use std::collections::HashMap;
use std::path::Path;
use std::sync::Arc;

use pyo3::exceptions::PyValueError;
use pyo3::prelude::*;
use pyo3::types::{PyBool, PyBytes, PyDict, PyList};
use pyo3::IntoPyObjectExt;

pub mod biff;
pub mod commands;
pub mod crypto;
pub mod format;
pub mod formula;
pub mod grid;
pub mod ooxml;
mod safe_write;
pub mod vba;
pub(crate) mod win_locale;
pub mod xll;

use commands::{
    ActivateFormControlCommand, AddCfRuleCommand, AddDaxCalcColumnCommand, AddDrawingCommand,
    AddInkStrokeCommand, AddRelationshipCommand, AddThreadedCommentCommand,
    ApplyColumnFilterCommand, ApplyCustomViewCommand, ClearAutoFilterCommand, ClearCfRulesCommand,
    ClearInkStrokesCommand, CommandHistory, CreateChartCommand, CreatePivotSlicerCommand,
    CreatePivotTableCommand, CreatePivotTimelineCommand, CreateSparklineGroupCommand,
    CreateTableCommand, DeleteCfRuleCommand, DeleteChartCommand, DeleteCommentCommand,
    DeleteCustomViewCommand, DeleteDefinedNameCommand, DeleteDrawingCommand,
    DeletePivotSlicerCommand, DeletePivotTableCommand, DeletePivotTimelineCommand,
    DeleteSparklineGroupCommand, DeleteTableCommand, DeleteThreadedCommentCommand,
    DeleteValidationCommand, DrillDownPivotCommand, FreezePanesCommand, GroupOutlineCommand,
    ImportDataModelTableCommand, MacroAction, MacroActionKind, MergeRangeCommand,
    ProtectSheetCommand, ProtectWorkbookCommand, ReapplyAutoFilterCommand,
    RecalculateDataModelCommand, RefreshPivotTableCommand, RemoveDataModelTableCommand,
    RemoveDaxMeasureCommand, RemoveInkStrokeCommand, RemoveRelationshipCommand,
    RemoveVbaModuleCommand, ReorderCfRulesCommand, ReorderDrawingCommand,
    ResetAllPageBreaksCommand, ResizeAxisCommand, ResizeAxisRangeCommand, ResizeTableCommand,
    ResolveThreadedCommentCommand, ReviewChangeAction, ReviewChangeCommand, RunVbaMacroCommand,
    SaveCustomViewCommand, ScrubDocumentCommand, SetArrayFormulaCommand, SetCommentCommand,
    SetDaxMeasureCommand, SetDefinedNameCommand, SetHyperlinkCommand, SetPrintAreaCommand,
    SetPrintTitlesCommand, SetProtectedRangesCommand, SetRangeCommand, SetSplitPanesCommand,
    SetStyleCommand, SetTableColumnTotalCommand, SetTimelineSelectionCommand, SetValidationCommand,
    SetVbaModuleCommand, SetWindowViewCommand, SheetMutCommand, ShiftCellsCommand,
    ShiftColsRightCommand, ShiftRowsBelowCommand, ShowOutlineLevelCommand, SortRangeCommand,
    ToggleAutoFilterCommand, ToggleManualPageBreakCommand, ToggleOutlineGroupCommand,
    ToggleSlicerSelectionCommand, UnprotectSheetCommand, UnprotectWorkbookCommand,
    UpdateCfRuleCommand, UpdateChartCommand, UpdateDrawingCommand, UpdatePageSetupCommand,
    UpdatePivotSlicerCommand, UpdatePivotTableCommand, UpdatePivotTimelineCommand,
    UpdateSparklineGroupCommand, UpdateTableCommand, VbaMacroOutput,
};
use format::{date_to_serial, serial_to_date_hms};
use formula::{EvalValue, Expr, RefCoord, SheetRefTarget};
use grid::{
    break_external_link, build_sparkline_items, compute_print_pages,
    compute_print_pages_with_areas, consolidate_ranges, create_chart_from_selection,
    create_scenario_summary_sheet, delete_scenario, evaluate_chart_snapshot, evaluate_chart_spec,
    find_invalid_cells, flash_fill, format_header_footer_sections_with_sequence, format_sqref_str,
    format_ymd_iso, get_outline_info, get_validation_dropdown_items, goal_seek,
    insert_subtotal_groups, is_date_num_format, normalize_sqref, parse_header_footer_sections,
    parse_sqref_str, parse_ymd_iso, rect_to_anchor, remove_duplicates, resolve_drawing_rect,
    resolve_table_style_palette, save_scenario, set_data_table, sheet_scroll_geometry,
    show_scenario, slicer_items_snapshot, timeline_snapshot, validate_cell_input, AnchorKind,
    AnchorPlacement, AnchorPoint, AutoFilterState, BorderLineStyle, BorderWeight, BoxWhiskerGroup,
    CalcMode, CellBounds, CellComment, CellCoord, CellHyperlink, CellValue, CfCellVisual,
    CfIconSetType, CfOperator, CfRuleKind, CfTextOperator, CfTimePeriod, Cfvo, CfvoType,
    ChartAxisGroup, ChartAxisSnapshot, ChartAxisSpec, ChartAxisType, ChartDataLabels,
    ChartDisplayBlanksAs, ChartErrorBarDirection, ChartErrorBarType, ChartErrorBars,
    ChartLegendPos, ChartManualLayout, ChartRowCol, ChartSeries, ChartSeriesSnapshot,
    ChartSnapshot, ChartSpec, ChartTickLabelPos, ChartTickMark, ChartTrendline,
    ChartTrendlineSnapshot, ChartTrendlineType, ChartType, ChartUpdate, ColumnFilterOptions,
    ConditionalFormatRule, ConsolidateResult, ConsolidationFunction, CustomFilterCriterion,
    CustomWorkbookViewSpec, DataModel, DataModelRelationship, DataModelTable, DataModelValue,
    DataTableSpec, DateGroupItem, DaxMeasure, DefinedName, DrawingKind, DrawingObject,
    DrawingReorderOp, DrawingUpdate, DxfBorderEdge, DxfBorders, DxfFill, DxfFont, DxfStyle,
    DynamicFilterCriteria, EnableSelection, EndDirection, ExcelTable, ExternalWorkbookLink,
    FileSharingSpec, FillPattern, FilterColumnRule, FilterDateGroup, FindLookIn, FindMatch,
    FindOptions, FormControlKind, FormattedHeaderFooterLine, GridError, HeaderFooterRun,
    HeaderFooterTimestamp, HistogramBin, HorizontalAlign, ImageViewportEntry, InkPenKind,
    InkStroke, NonEmptyCellEntry, OutlineInfo, PageSetupPatch, PageSetupSpec, PaperSize,
    ParetoPoint, PasswordVerifier, PersonRecord, PivotCache, PivotCacheValue, PivotCalculatedField,
    PivotCalculatedItem, PivotChartSource, PivotDataField, PivotDateGroupingKind,
    PivotFieldCalculation, PivotFieldFilter, PivotFieldOrientation, PivotFieldSpec,
    PivotFilterType, PivotGroupingSpec, PivotReportLayout, PivotSlicer, PivotSlicerItemState,
    PivotSlicerUpdate, PivotTable, PivotTableStyleInfo, PivotTableUpdate, PivotTimeline,
    PivotTimelineSnapshot, PivotTimelineUpdate, PrintPaginationResult, PrintTitlesSpec,
    ProtectedRange, ProtectionPatch, ScenarioInputCell, ScenarioSpec, ScenarioSummaryResult,
    ShapePreset, ShapeStyle, SheetProtection, SheetVisibility, SlicerCrossFilterType, SlicerSort,
    SortKey, SortOn, SortOrder, SortSpec, SparklineCellVisual, SparklineColors, SparklineGroup,
    SparklineGroupUpdate, SparklineOrientation, SparklineScale, SparklineType, StylePatch,
    StyledCellEntry, TableCellVisual, TableStylePalette, ThreadedComment, TimelineGranularity,
    TotalsCalculation, UnderlineStyle, ValidationAlertStyle, ValidationRule, ValidationType,
    WaterfallStep, WindowViewMode, Workbook, WorkbookProtection, XlCellType, DEFAULT_COL_WIDTH,
    DEFAULT_ROW_HEIGHT,
};

pub const MAX_ROWS: u32 = 1_048_576;
pub const MAX_COLS: u16 = 16_384;

pub type AxisStylesSnapshot = (u32, Vec<(u32, u32)>, Vec<(u16, u32)>);

pyo3::create_exception!(hms_excel_core, VbaSecurityError, PyValueError);

fn to_py_err(err: GridError) -> PyErr {
    match err {
        GridError::VbaSecurityError(msg) => VbaSecurityError::new_err(msg),
        other => PyValueError::new_err(other.to_string()),
    }
}

fn parse_find_look_in(obj: Option<&Bound<'_, PyAny>>, default: FindLookIn) -> PyResult<FindLookIn> {
    let Some(val) = obj else {
        return Ok(default);
    };
    if val.is_instance_of::<PyBool>() {
        return Err(PyValueError::new_err(
            "look_in must be str or int, not bool",
        ));
    }
    if let Ok(code) = val.extract::<i32>() {
        return FindLookIn::from_typelib_i32(code)
            .ok_or_else(|| PyValueError::new_err(format!("unknown FindLookIn code: {code}")));
    }
    if let Ok(s) = val.extract::<String>() {
        return FindLookIn::parse_str(&s).map_err(to_py_err);
    }
    Err(PyValueError::new_err("look_in must be str or int"))
}

fn parse_xl_cell_type(val: &Bound<'_, PyAny>) -> PyResult<XlCellType> {
    if val.is_instance_of::<PyBool>() {
        return Err(PyValueError::new_err(
            "cell_type must be str or int, not bool",
        ));
    }
    if let Ok(code) = val.extract::<i32>() {
        return XlCellType::from_typelib_i32(code)
            .ok_or_else(|| PyValueError::new_err(format!("unknown XlCellType code: {code}")));
    }
    if let Ok(s) = val.extract::<String>() {
        return XlCellType::parse_str(&s).map_err(to_py_err);
    }
    Err(PyValueError::new_err("cell_type must be str or int"))
}

type PyFindMatch = (String, u32, u16, String, String, String);
type PyAuditRect = (String, u32, u16, u32, u16, bool);
type PyEvalStep = (String, usize, usize, String);

fn parse_single_char(s: &str, name: &str) -> PyResult<char> {
    let mut chars = s.chars();
    let Some(first) = chars.next() else {
        return Err(PyValueError::new_err(format!("{name} must not be empty")));
    };
    if chars.next().is_some() {
        return Err(PyValueError::new_err(format!(
            "{name} must be a single character"
        )));
    }
    Ok(first)
}

fn parse_optional_single_char(opt: Option<&str>, name: &str) -> PyResult<Option<char>> {
    match opt {
        None | Some("") => Ok(None),
        Some(s) => parse_single_char(s, name).map(Some),
    }
}

fn find_match_to_tuple(m: FindMatch) -> PyFindMatch {
    let a1 = m.coord.to_a1();
    (m.sheet, m.coord.row, m.coord.col, a1, m.display, m.raw)
}

fn parse_totals_calculation(val: &Bound<'_, PyAny>) -> PyResult<TotalsCalculation> {
    if val.is_instance_of::<PyBool>() {
        return Err(PyValueError::new_err(
            "totals calculation must be str or int, not bool",
        ));
    }
    if let Ok(code) = val.extract::<i32>() {
        return TotalsCalculation::from_typelib_i32(code).ok_or_else(|| {
            PyValueError::new_err(format!("unknown TotalsCalculation code: {code}"))
        });
    }
    if let Ok(s) = val.extract::<String>() {
        return TotalsCalculation::parse_flexible(&s).map_err(to_py_err);
    }
    Err(PyValueError::new_err(
        "totals calculation must be str or int",
    ))
}

fn excel_table_to_py_dict(py: Python<'_>, sheet: &str, tbl: &ExcelTable) -> PyResult<Py<PyDict>> {
    let dict = PyDict::new(py);
    dict.set_item("sheet", sheet)?;
    dict.set_item("id", tbl.id)?;
    dict.set_item("name", &tbl.name)?;
    dict.set_item("display_name", &tbl.display_name)?;
    dict.set_item(
        "range",
        (
            tbl.range.0.row,
            tbl.range.0.col,
            tbl.range.1.row,
            tbl.range.1.col,
        ),
    )?;
    dict.set_item("header_row_count", tbl.header_row_count)?;
    dict.set_item("totals_row_count", tbl.totals_row_count)?;
    dict.set_item("show_headers", tbl.header_row_count > 0)?;
    dict.set_item("show_totals", tbl.totals_row_count > 0)?;
    dict.set_item("show_first_column", tbl.show_first_column)?;
    dict.set_item("show_last_column", tbl.show_last_column)?;
    dict.set_item("show_row_stripes", tbl.show_row_stripes)?;
    dict.set_item("show_column_stripes", tbl.show_column_stripes)?;
    dict.set_item("style_name", &tbl.style_name)?;
    dict.set_item(
        "header_filter_ref",
        tbl.auto_filter.as_ref().map(|af| {
            (
                af.range.0.row,
                af.range.0.col,
                af.range.1.row,
                af.range.1.col,
            )
        }),
    )?;
    dict.set_item(
        "auto_filter",
        tbl.auto_filter
            .as_ref()
            .map(|af| auto_filter_state_to_py_dict(py, &tbl.name, sheet, af))
            .transpose()?,
    )?;

    let mut cols: Vec<Py<PyDict>> = Vec::with_capacity(tbl.columns.len());
    for col in &tbl.columns {
        let cd = PyDict::new(py);
        cd.set_item("id", col.id)?;
        cd.set_item("name", &col.name)?;
        cd.set_item("totals_label", col.totals_label.as_deref())?;
        cd.set_item("totals_calculation", col.totals_calculation.as_str())?;
        cd.set_item(
            "totals_calculation_code",
            col.totals_calculation.to_typelib_i32(),
        )?;
        cd.set_item("totals_formula", col.totals_formula.as_deref())?;
        cd.set_item(
            "calculated_column_formula",
            col.calculated_column_formula.as_deref(),
        )?;
        cols.push(cd.unbind());
    }
    dict.set_item("columns", cols)?;
    Ok(dict.unbind())
}

fn table_visual_to_py_dict(py: Python<'_>, vis: &TableCellVisual) -> PyResult<Py<PyDict>> {
    let dict = PyDict::new(py);
    dict.set_item("table_name", &vis.table_name)?;
    dict.set_item("role", vis.role)?;
    dict.set_item("fill_rgb", vis.fill_rgb)?;
    dict.set_item("font_color_rgb", vis.font_color_rgb)?;
    dict.set_item("bold", vis.bold)?;
    dict.set_item("border_top_rgb", vis.border_top_rgb)?;
    dict.set_item("border_bottom_rgb", vis.border_bottom_rgb)?;
    dict.set_item("border_bottom_double", vis.border_bottom_double)?;
    dict.set_item("border_rgb", vis.border_rgb)?;
    Ok(dict.unbind())
}

fn table_palette_to_py_dict(py: Python<'_>, p: &TableStylePalette) -> PyResult<Py<PyDict>> {
    let dict = PyDict::new(py);
    dict.set_item("style_name", &p.style_name)?;
    dict.set_item("header_fill", p.header_fill)?;
    dict.set_item("header_fg", p.header_fg)?;
    dict.set_item("header_bold", p.header_bold)?;
    dict.set_item("stripe1_fill", p.stripe1_fill)?;
    dict.set_item("stripe2_fill", p.stripe2_fill)?;
    dict.set_item("stripe1_fg", p.stripe1_fg)?;
    dict.set_item("stripe2_fg", p.stripe2_fg)?;
    dict.set_item("col_stripe1_fill", p.col_stripe1_fill)?;
    dict.set_item("col_stripe2_fill", p.col_stripe2_fill)?;
    dict.set_item("first_col_bold", p.first_col_bold)?;
    dict.set_item("first_col_fill", p.first_col_fill)?;
    dict.set_item("first_col_fg", p.first_col_fg)?;
    dict.set_item("last_col_bold", p.last_col_bold)?;
    dict.set_item("last_col_fill", p.last_col_fill)?;
    dict.set_item("last_col_fg", p.last_col_fg)?;
    dict.set_item("totals_fill", p.totals_fill)?;
    dict.set_item("totals_fg", p.totals_fg)?;
    dict.set_item("totals_bold", p.totals_bold)?;
    dict.set_item("totals_top_border", p.totals_top_border)?;
    dict.set_item("totals_bottom_double_border", p.totals_bottom_double_border)?;
    dict.set_item("border_rgb", p.border_rgb)?;
    Ok(dict.unbind())
}

fn filter_column_rule_to_py_dict(py: Python<'_>, rule: &FilterColumnRule) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("operator", rule.operator().as_str())?;
    d.set_item("operator_code", rule.operator().to_typelib_i32())?;
    match rule {
        FilterColumnRule::Values {
            values,
            include_blank,
            date_groups,
        } => {
            d.set_item("type", "values")?;
            d.set_item("values", values)?;
            d.set_item("include_blank", *include_blank)?;
            let mut dgs = Vec::with_capacity(date_groups.len());
            for dg in date_groups {
                let item = PyDict::new(py);
                item.set_item("grouping", dg.grouping.as_str())?;
                item.set_item("grouping_code", dg.grouping.to_typelib_i32())?;
                item.set_item("year", dg.year)?;
                item.set_item("month", dg.month)?;
                item.set_item("day", dg.day)?;
                item.set_item("hour", dg.hour)?;
                item.set_item("minute", dg.minute)?;
                item.set_item("second", dg.second)?;
                dgs.push(item.unbind());
            }
            d.set_item("date_groups", dgs)?;
        }
        FilterColumnRule::Custom { criteria, and_mode } => {
            d.set_item("type", "custom")?;
            d.set_item("and_mode", *and_mode)?;
            let mut crits = Vec::with_capacity(criteria.len());
            for c in criteria {
                let item = PyDict::new(py);
                item.set_item("op", c.op.as_str())?;
                item.set_item("val", &c.val)?;
                crits.push(item.unbind());
            }
            d.set_item("criteria", crits)?;
        }
        FilterColumnRule::Top10 {
            top,
            percent,
            val,
            filter_val,
        } => {
            d.set_item("type", "top10")?;
            d.set_item("top", *top)?;
            d.set_item("percent", *percent)?;
            d.set_item("val", *val)?;
            d.set_item("filter_val", *filter_val)?;
        }
        FilterColumnRule::Dynamic {
            criteria,
            val,
            max_val,
        } => {
            d.set_item("type", "dynamic")?;
            d.set_item("criteria", criteria.as_str())?;
            d.set_item("criteria_ooxml", criteria.as_ooxml_str())?;
            d.set_item("criteria_code", criteria.to_typelib_i32())?;
            d.set_item("val", *val)?;
            d.set_item("max_val", *max_val)?;
        }
        FilterColumnRule::Color {
            target_rgb,
            is_font,
        } => {
            d.set_item("type", "color")?;
            d.set_item("target_rgb", *target_rgb)?;
            d.set_item("is_font", *is_font)?;
        }
    }
    Ok(d.unbind())
}

fn sort_spec_to_py_dict(py: Python<'_>, ss: &SortSpec) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item(
        "range",
        (
            ss.range.0.row,
            ss.range.0.col,
            ss.range.1.row,
            ss.range.1.col,
        ),
    )?;
    d.set_item("has_header", ss.has_header)?;
    d.set_item("case_sensitive", ss.case_sensitive)?;
    let mut keys = Vec::with_capacity(ss.keys.len());
    for k in &ss.keys {
        let kd = PyDict::new(py);
        kd.set_item("col_offset", k.col_offset)?;
        kd.set_item("order", k.order.as_str())?;
        kd.set_item("order_code", k.order.to_typelib_i32())?;
        kd.set_item("sort_on", k.sort_on.as_str())?;
        kd.set_item("sort_on_code", k.sort_on.to_typelib_i32())?;
        kd.set_item("target_rgb", k.target_rgb)?;
        kd.set_item("case_sensitive", k.case_sensitive)?;
        kd.set_item("custom_list", k.custom_list.clone())?;
        keys.push(kd.unbind());
    }
    d.set_item("keys", keys)?;
    Ok(d.unbind())
}

fn auto_filter_state_to_py_dict(
    py: Python<'_>,
    table_name: &str,
    sheet: &str,
    af: &AutoFilterState,
) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("sheet", sheet)?;
    d.set_item(
        "table_name",
        if table_name.is_empty() {
            None
        } else {
            Some(table_name)
        },
    )?;
    d.set_item(
        "range",
        (
            af.range.0.row,
            af.range.0.col,
            af.range.1.row,
            af.range.1.col,
        ),
    )?;
    let cols_dict = PyDict::new(py);
    let mut col_ids: Vec<u16> = af.columns.keys().copied().collect();
    col_ids.sort_unstable();
    for cid in col_ids {
        cols_dict.set_item(cid, filter_column_rule_to_py_dict(py, &af.columns[&cid])?)?;
    }
    d.set_item("columns", cols_dict)?;
    d.set_item(
        "sort_state",
        af.sort_state
            .as_ref()
            .map(|ss| sort_spec_to_py_dict(py, ss))
            .transpose()?,
    )?;
    Ok(d.unbind())
}

fn column_filter_options_to_py_dict(
    py: Python<'_>,
    opts: &ColumnFilterOptions,
) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("col_id", opts.col_id)?;
    d.set_item("abs_col", opts.abs_col)?;
    d.set_item("header", &opts.header)?;
    d.set_item("total_rows", opts.total_rows)?;
    d.set_item("blank_count", opts.blank_count)?;
    d.set_item("blank_checked", opts.blank_checked)?;

    let mut uvals = Vec::with_capacity(opts.unique_values.len());
    for u in &opts.unique_values {
        let ud = PyDict::new(py);
        ud.set_item("value", &u.value)?;
        ud.set_item("count", u.count)?;
        ud.set_item("checked", u.checked)?;
        ud.set_item("is_date", u.is_date)?;
        uvals.push(ud.unbind());
    }
    d.set_item("unique_values", uvals)?;

    let mut years = Vec::with_capacity(opts.date_tree.len());
    for yr in &opts.date_tree {
        let yd = PyDict::new(py);
        yd.set_item("year", yr.year)?;
        yd.set_item("count", yr.count)?;
        yd.set_item("checked", yr.checked)?;
        let mut months = Vec::with_capacity(yr.months.len());
        for mo in &yr.months {
            let md = PyDict::new(py);
            md.set_item("month", mo.month)?;
            md.set_item("name", &mo.name)?;
            md.set_item("count", mo.count)?;
            md.set_item("checked", mo.checked)?;
            let mut days = Vec::with_capacity(mo.days.len());
            for dy in &mo.days {
                let dd = PyDict::new(py);
                dd.set_item("day", dy.day)?;
                dd.set_item("count", dy.count)?;
                dd.set_item("checked", dy.checked)?;
                days.push(dd.unbind());
            }
            md.set_item("days", days)?;
            months.push(md.unbind());
        }
        yd.set_item("months", months)?;
        years.push(yd.unbind());
    }
    d.set_item("date_tree", years)?;
    d.set_item("fill_colors", &opts.fill_colors)?;
    d.set_item("font_colors", &opts.font_colors)?;
    d.set_item("has_no_fill", opts.has_no_fill)?;
    d.set_item("has_auto_font", opts.has_auto_font)?;
    d.set_item(
        "active_rule",
        opts.active_rule
            .as_ref()
            .map(|r| filter_column_rule_to_py_dict(py, r))
            .transpose()?,
    )?;
    Ok(d.unbind())
}

fn parse_rgb_py_opt(val: Option<&Bound<'_, PyAny>>) -> PyResult<Option<u32>> {
    let Some(v) = val else {
        return Ok(None);
    };
    if v.is_none() {
        return Ok(None);
    }
    if v.is_instance_of::<PyBool>() {
        return Err(PyValueError::new_err("RGB color cannot be bool"));
    }
    if let Ok(n) = v.extract::<u32>() {
        grid::style::validate_rgb(n).map_err(to_py_err)?;
        return Ok(Some(n));
    }
    if let Ok(s) = v.extract::<String>() {
        let trimmed = s.trim();
        let hex = trimmed
            .strip_prefix('#')
            .or_else(|| trimmed.strip_prefix("0x"))
            .or_else(|| trimmed.strip_prefix("0X"))
            .unwrap_or(trimmed);
        if hex.len() != 6 || !hex.bytes().all(|b| b.is_ascii_hexdigit()) {
            return Err(PyValueError::new_err(format!("invalid RGB hex '{s}'")));
        }
        let n = u32::from_str_radix(hex, 16)
            .map_err(|e| PyValueError::new_err(format!("invalid RGB hex '{s}': {e}")))?;
        return Ok(Some(n));
    }
    Err(PyValueError::new_err(
        "target_rgb must be 24-bit int, '#RRGGBB' string, or None",
    ))
}

fn parse_date_group_py(obj: &Bound<'_, PyDict>) -> PyResult<DateGroupItem> {
    let year: i32 = obj
        .get_item("year")?
        .ok_or_else(|| PyValueError::new_err("date_group requires 'year'"))?
        .extract()?;
    let month: Option<u32> = obj
        .get_item("month")?
        .filter(|v| !v.is_none())
        .map(|v| v.extract())
        .transpose()?;
    let day: Option<u32> = obj
        .get_item("day")?
        .filter(|v| !v.is_none())
        .map(|v| v.extract())
        .transpose()?;
    let hour: Option<u32> = obj
        .get_item("hour")?
        .filter(|v| !v.is_none())
        .map(|v| v.extract())
        .transpose()?;
    let minute: Option<u32> = obj
        .get_item("minute")?
        .filter(|v| !v.is_none())
        .map(|v| v.extract())
        .transpose()?;
    let second: Option<u32> = obj
        .get_item("second")?
        .filter(|v| !v.is_none())
        .map(|v| v.extract())
        .transpose()?;
    let grouping = if let Some(g_val) = obj.get_item("grouping")?.filter(|v| !v.is_none()) {
        if let Ok(code) = g_val.extract::<i32>() {
            FilterDateGroup::from_typelib_i32(code)
                .ok_or_else(|| PyValueError::new_err(format!("unknown grouping code {code}")))?
        } else {
            let s: String = g_val.extract()?;
            FilterDateGroup::parse_flexible(&s).map_err(to_py_err)?
        }
    } else if day.is_some() {
        FilterDateGroup::Day
    } else if month.is_some() {
        FilterDateGroup::Month
    } else {
        FilterDateGroup::Year
    };
    Ok(DateGroupItem {
        grouping,
        year,
        month,
        day,
        hour,
        minute,
        second,
    })
}

fn parse_filter_column_rule(val: &Bound<'_, PyAny>) -> PyResult<FilterColumnRule> {
    if let Ok(json_str) = val.extract::<String>() {
        return serde_json::from_str::<FilterColumnRule>(&json_str)
            .map_err(|e| PyValueError::new_err(format!("invalid filter rule JSON: {e}")));
    }
    let dict = val
        .downcast::<PyDict>()
        .map_err(|_| PyValueError::new_err("filter rule must be a dict or JSON string"))?;
    let rtype = dict
        .get_item("type")?
        .and_then(|v| v.extract::<String>().ok())
        .map(|s| s.trim().to_ascii_lowercase());

    match rtype.as_deref() {
        Some("values") | None
            if rtype.as_deref() == Some("values")
                || dict.contains("values")?
                || dict.contains("date_groups")? =>
        {
            let values: Vec<String> = dict
                .get_item("values")?
                .filter(|v| !v.is_none())
                .map(|v| v.extract())
                .transpose()?
                .unwrap_or_default();
            let include_blank: bool = dict
                .get_item("include_blank")?
                .filter(|v| !v.is_none())
                .map(|v| v.extract())
                .transpose()?
                .unwrap_or(false);
            let mut date_groups = Vec::new();
            if let Some(dg_list) = dict.get_item("date_groups")?.filter(|v| !v.is_none()) {
                for item in dg_list.try_iter()? {
                    let item = item?;
                    let item_dict = item
                        .downcast::<PyDict>()
                        .map_err(|_| PyValueError::new_err("date_groups entries must be dicts"))?;
                    date_groups.push(parse_date_group_py(item_dict)?);
                }
            }
            Ok(FilterColumnRule::Values {
                values,
                include_blank,
                date_groups,
            })
        }
        Some("custom") => {
            let and_mode: bool = dict
                .get_item("and_mode")?
                .filter(|v| !v.is_none())
                .map(|v| v.extract())
                .transpose()?
                .unwrap_or(false);
            let mut criteria = Vec::new();
            if let Some(clist) = dict.get_item("criteria")?.filter(|v| !v.is_none()) {
                for item in clist.try_iter()? {
                    let item = item?;
                    let cd = item.downcast::<PyDict>().map_err(|_| {
                        PyValueError::new_err("custom criteria entries must be dicts")
                    })?;
                    let op_str: String = cd
                        .get_item("op")?
                        .or_else(|| cd.get_item("operator").ok().flatten())
                        .ok_or_else(|| PyValueError::new_err("custom criterion requires 'op'"))?
                        .extract()?;
                    let val_s: String = cd
                        .get_item("val")?
                        .or_else(|| cd.get_item("value").ok().flatten())
                        .map(|v| v.extract())
                        .transpose()?
                        .unwrap_or_default();
                    criteria.push(
                        CustomFilterCriterion::from_shorthand(&op_str, &val_s)
                            .map_err(to_py_err)?,
                    );
                }
            }
            Ok(FilterColumnRule::Custom { criteria, and_mode })
        }
        Some("top10") => {
            let top: bool = dict
                .get_item("top")?
                .filter(|v| !v.is_none())
                .map(|v| v.extract())
                .transpose()?
                .unwrap_or(true);
            let percent: bool = dict
                .get_item("percent")?
                .filter(|v| !v.is_none())
                .map(|v| v.extract())
                .transpose()?
                .unwrap_or(false);
            let val_f: f64 = dict
                .get_item("val")?
                .or_else(|| dict.get_item("value").ok().flatten())
                .map(|v| v.extract())
                .transpose()?
                .unwrap_or(10.0);
            let filter_val: Option<f64> = dict
                .get_item("filter_val")?
                .filter(|v| !v.is_none())
                .map(|v| v.extract())
                .transpose()?;
            Ok(FilterColumnRule::Top10 {
                top,
                percent,
                val: val_f,
                filter_val,
            })
        }
        Some("dynamic") => {
            let crit_obj = dict
                .get_item("criteria")?
                .ok_or_else(|| PyValueError::new_err("dynamic filter requires 'criteria'"))?;
            let criteria = if !crit_obj.is_instance_of::<PyBool>() {
                if let Ok(code) = crit_obj.extract::<i32>() {
                    DynamicFilterCriteria::from_typelib_i32(code).ok_or_else(|| {
                        PyValueError::new_err(format!("unknown DynamicFilterCriteria code {code}"))
                    })?
                } else {
                    let s: String = crit_obj.extract()?;
                    DynamicFilterCriteria::parse_flexible(&s).map_err(to_py_err)?
                }
            } else {
                return Err(PyValueError::new_err("dynamic criteria cannot be bool"));
            };
            let val_f: Option<f64> = dict
                .get_item("val")?
                .filter(|v| !v.is_none())
                .map(|v| v.extract())
                .transpose()?;
            let max_val: Option<f64> = dict
                .get_item("max_val")?
                .filter(|v| !v.is_none())
                .map(|v| v.extract())
                .transpose()?;
            Ok(FilterColumnRule::Dynamic {
                criteria,
                val: val_f,
                max_val,
            })
        }
        Some("color") => {
            let target_rgb = parse_rgb_py_opt(dict.get_item("target_rgb")?.as_ref())?;
            let is_font: bool = dict
                .get_item("is_font")?
                .filter(|v| !v.is_none())
                .map(|v| v.extract())
                .transpose()?
                .unwrap_or(false);
            Ok(FilterColumnRule::Color {
                target_rgb,
                is_font,
            })
        }
        other => Err(PyValueError::new_err(format!(
            "unsupported filter rule type: {:?}",
            other
        ))),
    }
}

fn parse_sort_keys(
    keys_obj: &Bound<'_, PyAny>,
    default_case_sensitive: bool,
) -> PyResult<Vec<SortKey>> {
    if let Ok(json_str) = keys_obj.extract::<String>() {
        return serde_json::from_str::<Vec<SortKey>>(&json_str)
            .map_err(|e| PyValueError::new_err(format!("invalid sort keys JSON: {e}")));
    }
    let mut keys = Vec::new();
    for item in keys_obj.try_iter()? {
        let item = item?;
        let kd = item
            .downcast::<PyDict>()
            .map_err(|_| PyValueError::new_err("sort keys must be dicts"))?;
        let col_offset: u16 = kd
            .get_item("col_offset")?
            .ok_or_else(|| PyValueError::new_err("sort key requires 'col_offset'"))?
            .extract()?;
        let order = if let Some(ord_obj) = kd.get_item("order")?.filter(|v| !v.is_none()) {
            if ord_obj.is_instance_of::<PyBool>() {
                return Err(PyValueError::new_err("sort order cannot be bool"));
            }
            if let Ok(code) = ord_obj.extract::<i32>() {
                SortOrder::from_typelib_i32(code).ok_or_else(|| {
                    PyValueError::new_err(format!("unknown SortOrder code {code}"))
                })?
            } else {
                let s: String = ord_obj.extract()?;
                SortOrder::parse_flexible(&s).map_err(to_py_err)?
            }
        } else {
            SortOrder::Ascending
        };
        let sort_on = if let Some(so_obj) = kd.get_item("sort_on")?.filter(|v| !v.is_none()) {
            if so_obj.is_instance_of::<PyBool>() {
                return Err(PyValueError::new_err("sort_on cannot be bool"));
            }
            if let Ok(code) = so_obj.extract::<i32>() {
                SortOn::from_typelib_i32(code)
                    .ok_or_else(|| PyValueError::new_err(format!("unknown SortOn code {code}")))?
            } else {
                let s: String = so_obj.extract()?;
                SortOn::parse_flexible(&s).map_err(to_py_err)?
            }
        } else {
            SortOn::Values
        };
        let target_rgb = parse_rgb_py_opt(kd.get_item("target_rgb")?.as_ref())?;
        let case_sensitive: bool = kd
            .get_item("case_sensitive")?
            .filter(|v| !v.is_none())
            .map(|v| v.extract())
            .transpose()?
            .unwrap_or(default_case_sensitive);
        let custom_list: Option<Vec<String>> = kd
            .get_item("custom_list")?
            .filter(|v| !v.is_none())
            .map(|v| v.extract())
            .transpose()?;
        keys.push(SortKey {
            col_offset,
            order,
            sort_on,
            target_rgb,
            case_sensitive,
            custom_list,
        });
    }
    Ok(keys)
}

fn resolve_filter_col_id(
    wb: &Workbook,
    sheet: &str,
    col_arg: &Bound<'_, PyAny>,
    table_name: Option<&str>,
) -> PyResult<u16> {
    if col_arg.is_instance_of::<PyBool>() {
        return Err(PyValueError::new_err(
            "column selector must be col_id int or header str, not bool",
        ));
    }
    if let Ok(cid) = col_arg.extract::<u16>() {
        return Ok(cid);
    }
    if let Ok(header_name) = col_arg.extract::<String>() {
        let ws = wb.sheet(sheet).map_err(to_py_err)?;
        let af = match table_name {
            Some(tn) => ws
                .table_by_name(tn)
                .ok_or_else(|| to_py_err(GridError::TableNotFound(tn.to_string())))?
                .auto_filter
                .as_ref()
                .ok_or_else(|| {
                    to_py_err(GridError::InvalidAutoFilterRange(format!(
                        "table '{tn}' has no AutoFilter"
                    )))
                })?,
            None => ws.auto_filter().ok_or_else(|| {
                to_py_err(GridError::InvalidAutoFilterRange(format!(
                    "sheet '{}' has no active AutoFilter",
                    ws.name()
                )))
            })?,
        };
        let hdr_row = af.range.0.row;
        for c in af.range.0.col..=af.range.1.col {
            let disp = wb.get_cell_display(sheet, hdr_row, c).unwrap_or_default();
            if disp.eq_ignore_ascii_case(header_name.trim()) {
                return Ok(c - af.range.0.col);
            }
        }
        return Err(to_py_err(GridError::InvalidAutoFilterColumn(format!(
            "header '{header_name}' not found in AutoFilter"
        ))));
    }
    Err(PyValueError::new_err(
        "column selector must be int col_id or str header name",
    ))
}

#[pyfunction]
fn version() -> &'static str {
    env!("CARGO_PKG_VERSION")
}

#[pyfunction]
fn grid_limits() -> (u32, u16) {
    (MAX_ROWS, MAX_COLS)
}

#[pyfunction]
fn xls_parts_not_read(bytes: &[u8]) -> PyResult<Vec<&'static str>> {
    biff::biff8::xls_parts_not_read(bytes).map_err(to_py_err)
}

#[pyfunction]
fn shift_formula(formula_str: &str, dr: i32, dc: i32) -> String {
    formula::shift_formula(formula_str, dr, dc)
}

/// Character formats of a cell text as the interface gives them.
fn runs_from_py(runs: Vec<Bound<'_, PyDict>>) -> PyResult<Vec<crate::grid::RichTextRun>> {
    let mut parsed: Vec<crate::grid::RichTextRun> = Vec::with_capacity(runs.len());
    for rd in runs {
        let text: String = rd
            .get_item("text")?
            .map(|v| v.extract())
            .transpose()?
            .unwrap_or_default();
        let bold: bool = rd
            .get_item("bold")?
            .map(|v| v.extract())
            .transpose()?
            .unwrap_or(false);
        let italic: bool = rd
            .get_item("italic")?
            .map(|v| v.extract())
            .transpose()?
            .unwrap_or(false);
        let underline: bool = rd
            .get_item("underline")?
            .map(|v| v.extract())
            .transpose()?
            .unwrap_or(false);
        let strike: bool = rd
            .get_item("strike")?
            .map(|v| v.extract())
            .transpose()?
            .unwrap_or(false);
        let font_name: Option<String> = rd
            .get_item("font_name")?
            .filter(|v| !v.is_none())
            .map(|v| v.extract())
            .transpose()?;
        let font_size_tenth_pt: Option<u16> = rd
            .get_item("font_size")?
            .filter(|v| !v.is_none())
            .map(|v| v.extract::<f64>())
            .transpose()?
            .filter(|&sz| sz > 0.0 && sz <= 4096.0)
            .map(|sz| (sz * 10.0).round() as u16);
        let color_argb: Option<String> = rd
            .get_item("color")?
            .filter(|v| !v.is_none())
            .map(|v| v.extract::<String>())
            .transpose()?
            .map(|s| {
                let clean = s.trim().trim_start_matches('#').to_ascii_uppercase();
                if clean.len() == 6 {
                    format!("FF{clean}")
                } else {
                    clean
                }
            })
            .filter(|s| s.len() == 8 && s.chars().all(|c| c.is_ascii_hexdigit()));
        let vert_align = rd
            .get_item("vert_align")?
            .filter(|v| !v.is_none())
            .map(|v| v.extract::<String>())
            .transpose()?
            .and_then(|s| crate::grid::FontVertAlign::parse_str(&s))
            .unwrap_or_default();
        parsed.push(crate::grid::RichTextRun {
            text,
            bold,
            italic,
            underline,
            strike,
            font_name,
            font_size_tenth_pt,
            color_argb,
            vert_align,
        });
    }
    Ok(parsed)
}

#[pyclass(name = "PyWorkbook")]
pub struct PyWorkbook {
    workbook: Workbook,
    history: CommandHistory,
    vba_debug_session: Option<vba::debugger::VbaDebugSession>,
}

impl Default for PyWorkbook {
    fn default() -> Self {
        Self::new()
    }
}

#[pymethods]
impl PyWorkbook {
    #[new]
    pub fn new() -> Self {
        Self {
            workbook: Workbook::new(),
            history: CommandHistory::new(),
            vba_debug_session: None,
        }
    }

    #[staticmethod]
    #[pyo3(signature = (path, password = None))]
    pub fn from_xlsx(path: &str, password: Option<&str>) -> PyResult<Self> {
        Self::from_file(path, password)
    }

    #[staticmethod]
    #[pyo3(signature = (path, password = None))]
    pub fn from_file(path: &str, password: Option<&str>) -> PyResult<Self> {
        let mut workbook = biff::load_workbook_from_path_with_password(Path::new(path), password)
            .map_err(to_py_err)?;
        workbook.refresh_webservice_trust_cells();
        Ok(Self {
            workbook,
            history: CommandHistory::new(),
            vba_debug_session: None,
        })
    }

    #[staticmethod]
    #[pyo3(signature = (bytes, password = None))]
    pub fn from_xlsx_bytes(bytes: &[u8], password: Option<&str>) -> PyResult<Self> {
        Self::from_file_bytes(bytes, password)
    }

    #[staticmethod]
    #[pyo3(signature = (bytes, password = None))]
    pub fn from_file_bytes(bytes: &[u8], password: Option<&str>) -> PyResult<Self> {
        let mut workbook =
            biff::load_workbook_from_bytes_with_password(bytes, password).map_err(to_py_err)?;
        workbook.refresh_webservice_trust_cells();
        Ok(Self {
            workbook,
            history: CommandHistory::new(),
            vba_debug_session: None,
        })
    }

    #[pyo3(signature = (path, password = None))]
    pub fn load_xlsx(&mut self, path: &str, password: Option<&str>) -> PyResult<()> {
        self.load_file(path, password)
    }

    #[pyo3(signature = (path, password = None))]
    pub fn load_file(&mut self, path: &str, password: Option<&str>) -> PyResult<()> {
        let mut workbook = biff::load_workbook_from_path_with_password(Path::new(path), password)
            .map_err(to_py_err)?;
        workbook.refresh_webservice_trust_cells();
        self.workbook = workbook;
        self.history = CommandHistory::new();
        self.vba_debug_session = None;
        Ok(())
    }

    #[pyo3(signature = (path, password = None))]
    pub fn save_xlsx(&self, path: &str, password: Option<&str>) -> PyResult<()> {
        let p = Path::new(path);
        ooxml::write_xlsx_path_with_password(&self.workbook, p, password).map_err(to_py_err)?;
        self.workbook
            .set_source_path(Some(grid::workbook::normalize_display_source_path(p)));
        Ok(())
    }

    #[pyo3(signature = (password = None))]
    pub fn save_xlsx_bytes(&self, password: Option<&str>) -> PyResult<Vec<u8>> {
        ooxml::write_xlsx_bytes_with_password(&self.workbook, password).map_err(to_py_err)
    }

    #[pyo3(signature = (path, password = None))]
    pub fn save_xls(&self, path: &str, password: Option<&str>) -> PyResult<()> {
        let p = Path::new(path);
        biff::write_xls_path(&self.workbook, p, password).map_err(to_py_err)?;
        self.workbook
            .set_source_path(Some(grid::workbook::normalize_display_source_path(p)));
        Ok(())
    }

    #[pyo3(signature = (password = None))]
    pub fn save_xls_bytes(&self, password: Option<&str>) -> PyResult<Vec<u8>> {
        biff::write_xls_bytes(&self.workbook, password).map_err(to_py_err)
    }

    #[pyo3(signature = (path, password = None))]
    pub fn save_xlsb(&self, path: &str, password: Option<&str>) -> PyResult<()> {
        let p = Path::new(path);
        biff::write_xlsb_path(&self.workbook, p, password).map_err(to_py_err)?;
        self.workbook
            .set_source_path(Some(grid::workbook::normalize_display_source_path(p)));
        Ok(())
    }

    #[pyo3(signature = (password = None))]
    pub fn save_xlsb_bytes(&self, password: Option<&str>) -> PyResult<Vec<u8>> {
        biff::write_xlsb_bytes(&self.workbook, password).map_err(to_py_err)
    }

    pub fn save_ods(&self, path: &str) -> PyResult<()> {
        let p = Path::new(path);
        ooxml::write_ods_path(&self.workbook, p).map_err(to_py_err)?;
        self.workbook
            .set_source_path(Some(grid::workbook::normalize_display_source_path(p)));
        Ok(())
    }

    pub fn save_ods_bytes(&self) -> PyResult<Vec<u8>> {
        ooxml::write_ods_bytes(&self.workbook).map_err(to_py_err)
    }

    #[pyo3(signature = (path, password = None))]
    pub fn save_file(&self, path: &str, password: Option<&str>) -> PyResult<()> {
        let p = Path::new(path);
        let ext = p
            .extension()
            .and_then(|s| s.to_str())
            .map(|s| s.to_ascii_lowercase())
            .unwrap_or_default();
        match ext.as_str() {
            "xls" => biff::write_xls_path(&self.workbook, p, password).map_err(to_py_err)?,
            "xlsb" => biff::write_xlsb_path(&self.workbook, p, password).map_err(to_py_err)?,
            "ods" => ooxml::write_ods_path(&self.workbook, p).map_err(to_py_err)?,
            _ => ooxml::write_xlsx_path_with_password(&self.workbook, p, password)
                .map_err(to_py_err)?,
        }
        self.workbook
            .set_source_path(Some(grid::workbook::normalize_display_source_path(p)));
        Ok(())
    }

    pub fn archive_part_names(&self) -> Vec<String> {
        self.workbook.archive_part_names()
    }

    pub fn get_custom_part(&self, py: Python<'_>, part_path: &str) -> Option<Py<PyBytes>> {
        self.workbook
            .get_custom_part(part_path)
            .map(|b| PyBytes::new(py, b).unbind())
    }

    #[pyo3(signature = (part_path, data, content_type = None, workbook_rel_type = None))]
    pub fn set_custom_part(
        &mut self,
        part_path: &str,
        data: &[u8],
        content_type: Option<&str>,
        workbook_rel_type: Option<&str>,
    ) -> PyResult<()> {
        let cmd = commands::SetCustomPartCommand::new(
            part_path,
            data.to_vec(),
            content_type.map(str::to_string),
            workbook_rel_type.map(str::to_string),
        );
        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)
    }

    pub fn remove_custom_part(&mut self, part_path: &str) -> PyResult<bool> {
        self.workbook
            .validate_custom_part_path(part_path)
            .map_err(to_py_err)?;
        if self.workbook.get_custom_part(part_path).is_none() {
            return Ok(false);
        }
        let cmd = commands::RemoveCustomPartCommand::new(part_path);
        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)?;
        Ok(true)
    }

    pub fn list_custom_parts(&self) -> Vec<String> {
        self.workbook.list_custom_parts()
    }

    pub fn get_cell_comment(&self, sheet: &str, row: u32, col: u16) -> PyResult<Option<String>> {
        self.workbook
            .get_cell_comment(sheet, row, col)
            .map_err(to_py_err)
    }

    pub fn get_cell_hyperlink(&self, sheet: &str, row: u32, col: u16) -> PyResult<Option<String>> {
        self.workbook
            .get_cell_hyperlink(sheet, row, col)
            .map_err(to_py_err)
    }

    pub fn get_cell_hyperlink_info(
        &self,
        py: Python<'_>,
        sheet: &str,
        row: u32,
        col: u16,
    ) -> PyResult<Option<Py<PyDict>>> {
        let coord = CellCoord::new(row, col).map_err(to_py_err)?;
        let link_opt = self
            .workbook
            .get_cell_hyperlink_struct(sheet, row, col)
            .map_err(to_py_err)?;
        match link_opt {
            Some(link) => Ok(Some(hyperlink_to_py_dict(py, coord, &link)?)),
            None => Ok(None),
        }
    }

    #[pyo3(signature = (sheet, row, col, target = None, location = None, display = None, tooltip = None))]
    #[allow(clippy::too_many_arguments)]
    pub fn set_cell_hyperlink(
        &mut self,
        py: Python<'_>,
        sheet: &str,
        row: u32,
        col: u16,
        target: Option<String>,
        location: Option<String>,
        display: Option<String>,
        tooltip: Option<String>,
    ) -> PyResult<Option<Py<PyDict>>> {
        let coord = CellCoord::new(row, col).map_err(to_py_err)?;
        let clean_target = target.map(|s| s.trim().to_string()).unwrap_or_default();
        let clean_location = location
            .map(|s| s.trim().trim_start_matches('#').to_string())
            .filter(|s| !s.is_empty());
        let link_opt = if clean_target.is_empty() && clean_location.is_none() {
            None
        } else {
            Some(CellHyperlink {
                target: clean_target,
                location: clean_location,
                display: display.filter(|s| !s.is_empty()),
                tooltip: tooltip.filter(|s| !s.is_empty()),
            })
        };
        self.history
            .execute(
                Box::new(SetHyperlinkCommand::new(sheet, coord, link_opt.clone())),
                &mut self.workbook,
            )
            .map_err(to_py_err)?;
        match link_opt {
            Some(link) => Ok(Some(hyperlink_to_py_dict(py, coord, &link)?)),
            None => Ok(None),
        }
    }

    pub fn list_cell_hyperlinks(&self, py: Python<'_>, sheet: &str) -> PyResult<Vec<Py<PyDict>>> {
        let entries = self
            .workbook
            .list_cell_hyperlinks(sheet)
            .map_err(to_py_err)?;
        entries
            .into_iter()
            .map(|(c, l)| hyperlink_to_py_dict(py, c, &l))
            .collect()
    }

    pub fn list_viewport_dynamic_hyperlinks(
        &self,
        sheet: &str,
        r0: u32,
        c0: u16,
        r1: u32,
        c1: u16,
    ) -> PyResult<Vec<(u32, u16)>> {
        self.workbook
            .list_viewport_dynamic_hyperlinks(sheet, r0, c0, r1, c1)
            .map_err(to_py_err)
    }

    pub fn set_row_hidden(&mut self, sheet: &str, row: u32, hidden: bool) -> PyResult<()> {
        let canonical = self
            .workbook
            .sheet(sheet)
            .map_err(to_py_err)?
            .name()
            .to_string();
        self.workbook
            .set_row_hidden(sheet, row, hidden)
            .map_err(to_py_err)?;
        if self.history.is_macro_recording() {
            self.history.record_direct_macro_action(MacroAction::new(
                MacroActionKind::SetAxisHidden {
                    sheet: canonical.clone(),
                    is_col: false,
                    index: row,
                    hidden,
                },
                Some(canonical),
                Some(format!("{}:{}", row + 1, row + 1)),
                format!("Set row {} hidden={hidden}", row + 1),
            ));
        }
        Ok(())
    }

    pub fn is_row_hidden(&self, sheet: &str, row: u32) -> PyResult<bool> {
        self.workbook.is_row_hidden(sheet, row).map_err(to_py_err)
    }

    pub fn is_row_manually_hidden(&self, sheet: &str, row: u32) -> PyResult<bool> {
        self.workbook
            .sheet(sheet)
            .and_then(|ws| ws.is_row_manually_hidden(row))
            .map_err(to_py_err)
    }

    pub fn is_row_filter_hidden(&self, sheet: &str, row: u32) -> PyResult<bool> {
        self.workbook
            .sheet(sheet)
            .and_then(|ws| ws.is_row_filter_hidden(row))
            .map_err(to_py_err)
    }

    pub fn set_col_hidden(&mut self, sheet: &str, col: u16, hidden: bool) -> PyResult<()> {
        let canonical = self
            .workbook
            .sheet(sheet)
            .map_err(to_py_err)?
            .name()
            .to_string();
        self.workbook
            .set_col_hidden(sheet, col, hidden)
            .map_err(to_py_err)?;
        if self.history.is_macro_recording() {
            let col_ltr = grid::col_to_letters(col);
            self.history.record_direct_macro_action(MacroAction::new(
                MacroActionKind::SetAxisHidden {
                    sheet: canonical.clone(),
                    is_col: true,
                    index: col as u32,
                    hidden,
                },
                Some(canonical),
                Some(format!("{col_ltr}:{col_ltr}")),
                format!("Set column {col_ltr} hidden={hidden}"),
            ));
        }
        Ok(())
    }

    pub fn set_rows_hidden_range(
        &mut self,
        sheet: &str,
        start_row: u32,
        end_row: u32,
        hidden: bool,
    ) -> PyResult<()> {
        let canonical = self
            .workbook
            .sheet(sheet)
            .map_err(to_py_err)?
            .name()
            .to_string();
        let (s0, s1) = (start_row.min(end_row), start_row.max(end_row));
        self.workbook
            .set_rows_hidden_range(sheet, s0, s1, hidden)
            .map_err(to_py_err)?;
        if self.history.is_macro_recording() {
            self.history.record_direct_macro_action(MacroAction::new(
                MacroActionKind::SetAxisHiddenRange {
                    sheet: canonical.clone(),
                    is_col: false,
                    start: s0,
                    end: s1,
                    hidden,
                },
                Some(canonical),
                Some(format!("{}:{}", s0 + 1, s1 + 1)),
                format!("Set rows {}:{} hidden={hidden}", s0 + 1, s1 + 1),
            ));
        }
        Ok(())
    }

    pub fn set_cols_hidden_range(
        &mut self,
        sheet: &str,
        start_col: u16,
        end_col: u16,
        hidden: bool,
    ) -> PyResult<()> {
        let canonical = self
            .workbook
            .sheet(sheet)
            .map_err(to_py_err)?
            .name()
            .to_string();
        let (c0, c1) = (start_col.min(end_col), start_col.max(end_col));
        self.workbook
            .set_cols_hidden_range(sheet, c0, c1, hidden)
            .map_err(to_py_err)?;
        if self.history.is_macro_recording() {
            let l0 = grid::col_to_letters(c0);
            let l1 = grid::col_to_letters(c1);
            self.history.record_direct_macro_action(MacroAction::new(
                MacroActionKind::SetAxisHiddenRange {
                    sheet: canonical.clone(),
                    is_col: true,
                    start: c0 as u32,
                    end: c1 as u32,
                    hidden,
                },
                Some(canonical),
                Some(format!("{l0}:{l1}")),
                format!("Set columns {l0}:{l1} hidden={hidden}"),
            ));
        }
        Ok(())
    }

    pub fn is_col_hidden(&self, sheet: &str, col: u16) -> PyResult<bool> {
        self.workbook.is_col_hidden(sheet, col).map_err(to_py_err)
    }

    #[pyo3(signature = (sheet, start_row, end_exclusive = MAX_ROWS))]
    pub fn next_visible_row(
        &self,
        sheet: &str,
        start_row: u32,
        end_exclusive: u32,
    ) -> PyResult<Option<u32>> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        Ok(ws.next_visible_row_in_range(start_row, end_exclusive))
    }

    #[pyo3(signature = (sheet, start_col, end_exclusive = MAX_COLS))]
    pub fn next_visible_col(
        &self,
        sheet: &str,
        start_col: u16,
        end_exclusive: u16,
    ) -> PyResult<Option<u16>> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        Ok(ws.next_visible_col_in_range(start_col, end_exclusive))
    }

    pub fn get_tab_color(&self, sheet: &str) -> PyResult<Option<u32>> {
        self.workbook.get_tab_color(sheet).map_err(to_py_err)
    }

    #[pyo3(signature = (sheet, color_rgb = None))]
    pub fn set_tab_color(&mut self, sheet: &str, color_rgb: Option<u32>) -> PyResult<()> {
        let canonical = self
            .workbook
            .sheet(sheet)
            .map_err(to_py_err)?
            .name()
            .to_string();
        self.workbook
            .set_tab_color(sheet, color_rgb)
            .map_err(to_py_err)?;
        if self.history.is_macro_recording() {
            self.history.record_direct_macro_action(MacroAction::new(
                MacroActionKind::SetTabColor {
                    sheet: canonical.clone(),
                    color_rgb,
                },
                Some(canonical),
                None,
                "Set Tab Color",
            ));
        }
        Ok(())
    }

    pub fn sheet_names(&self) -> Vec<String> {
        self.workbook
            .sheet_names()
            .into_iter()
            .map(str::to_owned)
            .collect()
    }

    pub fn add_sheet(&mut self, name: &str) -> PyResult<()> {
        self.history
            .execute(Box::new(SheetMutCommand::add(name)), &mut self.workbook)
            .map_err(to_py_err)?;
        self.workbook.eval_if_auto();
        Ok(())
    }

    pub fn rename_sheet(&mut self, old_name: &str, new_name: &str) -> PyResult<()> {
        self.history
            .execute(
                Box::new(SheetMutCommand::rename(old_name, new_name)),
                &mut self.workbook,
            )
            .map_err(to_py_err)?;
        self.workbook.eval_if_auto();
        Ok(())
    }

    pub fn delete_sheet(&mut self, name: &str) -> PyResult<()> {
        self.history
            .execute(Box::new(SheetMutCommand::delete(name)), &mut self.workbook)
            .map_err(to_py_err)?;
        self.workbook.eval_if_auto();
        Ok(())
    }

    pub fn set_cell_input(&mut self, sheet: &str, row: u32, col: u16, raw: &str) -> PyResult<()> {
        let coord = CellCoord::new(row, col).map_err(to_py_err)?;
        self.history
            .execute(
                Box::new(SetRangeCommand::single(sheet, coord, raw)),
                &mut self.workbook,
            )
            .map_err(to_py_err)?;
        if self.workbook.calc_mode() == CalcMode::Manual {
            self.workbook.eval_manual_entry_formula(sheet, coord, raw);
        } else {
            self.workbook.eval_if_auto();
        }
        Ok(())
    }

    /// Enters `formula` for the whole block, as Ctrl+Shift+Enter does.
    pub fn set_array_formula(
        &mut self,
        sheet: &str,
        r0: u32,
        c0: u16,
        r1: u32,
        c1: u16,
        formula: &str,
    ) -> PyResult<()> {
        let tl = CellCoord::new(r0, c0).map_err(to_py_err)?;
        let br = CellCoord::new(r1, c1).map_err(to_py_err)?;
        if r1 < r0 || c1 < c0 || u64::from(r1 - r0 + 1) * u64::from(c1 - c0 + 1) > 262_144 {
            return Err(PyValueError::new_err(
                "The array formula covers too many cells.",
            ));
        }
        self.history
            .execute(
                Box::new(SetArrayFormulaCommand::new(sheet, tl, br, formula)),
                &mut self.workbook,
            )
            .map_err(to_py_err)?;
        if self.workbook.calc_mode() == CalcMode::Manual {
            self.workbook.eval_manual_entry_formula(sheet, tl, formula);
        } else {
            self.workbook.eval_if_auto();
        }
        Ok(())
    }

    /// The block of the Ctrl+Shift+Enter formula this cell belongs to, or `None`.
    pub fn array_block(
        &self,
        sheet: &str,
        row: u32,
        col: u16,
    ) -> PyResult<Option<(u32, u16, u32, u16)>> {
        let coord = CellCoord::new(row, col).map_err(to_py_err)?;
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        let first = ws.spill_origin_for(coord).unwrap_or(coord);
        Ok(ws
            .get_record(first)
            .and_then(|rec| rec.array.get())
            .map(|(rows, cols)| {
                (
                    first.row,
                    first.col,
                    first.row + rows - 1,
                    first.col + cols - 1,
                )
            }))
    }

    pub fn set_range_inputs(
        &mut self,
        sheet: &str,
        edits: Vec<(u32, u16, String)>,
    ) -> PyResult<()> {
        let _ = self.workbook.sheet(sheet).map_err(to_py_err)?;
        let mut parsed = Vec::with_capacity(edits.len());
        for (row, col, raw) in edits {
            let coord = CellCoord::new(row, col).map_err(to_py_err)?;
            parsed.push((coord, raw));
        }
        if parsed.is_empty() {
            return Ok(());
        }
        self.history
            .execute(
                Box::new(SetRangeCommand::new(sheet, parsed)),
                &mut self.workbook,
            )
            .map_err(to_py_err)?;
        self.workbook.eval_if_auto();
        Ok(())
    }

    #[pyo3(signature = (sheet, entries, auto_recalc = true))]
    pub fn set_cells_bulk(
        &mut self,
        py: Python<'_>,
        sheet: &str,
        entries: Vec<(u32, u16, String)>,
        auto_recalc: bool,
    ) -> PyResult<usize> {
        if self.history.is_in_group() {
            return Err(to_py_err(GridError::InvalidUndoGroup(
                "cannot run set_cells_bulk while an undo group is active".to_string(),
            )));
        }
        let count = py
            .allow_threads(|| self.workbook.set_cells_bulk_raw(sheet, &entries))
            .map_err(to_py_err)?;
        if count > 0 {
            self.history.clear_undo_redo();
            if auto_recalc {
                py.allow_threads(|| self.workbook.eval_if_auto());
            }
        }
        Ok(count)
    }

    pub fn set_parallel_recalc(&mut self, enabled: bool) {
        self.workbook.set_parallel_recalc(enabled);
    }

    pub fn is_parallel_recalc_enabled(&self) -> bool {
        self.workbook.is_parallel_recalc_enabled()
    }

    pub fn set_parallel_recalc_threshold(&mut self, threshold: usize) {
        self.workbook.set_parallel_recalc_threshold(threshold);
    }

    pub fn parallel_recalc_threshold(&self) -> usize {
        self.workbook.parallel_recalc_threshold()
    }

    pub fn formula_cell_count(&self) -> usize {
        self.workbook.formula_cell_count()
    }

    pub fn recalc_stats(&self, py: Python<'_>) -> PyResult<Py<PyDict>> {
        let d = PyDict::new(py);
        d.set_item("last_recalc_ms", self.workbook.last_recalc_ms())?;
        d.set_item("last_recalc_threads", self.workbook.last_recalc_threads())?;
        d.set_item("last_eval_cell_count", self.workbook.last_eval_cell_count())?;
        d.set_item("formula_cell_count", self.workbook.formula_cell_count())?;
        d.set_item(
            "parallel_enabled",
            self.workbook.is_parallel_recalc_enabled(),
        )?;
        d.set_item(
            "parallel_threshold",
            self.workbook.parallel_recalc_threshold(),
        )?;
        Ok(d.unbind())
    }

    pub fn iter_non_empty_cells(
        &self,
        sheet: &str,
        r0: u32,
        c0: u16,
        r1: u32,
        c1: u16,
    ) -> PyResult<Vec<NonEmptyCellEntry>> {
        self.workbook
            .iter_non_empty_cells(sheet, r0, c0, r1, c1)
            .map_err(to_py_err)
    }

    pub fn recalculate(&mut self, py: Python<'_>) {
        py.allow_threads(|| self.workbook.recalculate());
    }

    #[pyo3(signature = (callback = None))]
    pub fn set_web_fetch_callback(
        &mut self,
        py: Python<'_>,
        callback: Option<Py<PyAny>>,
    ) -> PyResult<()> {
        match callback {
            Some(cb) => {
                if !cb.bind(py).is_callable() {
                    return Err(PyValueError::new_err("web_fetch callback must be callable"));
                }
                let cb_arc = Arc::new(cb);
                let fetcher: grid::WebFetchFn = Arc::new(move |url: &str| {
                    Python::with_gil(|py| {
                        let Ok(obj) = cb_arc.call1(py, (url,)) else {
                            return Err(grid::ExcelError::Value);
                        };
                        if obj.is_none(py) {
                            return Err(grid::ExcelError::Value);
                        }
                        obj.extract::<String>(py)
                            .map_err(|_| grid::ExcelError::Value)
                    })
                });
                self.workbook.set_web_fetch_fn(Some(fetcher));
            }
            None => self.workbook.set_web_fetch_fn(None),
        }
        Ok(())
    }

    pub fn set_webservice_enabled(&mut self, py: Python<'_>, enabled: bool) {
        py.allow_threads(|| self.workbook.set_webservice_enabled(enabled));
    }

    pub fn webservice_enabled(&self) -> bool {
        self.workbook.webservice_enabled()
    }

    pub fn clear_webservice_cache(&self) {
        self.workbook.clear_webservice_cache();
    }

    pub fn blocked_webservice_urls(&self) -> Vec<String> {
        self.workbook.blocked_webservice_urls()
    }

    #[pyo3(signature = (path = None))]
    pub fn set_source_path(&self, path: Option<String>) {
        let normalized = path.map(|p| {
            if grid::workbook::is_bare_unsaved_workbook_title(&p) {
                p
            } else {
                grid::workbook::normalize_display_source_path(Path::new(&p))
            }
        });
        self.workbook.set_source_path(normalized);
    }

    pub fn source_path(&self) -> Option<String> {
        self.workbook.source_path()
    }

    pub fn get_cell_display(
        &self,
        py: Python<'_>,
        sheet: &str,
        row: u32,
        col: u16,
    ) -> PyResult<PyObject> {
        let s = self
            .workbook
            .get_cell_display(sheet, row, col)
            .map_err(to_py_err)?;
        excel_text_to_py(py, &s)
    }

    pub fn get_cell_raw(&self, sheet: &str, row: u32, col: u16) -> PyResult<String> {
        self.workbook
            .get_cell_raw(sheet, row, col)
            .map_err(to_py_err)
    }

    pub fn get_cell_formula(&self, sheet: &str, row: u32, col: u16) -> PyResult<Option<String>> {
        self.workbook
            .get_cell_formula(sheet, row, col)
            .map_err(to_py_err)
    }

    pub fn get_cell_value(
        &self,
        py: Python<'_>,
        sheet: &str,
        row: u32,
        col: u16,
    ) -> PyResult<PyObject> {
        let val = self
            .workbook
            .get_cell_value(sheet, row, col)
            .map_err(to_py_err)?;
        match val {
            CellValue::Empty => Ok(py.None()),
            CellValue::Number(n) => n.into_py_any(py),
            CellValue::Text(s) => excel_text_to_py(py, &s),
            CellValue::Bool(b) => b.into_py_any(py),
            CellValue::Error(e) => e.as_str().into_py_any(py),
        }
    }

    pub fn has_circular_ref(&self, sheet: &str, row: u32, col: u16) -> PyResult<bool> {
        self.workbook
            .has_circular_ref(sheet, row, col)
            .map_err(to_py_err)
    }

    pub fn last_eval_count(&self, sheet: &str, row: u32, col: u16) -> PyResult<usize> {
        self.workbook
            .last_eval_count(sheet, row, col)
            .map_err(to_py_err)
    }

    pub fn get_spill_bounds(
        &self,
        sheet: &str,
        row: u32,
        col: u16,
    ) -> PyResult<Option<(u32, u16, u32, u16)>> {
        let coord = CellCoord::new(row, col).map_err(to_py_err)?;
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        Ok(ws.spill_bounds(coord))
    }

    pub fn get_spill_origin(
        &self,
        sheet: &str,
        row: u32,
        col: u16,
    ) -> PyResult<Option<(u32, u16)>> {
        let coord = CellCoord::new(row, col).map_err(to_py_err)?;
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        Ok(ws.spill_origin_for(coord).map(|c| c.as_tuple()))
    }

    pub fn list_defined_names(&self) -> Vec<(String, Option<String>, String, String)> {
        self.workbook
            .defined_names()
            .iter()
            .map(|dn| {
                (
                    dn.name.clone(),
                    dn.scope.clone(),
                    dn.formula_or_ref.clone(),
                    dn.comment.clone(),
                )
            })
            .collect()
    }

    pub fn list_defined_names_detailed(&self, py: Python<'_>) -> PyResult<Vec<Py<PyDict>>> {
        let mut out = Vec::with_capacity(self.workbook.defined_names().len());
        for dn in self.workbook.defined_names() {
            let d = PyDict::new(py);
            d.set_item("name", &dn.name)?;
            d.set_item("scope", &dn.scope)?;
            d.set_item("formula_or_ref", &dn.formula_or_ref)?;
            d.set_item("comment", &dn.comment)?;
            d.set_item("hidden", dn.hidden)?;
            out.push(d.unbind());
        }
        Ok(out)
    }

    #[pyo3(signature = (name, scope = None))]
    pub fn is_defined_name_hidden(&self, name: &str, scope: Option<&str>) -> Option<bool> {
        self.workbook
            .get_defined_name(name, scope)
            .map(|dn| dn.hidden)
    }

    #[pyo3(signature = (name, formula_or_ref, scope = None, comment = "", hidden = None))]
    pub fn set_defined_name(
        &mut self,
        name: &str,
        formula_or_ref: &str,
        scope: Option<&str>,
        comment: &str,
        hidden: Option<bool>,
    ) -> PyResult<()> {
        let resolved_hidden = hidden.unwrap_or_else(|| {
            self.workbook
                .get_defined_name(name, scope)
                .is_some_and(|dn| dn.hidden)
        });
        let entry = DefinedName {
            name: name.to_string(),
            scope: scope.map(str::to_owned),
            formula_or_ref: formula_or_ref.to_string(),
            comment: comment.to_string(),
            hidden: resolved_hidden,
        };
        self.history
            .execute(
                Box::new(SetDefinedNameCommand::new(entry)),
                &mut self.workbook,
            )
            .map_err(to_py_err)?;
        self.workbook.eval_if_auto();
        Ok(())
    }

    #[pyo3(signature = (name, scope = None))]
    pub fn delete_defined_name(&mut self, name: &str, scope: Option<&str>) -> PyResult<()> {
        self.history
            .execute(
                Box::new(DeleteDefinedNameCommand::new(
                    name,
                    scope.map(str::to_owned),
                )),
                &mut self.workbook,
            )
            .map_err(to_py_err)?;
        self.workbook.eval_if_auto();
        Ok(())
    }

    #[pyo3(signature = (name, scope = None, active_sheet = "Sheet1"))]
    pub fn eval_defined_name_preview(
        &self,
        name: &str,
        scope: Option<&str>,
        active_sheet: &str,
    ) -> String {
        self.workbook
            .eval_defined_name_preview(name, scope, active_sheet)
    }

    pub fn trace_precedents(&self, sheet: &str, row: u32, col: u16) -> PyResult<Vec<PyAuditRect>> {
        self.workbook
            .trace_precedents(sheet, row, col)
            .map_err(to_py_err)
    }

    pub fn trace_dependents(&self, sheet: &str, row: u32, col: u16) -> PyResult<Vec<PyAuditRect>> {
        self.workbook
            .trace_dependents(sheet, row, col)
            .map_err(to_py_err)
    }

    pub fn evaluate_formula_steps(
        &self,
        sheet: &str,
        row: u32,
        col: u16,
    ) -> PyResult<Vec<PyEvalStep>> {
        self.workbook
            .evaluate_formula_steps(sheet, row, col)
            .map_err(to_py_err)
    }

    /// What must change when the cells `(r0, c0)..=(r1, c1)` of `src_sheet` are cut and pasted at
    /// `(dst_r, dst_c)` of `dst_sheet`: `(formulas, names)` with `formulas` as
    /// `(sheet, row, col, old place in the block, new formula)` and `names` as
    /// `(name, scope, new reference)`.
    #[allow(clippy::too_many_arguments, clippy::type_complexity)]
    pub fn moved_references(
        &self,
        src_sheet: &str,
        r0: u32,
        c0: u16,
        r1: u32,
        c1: u16,
        dst_sheet: &str,
        dst_r: u32,
        dst_c: u16,
    ) -> PyResult<(
        Vec<(String, u32, u16, bool, String)>,
        Vec<(String, Option<String>, String)>,
    )> {
        let block = formula::MovedBlock {
            src_sheet,
            rows: (r0, r1),
            cols: (c0, c1),
            dst_sheet,
            dr: dst_r as i32 - r0 as i32,
            dc: dst_c as i32 - c0 as i32,
        };
        let mut cells = Vec::new();
        for ws in self.workbook.sheets() {
            let on_src = ws.name().eq_ignore_ascii_case(src_sheet);
            let _ = ws.visit_range_records(0, MAX_ROWS - 1, 0, MAX_COLS - 1, |at, rec| {
                if let Some(f) = &rec.formula {
                    let inside =
                        on_src && (r0..=r1).contains(&at.row) && (c0..=c1).contains(&at.col);
                    let new_sheet = if inside { dst_sheet } else { ws.name() };
                    let next = formula::move_formula_refs(f, ws.name(), new_sheet, block);
                    if inside || &next != f {
                        cells.push((ws.name().to_string(), at.row, at.col, inside, next));
                    }
                }
                std::ops::ControlFlow::<()>::Continue(())
            });
        }
        let mut names = Vec::new();
        for dn in self.workbook.defined_names() {
            let scope = dn.scope.as_deref().unwrap_or("");
            let has_eq = dn.formula_or_ref.starts_with('=');
            let text = format!("={}", dn.formula_or_ref.trim_start_matches('='));
            let next = formula::move_formula_refs(&text, scope, scope, block);
            if next != text {
                let next = if has_eq { next } else { next[1..].to_string() };
                names.push((dn.name.clone(), dn.scope.clone(), next));
            }
        }
        Ok((cells, names))
    }

    #[staticmethod]
    #[pyo3(name = "shift_formula")]
    pub fn py_shift_formula(formula_str: &str, dr: i32, dc: i32) -> String {
        formula::shift_formula(formula_str, dr, dc)
    }

    pub fn undo(&mut self) -> PyResult<bool> {
        let changed = self.history.undo(&mut self.workbook).map_err(to_py_err)?;
        if changed {
            self.workbook.eval_if_auto();
        }
        Ok(changed)
    }

    pub fn redo(&mut self) -> PyResult<bool> {
        let changed = self.history.redo(&mut self.workbook).map_err(to_py_err)?;
        if changed {
            self.workbook.eval_if_auto();
        }
        Ok(changed)
    }

    pub fn can_undo(&self) -> bool {
        self.history.can_undo()
    }

    pub fn can_redo(&self) -> bool {
        self.history.can_redo()
    }

    #[pyo3(signature = (label = "Batch Edit"))]
    pub fn begin_undo_group(&mut self, label: &str) {
        self.history.begin_group(label);
    }

    #[pyo3(signature = (label = None))]
    pub fn end_undo_group(&mut self, label: Option<&str>) -> PyResult<bool> {
        let committed = self.history.end_group(label).map_err(to_py_err)?;
        if committed && !self.history.is_in_group() {
            self.workbook.eval_if_auto();
        }
        Ok(committed)
    }

    pub fn cancel_undo_group(&mut self) -> PyResult<usize> {
        let rolled_back = self
            .history
            .cancel_group(&mut self.workbook)
            .map_err(to_py_err)?;
        if rolled_back > 0 {
            self.workbook.eval_if_auto();
        }
        Ok(rolled_back)
    }

    pub fn undo_group_depth(&self) -> usize {
        self.history.group_depth()
    }

    pub fn clear_undo(&mut self) {
        self.history.clear_undo_redo();
    }

    pub fn set_col_width(&mut self, sheet: &str, col: u16, width: f64) -> PyResult<()> {
        self.history
            .execute(
                Box::new(ResizeAxisCommand::col_width(sheet, col, Some(width))),
                &mut self.workbook,
            )
            .map_err(to_py_err)
    }

    pub fn set_row_height(&mut self, sheet: &str, row: u32, height: f64) -> PyResult<()> {
        self.history
            .execute(
                Box::new(ResizeAxisCommand::row_height(sheet, row, Some(height))),
                &mut self.workbook,
            )
            .map_err(to_py_err)
    }

    #[pyo3(signature = (sheet, start_col, end_col, width = None))]
    pub fn set_col_widths_range(
        &mut self,
        sheet: &str,
        start_col: u16,
        end_col: u16,
        width: Option<f64>,
    ) -> PyResult<()> {
        self.history
            .execute(
                Box::new(ResizeAxisRangeCommand::col_width_range(
                    sheet, start_col, end_col, width,
                )),
                &mut self.workbook,
            )
            .map_err(to_py_err)
    }

    #[pyo3(signature = (sheet, start_row, end_row, height = None))]
    pub fn set_row_heights_range(
        &mut self,
        sheet: &str,
        start_row: u32,
        end_row: u32,
        height: Option<f64>,
    ) -> PyResult<()> {
        self.history
            .execute(
                Box::new(ResizeAxisRangeCommand::row_height_range(
                    sheet, start_row, end_row, height,
                )),
                &mut self.workbook,
            )
            .map_err(to_py_err)
    }

    pub fn get_col_width(&self, sheet: &str, col: u16) -> PyResult<f64> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        ws.get_col_width(col).map_err(to_py_err)
    }

    pub fn get_row_height(&self, sheet: &str, row: u32) -> PyResult<f64> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        ws.get_row_height(row).map_err(to_py_err)
    }

    pub fn get_uniform_col_width(
        &self,
        sheet: &str,
        start_col: u16,
        end_col: u16,
    ) -> PyResult<Option<f64>> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        ws.uniform_col_width_in_range(start_col, end_col)
            .map_err(to_py_err)
    }

    #[pyo3(signature = (sheet, row, count = 1))]
    pub fn insert_rows(&mut self, sheet: &str, row: u32, count: u32) -> PyResult<()> {
        if count == 0 || row >= MAX_ROWS || row as u64 + count as u64 > MAX_ROWS as u64 {
            return Err(PyValueError::new_err("invalid row insert count or index"));
        }
        let delta = i32::try_from(count)
            .map_err(|_| PyValueError::new_err("row insert count out of range"))?;
        self.history
            .execute(
                Box::new(ShiftRowsBelowCommand::new(sheet, row, delta)),
                &mut self.workbook,
            )
            .map_err(to_py_err)
    }

    #[pyo3(signature = (sheet, row, count = 1))]
    pub fn delete_rows(&mut self, sheet: &str, row: u32, count: u32) -> PyResult<()> {
        if count == 0 || row as u64 + count as u64 > MAX_ROWS as u64 {
            return Err(PyValueError::new_err("invalid row delete count or index"));
        }
        let delta = i32::try_from(count)
            .map_err(|_| PyValueError::new_err("row delete count out of range"))?;
        self.history
            .execute(
                Box::new(ShiftRowsBelowCommand::new(sheet, row + count, -delta)),
                &mut self.workbook,
            )
            .map_err(to_py_err)
    }

    /// Inserts or deletes a block of cells and shifts the ones below it (`down`) or beside it.
    #[allow(clippy::too_many_arguments)]
    pub fn shift_cells(
        &mut self,
        sheet: &str,
        r0: u32,
        c0: u16,
        r1: u32,
        c1: u16,
        insert: bool,
        down: bool,
    ) -> PyResult<()> {
        let tl = CellCoord::new(r0, c0).map_err(to_py_err)?;
        let br = CellCoord::new(r1, c1).map_err(to_py_err)?;
        if r1 < r0 || c1 < c0 {
            return Err(PyValueError::new_err("invalid cell range"));
        }
        self.history
            .execute(
                Box::new(ShiftCellsCommand::new(sheet, tl, br, insert, down)),
                &mut self.workbook,
            )
            .map_err(to_py_err)
    }

    #[pyo3(signature = (sheet, col, count = 1))]
    pub fn insert_cols(&mut self, sheet: &str, col: u16, count: u16) -> PyResult<()> {
        if count == 0 || col >= MAX_COLS || col as u32 + count as u32 > MAX_COLS as u32 {
            return Err(PyValueError::new_err(
                "invalid column insert count or index",
            ));
        }
        self.history
            .execute(
                Box::new(ShiftColsRightCommand::new(sheet, col, count as i32)),
                &mut self.workbook,
            )
            .map_err(to_py_err)
    }

    #[pyo3(signature = (sheet, col, count = 1))]
    pub fn delete_cols(&mut self, sheet: &str, col: u16, count: u16) -> PyResult<()> {
        if count == 0 || col as u32 + count as u32 > MAX_COLS as u32 {
            return Err(PyValueError::new_err(
                "invalid column delete count or index",
            ));
        }
        self.history
            .execute(
                Box::new(ShiftColsRightCommand::new(
                    sheet,
                    col + count,
                    -(count as i32),
                )),
                &mut self.workbook,
            )
            .map_err(to_py_err)
    }

    pub fn get_uniform_row_height(
        &self,
        sheet: &str,
        start_row: u32,
        end_row: u32,
    ) -> PyResult<Option<f64>> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        ws.uniform_row_height_in_range(start_row, end_row)
            .map_err(to_py_err)
    }

    pub fn used_range(&self, sheet: &str) -> PyResult<Option<CellBounds>> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        Ok(ws.used_range())
    }

    pub fn allocated_chunk_count(&self, sheet: &str) -> PyResult<usize> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        Ok(ws.allocated_chunk_count())
    }

    pub fn get_calc_mode(&self) -> &'static str {
        self.workbook.calc_mode().as_str()
    }

    pub fn set_calc_mode(&mut self, mode: &str) -> PyResult<()> {
        let parsed = CalcMode::parse(mode).map_err(to_py_err)?;
        self.workbook.set_calc_mode(parsed);
        Ok(())
    }

    pub fn get_date_1904(&self) -> bool {
        self.workbook.date_1904()
    }

    pub fn set_date_1904(&mut self, enabled: bool) {
        self.workbook.set_date_1904(enabled);
    }

    pub fn get_r1c1_mode(&self) -> bool {
        self.workbook.r1c1_mode()
    }

    pub fn set_r1c1_mode(&mut self, enabled: bool) {
        self.workbook.set_r1c1_mode(enabled);
    }

    pub fn get_filter_privacy(&self) -> bool {
        self.workbook.filter_privacy()
    }

    pub fn set_filter_privacy(&mut self, enabled: bool) {
        self.workbook.set_filter_privacy(enabled);
    }

    pub fn get_hide_pivot_field_list(&self) -> bool {
        self.workbook.hide_pivot_field_list()
    }

    pub fn set_hide_pivot_field_list(&mut self, hidden: bool) {
        self.workbook.set_hide_pivot_field_list(hidden);
    }

    pub fn get_tab_ratio(&self) -> Option<u16> {
        self.workbook.tab_ratio()
    }

    pub fn set_tab_ratio(&mut self, permille: Option<u16>) {
        self.workbook.set_tab_ratio(permille);
    }

    #[pyo3(signature = (
        *,
        show_horizontal_scroll=None,
        show_vertical_scroll=None,
        show_sheet_tabs=None,
        show_objects=None,
        backup_file=None,
        auto_compress_pictures=None,
        tab_ratio=None,
        filter_privacy=None,
        hide_pivot_field_list=None,
    ))]
    #[allow(clippy::too_many_arguments)]
    pub fn set_workbook_view_options(
        &mut self,
        show_horizontal_scroll: Option<bool>,
        show_vertical_scroll: Option<bool>,
        show_sheet_tabs: Option<bool>,
        show_objects: Option<&str>,
        backup_file: Option<bool>,
        auto_compress_pictures: Option<bool>,
        tab_ratio: Option<u16>,
        filter_privacy: Option<bool>,
        hide_pivot_field_list: Option<bool>,
    ) -> PyResult<()> {
        if let Some(v) = show_horizontal_scroll {
            self.workbook.set_show_horizontal_scroll(v);
        }
        if let Some(v) = show_vertical_scroll {
            self.workbook.set_show_vertical_scroll(v);
        }
        if let Some(v) = show_sheet_tabs {
            self.workbook.set_show_sheet_tabs(v);
        }
        if let Some(s) = show_objects {
            let mode = crate::grid::ShowObjectsMode::parse_ooxml(s)
                .ok_or_else(|| PyValueError::new_err(format!("Unknown show_objects mode: {s}")))?;
            self.workbook.set_show_objects(mode);
        }
        if let Some(v) = backup_file {
            self.workbook.set_backup_file(v);
        }
        if let Some(v) = auto_compress_pictures {
            self.workbook.set_auto_compress_pictures(v);
        }
        if let Some(v) = tab_ratio {
            self.workbook.set_tab_ratio(Some(v));
        }
        if let Some(v) = filter_privacy {
            self.workbook.set_filter_privacy(v);
        }
        if let Some(v) = hide_pivot_field_list {
            self.workbook.set_hide_pivot_field_list(v);
        }
        Ok(())
    }

    pub fn get_workbook_view_options(&self, py: Python<'_>) -> PyResult<Py<PyDict>> {
        let d = PyDict::new(py);
        d.set_item(
            "show_horizontal_scroll",
            self.workbook.show_horizontal_scroll(),
        )?;
        d.set_item("show_vertical_scroll", self.workbook.show_vertical_scroll())?;
        d.set_item("show_sheet_tabs", self.workbook.show_sheet_tabs())?;
        d.set_item("show_objects", self.workbook.show_objects().as_ooxml_str())?;
        d.set_item("backup_file", self.workbook.backup_file())?;
        d.set_item(
            "auto_compress_pictures",
            self.workbook.auto_compress_pictures(),
        )?;
        d.set_item("tab_ratio", self.workbook.tab_ratio())?;
        d.set_item("filter_privacy", self.workbook.filter_privacy())?;
        d.set_item(
            "hide_pivot_field_list",
            self.workbook.hide_pivot_field_list(),
        )?;
        Ok(d.unbind())
    }

    #[pyo3(signature = (
        *,
        full_precision=None,
        force_full_calc=None,
        concurrent_calc=None,
        save_external_link_values=None,
        check_compatibility=None,
        refresh_all_connections=None,
    ))]
    pub fn set_workbook_calc_options(
        &mut self,
        full_precision: Option<bool>,
        force_full_calc: Option<bool>,
        concurrent_calc: Option<bool>,
        save_external_link_values: Option<bool>,
        check_compatibility: Option<bool>,
        refresh_all_connections: Option<bool>,
    ) -> PyResult<()> {
        if let Some(v) = full_precision {
            self.workbook.set_full_precision(v);
        }
        if let Some(v) = force_full_calc {
            self.workbook.set_force_full_calc(v);
        }
        if let Some(v) = concurrent_calc {
            self.workbook.set_concurrent_calc(v);
        }
        if let Some(v) = save_external_link_values {
            self.workbook.set_save_external_link_values(v);
        }
        if let Some(v) = check_compatibility {
            self.workbook.set_check_compatibility(v);
        }
        if let Some(v) = refresh_all_connections {
            self.workbook.set_refresh_all_connections(v);
        }
        Ok(())
    }

    pub fn get_workbook_calc_options(&self, py: Python<'_>) -> PyResult<Py<PyDict>> {
        let d = PyDict::new(py);
        d.set_item("full_precision", self.workbook.full_precision())?;
        d.set_item("force_full_calc", self.workbook.force_full_calc())?;
        d.set_item("concurrent_calc", self.workbook.concurrent_calc())?;
        d.set_item(
            "save_external_link_values",
            self.workbook.save_external_link_values(),
        )?;
        d.set_item("check_compatibility", self.workbook.check_compatibility())?;
        d.set_item(
            "refresh_all_connections",
            self.workbook.refresh_all_connections(),
        )?;
        Ok(d.unbind())
    }

    #[pyo3(signature = (
        sheet,
        *,
        enable_format_conditions_calc=None,
        transition_evaluation=None,
        transition_entry=None,
    ))]
    pub fn set_sheet_calc_options(
        &mut self,
        sheet: &str,
        enable_format_conditions_calc: Option<bool>,
        transition_evaluation: Option<bool>,
        transition_entry: Option<bool>,
    ) -> PyResult<()> {
        let ws = self.workbook.sheet_mut(sheet).map_err(to_py_err)?;
        if let Some(v) = enable_format_conditions_calc {
            ws.set_enable_format_conditions_calc(v);
        }
        if let Some(v) = transition_evaluation {
            ws.set_transition_evaluation(v);
        }
        if let Some(v) = transition_entry {
            ws.set_transition_entry(v);
        }
        Ok(())
    }

    pub fn get_sheet_calc_options(&self, py: Python<'_>, sheet: &str) -> PyResult<Py<PyDict>> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        let d = PyDict::new(py);
        d.set_item(
            "enable_format_conditions_calc",
            ws.enable_format_conditions_calc(),
        )?;
        d.set_item("transition_evaluation", ws.transition_evaluation())?;
        d.set_item("transition_entry", ws.transition_entry())?;
        Ok(d.unbind())
    }

    #[pyo3(signature = (
        *,
        update_links=None,
        allow_refresh_query=None,
        auto_filter_date_grouping=None,
        calc_on_save=None,
        auto_recover=None,
    ))]
    pub fn set_workbook_recovery_and_links(
        &mut self,
        update_links: Option<&str>,
        allow_refresh_query: Option<bool>,
        auto_filter_date_grouping: Option<bool>,
        calc_on_save: Option<bool>,
        auto_recover: Option<bool>,
    ) -> PyResult<()> {
        if let Some(s) = update_links {
            let mode = crate::grid::UpdateLinksMode::parse_ooxml(s).ok_or_else(|| {
                PyValueError::new_err(format!(
                    "invalid update_links mode '{s}' (expected userSet, never, or always)"
                ))
            })?;
            self.workbook.set_update_links(mode);
        }
        if let Some(v) = allow_refresh_query {
            self.workbook.set_allow_refresh_query(v);
        }
        if let Some(v) = auto_filter_date_grouping {
            self.workbook.set_auto_filter_date_grouping(v);
        }
        if let Some(v) = calc_on_save {
            self.workbook.set_calc_on_save(v);
        }
        if let Some(v) = auto_recover {
            self.workbook.set_auto_recover(v);
        }
        Ok(())
    }

    pub fn get_workbook_recovery_and_links(&self, py: Python<'_>) -> PyResult<Py<PyDict>> {
        let d = PyDict::new(py);
        d.set_item("update_links", self.workbook.update_links().as_ooxml_str())?;
        d.set_item("allow_refresh_query", self.workbook.allow_refresh_query())?;
        d.set_item(
            "auto_filter_date_grouping",
            self.workbook.auto_filter_date_grouping(),
        )?;
        d.set_item("calc_on_save", self.workbook.calc_on_save())?;
        d.set_item("auto_recover", self.workbook.auto_recover())?;
        Ok(d.unbind())
    }

    #[pyo3(signature = (
        sheet,
        *,
        outline_apply_styles=None,
        auto_page_breaks=None,
        show_ruler=None,
    ))]
    pub fn set_sheet_view_and_outline_options(
        &mut self,
        sheet: &str,
        outline_apply_styles: Option<bool>,
        auto_page_breaks: Option<bool>,
        show_ruler: Option<bool>,
    ) -> PyResult<()> {
        let ws = self.workbook.sheet_mut(sheet).map_err(to_py_err)?;
        if let Some(v) = outline_apply_styles {
            ws.set_outline_apply_styles(v);
        }
        if let Some(v) = auto_page_breaks {
            ws.set_auto_page_breaks(v);
        }
        if let Some(v) = show_ruler {
            ws.set_show_ruler(v);
        }
        Ok(())
    }

    pub fn get_sheet_view_and_outline_options(
        &self,
        py: Python<'_>,
        sheet: &str,
    ) -> PyResult<Py<PyDict>> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        let d = PyDict::new(py);
        d.set_item("outline_apply_styles", ws.outline_apply_styles())?;
        d.set_item("auto_page_breaks", ws.auto_page_breaks())?;
        d.set_item("show_ruler", ws.show_ruler())?;
        Ok(d.unbind())
    }

    #[pyo3(signature = (
        *,
        show_border_unselected_tables=None,
        show_ink_annotation=None,
        window_visibility=None,
        first_sheet=None,
    ))]
    pub fn set_workbook_window_and_display_options(
        &mut self,
        show_border_unselected_tables: Option<bool>,
        show_ink_annotation: Option<bool>,
        window_visibility: Option<&str>,
        first_sheet: Option<u32>,
    ) -> PyResult<()> {
        if let Some(v) = show_border_unselected_tables {
            self.workbook.set_show_border_unselected_tables(v);
        }
        if let Some(v) = show_ink_annotation {
            self.workbook.set_show_ink_annotation(v);
        }
        if let Some(s) = window_visibility {
            let vis = crate::grid::WorkbookWindowVisibility::parse_ooxml(s).ok_or_else(|| {
                PyValueError::new_err(format!(
                    "invalid window_visibility '{s}' (expected visible, hidden, or veryHidden)"
                ))
            })?;
            self.workbook.set_window_visibility(vis);
        }
        if let Some(fs) = first_sheet {
            self.workbook.set_first_sheet(fs);
        }
        Ok(())
    }

    pub fn get_workbook_window_and_display_options(&self, py: Python<'_>) -> PyResult<Py<PyDict>> {
        let d = PyDict::new(py);
        d.set_item(
            "show_border_unselected_tables",
            self.workbook.show_border_unselected_tables(),
        )?;
        d.set_item("show_ink_annotation", self.workbook.show_ink_annotation())?;
        d.set_item(
            "window_visibility",
            self.workbook.window_visibility().as_ooxml_str(),
        )?;
        d.set_item("first_sheet", self.workbook.first_sheet())?;
        Ok(d.unbind())
    }

    pub fn set_sheet_window_protection(&mut self, sheet: &str, protected: bool) -> PyResult<()> {
        let ws = self.workbook.sheet_mut(sheet).map_err(to_py_err)?;
        ws.set_window_protection(protected);
        Ok(())
    }

    pub fn get_sheet_window_protection(&self, sheet: &str) -> PyResult<bool> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        Ok(ws.window_protection())
    }

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (
        *,
        show_pivot_chart_filter=None,
        publish_items=None,
        window_minimized=None,
        window_x=None,
        window_y=None,
        window_width=None,
        window_height=None,
        concurrent_manual_count=None,
        repair_load=None,
        crash_save=None,
        data_extract_load=None,
    ))]
    pub fn set_workbook_geometry_and_recovery_flags(
        &mut self,
        show_pivot_chart_filter: Option<bool>,
        publish_items: Option<bool>,
        window_minimized: Option<bool>,
        window_x: Option<i32>,
        window_y: Option<i32>,
        window_width: Option<u32>,
        window_height: Option<u32>,
        concurrent_manual_count: Option<u32>,
        repair_load: Option<bool>,
        crash_save: Option<bool>,
        data_extract_load: Option<bool>,
    ) -> PyResult<()> {
        if let Some(v) = show_pivot_chart_filter {
            self.workbook.set_show_pivot_chart_filter(v);
        }
        if let Some(v) = publish_items {
            self.workbook.set_publish_items(v);
        }
        if let Some(v) = window_minimized {
            self.workbook.set_window_minimized(v);
        }
        if window_x.is_some()
            || window_y.is_some()
            || window_width.is_some()
            || window_height.is_some()
        {
            let (cx, cy, cw, ch) = self.workbook.window_geometry();
            self.workbook.set_window_geometry(
                window_x.or(cx),
                window_y.or(cy),
                window_width.or(cw),
                window_height.or(ch),
            );
        }
        if let Some(c) = concurrent_manual_count {
            self.workbook
                .set_concurrent_manual_count(if c > 0 { Some(c) } else { None });
        }
        if let Some(v) = repair_load {
            self.workbook.set_repair_load(v);
        }
        if let Some(v) = crash_save {
            self.workbook.set_crash_save(v);
        }
        if let Some(v) = data_extract_load {
            self.workbook.set_data_extract_load(v);
        }
        Ok(())
    }

    pub fn get_workbook_geometry_and_recovery_flags(&self, py: Python<'_>) -> PyResult<Py<PyDict>> {
        let d = PyDict::new(py);
        let (wx, wy, ww, wh) = self.workbook.window_geometry();
        d.set_item(
            "show_pivot_chart_filter",
            self.workbook.show_pivot_chart_filter(),
        )?;
        d.set_item("publish_items", self.workbook.publish_items())?;
        d.set_item("window_minimized", self.workbook.window_minimized())?;
        d.set_item("window_x", wx)?;
        d.set_item("window_y", wy)?;
        d.set_item("window_width", ww)?;
        d.set_item("window_height", wh)?;
        d.set_item(
            "concurrent_manual_count",
            self.workbook.concurrent_manual_count(),
        )?;
        d.set_item("repair_load", self.workbook.repair_load())?;
        d.set_item("crash_save", self.workbook.crash_save())?;
        d.set_item("data_extract_load", self.workbook.data_extract_load())?;
        Ok(d.unbind())
    }

    #[pyo3(signature = (
        sheet,
        *,
        published=None,
        sync_horizontal=None,
        sync_vertical=None,
        sync_ref=None,
    ))]
    pub fn set_sheet_publish_and_sync(
        &mut self,
        sheet: &str,
        published: Option<bool>,
        sync_horizontal: Option<bool>,
        sync_vertical: Option<bool>,
        sync_ref: Option<String>,
    ) -> PyResult<()> {
        let ws = self.workbook.sheet_mut(sheet).map_err(to_py_err)?;
        if let Some(v) = published {
            ws.set_published(v);
        }
        if let Some(v) = sync_horizontal {
            ws.set_sync_horizontal(v);
        }
        if let Some(v) = sync_vertical {
            ws.set_sync_vertical(v);
        }
        if let Some(sr) = sync_ref {
            ws.set_sync_ref(Some(sr));
        }
        Ok(())
    }

    pub fn get_sheet_publish_and_sync(&self, py: Python<'_>, sheet: &str) -> PyResult<Py<PyDict>> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        let d = PyDict::new(py);
        d.set_item("published", ws.published())?;
        d.set_item("sync_horizontal", ws.sync_horizontal())?;
        d.set_item("sync_vertical", ws.sync_vertical())?;
        d.set_item("sync_ref", ws.sync_ref())?;
        Ok(d.unbind())
    }

    #[pyo3(signature = (
        *,
        date_compatibility=None,
        prompted_solutions=None,
        builtin_function_group_count=None,
        web_pub_css=None,
        web_pub_thicket=None,
        web_pub_long_file_names=None,
        web_pub_vml=None,
        web_pub_allow_png=None,
        web_pub_target_screen_size=None,
        web_pub_dpi=None,
        web_pub_code_page=None,
    ))]
    #[allow(clippy::too_many_arguments)]
    pub fn set_workbook_web_publishing_and_compat(
        &mut self,
        date_compatibility: Option<bool>,
        prompted_solutions: Option<bool>,
        builtin_function_group_count: Option<u32>,
        web_pub_css: Option<bool>,
        web_pub_thicket: Option<bool>,
        web_pub_long_file_names: Option<bool>,
        web_pub_vml: Option<bool>,
        web_pub_allow_png: Option<bool>,
        web_pub_target_screen_size: Option<String>,
        web_pub_dpi: Option<u32>,
        web_pub_code_page: Option<u32>,
    ) -> PyResult<()> {
        if let Some(v) = date_compatibility {
            self.workbook.set_date_compatibility(Some(v));
        }
        if let Some(v) = prompted_solutions {
            self.workbook.set_prompted_solutions(v);
        }
        if let Some(c) = builtin_function_group_count {
            self.workbook
                .set_builtin_function_group_count(if c > 0 { Some(c) } else { None });
        }
        if let Some(v) = web_pub_css {
            self.workbook.set_web_pub_css(Some(v));
        }
        if let Some(v) = web_pub_thicket {
            self.workbook.set_web_pub_thicket(Some(v));
        }
        if let Some(v) = web_pub_long_file_names {
            self.workbook.set_web_pub_long_file_names(Some(v));
        }
        if let Some(v) = web_pub_vml {
            self.workbook.set_web_pub_vml(Some(v));
        }
        if let Some(v) = web_pub_allow_png {
            self.workbook.set_web_pub_allow_png(Some(v));
        }
        if let Some(sz) = web_pub_target_screen_size {
            self.workbook.set_web_pub_target_screen_size(Some(sz));
        }
        if let Some(d) = web_pub_dpi {
            self.workbook
                .set_web_pub_dpi(if d > 0 { Some(d) } else { None });
        }
        if let Some(cp) = web_pub_code_page {
            self.workbook
                .set_web_pub_code_page(if cp > 0 { Some(cp) } else { None });
        }
        Ok(())
    }

    pub fn get_workbook_web_publishing_and_compat(&self, py: Python<'_>) -> PyResult<Py<PyDict>> {
        let d = PyDict::new(py);
        d.set_item("date_compatibility", self.workbook.date_compatibility())?;
        d.set_item("prompted_solutions", self.workbook.prompted_solutions())?;
        d.set_item(
            "builtin_function_group_count",
            self.workbook.builtin_function_group_count(),
        )?;
        d.set_item("web_pub_css", self.workbook.web_pub_css())?;
        d.set_item("web_pub_thicket", self.workbook.web_pub_thicket())?;
        d.set_item(
            "web_pub_long_file_names",
            self.workbook.web_pub_long_file_names(),
        )?;
        d.set_item("web_pub_vml", self.workbook.web_pub_vml())?;
        d.set_item("web_pub_allow_png", self.workbook.web_pub_allow_png())?;
        d.set_item(
            "web_pub_target_screen_size",
            self.workbook.web_pub_target_screen_size(),
        )?;
        d.set_item("web_pub_dpi", self.workbook.web_pub_dpi())?;
        d.set_item("web_pub_code_page", self.workbook.web_pub_code_page())?;
        Ok(d.unbind())
    }

    #[pyo3(signature = (
        sheet,
        *,
        thick_top=None,
        thick_bottom=None,
        use_printer_defaults=None,
    ))]
    pub fn set_sheet_format_borders_and_printer_defaults(
        &mut self,
        sheet: &str,
        thick_top: Option<bool>,
        thick_bottom: Option<bool>,
        use_printer_defaults: Option<bool>,
    ) -> PyResult<()> {
        let ws = self.workbook.sheet_mut(sheet).map_err(to_py_err)?;
        if let Some(v) = thick_top {
            ws.set_sheet_format_thick_top(v);
        }
        if let Some(v) = thick_bottom {
            ws.set_sheet_format_thick_bottom(v);
        }
        if let Some(v) = use_printer_defaults {
            let mut ps = ws.page_setup().clone();
            ps.use_printer_defaults = Some(v);
            ws.set_page_setup(ps).map_err(to_py_err)?;
        }
        Ok(())
    }

    pub fn get_sheet_format_borders_and_printer_defaults(
        &self,
        py: Python<'_>,
        sheet: &str,
    ) -> PyResult<Py<PyDict>> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        let d = PyDict::new(py);
        d.set_item("thick_top", ws.sheet_format_thick_top())?;
        d.set_item("thick_bottom", ws.sheet_format_thick_bottom())?;
        d.set_item("use_printer_defaults", ws.page_setup().use_printer_defaults)?;
        Ok(d.unbind())
    }

    #[pyo3(signature = (
        *,
        doc_security=None,
        scale_crop=None,
        shared_doc=None,
        links_up_to_date=None,
        hyperlinks_changed=None,
        default_theme_version=None,
        ole_size_ref=None,
        smart_tag_embed=None,
        smart_tag_show=None,
    ))]
    #[allow(clippy::too_many_arguments)]
    pub fn set_workbook_app_flags_and_smart_tags(
        &mut self,
        doc_security: Option<u32>,
        scale_crop: Option<bool>,
        shared_doc: Option<bool>,
        links_up_to_date: Option<bool>,
        hyperlinks_changed: Option<bool>,
        default_theme_version: Option<u32>,
        ole_size_ref: Option<String>,
        smart_tag_embed: Option<bool>,
        smart_tag_show: Option<String>,
    ) -> PyResult<()> {
        if let Some(v) = doc_security {
            self.workbook.set_doc_security(Some(v));
        }
        if let Some(v) = scale_crop {
            self.workbook.set_scale_crop(v);
        }
        if let Some(v) = shared_doc {
            self.workbook.set_shared_doc(v);
        }
        if let Some(v) = links_up_to_date {
            self.workbook.set_links_up_to_date(v);
        }
        if let Some(v) = hyperlinks_changed {
            self.workbook.set_hyperlinks_changed(v);
        }
        if let Some(v) = default_theme_version {
            self.workbook
                .set_default_theme_version(if v > 0 { Some(v) } else { None });
        }
        if let Some(r) = ole_size_ref {
            self.workbook.set_ole_size_ref(Some(r));
        }
        if let Some(v) = smart_tag_embed {
            self.workbook.set_smart_tag_embed(v);
        }
        if let Some(s) = smart_tag_show {
            self.workbook.set_smart_tag_show(Some(s));
        }
        Ok(())
    }

    pub fn get_workbook_app_flags_and_smart_tags(&self, py: Python<'_>) -> PyResult<Py<PyDict>> {
        let p = self.workbook.doc_properties();
        let d = PyDict::new(py);
        d.set_item("doc_security", p.doc_security)?;
        d.set_item("scale_crop", p.scale_crop)?;
        d.set_item("shared_doc", p.shared_doc)?;
        d.set_item("links_up_to_date", p.links_up_to_date)?;
        d.set_item("hyperlinks_changed", p.hyperlinks_changed)?;
        d.set_item(
            "default_theme_version",
            self.workbook.default_theme_version(),
        )?;
        d.set_item("ole_size_ref", self.workbook.ole_size_ref())?;
        d.set_item("smart_tag_embed", self.workbook.smart_tag_embed())?;
        d.set_item("smart_tag_show", self.workbook.smart_tag_show())?;
        Ok(d.unbind())
    }

    #[pyo3(signature = (
        sheet,
        *,
        base_col_width=None,
        paper_width_mm=None,
        paper_height_mm=None,
    ))]
    pub fn set_sheet_base_col_width_and_custom_paper(
        &mut self,
        sheet: &str,
        base_col_width: Option<u8>,
        paper_width_mm: Option<f64>,
        paper_height_mm: Option<f64>,
    ) -> PyResult<()> {
        let ws = self.workbook.sheet_mut(sheet).map_err(to_py_err)?;
        if let Some(w) = base_col_width {
            ws.set_base_col_width(if w > 0 { Some(w) } else { None });
        }
        if paper_width_mm.is_some() || paper_height_mm.is_some() {
            let mut ps = ws.page_setup().clone();
            if let Some(pw) = paper_width_mm {
                ps.paper_width_mm = if pw > 0.0 { Some(pw) } else { None };
            }
            if let Some(ph) = paper_height_mm {
                ps.paper_height_mm = if ph > 0.0 { Some(ph) } else { None };
            }
            ws.set_page_setup(ps).map_err(to_py_err)?;
        }
        Ok(())
    }

    pub fn get_sheet_base_col_width_and_custom_paper(
        &self,
        py: Python<'_>,
        sheet: &str,
    ) -> PyResult<Py<PyDict>> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        let d = PyDict::new(py);
        d.set_item("base_col_width", ws.base_col_width())?;
        d.set_item("paper_width_mm", ws.page_setup().paper_width_mm)?;
        d.set_item("paper_height_mm", ws.page_setup().paper_height_mm)?;
        Ok(d.unbind())
    }

    #[pyo3(signature = (
        *,
        default_table_style=None,
        default_pivot_style=None,
    ))]
    pub fn set_workbook_default_table_styles(
        &mut self,
        default_table_style: Option<String>,
        default_pivot_style: Option<String>,
    ) -> PyResult<()> {
        if let Some(s) = default_table_style {
            self.workbook.set_default_table_style(Some(s));
        }
        if let Some(s) = default_pivot_style {
            self.workbook.set_default_pivot_style(Some(s));
        }
        Ok(())
    }

    pub fn get_workbook_default_table_styles(&self, py: Python<'_>) -> PyResult<Py<PyDict>> {
        let d = PyDict::new(py);
        d.set_item("default_table_style", self.workbook.default_table_style())?;
        d.set_item("default_pivot_style", self.workbook.default_pivot_style())?;
        Ok(d.unbind())
    }

    #[pyo3(signature = (
        sheet,
        *,
        cell_watches=None,
        sheet_calc_full_on_load=None,
        phonetic_type=None,
        phonetic_alignment=None,
    ))]
    pub fn set_sheet_watches_and_calc_phonetic(
        &mut self,
        sheet: &str,
        cell_watches: Option<Vec<String>>,
        sheet_calc_full_on_load: Option<bool>,
        phonetic_type: Option<String>,
        phonetic_alignment: Option<String>,
    ) -> PyResult<()> {
        let ws = self.workbook.sheet_mut(sheet).map_err(to_py_err)?;
        if let Some(w) = cell_watches {
            ws.set_cell_watches(w);
        }
        if let Some(v) = sheet_calc_full_on_load {
            ws.set_sheet_calc_full_on_load(v);
        }
        if let Some(pt) = phonetic_type {
            ws.set_phonetic_type(Some(pt));
        }
        if let Some(pa) = phonetic_alignment {
            ws.set_phonetic_alignment(Some(pa));
        }
        Ok(())
    }

    pub fn get_sheet_watches_and_calc_phonetic(
        &self,
        py: Python<'_>,
        sheet: &str,
    ) -> PyResult<Py<PyDict>> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        let d = PyDict::new(py);
        d.set_item("cell_watches", ws.cell_watches().to_vec())?;
        d.set_item("sheet_calc_full_on_load", ws.sheet_calc_full_on_load())?;
        d.set_item("phonetic_type", ws.phonetic_type())?;
        d.set_item("phonetic_alignment", ws.phonetic_alignment())?;
        Ok(d.unbind())
    }

    #[pyo3(signature = (
        *,
        indexed_palette_overrides=None,
        mru_colors=None,
        smart_tag_types=None,
    ))]
    pub fn set_workbook_colors_and_smart_tag_types(
        &mut self,
        indexed_palette_overrides: Option<HashMap<u8, String>>,
        mru_colors: Option<Vec<String>>,
        smart_tag_types: Option<Vec<Bound<'_, PyDict>>>,
    ) -> PyResult<()> {
        let parse_hex_rgb = |raw: &str| -> PyResult<u32> {
            let trimmed = raw.trim().trim_start_matches('#');
            let hex = if trimmed.len() == 8 {
                &trimmed[2..]
            } else {
                trimmed
            };
            u32::from_str_radix(hex, 16)
                .map(|v| v & 0x00FF_FFFF)
                .map_err(|_| PyValueError::new_err(format!("invalid RGB hex color: {raw}")))
        };
        if let Some(map) = indexed_palette_overrides {
            let mut parsed = std::collections::BTreeMap::new();
            for (idx, hex) in map {
                if idx < 64 {
                    parsed.insert(idx, parse_hex_rgb(&hex)?);
                }
            }
            self.workbook.set_indexed_palette_overrides(parsed);
        }
        if let Some(mru) = mru_colors {
            let mut parsed = Vec::with_capacity(mru.len());
            for hex in mru {
                parsed.push(parse_hex_rgb(&hex)?);
            }
            self.workbook.set_mru_colors(parsed);
        }
        if let Some(types) = smart_tag_types {
            let mut parsed = Vec::with_capacity(types.len());
            for d in types {
                let ns: String = match d.get_item("namespace_uri")? {
                    Some(v) => v.extract()?,
                    None => continue,
                };
                let name: String = match d.get_item("name")? {
                    Some(v) => v.extract()?,
                    None => continue,
                };
                let url: Option<String> = match d.get_item("url")? {
                    Some(v) if !v.is_none() => Some(v.extract()?),
                    _ => None,
                };
                parsed.push(crate::grid::SmartTagTypeSpec {
                    namespace_uri: ns,
                    name,
                    url,
                });
            }
            self.workbook.set_smart_tag_types(parsed);
        }
        Ok(())
    }

    pub fn get_workbook_colors_and_smart_tag_types(&self, py: Python<'_>) -> PyResult<Py<PyDict>> {
        let d = PyDict::new(py);
        let ov_dict = PyDict::new(py);
        for (&idx, &rgb) in self.workbook.indexed_palette_overrides() {
            ov_dict.set_item(idx, format!("#{:06X}", rgb & 0x00FF_FFFF))?;
        }
        d.set_item("indexed_palette_overrides", ov_dict)?;
        let mru: Vec<String> = self
            .workbook
            .mru_colors()
            .iter()
            .map(|&rgb| format!("#{:06X}", rgb & 0x00FF_FFFF))
            .collect();
        d.set_item("mru_colors", mru)?;
        let st_list = PyList::empty(py);
        for stt in self.workbook.smart_tag_types() {
            let sd = PyDict::new(py);
            sd.set_item("namespace_uri", &stt.namespace_uri)?;
            sd.set_item("name", &stt.name)?;
            sd.set_item("url", stt.url.as_deref())?;
            st_list.append(sd)?;
        }
        d.set_item("smart_tag_types", st_list)?;
        Ok(d.unbind())
    }

    #[pyo3(signature = (
        sheet,
        *,
        filter_mode=None,
        data_consolidate=None,
        custom_properties=None,
    ))]
    pub fn set_sheet_filter_consolidate_and_custom_props(
        &mut self,
        sheet: &str,
        filter_mode: Option<bool>,
        data_consolidate: Option<Bound<'_, PyDict>>,
        custom_properties: Option<Vec<(String, String)>>,
    ) -> PyResult<()> {
        let ws = self.workbook.sheet_mut(sheet).map_err(to_py_err)?;
        if let Some(fm) = filter_mode {
            ws.set_filter_mode(fm);
        }
        if let Some(dc_dict) = data_consolidate {
            let function: String = match dc_dict.get_item("function")? {
                Some(v) if !v.is_none() => v.extract()?,
                _ => "sum".to_string(),
            };
            let bool_key = |k: &str| -> PyResult<bool> {
                Ok(match dc_dict.get_item(k)? {
                    Some(v) if !v.is_none() => v.extract()?,
                    _ => false,
                })
            };
            let mut refs = Vec::new();
            if let Some(raw_refs) = dc_dict.get_item("refs")? {
                if !raw_refs.is_none() {
                    let list: Vec<Bound<'_, PyDict>> = raw_refs.extract()?;
                    for rd in list {
                        let ref_range: String = match rd.get_item("ref")? {
                            Some(v) if !v.is_none() => v.extract()?,
                            _ => String::new(),
                        };
                        let name: Option<String> = match rd.get_item("name")? {
                            Some(v) if !v.is_none() => Some(v.extract()?),
                            _ => None,
                        };
                        let sh: Option<String> = match rd.get_item("sheet")? {
                            Some(v) if !v.is_none() => Some(v.extract()?),
                            _ => None,
                        };
                        let rid: Option<String> = match rd.get_item("rid")? {
                            Some(v) if !v.is_none() => Some(v.extract()?),
                            _ => None,
                        };
                        refs.push(crate::grid::DataConsolidateRef {
                            ref_range,
                            name,
                            sheet: sh,
                            rid,
                        });
                    }
                }
            }
            ws.set_data_consolidate(Some(crate::grid::DataConsolidateSpec {
                function,
                start_labels: bool_key("start_labels")?,
                left_labels: bool_key("left_labels")?,
                top_labels: bool_key("top_labels")?,
                link: bool_key("link")?,
                refs,
            }));
        }
        if let Some(props) = custom_properties {
            ws.set_custom_properties(props);
        }
        Ok(())
    }

    pub fn get_sheet_filter_consolidate_and_custom_props(
        &self,
        py: Python<'_>,
        sheet: &str,
    ) -> PyResult<Py<PyDict>> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        let d = PyDict::new(py);
        d.set_item("filter_mode", ws.filter_mode())?;
        if let Some(dc) = ws.data_consolidate() {
            let dcd = PyDict::new(py);
            dcd.set_item("function", &dc.function)?;
            dcd.set_item("start_labels", dc.start_labels)?;
            dcd.set_item("left_labels", dc.left_labels)?;
            dcd.set_item("top_labels", dc.top_labels)?;
            dcd.set_item("link", dc.link)?;
            let rlist = PyList::empty(py);
            for r in &dc.refs {
                let rd = PyDict::new(py);
                rd.set_item("ref", &r.ref_range)?;
                rd.set_item("name", r.name.as_deref())?;
                rd.set_item("sheet", r.sheet.as_deref())?;
                rd.set_item("rid", r.rid.as_deref())?;
                rlist.append(rd)?;
            }
            dcd.set_item("refs", rlist)?;
            d.set_item("data_consolidate", dcd)?;
        } else {
            d.set_item("data_consolidate", py.None())?;
        }
        d.set_item("custom_properties", ws.custom_properties().to_vec())?;
        Ok(d.unbind())
    }

    #[pyo3(signature = (
        name,
        style_json=None,
        *,
        builtin_id=None,
        custom_builtin=false,
        hidden=false,
    ))]
    pub fn add_named_cell_style(
        &mut self,
        name: &str,
        style_json: Option<&str>,
        builtin_id: Option<u32>,
        custom_builtin: bool,
        hidden: bool,
    ) -> PyResult<()> {
        let mut style = crate::grid::CellStyle::default();
        if let Some(json_str) = style_json.filter(|s| !s.trim().is_empty()) {
            let patch = StylePatch::from_json(json_str).map_err(to_py_err)?;
            style = patch.apply_to(&style).map_err(to_py_err)?;
        }
        style.named_style = None;
        self.workbook
            .upsert_named_cell_style(crate::grid::NamedCellStyleSpec {
                name: name.to_string(),
                builtin_id,
                custom_builtin,
                hidden,
                style,
            });
        Ok(())
    }

    pub fn get_named_cell_styles(&self, py: Python<'_>) -> PyResult<Py<PyList>> {
        let list = PyList::empty(py);
        for ns in self.workbook.named_cell_styles() {
            let d = PyDict::new(py);
            d.set_item("name", &ns.name)?;
            d.set_item("builtin_id", ns.builtin_id)?;
            d.set_item("custom_builtin", ns.custom_builtin)?;
            d.set_item("hidden", ns.hidden)?;
            let style_json = serde_json::to_string(&ns.style)
                .map_err(|e| PyValueError::new_err(format!("style serialize error: {e}")))?;
            d.set_item("style_json", style_json)?;
            list.append(d)?;
        }
        Ok(list.unbind())
    }

    pub fn apply_named_cell_style(
        &mut self,
        sheet: &str,
        r0: u32,
        c0: u16,
        r1: u32,
        c1: u16,
        style_name: &str,
    ) -> PyResult<()> {
        let spec = self
            .workbook
            .named_cell_styles()
            .iter()
            .find(|s| s.name.eq_ignore_ascii_case(style_name))
            .cloned()
            .ok_or_else(|| {
                PyValueError::new_err(format!("unknown named cell style: {style_name}"))
            })?;
        let mut cs = spec.style;
        cs.named_style = Some(spec.name);
        let sid = self.workbook.styles_mut().intern(cs);
        let ws = self.workbook.sheet_mut(sheet).map_err(to_py_err)?;
        let (ra, rb) = if r0 <= r1 { (r0, r1) } else { (r1, r0) };
        let (ca, cb) = if c0 <= c1 { (c0, c1) } else { (c1, c0) };
        for r in ra..=rb {
            for c in ca..=cb {
                let coord = CellCoord::new(r, c).map_err(to_py_err)?;
                ws.set_cell_style(coord, sid);
            }
        }
        Ok(())
    }

    #[pyo3(signature = (
        sheet,
        *,
        sheet_items=None,
        workbook_objects=None,
    ))]
    pub fn set_web_publish_items_and_objects(
        &mut self,
        sheet: &str,
        sheet_items: Option<Vec<Bound<'_, PyDict>>>,
        workbook_objects: Option<Vec<Bound<'_, PyDict>>>,
    ) -> PyResult<()> {
        if let Some(items) = sheet_items {
            let mut parsed = Vec::with_capacity(items.len());
            for d in items {
                let id: u32 = match d.get_item("id")? {
                    Some(v) if !v.is_none() => v.extract()?,
                    _ => 1,
                };
                let div_id: String = match d.get_item("div_id")? {
                    Some(v) if !v.is_none() => v.extract()?,
                    _ => continue,
                };
                let source_type: String = match d.get_item("source_type")? {
                    Some(v) if !v.is_none() => v.extract()?,
                    _ => "sheet".to_string(),
                };
                let source_ref: Option<String> = match d.get_item("source_ref")? {
                    Some(v) if !v.is_none() => Some(v.extract()?),
                    _ => None,
                };
                let source_object: Option<String> = match d.get_item("source_object")? {
                    Some(v) if !v.is_none() => Some(v.extract()?),
                    _ => None,
                };
                let destination_file: String = match d.get_item("destination_file")? {
                    Some(v) if !v.is_none() => v.extract()?,
                    _ => continue,
                };
                let title: Option<String> = match d.get_item("title")? {
                    Some(v) if !v.is_none() => Some(v.extract()?),
                    _ => None,
                };
                let auto_republish: bool = match d.get_item("auto_republish")? {
                    Some(v) if !v.is_none() => v.extract()?,
                    _ => false,
                };
                parsed.push(crate::grid::WebPublishItemSpec {
                    id,
                    div_id,
                    source_type,
                    source_ref,
                    source_object,
                    destination_file,
                    title,
                    auto_republish,
                });
            }
            let ws = self.workbook.sheet_mut(sheet).map_err(to_py_err)?;
            ws.set_web_publish_items(parsed);
        }
        if let Some(objs) = workbook_objects {
            let mut parsed = Vec::with_capacity(objs.len());
            for d in objs {
                let id: u32 = match d.get_item("id")? {
                    Some(v) if !v.is_none() => v.extract()?,
                    _ => 1,
                };
                let div_id: String = match d.get_item("div_id")? {
                    Some(v) if !v.is_none() => v.extract()?,
                    _ => continue,
                };
                let source_object: Option<String> = match d.get_item("source_object")? {
                    Some(v) if !v.is_none() => Some(v.extract()?),
                    _ => None,
                };
                let destination_file: String = match d.get_item("destination_file")? {
                    Some(v) if !v.is_none() => v.extract()?,
                    _ => continue,
                };
                let title: Option<String> = match d.get_item("title")? {
                    Some(v) if !v.is_none() => Some(v.extract()?),
                    _ => None,
                };
                let auto_republish: bool = match d.get_item("auto_republish")? {
                    Some(v) if !v.is_none() => v.extract()?,
                    _ => false,
                };
                parsed.push(crate::grid::WebPublishObjectSpec {
                    id,
                    div_id,
                    source_object,
                    destination_file,
                    title,
                    auto_republish,
                });
            }
            self.workbook.set_web_publish_objects(parsed);
        }
        Ok(())
    }

    pub fn get_calc_chain(&self, py: Python<'_>) -> PyResult<Vec<Py<PyDict>>> {
        let entries = if !self.workbook.calc_chain_entries().is_empty() {
            self.workbook.calc_chain_entries().to_vec()
        } else {
            let sids: Vec<u32> = (1..=self.workbook.sheet_count() as u32).collect();
            self.workbook.collect_formula_calc_chain(&sids)
        };
        let mut out = Vec::with_capacity(entries.len());
        for e in entries {
            let d = PyDict::new(py);
            d.set_item("sheet_id", e.sheet_id)?;
            d.set_item("cell_ref", e.cell_ref)?;
            d.set_item("new_dep_level", e.new_dep_level)?;
            d.set_item("is_array", e.is_array)?;
            out.push(d.unbind());
        }
        Ok(out)
    }

    #[pyo3(signature = (sheet, image_bytes=None, extension=None))]
    pub fn set_sheet_background_image(
        &mut self,
        sheet: &str,
        image_bytes: Option<&[u8]>,
        extension: Option<&str>,
    ) -> PyResult<Option<u32>> {
        let mid = match image_bytes {
            Some(bytes) if !bytes.is_empty() => Some(
                self.workbook
                    .intern_media(bytes.to_vec(), None, extension)
                    .map_err(to_py_err)?,
            ),
            _ => None,
        };
        let ws = self.workbook.sheet_mut(sheet).map_err(to_py_err)?;
        ws.set_background_image_media_id(mid);
        Ok(mid)
    }

    pub fn get_sheet_background_image(
        &self,
        py: Python<'_>,
        sheet: &str,
    ) -> PyResult<Option<Py<PyBytes>>> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        let Some(mid) = ws.background_image_media_id() else {
            return Ok(None);
        };
        let Some(asset) = self.workbook.get_media(mid) else {
            return Ok(None);
        };
        Ok(Some(PyBytes::new(py, &asset.bytes).unbind()))
    }

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (sheet, slot, image_bytes=None, extension=None, width_pt=None, height_pt=None, title=None))]
    pub fn set_sheet_header_footer_picture(
        &mut self,
        sheet: &str,
        slot: &str,
        image_bytes: Option<&[u8]>,
        extension: Option<&str>,
        width_pt: Option<f64>,
        height_pt: Option<f64>,
        title: Option<String>,
    ) -> PyResult<Option<u32>> {
        let slot_u = slot.trim().to_ascii_uppercase();
        if !matches!(slot_u.as_str(), "LH" | "CH" | "RH" | "LF" | "CF" | "RF") {
            return Err(PyValueError::new_err(format!(
                "invalid header/footer picture slot '{slot}', expected one of LH/CH/RH/LF/CF/RF"
            )));
        }
        let spec_opt = match image_bytes {
            Some(bytes) if !bytes.is_empty() => {
                let mid = self
                    .workbook
                    .intern_media(bytes.to_vec(), None, extension)
                    .map_err(to_py_err)?;
                Some(crate::grid::HeaderFooterPictureSpec {
                    media_id: mid,
                    title: title.unwrap_or_else(|| format!("hf_{}", slot_u.to_ascii_lowercase())),
                    width_pt: width_pt.unwrap_or(24.0).max(1.0),
                    height_pt: height_pt.unwrap_or(12.0).max(1.0),
                })
            }
            _ => None,
        };
        let mid_ret = spec_opt.as_ref().map(|s| s.media_id);
        let ws = self.workbook.sheet_mut(sheet).map_err(to_py_err)?;
        if spec_opt.is_some() {
            let mut ps = ws.page_setup().clone();
            let prefix = match slot_u.as_str() {
                "LH" | "LF" => "&L",
                "RH" | "RF" => "&R",
                _ => "&C",
            };
            let target = if slot_u.ends_with('H') {
                &mut ps.header_footer.odd_header
            } else {
                &mut ps.header_footer.odd_footer
            };
            if !target.contains("&G") {
                target.push_str(prefix);
                target.push_str("&G");
            }
            ws.set_page_setup(ps).map_err(to_py_err)?;
        }
        ws.set_header_footer_picture(&slot_u, spec_opt);
        Ok(mid_ret)
    }

    pub fn get_sheet_header_footer_picture(
        &self,
        py: Python<'_>,
        sheet: &str,
        slot: &str,
    ) -> PyResult<Option<Py<PyDict>>> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        let Some(spec) = ws.header_footer_picture(slot) else {
            return Ok(None);
        };
        let Some(asset) = self.workbook.get_media(spec.media_id) else {
            return Ok(None);
        };
        let d = PyDict::new(py);
        d.set_item("bytes", PyBytes::new(py, &asset.bytes))?;
        d.set_item("title", &spec.title)?;
        d.set_item("width_pt", spec.width_pt)?;
        d.set_item("height_pt", spec.height_pt)?;
        Ok(Some(d.unbind()))
    }

    #[pyo3(signature = (sheet, row, col, phonetic=None))]
    pub fn set_cell_phonetic(
        &mut self,
        sheet: &str,
        row: u32,
        col: u16,
        phonetic: Option<String>,
    ) -> PyResult<()> {
        let coord = CellCoord::new(row, col).map_err(to_py_err)?;
        self.workbook
            .set_cell_phonetic(sheet, coord, phonetic)
            .map_err(to_py_err)
    }

    pub fn get_cell_phonetic(&self, sheet: &str, row: u32, col: u16) -> PyResult<Option<String>> {
        let coord = CellCoord::new(row, col).map_err(to_py_err)?;
        Ok(self
            .workbook
            .cell_phonetic(sheet, coord)
            .map(ToOwned::to_owned))
    }

    pub fn get_web_publish_items_and_objects(
        &self,
        py: Python<'_>,
        sheet: &str,
    ) -> PyResult<Py<PyDict>> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        let d = PyDict::new(py);
        let items = PyList::empty(py);
        for it in ws.web_publish_items() {
            let id_d = PyDict::new(py);
            id_d.set_item("id", it.id)?;
            id_d.set_item("div_id", &it.div_id)?;
            id_d.set_item("source_type", &it.source_type)?;
            id_d.set_item("source_ref", it.source_ref.as_deref())?;
            id_d.set_item("source_object", it.source_object.as_deref())?;
            id_d.set_item("destination_file", &it.destination_file)?;
            id_d.set_item("title", it.title.as_deref())?;
            id_d.set_item("auto_republish", it.auto_republish)?;
            items.append(id_d)?;
        }
        d.set_item("sheet_items", items)?;
        let objs = PyList::empty(py);
        for ob in self.workbook.web_publish_objects() {
            let ob_d = PyDict::new(py);
            ob_d.set_item("id", ob.id)?;
            ob_d.set_item("div_id", &ob.div_id)?;
            ob_d.set_item("source_object", ob.source_object.as_deref())?;
            ob_d.set_item("destination_file", &ob.destination_file)?;
            ob_d.set_item("title", ob.title.as_deref())?;
            ob_d.set_item("auto_republish", ob.auto_republish)?;
            objs.append(ob_d)?;
        }
        d.set_item("workbook_objects", objs)?;
        Ok(d.unbind())
    }

    pub fn set_ignored_errors(
        &mut self,
        sheet: &str,
        entries: Vec<Bound<'_, PyDict>>,
    ) -> PyResult<()> {
        let ws = self.workbook.sheet_mut(sheet).map_err(to_py_err)?;
        let mut parsed = Vec::with_capacity(entries.len());
        for d in entries {
            let sqref: String = match d.get_item("sqref")? {
                Some(v) => v.extract()?,
                None => continue,
            };
            let flag = |k: &str| -> PyResult<bool> {
                Ok(match d.get_item(k)? {
                    Some(v) if !v.is_none() => v.extract::<bool>()?,
                    _ => false,
                })
            };
            parsed.push(crate::grid::IgnoredErrorEntry {
                sqref,
                eval_error: flag("eval_error")?,
                two_digit_text_year: flag("two_digit_text_year")?,
                number_stored_as_text: flag("number_stored_as_text")?,
                formula: flag("formula")?,
                formula_range: flag("formula_range")?,
                unlocked_formula: flag("unlocked_formula")?,
                empty_cell_reference: flag("empty_cell_reference")?,
                list_data_validation: flag("list_data_validation")?,
                calculated_column: flag("calculated_column")?,
            });
        }
        ws.set_ignored_errors(parsed);
        Ok(())
    }

    pub fn get_ignored_errors(&self, py: Python<'_>, sheet: &str) -> PyResult<Py<PyList>> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        let list = PyList::empty(py);
        for ie in ws.ignored_errors() {
            let d = PyDict::new(py);
            d.set_item("sqref", &ie.sqref)?;
            d.set_item("eval_error", ie.eval_error)?;
            d.set_item("two_digit_text_year", ie.two_digit_text_year)?;
            d.set_item("number_stored_as_text", ie.number_stored_as_text)?;
            d.set_item("formula", ie.formula)?;
            d.set_item("formula_range", ie.formula_range)?;
            d.set_item("unlocked_formula", ie.unlocked_formula)?;
            d.set_item("empty_cell_reference", ie.empty_cell_reference)?;
            d.set_item("list_data_validation", ie.list_data_validation)?;
            d.set_item("calculated_column", ie.calculated_column)?;
            list.append(d)?;
        }
        Ok(list.unbind())
    }

    pub fn get_iterate(&self) -> bool {
        self.workbook.iterate()
    }

    pub fn set_iterate(&mut self, enabled: bool) {
        self.workbook.set_iterate(enabled);
    }

    pub fn get_iterate_count(&self) -> u32 {
        self.workbook.iterate_count()
    }

    pub fn set_iterate_count(&mut self, count: u32) -> PyResult<()> {
        self.workbook.set_iterate_count(count).map_err(to_py_err)
    }

    pub fn get_iterate_delta(&self) -> f64 {
        self.workbook.iterate_delta()
    }

    pub fn set_iterate_delta(&mut self, delta: f64) -> PyResult<()> {
        self.workbook.set_iterate_delta(delta).map_err(to_py_err)
    }

    pub fn get_cell_raw_r1c1(&self, sheet: &str, row: u32, col: u16) -> PyResult<String> {
        let raw = self
            .workbook
            .get_cell_raw(sheet, row, col)
            .map_err(to_py_err)?;
        if raw.starts_with("{=") && raw.ends_with('}') && raw.len() >= 3 {
            let inner = &raw[1..raw.len() - 1];
            let conv = formula::a1_formula_to_r1c1(inner, row, col);
            return Ok(format!("{{{conv}}}"));
        }
        Ok(formula::a1_formula_to_r1c1(&raw, row, col))
    }

    pub fn set_cell_input_r1c1(
        &mut self,
        sheet: &str,
        row: u32,
        col: u16,
        raw_r1c1: &str,
    ) -> PyResult<()> {
        // P68-T01: Cells with an effective Text format (`"@"`, `"[Red]@"`, row/col `"@"`)
        // store R1C1 input verbatim as text without translating R1C1 references into A1.
        if self.workbook.is_text_num_format_at(sheet, row, col) {
            self.workbook
                .set_cell_input(sheet, row, col, raw_r1c1)
                .map_err(to_py_err)?;
            return Ok(());
        }
        let canonical = formula::r1c1_formula_to_a1(raw_r1c1, row, col);
        self.workbook
            .set_cell_input(sheet, row, col, &canonical)
            .map_err(to_py_err)?;
        Ok(())
    }

    #[pyo3(signature = (value, fmt_pattern, col_width_chars = 0))]
    pub fn format_preview(
        &self,
        py: Python<'_>,
        value: &Bound<'_, PyAny>,
        fmt_pattern: &str,
        col_width_chars: usize,
    ) -> PyResult<(PyObject, Option<u32>)> {
        let cell_val = if value.is_none() {
            CellValue::Empty
        } else if value.is_instance_of::<PyBool>() {
            CellValue::Bool(value.extract::<bool>()?)
        } else if let Ok(n) = value.extract::<f64>() {
            if !n.is_finite() {
                return Err(PyValueError::new_err("non-finite numeric value"));
            }
            CellValue::Number(if n == 0.0 { 0.0 } else { n })
        } else if let Ok(s) = value.extract::<String>() {
            CellValue::Text(s)
        } else {
            return Err(PyValueError::new_err(
                "unsupported value type for format_preview",
            ));
        };

        let formatted = crate::format::format_cell_display_value(
            &cell_val,
            fmt_pattern,
            col_width_chars,
            self.workbook.date_1904(),
        )
        .map_err(|e| PyValueError::new_err(e.to_string()))?;
        let py_text = excel_text_to_py(py, &formatted.text)?;
        Ok((py_text, formatted.color_rgb))
    }

    pub fn apply_style_range(
        &mut self,
        sheet: &str,
        r0: u32,
        c0: u16,
        r1: u32,
        c1: u16,
        style_json: &str,
    ) -> PyResult<()> {
        let start = CellCoord::new(r0, c0).map_err(to_py_err)?;
        let end = CellCoord::new(r1, c1).map_err(to_py_err)?;
        let patch = StylePatch::from_json(style_json).map_err(to_py_err)?;
        self.history
            .execute(
                Box::new(SetStyleCommand::range(sheet, start, end, patch)),
                &mut self.workbook,
            )
            .map_err(to_py_err)
    }

    pub fn get_cell_style_json(&self, sheet: &str, row: u32, col: u16) -> PyResult<String> {
        self.workbook
            .get_cell_style_json(sheet, row, col)
            .map_err(to_py_err)
    }

    pub fn get_style_json(&self, style_id: u32) -> String {
        self.workbook.styles().get_json(style_id)
    }

    pub fn get_style_json_by_id(&self, style_id: u32) -> PyResult<String> {
        self.workbook
            .styles()
            .try_get_json(style_id)
            .ok_or_else(|| PyValueError::new_err(format!("unknown style id: {style_id}")))
    }

    /// Name and size of the Normal font of the file the sheet comes from.
    /// Pixels of a digit of the Normal font, the unit of column widths.
    pub fn digit_px(&self, sheet: &str) -> PyResult<f64> {
        Ok(self.workbook.sheet(sheet).map_err(to_py_err)?.digit_px())
    }

    /// XML of the theme of the file, if it has one.
    pub fn theme_xml(&self) -> Option<String> {
        let Some(cache) = self.workbook.ooxml_cache() else {
            // A workbook that never was a file gets this theme when it is saved.
            let mut out = Vec::new();
            ooxml::write_default_theme_xml(&mut out).ok()?;
            return String::from_utf8(out).ok();
        };
        let bytes = cache.get_part(cache.theme_path.as_deref()?)?;
        ooxml::decode_xml_to_utf8(bytes)
    }

    pub fn normal_font(&self, sheet: &str) -> PyResult<(String, f64)> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        let font = &self.workbook.styles().get(ws.normal_style_id()).font;
        Ok((font.name.clone(), font.size))
    }

    pub fn get_axis_styles(&self, sheet: &str) -> PyResult<AxisStylesSnapshot> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        Ok((
            ws.default_style_id(),
            ws.sorted_row_styles(),
            ws.sorted_col_styles(),
        ))
    }

    pub fn get_row_style_id(&self, sheet: &str, row: u32) -> PyResult<u32> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        ws.get_row_style(row).map_err(to_py_err)
    }

    pub fn get_col_style_id(&self, sheet: &str, col: u16) -> PyResult<u32> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        ws.get_col_style(col).map_err(to_py_err)
    }

    pub fn iter_row_styles(&self, sheet: &str, r0: u32, r1: u32) -> PyResult<Vec<(u32, u32)>> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        Ok(ws.row_styles_in_range(r0, r1))
    }

    pub fn iter_col_styles(&self, sheet: &str, c0: u16, c1: u16) -> PyResult<Vec<(u16, u32)>> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        Ok(ws.col_styles_in_range(c0, c1))
    }

    pub fn iter_styled_cells(
        &self,
        sheet: &str,
        r0: u32,
        c0: u16,
        r1: u32,
        c1: u16,
    ) -> PyResult<Vec<StyledCellEntry>> {
        self.workbook
            .iter_styled_cells(sheet, r0, c0, r1, c1)
            .map_err(to_py_err)
    }

    pub fn iter_default_style_overrides(
        &self,
        sheet: &str,
        r0: u32,
        c0: u16,
        r1: u32,
        c1: u16,
    ) -> PyResult<Vec<(u32, u16)>> {
        self.workbook
            .iter_default_style_overrides(sheet, r0, c0, r1, c1)
            .map_err(to_py_err)
    }

    pub fn merge_cells(&mut self, sheet: &str, r0: u32, c0: u16, r1: u32, c1: u16) -> PyResult<()> {
        let start = CellCoord::new(r0, c0).map_err(to_py_err)?;
        let end = CellCoord::new(r1, c1).map_err(to_py_err)?;
        if start == end {
            self.workbook
                .sheet(sheet)
                .map_err(to_py_err)?
                .can_merge(start, end)
                .map_err(to_py_err)?;
            return Ok(());
        }
        self.history
            .execute(
                Box::new(MergeRangeCommand::merge(sheet, start, end)),
                &mut self.workbook,
            )
            .map_err(to_py_err)?;
        self.workbook.eval_if_auto();
        Ok(())
    }

    pub fn unmerge_cells(
        &mut self,
        sheet: &str,
        r0: u32,
        c0: u16,
        r1: u32,
        c1: u16,
    ) -> PyResult<()> {
        let start = CellCoord::new(r0, c0).map_err(to_py_err)?;
        let end = CellCoord::new(r1, c1).map_err(to_py_err)?;
        self.history
            .execute(
                Box::new(MergeRangeCommand::unmerge(sheet, start, end)),
                &mut self.workbook,
            )
            .map_err(to_py_err)?;
        self.workbook.eval_if_auto();
        Ok(())
    }

    pub fn merged_ranges(&self, sheet: &str) -> PyResult<Vec<(u32, u16, u32, u16)>> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        Ok(ws
            .merged_ranges()
            .iter()
            .map(|(tl, br)| (tl.row, tl.col, br.row, br.col))
            .collect())
    }

    pub fn merge_containing(
        &self,
        sheet: &str,
        row: u32,
        col: u16,
    ) -> PyResult<Option<(u32, u16, u32, u16)>> {
        let _ = CellCoord::new(row, col).map_err(to_py_err)?;
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        Ok(ws
            .merge_containing(row, col)
            .map(|(tl, br)| (tl.row, tl.col, br.row, br.col)))
    }

    pub fn set_freeze_panes(&mut self, sheet: &str, rows: u32, cols: u16) -> PyResult<()> {
        self.history
            .execute(
                Box::new(FreezePanesCommand::new(sheet, rows, cols)),
                &mut self.workbook,
            )
            .map_err(to_py_err)
    }

    pub fn get_freeze_panes(&self, sheet: &str) -> PyResult<(u32, u16)> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        Ok(ws.freeze_panes())
    }

    #[pyo3(signature = (sheet, rows, cols, active_pane = None))]
    pub fn set_split_panes(
        &mut self,
        sheet: &str,
        rows: u32,
        cols: u16,
        active_pane: Option<String>,
    ) -> PyResult<()> {
        self.history
            .execute(
                Box::new(SetSplitPanesCommand::new(sheet, rows, cols, active_pane)),
                &mut self.workbook,
            )
            .map_err(to_py_err)
    }

    pub fn get_split_panes(&self, sheet: &str) -> PyResult<(u32, u16)> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        Ok(ws.split_panes())
    }

    pub fn get_split_active_pane(&self, sheet: &str) -> PyResult<Option<String>> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        Ok(ws.split_active_pane().map(str::to_string))
    }

    #[pyo3(signature = (sheet, active_pane = None))]
    pub fn set_split_active_pane(
        &mut self,
        sheet: &str,
        active_pane: Option<String>,
    ) -> PyResult<()> {
        let ws = self.workbook.sheet_mut(sheet).map_err(to_py_err)?;
        ws.set_split_active_pane(active_pane);
        Ok(())
    }

    #[pyo3(signature = (sheet, col, default_col_px = DEFAULT_COL_WIDTH))]
    pub fn col_x_offset(&self, sheet: &str, col: u16, default_col_px: f64) -> PyResult<f64> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        Ok(grid::drawing::col_x_px(ws, col, default_col_px))
    }

    #[pyo3(signature = (sheet, row, default_row_px = DEFAULT_ROW_HEIGHT))]
    pub fn row_y_offset(&self, sheet: &str, row: u32, default_row_px: f64) -> PyResult<f64> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        Ok(grid::drawing::row_y_px(ws, row, default_row_px))
    }

    #[pyo3(signature = (sheet, left_col, top_row, default_col_px = DEFAULT_COL_WIDTH, default_row_px = DEFAULT_ROW_HEIGHT))]
    pub fn sheet_scroll_offset(
        &self,
        sheet: &str,
        left_col: u16,
        top_row: u32,
        default_col_px: f64,
        default_row_px: f64,
    ) -> PyResult<(f64, f64)> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        Ok((
            grid::drawing::col_x_px(ws, left_col, default_col_px),
            grid::drawing::row_y_px(ws, top_row, default_row_px),
        ))
    }

    #[pyo3(signature = (sheet, left_col, top_row, default_col_px = DEFAULT_COL_WIDTH, default_row_px = DEFAULT_ROW_HEIGHT))]
    pub fn sheet_scroll_geometry(
        &self,
        sheet: &str,
        left_col: u16,
        top_row: u32,
        default_col_px: f64,
        default_row_px: f64,
    ) -> PyResult<(f64, f64, f64, f64)> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        Ok(sheet_scroll_geometry(
            ws,
            left_col,
            top_row,
            default_col_px,
            default_row_px,
        ))
    }

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (
        sheet,
        query,
        match_case = false,
        match_entire_cell = false,
        look_in = None,
        by_columns = false,
        whole_workbook = false
    ))]
    pub fn find_cells(
        &self,
        sheet: &str,
        query: &str,
        match_case: bool,
        match_entire_cell: bool,
        look_in: Option<&Bound<'_, PyAny>>,
        by_columns: bool,
        whole_workbook: bool,
    ) -> PyResult<Vec<PyFindMatch>> {
        let opts = FindOptions {
            query: query.to_string(),
            match_case,
            match_entire_cell,
            look_in: parse_find_look_in(look_in, FindLookIn::Values)?,
            by_columns,
            whole_workbook,
        };
        let matches = self.workbook.find_cells(sheet, &opts).map_err(to_py_err)?;
        Ok(matches.into_iter().map(find_match_to_tuple).collect())
    }

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (
        sheet,
        query,
        from_row = 0,
        from_col = 0,
        match_case = false,
        match_entire_cell = false,
        look_in = None,
        by_columns = false,
        whole_workbook = false
    ))]
    pub fn find_next(
        &self,
        sheet: &str,
        query: &str,
        from_row: u32,
        from_col: u16,
        match_case: bool,
        match_entire_cell: bool,
        look_in: Option<&Bound<'_, PyAny>>,
        by_columns: bool,
        whole_workbook: bool,
    ) -> PyResult<Option<PyFindMatch>> {
        let from_coord = CellCoord::new(from_row, from_col).map_err(to_py_err)?;
        let opts = FindOptions {
            query: query.to_string(),
            match_case,
            match_entire_cell,
            look_in: parse_find_look_in(look_in, FindLookIn::Values)?,
            by_columns,
            whole_workbook,
        };
        let next = self
            .workbook
            .find_next(sheet, from_coord, &opts)
            .map_err(to_py_err)?;
        Ok(next.map(find_match_to_tuple))
    }

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (
        sheet,
        row,
        col,
        query,
        replacement,
        match_case = false,
        match_entire_cell = false,
        look_in = None
    ))]
    pub fn replace_one(
        &mut self,
        sheet: &str,
        row: u32,
        col: u16,
        query: &str,
        replacement: &str,
        match_case: bool,
        match_entire_cell: bool,
        look_in: Option<&Bound<'_, PyAny>>,
    ) -> PyResult<bool> {
        let coord = CellCoord::new(row, col).map_err(to_py_err)?;
        let opts = FindOptions {
            query: query.to_string(),
            match_case,
            match_entire_cell,
            look_in: parse_find_look_in(look_in, FindLookIn::Formulas)?,
            by_columns: false,
            whole_workbook: false,
        };
        self.workbook
            .replace_one_with_history(&mut self.history, sheet, coord, &opts, replacement)
            .map_err(to_py_err)
    }

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (
        sheet,
        query,
        replacement,
        match_case = false,
        match_entire_cell = false,
        look_in = None,
        by_columns = false,
        whole_workbook = false
    ))]
    pub fn replace_all(
        &mut self,
        sheet: &str,
        query: &str,
        replacement: &str,
        match_case: bool,
        match_entire_cell: bool,
        look_in: Option<&Bound<'_, PyAny>>,
        by_columns: bool,
        whole_workbook: bool,
    ) -> PyResult<usize> {
        let opts = FindOptions {
            query: query.to_string(),
            match_case,
            match_entire_cell,
            look_in: parse_find_look_in(look_in, FindLookIn::Formulas)?,
            by_columns,
            whole_workbook,
        };
        self.workbook
            .replace_all_with_history(&mut self.history, sheet, &opts, replacement)
            .map_err(to_py_err)
    }

    #[pyo3(signature = (sheet, cell_type, ranges = None, value_mask = None))]
    pub fn go_to_special(
        &self,
        sheet: &str,
        cell_type: &Bound<'_, PyAny>,
        ranges: Option<Vec<(u32, u16, u32, u16)>>,
        value_mask: Option<u32>,
    ) -> PyResult<Vec<(u32, u16)>> {
        let parsed_type = parse_xl_cell_type(cell_type)?;
        let parsed_ranges: Option<Vec<(CellCoord, CellCoord)>> = match ranges {
            Some(list) => {
                let mut out = Vec::with_capacity(list.len());
                for (r0, c0, r1, c1) in list {
                    let a = CellCoord::new(r0, c0).map_err(to_py_err)?;
                    let b = CellCoord::new(r1, c1).map_err(to_py_err)?;
                    out.push((a, b));
                }
                Some(out)
            }
            None => None,
        };
        let coords = self
            .workbook
            .go_to_special_filtered(sheet, parsed_ranges.as_deref(), parsed_type, value_mask)
            .map_err(to_py_err)?;
        Ok(coords.into_iter().map(|c| c.as_tuple()).collect())
    }

    #[pyo3(signature = (bytes, preview_rows = 20))]
    pub fn detect_csv_metadata(
        &self,
        bytes: &[u8],
        preview_rows: usize,
    ) -> PyResult<(String, String, Vec<Vec<String>>)> {
        let (enc, delim, rows) = ooxml::csv::detect_csv_metadata(
            bytes,
            ooxml::csv::CsvEncoding::Auto,
            None,
            preview_rows,
        )
        .map_err(to_py_err)?;
        Ok((enc.as_str().to_string(), delim.to_string(), rows))
    }

    #[pyo3(signature = (bytes, encoding = "auto", delimiter = None, max_rows = 20))]
    pub fn preview_csv_bytes(
        &self,
        bytes: &[u8],
        encoding: &str,
        delimiter: Option<&str>,
        max_rows: usize,
    ) -> PyResult<(String, String, Vec<Vec<String>>)> {
        let enc = ooxml::csv::CsvEncoding::parse(encoding).map_err(to_py_err)?;
        let delim = parse_optional_single_char(delimiter, "delimiter")?;
        let (actual_enc, actual_delim, rows) =
            ooxml::csv::detect_csv_metadata(bytes, enc, delim, max_rows).map_err(to_py_err)?;
        Ok((
            actual_enc.as_str().to_string(),
            actual_delim.to_string(),
            rows,
        ))
    }

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (
        bytes,
        encoding = "auto",
        delimiter = None,
        sheet = None,
        start_row = 0,
        start_col = 0,
        clear_sheet = true
    ))]
    pub fn import_csv_bytes(
        &mut self,
        bytes: &[u8],
        encoding: &str,
        delimiter: Option<&str>,
        sheet: Option<&str>,
        start_row: u32,
        start_col: u16,
        clear_sheet: bool,
    ) -> PyResult<(String, String, usize, usize)> {
        let enc = ooxml::csv::CsvEncoding::parse(encoding).map_err(to_py_err)?;
        let delim = parse_optional_single_char(delimiter, "delimiter")?;
        let (actual_enc, actual_delim, rows, cols) = ooxml::csv::import_csv_bytes_into(
            &mut self.workbook,
            bytes,
            enc,
            delim,
            sheet,
            start_row,
            start_col,
            clear_sheet,
        )
        .map_err(to_py_err)?;
        self.history = CommandHistory::new();
        Ok((
            actual_enc.as_str().to_string(),
            actual_delim.to_string(),
            rows,
            cols,
        ))
    }

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (
        path,
        encoding = "auto",
        delimiter = None,
        sheet = None,
        start_row = 0,
        start_col = 0,
        clear_sheet = true
    ))]
    pub fn import_csv_path(
        &mut self,
        path: &str,
        encoding: &str,
        delimiter: Option<&str>,
        sheet: Option<&str>,
        start_row: u32,
        start_col: u16,
        clear_sheet: bool,
    ) -> PyResult<(String, String, usize, usize)> {
        let enc = ooxml::csv::CsvEncoding::parse(encoding).map_err(to_py_err)?;
        let delim = parse_optional_single_char(delimiter, "delimiter")?;
        let (actual_enc, actual_delim, rows, cols) = ooxml::csv::import_csv_path_into(
            &mut self.workbook,
            Path::new(path),
            enc,
            delim,
            sheet,
            start_row,
            start_col,
            clear_sheet,
        )
        .map_err(to_py_err)?;
        self.history = CommandHistory::new();
        Ok((
            actual_enc.as_str().to_string(),
            actual_delim.to_string(),
            rows,
            cols,
        ))
    }

    #[pyo3(signature = (sheet = None, encoding = "utf-8", delimiter = ","))]
    pub fn export_csv_bytes(
        &self,
        sheet: Option<&str>,
        encoding: &str,
        delimiter: &str,
    ) -> PyResult<Vec<u8>> {
        let target_sheet = match sheet {
            Some(s) => s.to_string(),
            None => self
                .workbook
                .sheet_names()
                .first()
                .copied()
                .unwrap_or("Sheet1")
                .to_string(),
        };
        let enc = ooxml::csv::CsvEncoding::parse(encoding).map_err(to_py_err)?;
        let delim = parse_single_char(delimiter, "delimiter")?;
        ooxml::csv::export_sheet_csv(
            &self.workbook,
            &target_sheet,
            ooxml::csv::CsvOptions {
                delimiter: delim,
                encoding: enc,
            },
        )
        .map_err(to_py_err)
    }

    #[pyo3(signature = (sheet, path, encoding = "utf-8", delimiter = ","))]
    pub fn export_csv_path(
        &self,
        sheet: &str,
        path: &str,
        encoding: &str,
        delimiter: &str,
    ) -> PyResult<()> {
        let enc = ooxml::csv::CsvEncoding::parse(encoding).map_err(to_py_err)?;
        let delim = parse_single_char(delimiter, "delimiter")?;
        ooxml::csv::export_sheet_csv_path(
            &self.workbook,
            sheet,
            Path::new(path),
            ooxml::csv::CsvOptions {
                delimiter: delim,
                encoding: enc,
            },
        )
        .map_err(to_py_err)
    }

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (
        sheet,
        r0,
        c0,
        r1,
        delimiters = ",",
        consecutive_delims_as_one = false,
        text_qualifier = Some("\""),
        dest_col = None
    ))]
    pub fn text_to_columns_delimited(
        &mut self,
        sheet: &str,
        r0: u32,
        c0: u16,
        r1: u32,
        delimiters: &str,
        consecutive_delims_as_one: bool,
        text_qualifier: Option<&str>,
        dest_col: Option<u16>,
    ) -> PyResult<bool> {
        let qual = parse_optional_single_char(text_qualifier, "text_qualifier")?;
        ooxml::csv::text_to_columns_delimited(
            &mut self.workbook,
            &mut self.history,
            sheet,
            r0,
            c0,
            r1,
            delimiters,
            consecutive_delims_as_one,
            qual,
            dest_col,
        )
        .map_err(to_py_err)
    }

    #[pyo3(signature = (sheet, r0, c0, r1, split_widths, dest_col = None))]
    pub fn text_to_columns_fixed(
        &mut self,
        sheet: &str,
        r0: u32,
        c0: u16,
        r1: u32,
        split_widths: Vec<usize>,
        dest_col: Option<u16>,
    ) -> PyResult<bool> {
        ooxml::csv::text_to_columns_fixed(
            &mut self.workbook,
            &mut self.history,
            sheet,
            r0,
            c0,
            r1,
            &split_widths,
            dest_col,
        )
        .map_err(to_py_err)
    }

    #[pyo3(signature = (
        samples,
        delimiters = ",",
        consecutive_delims_as_one = false,
        text_qualifier = Some("\"")
    ))]
    pub fn preview_text_to_columns_delimited(
        &self,
        samples: Vec<String>,
        delimiters: &str,
        consecutive_delims_as_one: bool,
        text_qualifier: Option<&str>,
    ) -> PyResult<Vec<Vec<String>>> {
        let qual = parse_optional_single_char(text_qualifier, "text_qualifier")?;
        Ok(samples
            .iter()
            .map(|s| {
                ooxml::csv::split_delimited_line(s, delimiters, consecutive_delims_as_one, qual)
            })
            .collect())
    }

    pub fn preview_text_to_columns_fixed(
        &self,
        samples: Vec<String>,
        split_widths: Vec<usize>,
    ) -> PyResult<Vec<Vec<String>>> {
        if split_widths.is_empty() || split_widths.contains(&0) {
            return Err(PyValueError::new_err(
                "split_widths must contain positive column widths",
            ));
        }
        Ok(samples
            .iter()
            .map(|s| ooxml::csv::split_fixed_line(s, &split_widths))
            .collect())
    }

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (sheet, r0, c0, r1, c1, name = None, has_headers = true, style_name = None))]
    pub fn create_table(
        &mut self,
        py: Python<'_>,
        sheet: &str,
        r0: u32,
        c0: u16,
        r1: u32,
        c1: u16,
        name: Option<String>,
        has_headers: bool,
        style_name: Option<String>,
    ) -> PyResult<Py<PyDict>> {
        let start = CellCoord::new(r0, c0).map_err(to_py_err)?;
        let end = CellCoord::new(r1, c1).map_err(to_py_err)?;
        self.history
            .execute(
                Box::new(CreateTableCommand::new(
                    sheet,
                    start,
                    end,
                    name,
                    has_headers,
                    style_name,
                )),
                &mut self.workbook,
            )
            .map_err(to_py_err)?;
        self.workbook.eval_if_auto();
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        let tbl = ws
            .tables()
            .last()
            .ok_or_else(|| PyValueError::new_err("created table not found"))?;
        excel_table_to_py_dict(py, ws.name(), tbl)
    }

    pub fn delete_table(&mut self, sheet: &str, table_name: &str) -> PyResult<()> {
        self.history
            .execute(
                Box::new(DeleteTableCommand::new(sheet, table_name)),
                &mut self.workbook,
            )
            .map_err(to_py_err)?;
        self.workbook.eval_if_auto();
        Ok(())
    }

    #[pyo3(signature = (sheet = None))]
    pub fn list_tables(&self, py: Python<'_>, sheet: Option<&str>) -> PyResult<Vec<Py<PyDict>>> {
        let tables = self.workbook.list_tables(sheet).map_err(to_py_err)?;
        let mut out = Vec::with_capacity(tables.len());
        for (sheet_name, tbl) in tables {
            out.push(excel_table_to_py_dict(py, &sheet_name, tbl)?);
        }
        Ok(out)
    }

    pub fn get_table_at(
        &self,
        py: Python<'_>,
        sheet: &str,
        row: u32,
        col: u16,
    ) -> PyResult<Option<Py<PyDict>>> {
        let _ = CellCoord::new(row, col).map_err(to_py_err)?;
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        ws.table_at(row, col)
            .map(|tbl| excel_table_to_py_dict(py, ws.name(), tbl))
            .transpose()
    }

    pub fn detect_current_region(
        &self,
        sheet: &str,
        row: u32,
        col: u16,
    ) -> PyResult<Option<(u32, u16, u32, u16)>> {
        let seed = CellCoord::new(row, col).map_err(to_py_err)?;
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        Ok(grid::detect_current_region(ws, seed).map(|(tl, br)| (tl.row, tl.col, br.row, br.col)))
    }

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (
        sheet,
        table_name,
        new_name = None,
        style_name = None,
        show_totals = None,
        show_headers = None,
        show_first_column = None,
        show_last_column = None,
        show_row_stripes = None,
        show_column_stripes = None
    ))]
    pub fn update_table(
        &mut self,
        py: Python<'_>,
        sheet: &str,
        table_name: &str,
        new_name: Option<String>,
        style_name: Option<String>,
        show_totals: Option<bool>,
        show_headers: Option<bool>,
        show_first_column: Option<bool>,
        show_last_column: Option<bool>,
        show_row_stripes: Option<bool>,
        show_column_stripes: Option<bool>,
    ) -> PyResult<Py<PyDict>> {
        let target_lookup = new_name
            .as_deref()
            .map(str::trim)
            .filter(|s| !s.is_empty())
            .unwrap_or(table_name)
            .to_string();
        let mut cmd = UpdateTableCommand::new(sheet, table_name);
        cmd.new_name = new_name;
        cmd.style_name = style_name;
        cmd.show_totals = show_totals;
        cmd.show_headers = show_headers;
        cmd.show_first_column = show_first_column;
        cmd.show_last_column = show_last_column;
        cmd.show_row_stripes = show_row_stripes;
        cmd.show_column_stripes = show_column_stripes;
        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)?;
        self.workbook.eval_if_auto();
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        let tbl = ws
            .table_by_name(&target_lookup)
            .ok_or_else(|| to_py_err(GridError::TableNotFound(target_lookup)))?;
        excel_table_to_py_dict(py, ws.name(), tbl)
    }

    #[allow(clippy::too_many_arguments)]
    pub fn resize_table(
        &mut self,
        py: Python<'_>,
        sheet: &str,
        table_name: &str,
        r0: u32,
        c0: u16,
        r1: u32,
        c1: u16,
    ) -> PyResult<Py<PyDict>> {
        let start = CellCoord::new(r0, c0).map_err(to_py_err)?;
        let end = CellCoord::new(r1, c1).map_err(to_py_err)?;
        self.history
            .execute(
                Box::new(ResizeTableCommand::new(sheet, table_name, start, end)),
                &mut self.workbook,
            )
            .map_err(to_py_err)?;
        self.workbook.eval_if_auto();
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        let tbl = ws
            .table_by_name(table_name)
            .ok_or_else(|| to_py_err(GridError::TableNotFound(table_name.to_string())))?;
        excel_table_to_py_dict(py, ws.name(), tbl)
    }

    #[pyo3(signature = (sheet, table_name, column, calc, custom_formula = None))]
    pub fn set_table_column_total(
        &mut self,
        py: Python<'_>,
        sheet: &str,
        table_name: &str,
        column: &Bound<'_, PyAny>,
        calc: &Bound<'_, PyAny>,
        custom_formula: Option<String>,
    ) -> PyResult<Py<PyDict>> {
        if column.is_instance_of::<PyBool>() {
            return Err(PyValueError::new_err(
                "column selector must be column index or name, not bool",
            ));
        }
        let parsed_calc = parse_totals_calculation(calc)?;
        let cmd = if let Ok(idx) = column.extract::<usize>() {
            SetTableColumnTotalCommand::by_index(
                sheet,
                table_name,
                idx,
                parsed_calc,
                custom_formula,
            )
        } else if let Ok(col_name) = column.extract::<String>() {
            SetTableColumnTotalCommand::by_name(
                sheet,
                table_name,
                col_name,
                parsed_calc,
                custom_formula,
            )
        } else {
            return Err(PyValueError::new_err(
                "column selector must be column index (int) or name (str)",
            ));
        };
        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)?;
        self.workbook.eval_if_auto();
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        let tbl = ws
            .table_by_name(table_name)
            .ok_or_else(|| to_py_err(GridError::TableNotFound(table_name.to_string())))?;
        excel_table_to_py_dict(py, ws.name(), tbl)
    }

    pub fn get_table_cell_visual(
        &self,
        py: Python<'_>,
        sheet: &str,
        row: u32,
        col: u16,
    ) -> PyResult<Option<Py<PyDict>>> {
        let vis = self
            .workbook
            .get_table_cell_visual(sheet, row, col)
            .map_err(to_py_err)?;
        vis.map(|v| table_visual_to_py_dict(py, &v)).transpose()
    }

    #[pyo3(signature = (style_name = "TableStyleMedium2"))]
    pub fn get_table_style_palette(
        &self,
        py: Python<'_>,
        style_name: &str,
    ) -> PyResult<Py<PyDict>> {
        let accents = self.workbook.theme_accents();
        let palette = resolve_table_style_palette(style_name, accents.as_ref());
        table_palette_to_py_dict(py, &palette)
    }

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (sheet, r0 = None, c0 = None, r1 = None, c1 = None, enable = None, table_name = None))]
    pub fn toggle_auto_filter(
        &mut self,
        py: Python<'_>,
        sheet: &str,
        r0: Option<u32>,
        c0: Option<u16>,
        r1: Option<u32>,
        c1: Option<u16>,
        enable: Option<bool>,
        table_name: Option<String>,
    ) -> PyResult<Option<Py<PyDict>>> {
        let range = match (r0, c0, r1, c1) {
            (Some(ar), Some(ac), Some(br), Some(bc)) => Some((
                CellCoord::new(ar, ac).map_err(to_py_err)?,
                CellCoord::new(br, bc).map_err(to_py_err)?,
            )),
            (Some(ar), Some(ac), None, None) => {
                let c = CellCoord::new(ar, ac).map_err(to_py_err)?;
                Some((c, c))
            }
            (None, None, None, None) => None,
            _ => {
                return Err(PyValueError::new_err(
                    "provide either (r0, c0, r1, c1), (r0, c0), or None",
                ));
            }
        };
        let tname_hint = table_name.clone();
        self.history
            .execute(
                Box::new(ToggleAutoFilterCommand::new(
                    sheet, range, enable, table_name,
                )),
                &mut self.workbook,
            )
            .map_err(to_py_err)?;
        self.workbook.eval_if_auto();
        let row_hint = range.map(|(a, _)| a.row);
        let col_hint = range.map(|(a, _)| a.col);
        self.get_auto_filter_info(py, sheet, tname_hint.as_deref(), row_hint, col_hint)
    }

    #[pyo3(signature = (sheet, table_name = None, row = None, col = None))]
    pub fn get_auto_filter_info(
        &self,
        py: Python<'_>,
        sheet: &str,
        table_name: Option<&str>,
        row: Option<u32>,
        col: Option<u16>,
    ) -> PyResult<Option<Py<PyDict>>> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        if let Some(tname) = table_name {
            let tbl = ws
                .table_by_name(tname)
                .ok_or_else(|| to_py_err(GridError::TableNotFound(tname.to_string())))?;
            return tbl
                .auto_filter
                .as_ref()
                .map(|af| auto_filter_state_to_py_dict(py, &tbl.name, ws.name(), af))
                .transpose();
        }
        if let (Some(r), Some(c)) = (row, col) {
            if let Some(tbl) = ws.table_at(r, c) {
                return tbl
                    .auto_filter
                    .as_ref()
                    .map(|af| auto_filter_state_to_py_dict(py, &tbl.name, ws.name(), af))
                    .transpose();
            }
        }
        ws.auto_filter()
            .map(|af| auto_filter_state_to_py_dict(py, "", ws.name(), af))
            .transpose()
    }

    #[pyo3(signature = (sheet, col_id, table_name = None))]
    pub fn get_column_filter_options(
        &self,
        py: Python<'_>,
        sheet: &str,
        col_id: &Bound<'_, PyAny>,
        table_name: Option<&str>,
    ) -> PyResult<Py<PyDict>> {
        let cid = resolve_filter_col_id(&self.workbook, sheet, col_id, table_name)?;
        let opts = self
            .workbook
            .get_column_filter_options(sheet, cid, table_name)
            .map_err(to_py_err)?;
        column_filter_options_to_py_dict(py, &opts)
    }

    #[pyo3(signature = (sheet, col_id, rule, table_name = None))]
    pub fn apply_column_filter(
        &mut self,
        py: Python<'_>,
        sheet: &str,
        col_id: &Bound<'_, PyAny>,
        rule: &Bound<'_, PyAny>,
        table_name: Option<String>,
    ) -> PyResult<Option<Py<PyDict>>> {
        let cid = resolve_filter_col_id(&self.workbook, sheet, col_id, table_name.as_deref())?;
        let parsed_rule = parse_filter_column_rule(rule)?;
        let tname_hint = table_name.clone();
        self.history
            .execute(
                Box::new(ApplyColumnFilterCommand::new(
                    sheet,
                    table_name,
                    cid,
                    Some(parsed_rule),
                )),
                &mut self.workbook,
            )
            .map_err(to_py_err)?;
        self.workbook.eval_if_auto();
        self.get_auto_filter_info(py, sheet, tname_hint.as_deref(), None, None)
    }

    #[pyo3(signature = (sheet, col_id, table_name = None))]
    pub fn clear_column_filter(
        &mut self,
        py: Python<'_>,
        sheet: &str,
        col_id: &Bound<'_, PyAny>,
        table_name: Option<String>,
    ) -> PyResult<Option<Py<PyDict>>> {
        let cid = resolve_filter_col_id(&self.workbook, sheet, col_id, table_name.as_deref())?;
        let tname_hint = table_name.clone();
        self.history
            .execute(
                Box::new(ApplyColumnFilterCommand::new(sheet, table_name, cid, None)),
                &mut self.workbook,
            )
            .map_err(to_py_err)?;
        self.workbook.eval_if_auto();
        self.get_auto_filter_info(py, sheet, tname_hint.as_deref(), None, None)
    }

    #[pyo3(signature = (sheet, table_name = None))]
    pub fn clear_auto_filter(
        &mut self,
        py: Python<'_>,
        sheet: &str,
        table_name: Option<String>,
    ) -> PyResult<Option<Py<PyDict>>> {
        let tname_hint = table_name.clone();
        self.history
            .execute(
                Box::new(ClearAutoFilterCommand::new(sheet, table_name)),
                &mut self.workbook,
            )
            .map_err(to_py_err)?;
        self.workbook.eval_if_auto();
        self.get_auto_filter_info(py, sheet, tname_hint.as_deref(), None, None)
    }

    #[pyo3(signature = (sheet, table_name = None))]
    pub fn reapply_auto_filter(
        &mut self,
        py: Python<'_>,
        sheet: &str,
        table_name: Option<String>,
    ) -> PyResult<Option<Py<PyDict>>> {
        let tname_hint = table_name.clone();
        self.history
            .execute(
                Box::new(ReapplyAutoFilterCommand::new(sheet, table_name)),
                &mut self.workbook,
            )
            .map_err(to_py_err)?;
        self.workbook.eval_if_auto();
        self.get_auto_filter_info(py, sheet, tname_hint.as_deref(), None, None)
    }

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (sheet, r0, c0, r1, c1, keys, has_header = true, case_sensitive = false))]
    pub fn sort_range(
        &mut self,
        sheet: &str,
        r0: u32,
        c0: u16,
        r1: u32,
        c1: u16,
        keys: &Bound<'_, PyAny>,
        has_header: bool,
        case_sensitive: bool,
    ) -> PyResult<()> {
        let start = CellCoord::new(r0, c0).map_err(to_py_err)?;
        let end = CellCoord::new(r1, c1).map_err(to_py_err)?;
        let parsed_keys = parse_sort_keys(keys, case_sensitive)?;
        self.history
            .execute(
                Box::new(SortRangeCommand::new(
                    sheet,
                    SortSpec {
                        range: (start, end),
                        keys: parsed_keys,
                        has_header,
                        case_sensitive,
                    },
                )),
                &mut self.workbook,
            )
            .map_err(to_py_err)?;
        self.workbook.eval_if_auto();
        Ok(())
    }

    pub fn intern_dxf(&mut self, style: &Bound<'_, PyAny>) -> PyResult<u32> {
        let parsed = parse_dxf_style_py(style)?;
        Ok(self.workbook.intern_dxf(parsed))
    }

    pub fn get_dxf(&self, py: Python<'_>, id: u32) -> PyResult<Option<Py<PyDict>>> {
        self.workbook
            .get_dxf(id)
            .map(|dxf| dxf_style_to_py_dict(py, dxf))
            .transpose()
    }

    #[pyo3(signature = (sheet, sqref, rule, priority = 0, stop_if_true = false))]
    pub fn add_cf_rule(
        &mut self,
        py: Python<'_>,
        sheet: &str,
        sqref: &Bound<'_, PyAny>,
        rule: &Bound<'_, PyAny>,
        priority: u32,
        stop_if_true: bool,
    ) -> PyResult<Py<PyDict>> {
        let ranges = parse_sqref_py(sqref)?;
        let _ = self.workbook.sheet(sheet).map_err(to_py_err)?;
        let parsed = parse_cf_rule_kind_py(rule)?;
        let final_priority = if priority > 0 {
            priority
        } else {
            parsed.priority.unwrap_or(0)
        };
        let final_stop = if stop_if_true {
            true
        } else {
            parsed.stop_if_true.unwrap_or(false)
        };
        let mut new_rule = ConditionalFormatRule {
            id: 0,
            sqref: ranges,
            priority: final_priority,
            stop_if_true: final_stop,
            kind: parsed.kind,
        };
        grid::validate_cf_rule(&self.workbook, &new_rule).map_err(to_py_err)?;
        if let Some(dxf_style) = parsed.pending_dxf {
            let id = self.workbook.intern_dxf(dxf_style);
            new_rule.kind.set_dxf_id(Some(id));
        }

        let cmd = AddCfRuleCommand::new(sheet, new_rule);
        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)?;
        let added = self
            .workbook
            .sheet(sheet)
            .map_err(to_py_err)?
            .cf_rules()
            .last()
            .ok_or_else(|| PyValueError::new_err("failed to locate newly added CF rule"))?;
        cf_rule_to_py_dict(py, added)
    }

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (sheet, rule_id, sqref = None, rule = None, priority = None, stop_if_true = None))]
    pub fn update_cf_rule(
        &mut self,
        py: Python<'_>,
        sheet: &str,
        rule_id: u32,
        sqref: Option<&Bound<'_, PyAny>>,
        rule: Option<&Bound<'_, PyAny>>,
        priority: Option<u32>,
        stop_if_true: Option<bool>,
    ) -> PyResult<Py<PyDict>> {
        let mut current = self
            .workbook
            .sheet(sheet)
            .map_err(to_py_err)?
            .cf_rule_by_id(rule_id)
            .cloned()
            .ok_or_else(|| to_py_err(GridError::CfRuleNotFound(rule_id)))?;

        if let Some(sr) = sqref {
            current.sqref = parse_sqref_py(sr)?;
        }
        let mut pending_dxf: Option<DxfStyle> = None;
        if let Some(r_obj) = rule {
            let parsed = parse_cf_rule_kind_py(r_obj)?;
            current.kind = parsed.kind;
            pending_dxf = parsed.pending_dxf;
            if priority.is_none() {
                if let Some(p) = parsed.priority {
                    current.priority = p;
                }
            }
            if stop_if_true.is_none() {
                if let Some(s) = parsed.stop_if_true {
                    current.stop_if_true = s;
                }
            }
        }
        if let Some(p) = priority {
            current.priority = p;
        }
        if let Some(s) = stop_if_true {
            current.stop_if_true = s;
        }
        grid::validate_cf_rule(&self.workbook, &current).map_err(to_py_err)?;
        if let Some(dxf_style) = pending_dxf {
            let id = self.workbook.intern_dxf(dxf_style);
            current.kind.set_dxf_id(Some(id));
        }

        self.history
            .execute(
                Box::new(UpdateCfRuleCommand::new(sheet, current)),
                &mut self.workbook,
            )
            .map_err(to_py_err)?;
        let updated = self
            .workbook
            .sheet(sheet)
            .map_err(to_py_err)?
            .cf_rule_by_id(rule_id)
            .ok_or_else(|| to_py_err(GridError::CfRuleNotFound(rule_id)))?;
        cf_rule_to_py_dict(py, updated)
    }

    pub fn delete_cf_rule(&mut self, sheet: &str, rule_id: u32) -> PyResult<()> {
        self.history
            .execute(
                Box::new(DeleteCfRuleCommand::new(sheet, rule_id)),
                &mut self.workbook,
            )
            .map_err(to_py_err)?;
        Ok(())
    }

    pub fn list_cf_rules(&self, py: Python<'_>, sheet: &str) -> PyResult<Vec<Py<PyDict>>> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        ws.cf_rules()
            .iter()
            .map(|r| cf_rule_to_py_dict(py, r))
            .collect()
    }

    pub fn reorder_cf_rules(
        &mut self,
        py: Python<'_>,
        sheet: &str,
        ordered_ids: Vec<u32>,
    ) -> PyResult<Vec<Py<PyDict>>> {
        self.history
            .execute(
                Box::new(ReorderCfRulesCommand::new(sheet, ordered_ids)),
                &mut self.workbook,
            )
            .map_err(to_py_err)?;
        self.list_cf_rules(py, sheet)
    }

    #[pyo3(signature = (sheet, r0 = None, c0 = None, r1 = None, c1 = None))]
    pub fn clear_cf_rules(
        &mut self,
        sheet: &str,
        r0: Option<u32>,
        c0: Option<u16>,
        r1: Option<u32>,
        c1: Option<u16>,
    ) -> PyResult<()> {
        let cmd = match (r0, c0, r1, c1) {
            (None, None, None, None) => ClearCfRulesCommand::all(sheet),
            (Some(sr), Some(sc), Some(er), Some(ec)) => {
                let start = CellCoord::new(sr, sc).map_err(to_py_err)?;
                let end = CellCoord::new(er, ec).map_err(to_py_err)?;
                ClearCfRulesCommand::range(sheet, start, end)
            }
            _ => {
                return Err(PyValueError::new_err(
                    "clear_cf_rules requires either all of (r0, c0, r1, c1) or none",
                ))
            }
        };
        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)?;
        Ok(())
    }

    pub fn evaluate_cf_viewport(
        &self,
        py: Python<'_>,
        sheet: &str,
        vr0: u32,
        vc0: u16,
        vr1: u32,
        vc1: u16,
    ) -> PyResult<Py<PyDict>> {
        let evaluated = self
            .workbook
            .evaluate_cf_viewport(sheet, vr0, vc0, vr1, vc1)
            .map_err(to_py_err)?;
        let out = PyDict::new(py);
        for ((r, c), vis) in evaluated {
            out.set_item((r, c), cf_visual_to_py_dict(py, &vis)?)?;
        }
        Ok(out.unbind())
    }

    pub fn set_validation(
        &mut self,
        py: Python<'_>,
        sheet: &str,
        sqref: &Bound<'_, PyAny>,
        rule: &Bound<'_, PyAny>,
    ) -> PyResult<Py<PyDict>> {
        let ranges = parse_sqref_py(sqref)?;
        let mut parsed = parse_validation_rule_py(ranges, rule)?;
        parsed = grid::normalize_and_validate_rule(parsed).map_err(to_py_err)?;
        let cmd = SetValidationCommand::new(sheet, parsed.clone());
        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)?;
        let anchor = parsed.anchor();
        let stored = self
            .workbook
            .sheet(sheet)
            .map_err(to_py_err)?
            .validation_rule_at(anchor.row, anchor.col)
            .unwrap_or(&parsed);
        parsed = stored.clone();
        validation_rule_to_py_dict(py, &parsed)
    }

    #[pyo3(signature = (sheet, r0 = None, c0 = None, r1 = None, c1 = None))]
    pub fn delete_validation(
        &mut self,
        sheet: &str,
        r0: Option<u32>,
        c0: Option<u16>,
        r1: Option<u32>,
        c1: Option<u16>,
    ) -> PyResult<()> {
        let cmd = match (r0, c0, r1, c1) {
            (None, None, None, None) => DeleteValidationCommand::all(sheet),
            (Some(ar0), Some(ac0), Some(ar1), Some(ac1)) => {
                let tl = CellCoord::new(ar0, ac0).map_err(to_py_err)?;
                let br = CellCoord::new(ar1, ac1).map_err(to_py_err)?;
                DeleteValidationCommand::range(sheet, tl, br)
            }
            _ => {
                return Err(PyValueError::new_err(
                    "delete_validation requires either all 4 bounds or none",
                ))
            }
        };
        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)?;
        Ok(())
    }

    pub fn get_validation_at(
        &self,
        py: Python<'_>,
        sheet: &str,
        row: u32,
        col: u16,
    ) -> PyResult<Option<Py<PyDict>>> {
        let _ = CellCoord::new(row, col).map_err(to_py_err)?;
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        ws.validation_rule_at(row, col)
            .map(|r| validation_rule_to_py_dict(py, r))
            .transpose()
    }

    pub fn list_validations(&self, py: Python<'_>, sheet: &str) -> PyResult<Vec<Py<PyDict>>> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        ws.validation_rules()
            .iter()
            .map(|r| validation_rule_to_py_dict(py, r))
            .collect()
    }

    pub fn get_validation_dropdown_items(
        &self,
        sheet: &str,
        row: u32,
        col: u16,
    ) -> PyResult<Vec<String>> {
        let coord = CellCoord::new(row, col).map_err(to_py_err)?;
        get_validation_dropdown_items(&self.workbook, sheet, coord).map_err(to_py_err)
    }

    pub fn validate_cell_input(
        &self,
        py: Python<'_>,
        sheet: &str,
        row: u32,
        col: u16,
        raw_input: &str,
    ) -> PyResult<Py<PyDict>> {
        let coord = CellCoord::new(row, col).map_err(to_py_err)?;
        let res =
            validate_cell_input(&self.workbook, sheet, coord, raw_input).map_err(to_py_err)?;
        let d = PyDict::new(py);
        d.set_item("valid", res.valid)?;
        d.set_item("alert_style", res.alert_style.as_str())?;
        d.set_item("show_error", res.show_error)?;
        d.set_item("error_title", &res.error_title)?;
        d.set_item("error_message", &res.error_message)?;
        d.set_item("dv_type", res.dv_type.as_str())?;
        Ok(d.unbind())
    }

    pub fn find_invalid_cells(&self, sheet: &str) -> PyResult<Vec<(u32, u16)>> {
        let coords = find_invalid_cells(&self.workbook, sheet).map_err(to_py_err)?;
        Ok(coords.into_iter().map(|c| (c.row, c.col)).collect())
    }

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (sheet, r0, c0, r1, c1, col_offsets, has_header = true))]
    pub fn remove_duplicates(
        &mut self,
        py: Python<'_>,
        sheet: &str,
        r0: u32,
        c0: u16,
        r1: u32,
        c1: u16,
        col_offsets: Vec<u16>,
        has_header: bool,
    ) -> PyResult<Py<PyDict>> {
        let tl = CellCoord::new(r0, c0).map_err(to_py_err)?;
        let br = CellCoord::new(r1, c1).map_err(to_py_err)?;
        let res = remove_duplicates(
            &mut self.workbook,
            &mut self.history,
            sheet,
            tl,
            br,
            col_offsets,
            has_header,
        )
        .map_err(to_py_err)?;
        let d = PyDict::new(py);
        d.set_item("removed_count", res.removed_count)?;
        d.set_item("remaining_count", res.remaining_count)?;
        Ok(d.unbind())
    }

    pub fn flash_fill(
        &mut self,
        py: Python<'_>,
        sheet: &str,
        r0: u32,
        c0: u16,
        r1: u32,
        c1: u16,
    ) -> PyResult<Vec<Py<PyDict>>> {
        let tl = CellCoord::new(r0, c0).map_err(to_py_err)?;
        let br = CellCoord::new(r1, c1).map_err(to_py_err)?;
        let edits =
            flash_fill(&mut self.workbook, &mut self.history, sheet, tl, br).map_err(to_py_err)?;
        let mut out = Vec::with_capacity(edits.len());
        for ed in edits {
            let d = PyDict::new(py);
            d.set_item("row", ed.row)?;
            d.set_item("col", ed.col)?;
            d.set_item("value", ed.value)?;
            out.push(d.unbind());
        }
        Ok(out)
    }

    #[allow(clippy::too_many_arguments)]
    pub fn goal_seek(
        &mut self,
        py: Python<'_>,
        target_sheet: &str,
        target_row: u32,
        target_col: u16,
        target_value: f64,
        changing_sheet: &str,
        changing_row: u32,
        changing_col: u16,
    ) -> PyResult<Py<PyDict>> {
        let t_coord = CellCoord::new(target_row, target_col).map_err(to_py_err)?;
        let c_coord = CellCoord::new(changing_row, changing_col).map_err(to_py_err)?;
        let res = goal_seek(
            &mut self.workbook,
            &mut self.history,
            target_sheet,
            t_coord,
            target_value,
            changing_sheet,
            c_coord,
        )
        .map_err(to_py_err)?;
        let d = PyDict::new(py);
        d.set_item("converged", res.converged)?;
        d.set_item("iterations", res.iterations)?;
        d.set_item("achieved_value", res.achieved_value)?;
        d.set_item("input_value", res.input_value)?;
        Ok(d.unbind())
    }

    pub fn group_rows(&mut self, sheet: &str, r0: u32, r1: u32) -> PyResult<()> {
        let _ = CellCoord::new(r0, 0).map_err(to_py_err)?;
        let _ = CellCoord::new(r1, 0).map_err(to_py_err)?;
        self.history
            .execute(
                Box::new(GroupOutlineCommand::rows(sheet, r0, r1, true)),
                &mut self.workbook,
            )
            .map_err(to_py_err)
    }

    pub fn ungroup_rows(&mut self, sheet: &str, r0: u32, r1: u32) -> PyResult<()> {
        let _ = CellCoord::new(r0, 0).map_err(to_py_err)?;
        let _ = CellCoord::new(r1, 0).map_err(to_py_err)?;
        self.history
            .execute(
                Box::new(GroupOutlineCommand::rows(sheet, r0, r1, false)),
                &mut self.workbook,
            )
            .map_err(to_py_err)
    }

    pub fn group_cols(&mut self, sheet: &str, c0: u16, c1: u16) -> PyResult<()> {
        let _ = CellCoord::new(0, c0).map_err(to_py_err)?;
        let _ = CellCoord::new(0, c1).map_err(to_py_err)?;
        self.history
            .execute(
                Box::new(GroupOutlineCommand::cols(sheet, c0, c1, true)),
                &mut self.workbook,
            )
            .map_err(to_py_err)
    }

    pub fn ungroup_cols(&mut self, sheet: &str, c0: u16, c1: u16) -> PyResult<()> {
        let _ = CellCoord::new(0, c0).map_err(to_py_err)?;
        let _ = CellCoord::new(0, c1).map_err(to_py_err)?;
        self.history
            .execute(
                Box::new(GroupOutlineCommand::cols(sheet, c0, c1, false)),
                &mut self.workbook,
            )
            .map_err(to_py_err)
    }

    pub fn toggle_row_outline_group(
        &mut self,
        sheet: &str,
        summary_row: u32,
        collapsed: bool,
    ) -> PyResult<()> {
        let _ = CellCoord::new(summary_row, 0).map_err(to_py_err)?;
        self.history
            .execute(
                Box::new(ToggleOutlineGroupCommand::row(
                    sheet,
                    summary_row,
                    collapsed,
                )),
                &mut self.workbook,
            )
            .map_err(to_py_err)
    }

    pub fn toggle_col_outline_group(
        &mut self,
        sheet: &str,
        summary_col: u16,
        collapsed: bool,
    ) -> PyResult<()> {
        let _ = CellCoord::new(0, summary_col).map_err(to_py_err)?;
        self.history
            .execute(
                Box::new(ToggleOutlineGroupCommand::col(
                    sheet,
                    summary_col,
                    collapsed,
                )),
                &mut self.workbook,
            )
            .map_err(to_py_err)
    }

    pub fn show_outline_level(&mut self, sheet: &str, axis: &str, level: u8) -> PyResult<()> {
        let norm = axis.trim().to_ascii_lowercase();
        let cmd = match norm.as_str() {
            "row" | "rows" => ShowOutlineLevelCommand::rows(sheet, level),
            "col" | "cols" | "column" | "columns" => ShowOutlineLevelCommand::cols(sheet, level),
            _ => {
                return Err(PyValueError::new_err(format!(
                    "outline axis must be 'row' or 'col', got '{axis}'"
                )))
            }
        };
        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)
    }

    pub fn get_outline_info(&self, py: Python<'_>, sheet: &str) -> PyResult<Py<PyDict>> {
        let info: OutlineInfo = get_outline_info(&self.workbook, sheet).map_err(to_py_err)?;
        let d = PyDict::new(py);
        d.set_item("row_levels", info.row_levels)?;
        d.set_item("col_levels", info.col_levels)?;
        d.set_item("collapsed_rows", info.collapsed_rows)?;
        d.set_item("collapsed_cols", info.collapsed_cols)?;
        d.set_item("max_row_level", info.max_row_level)?;
        d.set_item("max_col_level", info.max_col_level)?;
        d.set_item("summary_below", info.summary_below)?;
        d.set_item("summary_right", info.summary_right)?;
        Ok(d.unbind())
    }

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (sheet, r0, c0, r1, c1, group_by_col_offset, calc, subtotal_col_offsets, replace_existing = true, summary_below = true))]
    pub fn insert_subtotal_groups(
        &mut self,
        py: Python<'_>,
        sheet: &str,
        r0: u32,
        c0: u16,
        r1: u32,
        c1: u16,
        group_by_col_offset: u16,
        calc: &str,
        subtotal_col_offsets: Vec<u16>,
        replace_existing: bool,
        summary_below: bool,
    ) -> PyResult<Py<PyDict>> {
        let tl = CellCoord::new(r0, c0).map_err(to_py_err)?;
        let br = CellCoord::new(r1, c1).map_err(to_py_err)?;
        let parsed_calc = TotalsCalculation::parse_flexible(calc).map_err(to_py_err)?;
        let res = insert_subtotal_groups(
            &mut self.workbook,
            &mut self.history,
            sheet,
            tl,
            br,
            group_by_col_offset,
            parsed_calc,
            &subtotal_col_offsets,
            replace_existing,
            summary_below,
        )
        .map_err(to_py_err)?;
        let d = PyDict::new(py);
        d.set_item("groups_inserted", res.groups_inserted)?;
        d.set_item("total_rows_inserted", res.total_rows_inserted)?;
        d.set_item("new_end_row", res.new_end_row)?;
        Ok(d.unbind())
    }

    // ---- Phase 6 Task 1: Floating Drawings, Media & Comments ----

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (
        sheet,
        preset = "rect",
        text = "",
        x = 0.0,
        y = 0.0,
        width = 120.0,
        height = 60.0,
        placement = None,
        name = None,
        style = None,
        rotation_deg = 0.0,
        hidden = false,
        locked = false,
        anchor = None,
        default_col_px = DEFAULT_COL_WIDTH,
        default_row_px = DEFAULT_ROW_HEIGHT,
    ))]
    pub fn add_shape(
        &mut self,
        py: Python<'_>,
        sheet: &str,
        preset: &str,
        text: &str,
        x: f64,
        y: f64,
        width: f64,
        height: f64,
        placement: Option<&Bound<'_, PyAny>>,
        name: Option<String>,
        style: Option<&Bound<'_, PyAny>>,
        rotation_deg: f64,
        hidden: bool,
        locked: bool,
        anchor: Option<&Bound<'_, PyAny>>,
        default_col_px: f64,
        default_row_px: f64,
    ) -> PyResult<Py<PyDict>> {
        let parsed_preset = ShapePreset::parse_flexible(preset).map_err(to_py_err)?;
        let parsed_placement = match placement {
            Some(v) if !v.is_none() => parse_anchor_placement_py(v)?,
            _ => AnchorPlacement::MoveAndSize,
        };
        let resolved_anchor = match anchor {
            Some(a) if !a.is_none() => parse_anchor_kind_py(a)?,
            _ => {
                let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
                rect_to_anchor(
                    ws,
                    x,
                    y,
                    width,
                    height,
                    parsed_placement,
                    default_col_px,
                    default_row_px,
                )
            }
        };
        let mut shape_style = ShapeStyle::default();
        if let Some(st) = style {
            if !st.is_none() {
                apply_shape_style_dict_py(st, &mut shape_style)?;
            }
        }
        shape_style.validate().map_err(to_py_err)?;
        let obj = DrawingObject {
            source: None,
            id: 0,
            name: name.unwrap_or_default(),
            anchor: resolved_anchor,
            z_order: 0,
            rotation_deg,
            hidden,
            locked,
            kind: DrawingKind::Shape {
                preset: parsed_preset,
                text: text.to_string(),
                style: shape_style,
            },
        };
        let cmd = AddDrawingCommand::new(sheet, obj);
        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)?;
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        let added = ws
            .drawings()
            .last()
            .ok_or_else(|| PyValueError::new_err("failed to locate newly added drawing"))?;
        drawing_to_py_dict(py, ws, added, default_col_px, default_row_px)
    }

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (
        sheet,
        image_bytes,
        extension = None,
        content_type = None,
        x = 0.0,
        y = 0.0,
        width = 120.0,
        height = 120.0,
        placement = None,
        name = None,
        description = "",
        rotation_deg = 0.0,
        hidden = false,
        locked = false,
        anchor = None,
        default_col_px = DEFAULT_COL_WIDTH,
        default_row_px = DEFAULT_ROW_HEIGHT,
        camera_range = None,
    ))]
    pub fn add_picture(
        &mut self,
        py: Python<'_>,
        sheet: &str,
        image_bytes: &[u8],
        extension: Option<String>,
        content_type: Option<String>,
        x: f64,
        y: f64,
        width: f64,
        height: f64,
        placement: Option<&Bound<'_, PyAny>>,
        name: Option<String>,
        description: &str,
        rotation_deg: f64,
        hidden: bool,
        locked: bool,
        anchor: Option<&Bound<'_, PyAny>>,
        default_col_px: f64,
        default_row_px: f64,
        camera_range: Option<String>,
    ) -> PyResult<Py<PyDict>> {
        let parsed_placement = match placement {
            Some(v) if !v.is_none() => parse_anchor_placement_py(v)?,
            _ => AnchorPlacement::MoveAndSize,
        };
        let resolved_anchor = match anchor {
            Some(a) if !a.is_none() => parse_anchor_kind_py(a)?,
            _ => {
                let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
                rect_to_anchor(
                    ws,
                    x,
                    y,
                    width,
                    height,
                    parsed_placement,
                    default_col_px,
                    default_row_px,
                )
            }
        };
        let kind = match camera_range.and_then(|s| {
            let t = s.trim();
            if t.is_empty() {
                None
            } else {
                Some(t.to_string())
            }
        }) {
            Some(formula) => DrawingKind::CameraPicture {
                media_id: 0,
                description: description.to_string(),
                formula,
            },
            None => DrawingKind::Picture {
                media_id: 0,
                description: description.to_string(),
            },
        };
        let obj = DrawingObject {
            source: None,
            id: 0,
            name: name.unwrap_or_default(),
            anchor: resolved_anchor,
            z_order: 0,
            rotation_deg,
            hidden,
            locked,
            kind,
        };
        let cmd = AddDrawingCommand::with_media(
            sheet,
            obj,
            image_bytes.to_vec(),
            content_type,
            extension,
        );
        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)?;
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        let added = ws
            .drawings()
            .last()
            .ok_or_else(|| PyValueError::new_err("failed to locate newly added picture"))?;
        drawing_to_py_dict(py, ws, added, default_col_px, default_row_px)
    }

    /// Copies a shape or picture with everything its file says about it, moved by `dx`, `dy` pixels.
    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (
        sheet,
        drawing_id,
        to_sheet = None,
        dx = 0.0,
        dy = 0.0,
        default_col_px = DEFAULT_COL_WIDTH,
        default_row_px = DEFAULT_ROW_HEIGHT,
    ))]
    pub fn copy_drawing(
        &mut self,
        py: Python<'_>,
        sheet: &str,
        drawing_id: u32,
        to_sheet: Option<&str>,
        dx: f64,
        dy: f64,
        default_col_px: f64,
        default_row_px: f64,
    ) -> PyResult<Py<PyDict>> {
        let target = to_sheet.unwrap_or(sheet);
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        let mut obj = ws
            .drawings()
            .iter()
            .find(|d| d.id == drawing_id)
            .cloned()
            .ok_or_else(|| PyValueError::new_err("drawing not found"))?;
        if !matches!(
            obj.kind,
            DrawingKind::Shape { .. }
                | DrawingKind::Picture { .. }
                | DrawingKind::CameraPicture { .. }
        ) {
            return Err(PyValueError::new_err(
                "only shapes and pictures can be copied",
            ));
        }
        if dx != 0.0 || dy != 0.0 || !target.eq_ignore_ascii_case(sheet) {
            let (x, y, w, h) = resolve_drawing_rect(ws, &obj, default_col_px, default_row_px);
            let to = self.workbook.sheet(target).map_err(to_py_err)?;
            obj.anchor = rect_to_anchor(
                to,
                (x + dx).max(0.0),
                (y + dy).max(0.0),
                w,
                h,
                obj.anchor.placement(),
                default_col_px,
                default_row_px,
            );
        }
        obj.id = 0;
        obj.name = String::new();
        self.history
            .execute(
                Box::new(AddDrawingCommand::new(target, obj)),
                &mut self.workbook,
            )
            .map_err(to_py_err)?;
        let ws = self.workbook.sheet(target).map_err(to_py_err)?;
        let added = ws
            .drawings()
            .last()
            .ok_or_else(|| PyValueError::new_err("failed to locate the copied drawing"))?;
        drawing_to_py_dict(py, ws, added, default_col_px, default_row_px)
    }

    #[pyo3(signature = (sheet, default_col_px = DEFAULT_COL_WIDTH, default_row_px = DEFAULT_ROW_HEIGHT))]
    pub fn list_drawings(
        &self,
        py: Python<'_>,
        sheet: &str,
        default_col_px: f64,
        default_row_px: f64,
    ) -> PyResult<Vec<Py<PyDict>>> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        ws.drawings()
            .iter()
            .map(|d| drawing_to_py_dict(py, ws, d, default_col_px, default_row_px))
            .collect()
    }

    #[pyo3(signature = (sheet, default_col_px = DEFAULT_COL_WIDTH, default_row_px = DEFAULT_ROW_HEIGHT))]
    pub fn get_drawing_rects(
        &self,
        py: Python<'_>,
        sheet: &str,
        default_col_px: f64,
        default_row_px: f64,
    ) -> PyResult<Vec<Py<PyDict>>> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        let mut out = Vec::with_capacity(ws.drawings().len());
        for d in ws.drawings() {
            let (x, y, width, height) = resolve_drawing_rect(ws, d, default_col_px, default_row_px);
            let dict = PyDict::new(py);
            dict.set_item("id", d.id)?;
            dict.set_item("name", &d.name)?;
            dict.set_item(
                "kind",
                match d.kind {
                    DrawingKind::Picture { .. } | DrawingKind::CameraPicture { .. } => "picture",
                    DrawingKind::Shape { .. } => "shape",
                    DrawingKind::ChartRef { .. } => "chart",
                    DrawingKind::FormControl { .. } => "form_control",
                },
            )?;
            if let DrawingKind::CameraPicture { ref formula, .. } = d.kind {
                dict.set_item("camera_range", formula)?;
            }
            if let DrawingKind::ChartRef { chart_id } = d.kind {
                dict.set_item("chart_id", chart_id)?;
            }
            dict.set_item("z_order", d.z_order)?;
            dict.set_item("rotation_deg", d.rotation_deg)?;
            dict.set_item("hidden", d.hidden)?;
            dict.set_item("locked", d.locked)?;
            dict.set_item("x", x)?;
            dict.set_item("y", y)?;
            dict.set_item("width", width)?;
            dict.set_item("height", height)?;
            dict.set_item("rect", (x, y, width, height))?;
            out.push(dict.unbind());
        }
        Ok(out)
    }

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (
        sheet,
        drawing_id,
        x = None,
        y = None,
        width = None,
        height = None,
        placement = None,
        anchor = None,
        name = None,
        rotation_deg = None,
        hidden = None,
        locked = None,
        text = None,
        preset = None,
        style = None,
        description = None,
        default_col_px = DEFAULT_COL_WIDTH,
        default_row_px = DEFAULT_ROW_HEIGHT,
        camera_range = None,
        source_xml = None,
    ))]
    pub fn update_drawing(
        &mut self,
        py: Python<'_>,
        sheet: &str,
        drawing_id: u32,
        x: Option<f64>,
        y: Option<f64>,
        width: Option<f64>,
        height: Option<f64>,
        placement: Option<&Bound<'_, PyAny>>,
        anchor: Option<&Bound<'_, PyAny>>,
        name: Option<String>,
        rotation_deg: Option<f64>,
        hidden: Option<bool>,
        locked: Option<bool>,
        text: Option<String>,
        preset: Option<&str>,
        style: Option<&Bound<'_, PyAny>>,
        description: Option<String>,
        default_col_px: f64,
        default_row_px: f64,
        camera_range: Option<String>,
        source_xml: Option<String>,
    ) -> PyResult<Py<PyDict>> {
        let mut upd = DrawingUpdate {
            source_xml,
            name,
            rotation_deg,
            hidden,
            locked,
            text,
            description,
            camera_range,
            ..Default::default()
        };
        if let Some(p_str) = preset {
            upd.preset = Some(ShapePreset::parse_flexible(p_str).map_err(to_py_err)?);
        }

        if let Some(anc) = anchor.filter(|v| !v.is_none()) {
            upd.anchor = Some(parse_anchor_kind_py(anc)?);
        } else if x.is_some()
            || y.is_some()
            || width.is_some()
            || height.is_some()
            || placement.is_some_and(|v| !v.is_none())
        {
            let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
            let cur = ws
                .drawing_by_id(drawing_id)
                .ok_or_else(|| to_py_err(GridError::DrawingNotFound(drawing_id)))?;
            let (cx, cy, cw, ch) = resolve_drawing_rect(ws, cur, default_col_px, default_row_px);
            let next_placement = match placement {
                Some(v) if !v.is_none() => parse_anchor_placement_py(v)?,
                _ => cur.anchor.placement(),
            };
            upd.anchor = Some(rect_to_anchor(
                ws,
                x.unwrap_or(cx),
                y.unwrap_or(cy),
                width.unwrap_or(cw),
                height.unwrap_or(ch),
                next_placement,
                default_col_px,
                default_row_px,
            ));
        } else if let Some(rot) = rotation_deg {
            // The anchor holds the box as it lies: a quarter turn swaps its sides.
            let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
            let cur = ws
                .drawing_by_id(drawing_id)
                .ok_or_else(|| to_py_err(GridError::DrawingNotFound(drawing_id)))?;
            if ooxml::lies_on_side(rot) != ooxml::lies_on_side(cur.rotation_deg) {
                let (cx, cy, cw, ch) =
                    resolve_drawing_rect(ws, cur, default_col_px, default_row_px);
                upd.anchor = Some(rect_to_anchor(
                    ws,
                    (cx + (cw - ch) / 2.0).max(0.0),
                    (cy + (ch - cw) / 2.0).max(0.0),
                    ch,
                    cw,
                    cur.anchor.placement(),
                    default_col_px,
                    default_row_px,
                ));
            }
        }

        if let Some(st) = style.filter(|v| !v.is_none()) {
            apply_shape_style_patch_dict_py(st, &mut upd)?;
        }

        self.history
            .execute(
                Box::new(UpdateDrawingCommand::patch(sheet, drawing_id, upd)),
                &mut self.workbook,
            )
            .map_err(to_py_err)?;
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        let updated = ws
            .drawing_by_id(drawing_id)
            .ok_or_else(|| to_py_err(GridError::DrawingNotFound(drawing_id)))?;
        drawing_to_py_dict(py, ws, updated, default_col_px, default_row_px)
    }

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (
        sheet,
        control_kind,
        label = "",
        x = 0.0,
        y = 0.0,
        width = 110.0,
        height = 28.0,
        macro_name = None,
        linked_cell = None,
        checked = false,
        value = 0,
        min = 0,
        max = 100,
        step = 1,
        name = None,
        anchor = None,
        default_col_px = DEFAULT_COL_WIDTH,
        default_row_px = DEFAULT_ROW_HEIGHT,
        input_range = None,
    ))]
    pub fn add_form_control(
        &mut self,
        py: Python<'_>,
        sheet: &str,
        control_kind: &str,
        label: &str,
        x: f64,
        y: f64,
        width: f64,
        height: f64,
        macro_name: Option<String>,
        linked_cell: Option<String>,
        checked: bool,
        value: i32,
        min: i32,
        max: i32,
        step: i32,
        name: Option<String>,
        anchor: Option<&Bound<'_, PyAny>>,
        default_col_px: f64,
        default_row_px: f64,
        input_range: Option<String>,
    ) -> PyResult<Py<PyDict>> {
        let kind = FormControlKind::parse_flexible(control_kind).map_err(to_py_err)?;
        let resolved_anchor = match anchor {
            Some(a) if !a.is_none() => parse_anchor_kind_py(a)?,
            _ => {
                let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
                rect_to_anchor(
                    ws,
                    x,
                    y,
                    width,
                    height,
                    AnchorPlacement::MoveAndSize,
                    default_col_px,
                    default_row_px,
                )
            }
        };
        let resolved_label = if label.is_empty()
            && !matches!(
                kind,
                FormControlKind::SpinButton | FormControlKind::ListBox | FormControlKind::ComboBox
            ) {
            kind.default_label().to_string()
        } else {
            label.to_string()
        };
        let clean_macro = macro_name.and_then(|s| {
            let t = s.trim().to_string();
            (!t.is_empty()).then_some(t)
        });
        let clean_link = linked_cell.and_then(|s| {
            let t = s.trim().to_string();
            (!t.is_empty()).then_some(t)
        });
        let clean_input_range = input_range.and_then(|s| {
            let t = s.trim().to_string();
            (!t.is_empty()).then_some(t)
        });
        let obj = DrawingObject {
            source: None,
            id: 0,
            name: name.unwrap_or_default(),
            anchor: resolved_anchor,
            z_order: 0,
            rotation_deg: 0.0,
            hidden: false,
            locked: false,
            kind: DrawingKind::FormControl {
                control_kind: kind,
                label: resolved_label,
                macro_name: clean_macro,
                linked_cell: clean_link,
                checked,
                value: if matches!(kind, FormControlKind::ListBox | FormControlKind::ComboBox) {
                    value.max(0)
                } else {
                    value.clamp(min.min(max), max)
                },
                min: min.min(max),
                max: if matches!(kind, FormControlKind::ListBox | FormControlKind::ComboBox) {
                    max.max(value.max(0))
                } else {
                    max
                },
                step: step.max(1),
                input_range: clean_input_range,
            },
        };
        self.history
            .execute(
                Box::new(AddDrawingCommand::new(sheet, obj)),
                &mut self.workbook,
            )
            .map_err(to_py_err)?;
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        let added = ws
            .drawings()
            .last()
            .ok_or_else(|| PyValueError::new_err("failed to locate added form control"))?;
        drawing_to_py_dict(py, ws, added, default_col_px, default_row_px)
    }

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (
        sheet,
        drawing_id,
        label = None,
        macro_name = None,
        linked_cell = None,
        checked = None,
        value = None,
        min = None,
        max = None,
        step = None,
        default_col_px = DEFAULT_COL_WIDTH,
        default_row_px = DEFAULT_ROW_HEIGHT,
        input_range = None,
    ))]
    pub fn update_form_control(
        &mut self,
        py: Python<'_>,
        sheet: &str,
        drawing_id: u32,
        label: Option<String>,
        macro_name: Option<String>,
        linked_cell: Option<String>,
        checked: Option<bool>,
        value: Option<i32>,
        min: Option<i32>,
        max: Option<i32>,
        step: Option<i32>,
        default_col_px: f64,
        default_row_px: f64,
        input_range: Option<String>,
    ) -> PyResult<Py<PyDict>> {
        let mut upd = DrawingUpdate {
            text: label,
            checked,
            value,
            min,
            max,
            step,
            ..Default::default()
        };
        if let Some(m) = macro_name {
            let trimmed = m.trim().to_string();
            upd.macro_name = Some((!trimmed.is_empty()).then_some(trimmed));
        }
        if let Some(lc) = linked_cell {
            let trimmed = lc.trim().to_string();
            upd.linked_cell = Some((!trimmed.is_empty()).then_some(trimmed));
        }
        if let Some(ir) = input_range {
            let trimmed = ir.trim().to_string();
            upd.input_range = Some((!trimmed.is_empty()).then_some(trimmed));
        }
        self.history
            .execute(
                Box::new(UpdateDrawingCommand::patch(sheet, drawing_id, upd)),
                &mut self.workbook,
            )
            .map_err(to_py_err)?;
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        let updated = ws
            .drawing_by_id(drawing_id)
            .ok_or_else(|| to_py_err(GridError::DrawingNotFound(drawing_id)))?;
        drawing_to_py_dict(py, ws, updated, default_col_px, default_row_px)
    }

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (sheet, drawing_id, delta = 1, default_col_px = DEFAULT_COL_WIDTH, default_row_px = DEFAULT_ROW_HEIGHT, selected_index = None))]
    pub fn activate_form_control(
        &mut self,
        py: Python<'_>,
        sheet: &str,
        drawing_id: u32,
        delta: i32,
        default_col_px: f64,
        default_row_px: f64,
        selected_index: Option<i32>,
    ) -> PyResult<Py<PyDict>> {
        self.history
            .execute(
                Box::new(
                    ActivateFormControlCommand::new(sheet, drawing_id, delta)
                        .with_selected_index(selected_index),
                ),
                &mut self.workbook,
            )
            .map_err(to_py_err)?;
        self.workbook.eval_if_auto();
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        let updated = ws
            .drawing_by_id(drawing_id)
            .ok_or_else(|| to_py_err(GridError::DrawingNotFound(drawing_id)))?;
        drawing_to_py_dict(py, ws, updated, default_col_px, default_row_px)
    }

    #[pyo3(signature = (sheet, drawing_id, action, default_col_px = DEFAULT_COL_WIDTH, default_row_px = DEFAULT_ROW_HEIGHT))]
    pub fn reorder_drawing(
        &mut self,
        py: Python<'_>,
        sheet: &str,
        drawing_id: u32,
        action: &str,
        default_col_px: f64,
        default_row_px: f64,
    ) -> PyResult<Vec<Py<PyDict>>> {
        let op = DrawingReorderOp::parse_flexible(action).map_err(to_py_err)?;
        self.history
            .execute(
                Box::new(ReorderDrawingCommand::new(sheet, drawing_id, op)),
                &mut self.workbook,
            )
            .map_err(to_py_err)?;
        self.list_drawings(py, sheet, default_col_px, default_row_px)
    }

    pub fn delete_drawing(&mut self, sheet: &str, drawing_id: u32) -> PyResult<()> {
        self.history
            .execute(
                Box::new(DeleteDrawingCommand::new(sheet, drawing_id)),
                &mut self.workbook,
            )
            .map_err(to_py_err)
    }

    pub fn get_media_bytes(&self, py: Python<'_>, media_id: u32) -> Option<Py<PyBytes>> {
        self.workbook
            .get_media(media_id)
            .map(|m| PyBytes::new(py, &m.bytes).unbind())
    }

    pub fn get_media_info(&self, py: Python<'_>, media_id: u32) -> PyResult<Option<Py<PyDict>>> {
        let Some(asset) = self.workbook.get_media(media_id) else {
            return Ok(None);
        };
        let d = PyDict::new(py);
        d.set_item("id", asset.id)?;
        d.set_item("content_type", &asset.content_type)?;
        d.set_item("extension", &asset.extension)?;
        d.set_item("byte_len", asset.bytes.len())?;
        Ok(Some(d.unbind()))
    }

    #[pyo3(signature = (sheet, row, col, text, author = None))]
    pub fn set_comment(
        &mut self,
        py: Python<'_>,
        sheet: &str,
        row: u32,
        col: u16,
        text: &str,
        author: Option<String>,
    ) -> PyResult<Py<PyDict>> {
        let coord = CellCoord::new(row, col).map_err(to_py_err)?;
        let cmt = CellComment {
            text: text.to_string(),
            author,
        };
        self.history
            .execute(
                Box::new(SetCommentCommand::new(sheet, coord, cmt.clone())),
                &mut self.workbook,
            )
            .map_err(to_py_err)?;
        comment_to_py_dict(py, coord, &cmt)
    }

    pub fn delete_comment(&mut self, sheet: &str, row: u32, col: u16) -> PyResult<()> {
        let coord = CellCoord::new(row, col).map_err(to_py_err)?;
        self.history
            .execute(
                Box::new(DeleteCommentCommand::new(sheet, coord)),
                &mut self.workbook,
            )
            .map_err(to_py_err)
    }

    pub fn list_comments(&self, py: Python<'_>, sheet: &str) -> PyResult<Vec<Py<PyDict>>> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        let mut entries: Vec<(CellCoord, &CellComment)> =
            ws.comments().iter().map(|(&c, v)| (c, v)).collect();
        entries.sort_by_key(|&(c, _)| (c.row, c.col));
        entries
            .into_iter()
            .map(|(c, v)| comment_to_py_dict(py, c, v))
            .collect()
    }

    // =========================================================================
    // Phase 6 Task 2: Interactive Chart Engine
    // =========================================================================

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (
        sheet,
        chart_type = None,
        series = None,
        x = 48.0,
        y = 48.0,
        width = 480.0,
        height = 300.0,
        placement = None,
        anchor = None,
        drawing_name = None,
        hidden = false,
        locked = false,
        rotation_deg = 0.0,
        title = None,
        title_formula = None,
        show_legend = true,
        legend_pos = None,
        plot_visible_only = true,
        display_blanks_as = None,
        row_col = None,
        source_range = None,
        pivot_source = None,
        style_id = None,
        hole_size_pct = 50,
        gap_width_pct = None,
        overlap_pct = None,
        vary_colors = None,
        of_pie_split_type = None,
        of_pie_split_pos = None,
        of_pie_second_size_pct = None,
        of_pie_custom_split_pts = None,
        show_data_table = false,
        data_table_show_keys = true,
        data_table_show_horz_border = true,
        data_table_show_vert_border = true,
        data_table_show_outline = true,
        drop_lines = false,
        gap_depth_pct = None,
        show_dlbls_over_max = None,
        plot_area_layout = None,
        legend_layout = None,
        bubble_scale_pct = None,
        bubble_size_represents = None,
        show_neg_bubbles = None,
        bar_shape = None,
        up_down_bars = false,
        up_down_bars_gap_width = None,
        up_bars_fill_rgb = None,
        down_bars_fill_rgb = None,
        x_axis = None,
        y_axis = None,
        secondary_x_axis = None,
        secondary_y_axis = None,
        default_col_px = DEFAULT_COL_WIDTH,
        default_row_px = DEFAULT_ROW_HEIGHT,
    ))]
    pub fn create_chart(
        &mut self,
        py: Python<'_>,
        sheet: &str,
        chart_type: Option<&Bound<'_, PyAny>>,
        series: Option<&Bound<'_, PyAny>>,
        x: f64,
        y: f64,
        width: f64,
        height: f64,
        placement: Option<&Bound<'_, PyAny>>,
        anchor: Option<&Bound<'_, PyAny>>,
        drawing_name: Option<String>,
        hidden: bool,
        locked: bool,
        rotation_deg: f64,
        title: Option<String>,
        title_formula: Option<String>,
        show_legend: bool,
        legend_pos: Option<&Bound<'_, PyAny>>,
        plot_visible_only: bool,
        display_blanks_as: Option<&Bound<'_, PyAny>>,
        row_col: Option<&Bound<'_, PyAny>>,
        source_range: Option<String>,
        pivot_source: Option<&Bound<'_, PyAny>>,
        style_id: Option<u32>,
        hole_size_pct: u8,
        gap_width_pct: Option<u16>,
        overlap_pct: Option<i16>,
        vary_colors: Option<bool>,
        of_pie_split_type: Option<String>,
        of_pie_split_pos: Option<f64>,
        of_pie_second_size_pct: Option<u16>,
        of_pie_custom_split_pts: Option<Vec<u32>>,
        show_data_table: bool,
        data_table_show_keys: bool,
        data_table_show_horz_border: bool,
        data_table_show_vert_border: bool,
        data_table_show_outline: bool,
        drop_lines: bool,
        gap_depth_pct: Option<u16>,
        show_dlbls_over_max: Option<bool>,
        plot_area_layout: Option<&Bound<'_, PyAny>>,
        legend_layout: Option<&Bound<'_, PyAny>>,
        bubble_scale_pct: Option<u16>,
        bubble_size_represents: Option<String>,
        show_neg_bubbles: Option<bool>,
        bar_shape: Option<String>,
        up_down_bars: bool,
        up_down_bars_gap_width: Option<u16>,
        up_bars_fill_rgb: Option<&Bound<'_, PyAny>>,
        down_bars_fill_rgb: Option<&Bound<'_, PyAny>>,
        x_axis: Option<&Bound<'_, PyAny>>,
        y_axis: Option<&Bound<'_, PyAny>>,
        secondary_x_axis: Option<&Bound<'_, PyAny>>,
        secondary_y_axis: Option<&Bound<'_, PyAny>>,
        default_col_px: f64,
        default_row_px: f64,
    ) -> PyResult<Py<PyDict>> {
        let ct = match chart_type {
            Some(v) if !v.is_none() => parse_chart_type_py(v)?,
            _ => ChartType::ColumnClustered,
        };
        let mut spec = ChartSpec::new(sheet, ct);
        spec.title = title;
        spec.title_formula = title_formula;
        spec.show_legend = show_legend;
        if let Some(v) = legend_pos.filter(|v| !v.is_none()) {
            spec.legend_pos = parse_chart_legend_pos_py(v)?;
        }
        spec.plot_visible_only = plot_visible_only;
        if let Some(v) = display_blanks_as.filter(|v| !v.is_none()) {
            spec.display_blanks_as = parse_chart_display_blanks_py(v)?;
        }
        if let Some(v) = row_col.filter(|v| !v.is_none()) {
            spec.row_col = parse_chart_row_col_py(v)?;
        }
        spec.source_range = source_range;
        if let Some(ps) = pivot_source.filter(|v| !v.is_none()) {
            spec.pivot_source = Some(parse_pivot_chart_source_py(&self.workbook, ps)?);
        }
        spec.style_id = style_id;
        spec.hole_size_pct = hole_size_pct;
        spec.gap_width_pct = gap_width_pct;
        spec.overlap_pct = overlap_pct;
        spec.vary_colors = vary_colors;
        spec.of_pie_split_type = of_pie_split_type;
        spec.of_pie_split_pos = of_pie_split_pos;
        spec.of_pie_second_size_pct = of_pie_second_size_pct;
        if let Some(pts) = of_pie_custom_split_pts {
            spec.of_pie_custom_split_pts = pts;
        }
        spec.show_data_table = show_data_table;
        spec.data_table_show_keys = data_table_show_keys;
        spec.data_table_show_horz_border = data_table_show_horz_border;
        spec.data_table_show_vert_border = data_table_show_vert_border;
        spec.data_table_show_outline = data_table_show_outline;
        spec.drop_lines = drop_lines;
        spec.gap_depth_pct = gap_depth_pct;
        spec.show_dlbls_over_max = show_dlbls_over_max;
        if let Some(pl) = plot_area_layout.filter(|v| !v.is_none()) {
            spec.plot_area_layout = Some(parse_chart_manual_layout_py(pl)?);
        }
        if let Some(ll) = legend_layout.filter(|v| !v.is_none()) {
            spec.legend_layout = Some(parse_chart_manual_layout_py(ll)?);
        }
        spec.bubble_scale_pct = bubble_scale_pct;
        spec.bubble_size_represents = bubble_size_represents.map(|s| {
            crate::grid::chart::normalize_bubble_size_represents(&s)
                .map(str::to_string)
                .unwrap_or(s)
        });
        spec.show_neg_bubbles = show_neg_bubbles;
        spec.bar_shape = bar_shape.map(|s| {
            crate::grid::chart::normalize_bar_shape(&s)
                .map(str::to_string)
                .unwrap_or(s)
        });
        spec.up_down_bars = up_down_bars;
        spec.up_down_bars_gap_width = up_down_bars_gap_width;
        if up_bars_fill_rgb.is_some() {
            spec.up_bars_fill_rgb = parse_rgb_py_opt(up_bars_fill_rgb)?;
        }
        if down_bars_fill_rgb.is_some() {
            spec.down_bars_fill_rgb = parse_rgb_py_opt(down_bars_fill_rgb)?;
        }
        if let Some(ser_any) = series.filter(|v| !v.is_none()) {
            spec.series = parse_chart_series_list_py(ser_any)?;
        }
        if let Some(ax) = x_axis.filter(|v| !v.is_none()) {
            spec.x_axis = parse_chart_axis_py(ax, spec.x_axis)?;
        }
        if let Some(ay) = y_axis.filter(|v| !v.is_none()) {
            spec.y_axis = parse_chart_axis_py(ay, spec.y_axis)?;
        }
        if let Some(sax) = secondary_x_axis.filter(|v| !v.is_none()) {
            let def = ChartAxisSpec {
                axis_group: ChartAxisGroup::Secondary,
                ..ChartAxisSpec::default()
            };
            spec.secondary_x_axis = Some(parse_chart_axis_py(sax, def)?);
        }
        if let Some(say) = secondary_y_axis.filter(|v| !v.is_none()) {
            let def = ChartAxisSpec::default_value(ChartAxisGroup::Secondary);
            spec.secondary_y_axis = Some(parse_chart_axis_py(say, def)?);
        }

        let parsed_placement = match placement {
            Some(v) if !v.is_none() => parse_anchor_placement_py(v)?,
            _ => AnchorPlacement::MoveAndSize,
        };
        let resolved_anchor = match anchor {
            Some(a) if !a.is_none() => parse_anchor_kind_py(a)?,
            _ => {
                let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
                rect_to_anchor(
                    ws,
                    x,
                    y,
                    width,
                    height,
                    parsed_placement,
                    default_col_px,
                    default_row_px,
                )
            }
        };

        let mut cmd = CreateChartCommand::new(sheet, spec, resolved_anchor).with_flags(
            hidden,
            locked,
            rotation_deg,
        );
        if let Some(dname) = drawing_name {
            cmd = cmd.with_drawing_name(dname);
        }
        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)?;
        let created = self
            .workbook
            .charts()
            .last()
            .ok_or_else(|| PyValueError::new_err("failed to locate newly created chart"))?;
        chart_spec_to_py_dict(py, &self.workbook, created, default_col_px, default_row_px)
    }

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (
        sheet,
        r0,
        c0,
        r1,
        c1,
        chart_type = None,
        row_col = None,
        title = None,
        has_headers = None,
        x = None,
        y = None,
        width = 480.0,
        height = 300.0,
        placement = None,
        anchor = None,
        drawing_name = None,
        hidden = false,
        locked = false,
        rotation_deg = 0.0,
        default_col_px = DEFAULT_COL_WIDTH,
        default_row_px = DEFAULT_ROW_HEIGHT,
    ))]
    pub fn create_chart_from_selection(
        &mut self,
        py: Python<'_>,
        sheet: &str,
        r0: u32,
        c0: u16,
        r1: u32,
        c1: u16,
        chart_type: Option<&Bound<'_, PyAny>>,
        row_col: Option<&Bound<'_, PyAny>>,
        title: Option<String>,
        has_headers: Option<bool>,
        x: Option<f64>,
        y: Option<f64>,
        width: f64,
        height: f64,
        placement: Option<&Bound<'_, PyAny>>,
        anchor: Option<&Bound<'_, PyAny>>,
        drawing_name: Option<String>,
        hidden: bool,
        locked: bool,
        rotation_deg: f64,
        default_col_px: f64,
        default_row_px: f64,
    ) -> PyResult<Py<PyDict>> {
        let (nr0, nr1) = (r0.min(r1), r0.max(r1));
        let (nc0, nc1) = (c0.min(c1), c0.max(c1));
        let tl = CellCoord::new(nr0, nc0).map_err(to_py_err)?;
        let br = CellCoord::new(nr1, nc1).map_err(to_py_err)?;
        let parsed_ct = match chart_type {
            Some(v) if !v.is_none() => parse_chart_type_py(v)?,
            _ => ChartType::ColumnClustered,
        };
        let parsed_rc = match row_col {
            Some(v) if !v.is_none() => Some(parse_chart_row_col_py(v)?),
            _ => None,
        };
        let spec = create_chart_from_selection(
            &self.workbook,
            sheet,
            tl,
            br,
            parsed_ct,
            parsed_rc,
            title,
            has_headers,
        )
        .map_err(to_py_err)?;

        let parsed_placement = match placement {
            Some(v) if !v.is_none() => parse_anchor_placement_py(v)?,
            _ => AnchorPlacement::MoveAndSize,
        };
        let resolved_anchor = match anchor {
            Some(a) if !a.is_none() => parse_anchor_kind_py(a)?,
            _ => {
                let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
                let default_x = x.unwrap_or_else(|| {
                    grid::drawing::col_x_px(ws, nc1.saturating_add(1), default_col_px) + 16.0
                });
                let default_y =
                    y.unwrap_or_else(|| grid::drawing::row_y_px(ws, nr0, default_row_px));
                rect_to_anchor(
                    ws,
                    default_x,
                    default_y,
                    width,
                    height,
                    parsed_placement,
                    default_col_px,
                    default_row_px,
                )
            }
        };

        let mut cmd = CreateChartCommand::new(sheet, spec, resolved_anchor).with_flags(
            hidden,
            locked,
            rotation_deg,
        );
        if let Some(dname) = drawing_name {
            cmd = cmd.with_drawing_name(dname);
        }
        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)?;
        let created = self
            .workbook
            .charts()
            .last()
            .ok_or_else(|| PyValueError::new_err("failed to locate newly created chart"))?;
        chart_spec_to_py_dict(py, &self.workbook, created, default_col_px, default_row_px)
    }

    #[pyo3(signature = (chart_id, default_col_px = DEFAULT_COL_WIDTH, default_row_px = DEFAULT_ROW_HEIGHT))]
    pub fn get_chart(
        &self,
        py: Python<'_>,
        chart_id: u32,
        default_col_px: f64,
        default_row_px: f64,
    ) -> PyResult<Py<PyDict>> {
        let ch = self
            .workbook
            .get_chart(chart_id)
            .ok_or_else(|| to_py_err(GridError::ChartNotFound(chart_id)))?;
        chart_spec_to_py_dict(py, &self.workbook, ch, default_col_px, default_row_px)
    }

    #[pyo3(signature = (sheet = None, default_col_px = DEFAULT_COL_WIDTH, default_row_px = DEFAULT_ROW_HEIGHT))]
    pub fn list_charts(
        &self,
        py: Python<'_>,
        sheet: Option<&str>,
        default_col_px: f64,
        default_row_px: f64,
    ) -> PyResult<Vec<Py<PyDict>>> {
        let filter_sheet = match sheet {
            Some(s) => Some(
                self.workbook
                    .sheet(s)
                    .map_err(to_py_err)?
                    .name()
                    .to_string(),
            ),
            None => None,
        };
        let mut out = Vec::new();
        for ch in self.workbook.charts() {
            if let Some(ref target) = filter_sheet {
                if !ch.sheet.eq_ignore_ascii_case(target) {
                    continue;
                }
            }
            out.push(chart_spec_to_py_dict(
                py,
                &self.workbook,
                ch,
                default_col_px,
                default_row_px,
            )?);
        }
        Ok(out)
    }

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (
        chart_id,
        chart_type = None,
        title = None,
        clear_title = false,
        title_formula = None,
        clear_title_formula = false,
        show_legend = None,
        legend_pos = None,
        plot_visible_only = None,
        display_blanks_as = None,
        row_col = None,
        source_range = None,
        clear_source_range = false,
        pivot_source = None,
        clear_pivot_source = false,
        style_id = None,
        clear_style_id = false,
        hole_size_pct = None,
        gap_width_pct = None,
        overlap_pct = None,
        vary_colors = None,
        show_data_table = None,
        data_table_show_keys = None,
        data_table_show_horz_border = None,
        data_table_show_vert_border = None,
        data_table_show_outline = None,
        drop_lines = None,
        gap_depth_pct = None,
        show_dlbls_over_max = None,
        plot_area_layout = None,
        legend_layout = None,
        bubble_scale_pct = None,
        bubble_size_represents = None,
        show_neg_bubbles = None,
        bar_shape = None,
        up_down_bars = None,
        up_down_bars_gap_width = None,
        up_bars_fill_rgb = None,
        down_bars_fill_rgb = None,
        of_pie_custom_split_pts = None,
        series = None,
        x_axis = None,
        y_axis = None,
        secondary_x_axis = None,
        clear_secondary_x_axis = false,
        secondary_y_axis = None,
        clear_secondary_y_axis = false,
        x = None,
        y = None,
        width = None,
        height = None,
        placement = None,
        anchor = None,
        drawing_name = None,
        hidden = None,
        locked = None,
        rotation_deg = None,
        default_col_px = DEFAULT_COL_WIDTH,
        default_row_px = DEFAULT_ROW_HEIGHT,
    ))]
    pub fn update_chart(
        &mut self,
        py: Python<'_>,
        chart_id: u32,
        chart_type: Option<&Bound<'_, PyAny>>,
        title: Option<String>,
        clear_title: bool,
        title_formula: Option<String>,
        clear_title_formula: bool,
        show_legend: Option<bool>,
        legend_pos: Option<&Bound<'_, PyAny>>,
        plot_visible_only: Option<bool>,
        display_blanks_as: Option<&Bound<'_, PyAny>>,
        row_col: Option<&Bound<'_, PyAny>>,
        source_range: Option<String>,
        clear_source_range: bool,
        pivot_source: Option<&Bound<'_, PyAny>>,
        clear_pivot_source: bool,
        style_id: Option<u32>,
        clear_style_id: bool,
        hole_size_pct: Option<u8>,
        gap_width_pct: Option<u16>,
        overlap_pct: Option<i16>,
        vary_colors: Option<bool>,
        show_data_table: Option<bool>,
        data_table_show_keys: Option<bool>,
        data_table_show_horz_border: Option<bool>,
        data_table_show_vert_border: Option<bool>,
        data_table_show_outline: Option<bool>,
        drop_lines: Option<bool>,
        gap_depth_pct: Option<u16>,
        show_dlbls_over_max: Option<bool>,
        plot_area_layout: Option<&Bound<'_, PyAny>>,
        legend_layout: Option<&Bound<'_, PyAny>>,
        bubble_scale_pct: Option<u16>,
        bubble_size_represents: Option<String>,
        show_neg_bubbles: Option<bool>,
        bar_shape: Option<String>,
        up_down_bars: Option<bool>,
        up_down_bars_gap_width: Option<u16>,
        up_bars_fill_rgb: Option<&Bound<'_, PyAny>>,
        down_bars_fill_rgb: Option<&Bound<'_, PyAny>>,
        of_pie_custom_split_pts: Option<Vec<u32>>,
        series: Option<&Bound<'_, PyAny>>,
        x_axis: Option<&Bound<'_, PyAny>>,
        y_axis: Option<&Bound<'_, PyAny>>,
        secondary_x_axis: Option<&Bound<'_, PyAny>>,
        clear_secondary_x_axis: bool,
        secondary_y_axis: Option<&Bound<'_, PyAny>>,
        clear_secondary_y_axis: bool,
        x: Option<f64>,
        y: Option<f64>,
        width: Option<f64>,
        height: Option<f64>,
        placement: Option<&Bound<'_, PyAny>>,
        anchor: Option<&Bound<'_, PyAny>>,
        drawing_name: Option<String>,
        hidden: Option<bool>,
        locked: Option<bool>,
        rotation_deg: Option<f64>,
        default_col_px: f64,
        default_row_px: f64,
    ) -> PyResult<Py<PyDict>> {
        let prev = self
            .workbook
            .get_chart(chart_id)
            .cloned()
            .ok_or_else(|| to_py_err(GridError::ChartNotFound(chart_id)))?;
        let upd = build_chart_update_py(
            &self.workbook,
            &prev,
            chart_type,
            title,
            clear_title,
            title_formula,
            clear_title_formula,
            show_legend,
            legend_pos,
            plot_visible_only,
            display_blanks_as,
            row_col,
            source_range,
            clear_source_range,
            pivot_source,
            clear_pivot_source,
            style_id,
            clear_style_id,
            hole_size_pct,
            gap_width_pct,
            overlap_pct,
            vary_colors,
            show_data_table,
            data_table_show_keys,
            data_table_show_horz_border,
            data_table_show_vert_border,
            data_table_show_outline,
            drop_lines,
            gap_depth_pct,
            show_dlbls_over_max,
            plot_area_layout,
            legend_layout,
            bubble_scale_pct,
            bubble_size_represents,
            show_neg_bubbles,
            bar_shape,
            up_down_bars,
            up_down_bars_gap_width,
            up_bars_fill_rgb,
            down_bars_fill_rgb,
            of_pie_custom_split_pts,
            series,
            x_axis,
            y_axis,
            secondary_x_axis,
            clear_secondary_x_axis,
            secondary_y_axis,
            clear_secondary_y_axis,
        )?;

        let has_drawing_upd = x.is_some()
            || y.is_some()
            || width.is_some()
            || height.is_some()
            || placement.is_some_and(|v| !v.is_none())
            || anchor.is_some_and(|v| !v.is_none())
            || drawing_name.is_some()
            || hidden.is_some()
            || locked.is_some()
            || rotation_deg.is_some();

        let mut cmd = UpdateChartCommand::patch(chart_id, upd);
        if has_drawing_upd {
            let mut d_upd = DrawingUpdate {
                name: drawing_name,
                rotation_deg,
                hidden,
                locked,
                ..Default::default()
            };
            if let Some(anc) = anchor.filter(|v| !v.is_none()) {
                d_upd.anchor = Some(parse_anchor_kind_py(anc)?);
            } else if x.is_some()
                || y.is_some()
                || width.is_some()
                || height.is_some()
                || placement.is_some_and(|v| !v.is_none())
            {
                if let Some((ws, cur)) = find_chart_drawing(&self.workbook, &prev.sheet, prev.id) {
                    let (cx, cy, cw, ch) =
                        resolve_drawing_rect(ws, cur, default_col_px, default_row_px);
                    let next_placement = match placement {
                        Some(v) if !v.is_none() => parse_anchor_placement_py(v)?,
                        _ => cur.anchor.placement(),
                    };
                    d_upd.anchor = Some(rect_to_anchor(
                        ws,
                        x.unwrap_or(cx),
                        y.unwrap_or(cy),
                        width.unwrap_or(cw),
                        height.unwrap_or(ch),
                        next_placement,
                        default_col_px,
                        default_row_px,
                    ));
                }
            }
            cmd = cmd.with_drawing_update(d_upd);
        }

        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)?;
        let updated = self
            .workbook
            .get_chart(chart_id)
            .ok_or_else(|| to_py_err(GridError::ChartNotFound(chart_id)))?;
        chart_spec_to_py_dict(py, &self.workbook, updated, default_col_px, default_row_px)
    }

    pub fn delete_chart(&mut self, chart_id: u32) -> PyResult<()> {
        self.history
            .execute(
                Box::new(DeleteChartCommand::new(chart_id)),
                &mut self.workbook,
            )
            .map_err(to_py_err)
    }

    #[pyo3(signature = (chart_id, default_col_px = DEFAULT_COL_WIDTH, default_row_px = DEFAULT_ROW_HEIGHT))]
    pub fn evaluate_chart_snapshot(
        &self,
        py: Python<'_>,
        chart_id: u32,
        default_col_px: f64,
        default_row_px: f64,
    ) -> PyResult<Py<PyDict>> {
        let snap = evaluate_chart_snapshot(&self.workbook, chart_id).map_err(to_py_err)?;
        chart_snapshot_to_py_dict(py, &self.workbook, &snap, default_col_px, default_row_px)
    }

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (
        sheet,
        r0,
        c0,
        r1,
        c1,
        chart_type = None,
        row_col = None,
        title = None,
        has_headers = None,
        default_col_px = DEFAULT_COL_WIDTH,
        default_row_px = DEFAULT_ROW_HEIGHT,
    ))]
    pub fn preview_chart_from_selection(
        &self,
        py: Python<'_>,
        sheet: &str,
        r0: u32,
        c0: u16,
        r1: u32,
        c1: u16,
        chart_type: Option<&Bound<'_, PyAny>>,
        row_col: Option<&Bound<'_, PyAny>>,
        title: Option<String>,
        has_headers: Option<bool>,
        default_col_px: f64,
        default_row_px: f64,
    ) -> PyResult<Py<PyDict>> {
        let (nr0, nr1) = (r0.min(r1), r0.max(r1));
        let (nc0, nc1) = (c0.min(c1), c0.max(c1));
        let tl = CellCoord::new(nr0, nc0).map_err(to_py_err)?;
        let br = CellCoord::new(nr1, nc1).map_err(to_py_err)?;
        let parsed_ct = match chart_type {
            Some(v) if !v.is_none() => parse_chart_type_py(v)?,
            _ => ChartType::ColumnClustered,
        };
        let parsed_rc = match row_col {
            Some(v) if !v.is_none() => Some(parse_chart_row_col_py(v)?),
            _ => None,
        };
        let spec = create_chart_from_selection(
            &self.workbook,
            sheet,
            tl,
            br,
            parsed_ct,
            parsed_rc,
            title,
            has_headers,
        )
        .map_err(to_py_err)?;
        chart_spec_to_py_dict(py, &self.workbook, &spec, default_col_px, default_row_px)
    }

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (
        sheet,
        chart_id = None,
        chart_type = None,
        title = None,
        clear_title = false,
        title_formula = None,
        clear_title_formula = false,
        show_legend = None,
        legend_pos = None,
        plot_visible_only = None,
        display_blanks_as = None,
        row_col = None,
        source_range = None,
        clear_source_range = false,
        pivot_source = None,
        clear_pivot_source = false,
        style_id = None,
        clear_style_id = false,
        hole_size_pct = None,
        gap_width_pct = None,
        overlap_pct = None,
        vary_colors = None,
        show_data_table = None,
        data_table_show_keys = None,
        data_table_show_horz_border = None,
        data_table_show_vert_border = None,
        data_table_show_outline = None,
        drop_lines = None,
        gap_depth_pct = None,
        show_dlbls_over_max = None,
        plot_area_layout = None,
        legend_layout = None,
        bubble_scale_pct = None,
        bubble_size_represents = None,
        show_neg_bubbles = None,
        bar_shape = None,
        up_down_bars = None,
        up_down_bars_gap_width = None,
        up_bars_fill_rgb = None,
        down_bars_fill_rgb = None,
        of_pie_custom_split_pts = None,
        series = None,
        x_axis = None,
        y_axis = None,
        secondary_x_axis = None,
        clear_secondary_x_axis = false,
        secondary_y_axis = None,
        clear_secondary_y_axis = false,
        default_col_px = DEFAULT_COL_WIDTH,
        default_row_px = DEFAULT_ROW_HEIGHT,
    ))]
    pub fn preview_chart_snapshot(
        &self,
        py: Python<'_>,
        sheet: &str,
        chart_id: Option<u32>,
        chart_type: Option<&Bound<'_, PyAny>>,
        title: Option<String>,
        clear_title: bool,
        title_formula: Option<String>,
        clear_title_formula: bool,
        show_legend: Option<bool>,
        legend_pos: Option<&Bound<'_, PyAny>>,
        plot_visible_only: Option<bool>,
        display_blanks_as: Option<&Bound<'_, PyAny>>,
        row_col: Option<&Bound<'_, PyAny>>,
        source_range: Option<String>,
        clear_source_range: bool,
        pivot_source: Option<&Bound<'_, PyAny>>,
        clear_pivot_source: bool,
        style_id: Option<u32>,
        clear_style_id: bool,
        hole_size_pct: Option<u8>,
        gap_width_pct: Option<u16>,
        overlap_pct: Option<i16>,
        vary_colors: Option<bool>,
        show_data_table: Option<bool>,
        data_table_show_keys: Option<bool>,
        data_table_show_horz_border: Option<bool>,
        data_table_show_vert_border: Option<bool>,
        data_table_show_outline: Option<bool>,
        drop_lines: Option<bool>,
        gap_depth_pct: Option<u16>,
        show_dlbls_over_max: Option<bool>,
        plot_area_layout: Option<&Bound<'_, PyAny>>,
        legend_layout: Option<&Bound<'_, PyAny>>,
        bubble_scale_pct: Option<u16>,
        bubble_size_represents: Option<String>,
        show_neg_bubbles: Option<bool>,
        bar_shape: Option<String>,
        up_down_bars: Option<bool>,
        up_down_bars_gap_width: Option<u16>,
        up_bars_fill_rgb: Option<&Bound<'_, PyAny>>,
        down_bars_fill_rgb: Option<&Bound<'_, PyAny>>,
        of_pie_custom_split_pts: Option<Vec<u32>>,
        series: Option<&Bound<'_, PyAny>>,
        x_axis: Option<&Bound<'_, PyAny>>,
        y_axis: Option<&Bound<'_, PyAny>>,
        secondary_x_axis: Option<&Bound<'_, PyAny>>,
        clear_secondary_x_axis: bool,
        secondary_y_axis: Option<&Bound<'_, PyAny>>,
        clear_secondary_y_axis: bool,
        default_col_px: f64,
        default_row_px: f64,
    ) -> PyResult<Py<PyDict>> {
        let mut spec = if let Some(cid) = chart_id {
            self.workbook
                .get_chart(cid)
                .cloned()
                .ok_or_else(|| to_py_err(GridError::ChartNotFound(cid)))?
        } else {
            let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
            ChartSpec::new(ws.name(), ChartType::ColumnClustered)
        };
        let upd = build_chart_update_py(
            &self.workbook,
            &spec,
            chart_type,
            title,
            clear_title,
            title_formula,
            clear_title_formula,
            show_legend,
            legend_pos,
            plot_visible_only,
            display_blanks_as,
            row_col,
            source_range,
            clear_source_range,
            pivot_source,
            clear_pivot_source,
            style_id,
            clear_style_id,
            hole_size_pct,
            gap_width_pct,
            overlap_pct,
            vary_colors,
            show_data_table,
            data_table_show_keys,
            data_table_show_horz_border,
            data_table_show_vert_border,
            data_table_show_outline,
            drop_lines,
            gap_depth_pct,
            show_dlbls_over_max,
            plot_area_layout,
            legend_layout,
            bubble_scale_pct,
            bubble_size_represents,
            show_neg_bubbles,
            bar_shape,
            up_down_bars,
            up_down_bars_gap_width,
            up_bars_fill_rgb,
            down_bars_fill_rgb,
            of_pie_custom_split_pts,
            series,
            x_axis,
            y_axis,
            secondary_x_axis,
            clear_secondary_x_axis,
            secondary_y_axis,
            clear_secondary_y_axis,
        )?;
        upd.apply_to(&mut spec).map_err(to_py_err)?;
        let snap = evaluate_chart_spec(&self.workbook, &spec).map_err(to_py_err)?;
        chart_snapshot_to_py_dict(py, &self.workbook, &snap, default_col_px, default_row_px)
    }

    // =========================================================================
    // Phase 6 Task 3: PivotTable, PivotCache, Grouping, Calc Fields & Slicers
    // =========================================================================

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (
        dest_sheet,
        top_left,
        source_sheet = None,
        source_range = None,
        source_table = None,
        cache_id = None,
        name = None,
        fields = None,
        data_fields = None,
        calculated_fields = None,
        calculated_items = None,
        style = None,
        row_grand_totals = true,
        col_grand_totals = true,
        compact_layout = false,
        report_layout = None,
        repeat_all_labels = None,
        insert_blank_rows = None,
        values_in_rows = false,
        source_model_table = None,
    ))]
    pub fn create_pivot_table(
        &mut self,
        py: Python<'_>,
        dest_sheet: &str,
        top_left: &Bound<'_, PyAny>,
        source_sheet: Option<&str>,
        source_range: Option<&Bound<'_, PyAny>>,
        source_table: Option<&str>,
        cache_id: Option<u32>,
        name: Option<String>,
        fields: Option<&Bound<'_, PyAny>>,
        data_fields: Option<&Bound<'_, PyAny>>,
        calculated_fields: Option<&Bound<'_, PyAny>>,
        calculated_items: Option<&Bound<'_, PyAny>>,
        style: Option<&Bound<'_, PyAny>>,
        row_grand_totals: bool,
        col_grand_totals: bool,
        compact_layout: bool,
        report_layout: Option<&Bound<'_, PyAny>>,
        repeat_all_labels: Option<bool>,
        insert_blank_rows: Option<bool>,
        values_in_rows: bool,
        source_model_table: Option<&str>,
    ) -> PyResult<Py<PyDict>> {
        let tl_coord = parse_coord_arg_py(top_left)?;
        let mut cmd = if let Some(cid) = cache_id {
            CreatePivotTableCommand::from_cache(cid, dest_sheet, tl_coord)
        } else if let Some(m_tbl) = source_model_table {
            CreatePivotTableCommand::from_data_model(m_tbl, dest_sheet, tl_coord)
        } else if let Some(tbl) = source_table {
            CreatePivotTableCommand::from_table(tbl, dest_sheet, tl_coord)
        } else if let Some(rng_any) = source_range.filter(|v| !v.is_none()) {
            let (src_sh, (r0, c0, r1, c1)) = parse_range_arg_py(source_sheet, rng_any)?;
            let src_sheet_str = src_sh.ok_or_else(|| {
                PyValueError::new_err(
                    "source_sheet is required when source_range has no sheet prefix",
                )
            })?;
            let start = CellCoord::new(r0, c0).map_err(to_py_err)?;
            let end = CellCoord::new(r1, c1).map_err(to_py_err)?;
            CreatePivotTableCommand::from_range(src_sheet_str, start, end, dest_sheet, tl_coord)
        } else {
            return Err(PyValueError::new_err(
                "create_pivot_table requires source_range, source_table, source_model_table, or cache_id",
            ));
        };

        if let Some(n) = name {
            cmd = cmd.with_name(n);
        }
        if let Some(f_any) = fields.filter(|v| !v.is_none()) {
            cmd = cmd.with_fields(parse_pivot_field_list_py(f_any)?);
        }
        if let Some(df_any) = data_fields.filter(|v| !v.is_none()) {
            cmd = cmd.with_data_fields(parse_pivot_data_field_list_py(df_any)?);
        }
        if let Some(cf_any) = calculated_fields.filter(|v| !v.is_none()) {
            cmd = cmd.with_calculated_fields(parse_pivot_calc_field_list_py(cf_any)?);
        }
        if let Some(ci_any) = calculated_items.filter(|v| !v.is_none()) {
            cmd = cmd.with_calculated_items(parse_pivot_calc_item_list_py(ci_any)?);
        }
        if let Some(st_any) = style.filter(|v| !v.is_none()) {
            cmd = cmd.with_style(parse_pivot_style_py(st_any)?);
        }
        cmd = cmd
            .with_row_grand_totals(row_grand_totals)
            .with_col_grand_totals(col_grand_totals)
            .with_compact_layout(compact_layout)
            .with_values_in_rows(values_in_rows);
        if let Some(rl_any) = report_layout.filter(|v| !v.is_none()) {
            cmd = cmd.with_report_layout(parse_pivot_report_layout_py(rl_any)?);
        }
        if let Some(rep) = repeat_all_labels {
            cmd = cmd.with_repeat_all_labels(rep);
        }
        if let Some(blank) = insert_blank_rows {
            cmd = cmd.with_insert_blank_rows(blank);
        }

        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)?;
        let pt = self
            .workbook
            .pivot_tables()
            .last()
            .ok_or_else(|| to_py_err(GridError::PivotTableNotFound(0)))?;
        pivot_table_to_py_dict(py, pt)
    }

    pub fn get_pivot_table(&self, py: Python<'_>, pivot_id: u32) -> PyResult<Py<PyDict>> {
        let pt = self
            .workbook
            .get_pivot_table(pivot_id)
            .ok_or_else(|| to_py_err(GridError::PivotTableNotFound(pivot_id)))?;
        pivot_table_to_py_dict(py, pt)
    }

    #[pyo3(signature = (sheet = None))]
    pub fn list_pivot_tables(
        &self,
        py: Python<'_>,
        sheet: Option<&str>,
    ) -> PyResult<Vec<Py<PyDict>>> {
        let filter_sheet = match sheet {
            Some(s) => Some(
                self.workbook
                    .sheet(s)
                    .map_err(to_py_err)?
                    .name()
                    .to_string(),
            ),
            None => None,
        };
        let mut out = Vec::new();
        for pt in self.workbook.pivot_tables() {
            if let Some(ref target) = filter_sheet {
                if !pt.sheet.eq_ignore_ascii_case(target) {
                    continue;
                }
            }
            out.push(pivot_table_to_py_dict(py, pt)?);
        }
        Ok(out)
    }

    pub fn get_pivot_cache(&self, py: Python<'_>, cache_id: u32) -> PyResult<Py<PyDict>> {
        let cache = self
            .workbook
            .get_pivot_cache(cache_id)
            .ok_or_else(|| to_py_err(GridError::PivotCacheNotFound(cache_id)))?;
        pivot_cache_to_py_dict(py, cache, self.workbook.date_1904())
    }

    pub fn list_pivot_caches(&self, py: Python<'_>) -> PyResult<Vec<Py<PyDict>>> {
        self.workbook
            .pivot_caches()
            .iter()
            .map(|c| pivot_cache_to_py_dict(py, c, self.workbook.date_1904()))
            .collect()
    }

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (
        pivot_id,
        name = None,
        top_left = None,
        fields = None,
        data_fields = None,
        calculated_fields = None,
        calculated_items = None,
        row_grand_totals = None,
        col_grand_totals = None,
        style = None,
        compact_layout = None,
        report_layout = None,
        repeat_all_labels = None,
        insert_blank_rows = None,
        values_in_rows = None,
        refresh_cache = false,
    ))]
    pub fn update_pivot_table(
        &mut self,
        py: Python<'_>,
        pivot_id: u32,
        name: Option<String>,
        top_left: Option<&Bound<'_, PyAny>>,
        fields: Option<&Bound<'_, PyAny>>,
        data_fields: Option<&Bound<'_, PyAny>>,
        calculated_fields: Option<&Bound<'_, PyAny>>,
        calculated_items: Option<&Bound<'_, PyAny>>,
        row_grand_totals: Option<bool>,
        col_grand_totals: Option<bool>,
        style: Option<&Bound<'_, PyAny>>,
        compact_layout: Option<bool>,
        report_layout: Option<&Bound<'_, PyAny>>,
        repeat_all_labels: Option<bool>,
        insert_blank_rows: Option<bool>,
        values_in_rows: Option<bool>,
        refresh_cache: bool,
    ) -> PyResult<Py<PyDict>> {
        let mut upd = PivotTableUpdate {
            name,
            ..Default::default()
        };
        if let Some(tl) = top_left.filter(|v| !v.is_none()) {
            upd.top_left = Some(parse_coord_arg_py(tl)?);
        }
        if let Some(f) = fields.filter(|v| !v.is_none()) {
            upd.fields = Some(parse_pivot_field_list_py(f)?);
        }
        if let Some(df) = data_fields.filter(|v| !v.is_none()) {
            upd.data_fields = Some(parse_pivot_data_field_list_py(df)?);
        }
        if let Some(cf) = calculated_fields.filter(|v| !v.is_none()) {
            upd.calculated_fields = Some(parse_pivot_calc_field_list_py(cf)?);
        }
        if let Some(ci) = calculated_items.filter(|v| !v.is_none()) {
            upd.calculated_items = Some(parse_pivot_calc_item_list_py(ci)?);
        }
        upd.row_grand_totals = row_grand_totals;
        upd.col_grand_totals = col_grand_totals;
        if let Some(st) = style.filter(|v| !v.is_none()) {
            upd.style = Some(parse_pivot_style_py(st)?);
        }
        upd.compact_layout = compact_layout;
        if let Some(rl) = report_layout.filter(|v| !v.is_none()) {
            upd.report_layout = Some(parse_pivot_report_layout_py(rl)?);
        }
        upd.repeat_all_labels = repeat_all_labels;
        upd.insert_blank_rows = insert_blank_rows;
        upd.values_in_rows = values_in_rows;

        let cmd = UpdatePivotTableCommand::patch(pivot_id, upd).with_refresh_cache(refresh_cache);
        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)?;
        let pt = self
            .workbook
            .get_pivot_table(pivot_id)
            .ok_or_else(|| to_py_err(GridError::PivotTableNotFound(pivot_id)))?;
        pivot_table_to_py_dict(py, pt)
    }

    #[pyo3(signature = (pivot_id, field_name, item_label, show_detail = None))]
    pub fn set_pivot_item_detail(
        &mut self,
        py: Python<'_>,
        pivot_id: u32,
        field_name: &str,
        item_label: &str,
        show_detail: Option<bool>,
    ) -> PyResult<Py<PyDict>> {
        let pt = self
            .workbook
            .get_pivot_table(pivot_id)
            .cloned()
            .ok_or_else(|| to_py_err(GridError::PivotTableNotFound(pivot_id)))?;
        let mut fields = pt.fields.clone();
        let target = fields
            .iter_mut()
            .find(|f| f.name.eq_ignore_ascii_case(field_name.trim()))
            .ok_or_else(|| {
                to_py_err(GridError::InvalidPivotTable(format!(
                    "PivotField '{field_name}' not found"
                )))
            })?;
        let cur_collapsed = target.is_item_collapsed(item_label);
        let next_collapsed = match show_detail {
            Some(sd) => !sd,
            None => !cur_collapsed,
        };
        target
            .collapsed_items
            .retain(|x| !x.eq_ignore_ascii_case(item_label));
        if next_collapsed {
            target.collapsed_items.insert(item_label.to_string());
        }
        let upd = PivotTableUpdate {
            fields: Some(fields),
            ..Default::default()
        };
        let cmd = UpdatePivotTableCommand::patch(pivot_id, upd);
        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)?;
        let updated = self
            .workbook
            .get_pivot_table(pivot_id)
            .ok_or_else(|| to_py_err(GridError::PivotTableNotFound(pivot_id)))?;
        pivot_table_to_py_dict(py, updated)
    }

    pub fn drill_down_pivot_cell(
        &mut self,
        py: Python<'_>,
        pivot_id: u32,
        coord: &Bound<'_, PyAny>,
    ) -> PyResult<Py<PyDict>> {
        let cell = parse_coord_arg_py(coord)?;
        let sink = std::sync::Arc::new(std::sync::Mutex::new(None));
        let cmd = DrillDownPivotCommand::new(pivot_id, cell).with_result_sink(sink.clone());
        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)?;
        let (sh, tbl_name, rec_count) = sink
            .lock()
            .ok()
            .and_then(|mut g| g.take())
            .unwrap_or_default();
        let d = PyDict::new(py);
        d.set_item("sheet_name", sh)?;
        d.set_item("table_name", tbl_name)?;
        d.set_item("record_count", rec_count)?;
        Ok(d.unbind())
    }

    pub fn refresh_pivot_table(&mut self, py: Python<'_>, pivot_id: u32) -> PyResult<Py<PyDict>> {
        self.history
            .execute(
                Box::new(RefreshPivotTableCommand::for_pivot(pivot_id)),
                &mut self.workbook,
            )
            .map_err(to_py_err)?;
        let pt = self
            .workbook
            .get_pivot_table(pivot_id)
            .ok_or_else(|| to_py_err(GridError::PivotTableNotFound(pivot_id)))?;
        pivot_table_to_py_dict(py, pt)
    }

    pub fn refresh_pivot_cache(&mut self, py: Python<'_>, cache_id: u32) -> PyResult<Py<PyDict>> {
        self.history
            .execute(
                Box::new(RefreshPivotTableCommand::for_cache(cache_id)),
                &mut self.workbook,
            )
            .map_err(to_py_err)?;
        let cache = self
            .workbook
            .get_pivot_cache(cache_id)
            .ok_or_else(|| to_py_err(GridError::PivotCacheNotFound(cache_id)))?;
        pivot_cache_to_py_dict(py, cache, self.workbook.date_1904())
    }

    pub fn delete_pivot_table(&mut self, pivot_id: u32) -> PyResult<()> {
        self.history
            .execute(
                Box::new(DeletePivotTableCommand::new(pivot_id)),
                &mut self.workbook,
            )
            .map_err(to_py_err)
    }

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (
        field_name,
        sheet,
        pivot_id = None,
        cache_id = None,
        name = None,
        caption = None,
        target_pivot_ids = None,
        cross_filter = None,
        sort_order = None,
        style_name = None,
        column_count = 1,
        row_height_emu = 228_600,
        x = 400.0,
        y = 20.0,
        width = 180.0,
        height = 220.0,
        placement = None,
        anchor = None,
        default_col_px = DEFAULT_COL_WIDTH,
        default_row_px = DEFAULT_ROW_HEIGHT,
    ))]
    pub fn create_pivot_slicer(
        &mut self,
        py: Python<'_>,
        field_name: &str,
        sheet: &str,
        pivot_id: Option<u32>,
        cache_id: Option<u32>,
        name: Option<String>,
        caption: Option<String>,
        target_pivot_ids: Option<Vec<u32>>,
        cross_filter: Option<&Bound<'_, PyAny>>,
        sort_order: Option<&Bound<'_, PyAny>>,
        style_name: Option<String>,
        column_count: u32,
        row_height_emu: u32,
        x: f64,
        y: f64,
        width: f64,
        height: f64,
        placement: Option<&Bound<'_, PyAny>>,
        anchor: Option<&Bound<'_, PyAny>>,
        default_col_px: f64,
        default_row_px: f64,
    ) -> PyResult<Py<PyDict>> {
        let resolved_cid = match (cache_id, pivot_id) {
            (Some(cid), _) => cid,
            (None, Some(pid)) => {
                self.workbook
                    .get_pivot_table(pid)
                    .ok_or_else(|| to_py_err(GridError::PivotTableNotFound(pid)))?
                    .cache_id
            }
            (None, None) => {
                return Err(PyValueError::new_err(
                    "create_pivot_slicer requires cache_id or pivot_id",
                ));
            }
        };
        let resolved_anchor = if let Some(a_obj) = anchor.filter(|v| !v.is_none()) {
            parse_anchor_kind_py(a_obj)?
        } else {
            let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
            let pl = match placement.filter(|v| !v.is_none()) {
                Some(p) => parse_anchor_placement_py(p)?,
                None => AnchorPlacement::MoveAndSize,
            };
            rect_to_anchor(ws, x, y, width, height, pl, default_col_px, default_row_px)
        };
        let mut cmd =
            CreatePivotSlicerCommand::new(resolved_cid, field_name, sheet, resolved_anchor);
        if let Some(n) = name {
            cmd = cmd.with_name(n);
        }
        if let Some(c) = caption {
            cmd = cmd.with_caption(c);
        }
        if let Some(targets) = target_pivot_ids {
            cmd = cmd.with_target_pivots(targets);
        }
        if let Some(cf) = cross_filter.filter(|v| !v.is_none()) {
            cmd = cmd.with_cross_filter(parse_slicer_cross_filter_py(cf)?);
        }
        if let Some(so) = sort_order.filter(|v| !v.is_none()) {
            cmd = cmd.with_sort_order(parse_slicer_sort_py(so)?);
        }
        if let Some(st) = style_name {
            cmd = cmd.with_style_name(Some(st));
        }
        cmd = cmd
            .with_column_count(column_count)
            .with_row_height_emu(row_height_emu);

        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)?;
        let slicer = self
            .workbook
            .pivot_slicers()
            .last()
            .ok_or_else(|| to_py_err(GridError::PivotSlicerNotFound(0)))?;
        pivot_slicer_to_py_dict(py, &self.workbook, slicer, default_col_px, default_row_px)
    }

    #[pyo3(signature = (slicer_id, default_col_px = DEFAULT_COL_WIDTH, default_row_px = DEFAULT_ROW_HEIGHT))]
    pub fn get_pivot_slicer(
        &self,
        py: Python<'_>,
        slicer_id: u32,
        default_col_px: f64,
        default_row_px: f64,
    ) -> PyResult<Py<PyDict>> {
        let sl = self
            .workbook
            .get_pivot_slicer(slicer_id)
            .ok_or_else(|| to_py_err(GridError::PivotSlicerNotFound(slicer_id)))?;
        pivot_slicer_to_py_dict(py, &self.workbook, sl, default_col_px, default_row_px)
    }

    #[pyo3(signature = (sheet = None, default_col_px = DEFAULT_COL_WIDTH, default_row_px = DEFAULT_ROW_HEIGHT))]
    pub fn list_pivot_slicers(
        &self,
        py: Python<'_>,
        sheet: Option<&str>,
        default_col_px: f64,
        default_row_px: f64,
    ) -> PyResult<Vec<Py<PyDict>>> {
        let filter_sheet = match sheet {
            Some(s) => Some(
                self.workbook
                    .sheet(s)
                    .map_err(to_py_err)?
                    .name()
                    .to_string(),
            ),
            None => None,
        };
        let mut out = Vec::new();
        for sl in self.workbook.pivot_slicers() {
            if let Some(ref target) = filter_sheet {
                if !sl.sheet.eq_ignore_ascii_case(target) {
                    continue;
                }
            }
            out.push(pivot_slicer_to_py_dict(
                py,
                &self.workbook,
                sl,
                default_col_px,
                default_row_px,
            )?);
        }
        Ok(out)
    }

    pub fn get_slicer_items(&self, py: Python<'_>, slicer_id: u32) -> PyResult<Vec<Py<PyDict>>> {
        let items = slicer_items_snapshot(&self.workbook, slicer_id).map_err(to_py_err)?;
        items
            .iter()
            .map(|it| slicer_item_to_py_dict(py, it))
            .collect()
    }

    #[pyo3(signature = (slicer_id, item, multi_select = false, default_col_px = DEFAULT_COL_WIDTH, default_row_px = DEFAULT_ROW_HEIGHT))]
    pub fn toggle_slicer_selection(
        &mut self,
        py: Python<'_>,
        slicer_id: u32,
        item: &str,
        multi_select: bool,
        default_col_px: f64,
        default_row_px: f64,
    ) -> PyResult<Py<PyDict>> {
        self.history
            .execute(
                Box::new(ToggleSlicerSelectionCommand::toggle(
                    slicer_id,
                    item,
                    multi_select,
                )),
                &mut self.workbook,
            )
            .map_err(to_py_err)?;
        let sl = self
            .workbook
            .get_pivot_slicer(slicer_id)
            .ok_or_else(|| to_py_err(GridError::PivotSlicerNotFound(slicer_id)))?;
        pivot_slicer_to_py_dict(py, &self.workbook, sl, default_col_px, default_row_px)
    }

    #[pyo3(signature = (slicer_id, selected_items = None, default_col_px = DEFAULT_COL_WIDTH, default_row_px = DEFAULT_ROW_HEIGHT))]
    pub fn set_slicer_selection(
        &mut self,
        py: Python<'_>,
        slicer_id: u32,
        selected_items: Option<Vec<String>>,
        default_col_px: f64,
        default_row_px: f64,
    ) -> PyResult<Py<PyDict>> {
        self.history
            .execute(
                Box::new(ToggleSlicerSelectionCommand::set_selection(
                    slicer_id,
                    selected_items,
                )),
                &mut self.workbook,
            )
            .map_err(to_py_err)?;
        let sl = self
            .workbook
            .get_pivot_slicer(slicer_id)
            .ok_or_else(|| to_py_err(GridError::PivotSlicerNotFound(slicer_id)))?;
        pivot_slicer_to_py_dict(py, &self.workbook, sl, default_col_px, default_row_px)
    }

    #[pyo3(signature = (slicer_id, default_col_px = DEFAULT_COL_WIDTH, default_row_px = DEFAULT_ROW_HEIGHT))]
    pub fn clear_slicer_filter(
        &mut self,
        py: Python<'_>,
        slicer_id: u32,
        default_col_px: f64,
        default_row_px: f64,
    ) -> PyResult<Py<PyDict>> {
        self.history
            .execute(
                Box::new(ToggleSlicerSelectionCommand::clear(slicer_id)),
                &mut self.workbook,
            )
            .map_err(to_py_err)?;
        let sl = self
            .workbook
            .get_pivot_slicer(slicer_id)
            .ok_or_else(|| to_py_err(GridError::PivotSlicerNotFound(slicer_id)))?;
        pivot_slicer_to_py_dict(py, &self.workbook, sl, default_col_px, default_row_px)
    }

    pub fn delete_pivot_slicer(&mut self, slicer_id: u32) -> PyResult<()> {
        self.history
            .execute(
                Box::new(DeletePivotSlicerCommand::new(slicer_id)),
                &mut self.workbook,
            )
            .map_err(to_py_err)
    }

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (slicer_id, x = None, y = None, width = None, height = None, placement = None, anchor = None, caption = None, column_count = None, row_height_emu = None, cross_filter = None, sort_order = None, style_name = None, clear_style_name = false, target_pivot_ids = None, default_col_px = DEFAULT_COL_WIDTH, default_row_px = DEFAULT_ROW_HEIGHT))]
    pub fn update_pivot_slicer(
        &mut self,
        py: Python<'_>,
        slicer_id: u32,
        x: Option<f64>,
        y: Option<f64>,
        width: Option<f64>,
        height: Option<f64>,
        placement: Option<&Bound<'_, PyAny>>,
        anchor: Option<&Bound<'_, PyAny>>,
        caption: Option<String>,
        column_count: Option<u32>,
        row_height_emu: Option<u32>,
        cross_filter: Option<&Bound<'_, PyAny>>,
        sort_order: Option<&Bound<'_, PyAny>>,
        style_name: Option<String>,
        clear_style_name: bool,
        target_pivot_ids: Option<Vec<u32>>,
        default_col_px: f64,
        default_row_px: f64,
    ) -> PyResult<Py<PyDict>> {
        let mut upd = PivotSlicerUpdate {
            caption,
            column_count,
            row_height_emu,
            target_pivot_ids,
            ..Default::default()
        };
        if let Some(cf) = cross_filter.filter(|v| !v.is_none()) {
            upd.cross_filter = Some(parse_slicer_cross_filter_py(cf)?);
        }
        if let Some(so) = sort_order.filter(|v| !v.is_none()) {
            upd.sort_order = Some(parse_slicer_sort_py(so)?);
        }
        if clear_style_name {
            upd.style_name = Some(None);
        } else if let Some(st) = style_name {
            upd.style_name = Some(Some(st));
        }
        if let Some(anc) = anchor.filter(|v| !v.is_none()) {
            upd.anchor = Some(parse_anchor_kind_py(anc)?);
        } else if x.is_some()
            || y.is_some()
            || width.is_some()
            || height.is_some()
            || placement.is_some_and(|v| !v.is_none())
        {
            let cur = self
                .workbook
                .get_pivot_slicer(slicer_id)
                .ok_or_else(|| to_py_err(GridError::PivotSlicerNotFound(slicer_id)))?;
            let ws = self.workbook.sheet(&cur.sheet).map_err(to_py_err)?;
            let dummy = DrawingObject {
                source: None,
                id: cur.id,
                name: cur.name.clone(),
                anchor: cur.anchor.clone(),
                z_order: 0,
                rotation_deg: 0.0,
                hidden: false,
                locked: false,
                kind: DrawingKind::ChartRef { chart_id: 0 },
            };
            let (cx, cy, cw, ch) = resolve_drawing_rect(ws, &dummy, default_col_px, default_row_px);
            let next_placement = match placement {
                Some(v) if !v.is_none() => parse_anchor_placement_py(v)?,
                _ => cur.anchor.placement(),
            };
            upd.anchor = Some(rect_to_anchor(
                ws,
                x.unwrap_or(cx),
                y.unwrap_or(cy),
                width.unwrap_or(cw),
                height.unwrap_or(ch),
                next_placement,
                default_col_px,
                default_row_px,
            ));
        }

        self.history
            .execute(
                Box::new(UpdatePivotSlicerCommand::new(slicer_id, upd)),
                &mut self.workbook,
            )
            .map_err(to_py_err)?;
        let sl = self
            .workbook
            .get_pivot_slicer(slicer_id)
            .ok_or_else(|| to_py_err(GridError::PivotSlicerNotFound(slicer_id)))?;
        pivot_slicer_to_py_dict(py, &self.workbook, sl, default_col_px, default_row_px)
    }

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (field_name, sheet, pivot_id = None, cache_id = None, name = None, caption = None, target_pivot_ids = None, granularity = None, style_name = None, x = 400.0, y = 20.0, width = 280.0, height = 130.0, placement = None, anchor = None, default_col_px = DEFAULT_COL_WIDTH, default_row_px = DEFAULT_ROW_HEIGHT))]
    pub fn create_pivot_timeline(
        &mut self,
        py: Python<'_>,
        field_name: &str,
        sheet: &str,
        pivot_id: Option<u32>,
        cache_id: Option<u32>,
        name: Option<String>,
        caption: Option<String>,
        target_pivot_ids: Option<Vec<u32>>,
        granularity: Option<&Bound<'_, PyAny>>,
        style_name: Option<String>,
        x: f64,
        y: f64,
        width: f64,
        height: f64,
        placement: Option<&Bound<'_, PyAny>>,
        anchor: Option<&Bound<'_, PyAny>>,
        default_col_px: f64,
        default_row_px: f64,
    ) -> PyResult<Py<PyDict>> {
        let resolved_cid =
            resolve_pivot_cache_id_py(&self.workbook, cache_id, pivot_id, "create_pivot_timeline")?;
        let resolved_anchor = resolve_floating_anchor_arg_py(
            &self.workbook,
            sheet,
            anchor,
            x,
            y,
            width,
            height,
            placement,
            default_col_px,
            default_row_px,
        )?;
        let mut cmd =
            CreatePivotTimelineCommand::new(resolved_cid, field_name, sheet, resolved_anchor);
        if let Some(n) = name {
            cmd = cmd.with_name(n);
        }
        if let Some(c) = caption {
            cmd = cmd.with_caption(c);
        }
        if let Some(targets) = target_pivot_ids {
            cmd = cmd.with_target_pivots(targets);
        }
        if let Some(g) = granularity.filter(|v| !v.is_none()) {
            cmd = cmd.with_granularity(parse_timeline_granularity_py(g)?);
        }
        if let Some(st) = style_name {
            cmd = cmd.with_style_name(Some(st));
        }

        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)?;
        let tl = self
            .workbook
            .pivot_timelines()
            .last()
            .ok_or_else(|| to_py_err(GridError::PivotTimelineNotFound(0)))?;
        pivot_timeline_to_py_dict(py, &self.workbook, tl, default_col_px, default_row_px)
    }

    #[pyo3(signature = (timeline_id, default_col_px = DEFAULT_COL_WIDTH, default_row_px = DEFAULT_ROW_HEIGHT))]
    pub fn get_pivot_timeline(
        &self,
        py: Python<'_>,
        timeline_id: u32,
        default_col_px: f64,
        default_row_px: f64,
    ) -> PyResult<Py<PyDict>> {
        let tl = self
            .workbook
            .get_pivot_timeline(timeline_id)
            .ok_or_else(|| to_py_err(GridError::PivotTimelineNotFound(timeline_id)))?;
        pivot_timeline_to_py_dict(py, &self.workbook, tl, default_col_px, default_row_px)
    }

    #[pyo3(signature = (sheet = None, default_col_px = DEFAULT_COL_WIDTH, default_row_px = DEFAULT_ROW_HEIGHT))]
    pub fn list_pivot_timelines(
        &self,
        py: Python<'_>,
        sheet: Option<&str>,
        default_col_px: f64,
        default_row_px: f64,
    ) -> PyResult<Vec<Py<PyDict>>> {
        let mut out = Vec::new();
        for tl in self.workbook.pivot_timelines() {
            if sheet.is_none_or(|sh| tl.sheet.eq_ignore_ascii_case(sh)) {
                out.push(pivot_timeline_to_py_dict(
                    py,
                    &self.workbook,
                    tl,
                    default_col_px,
                    default_row_px,
                )?);
            }
        }
        Ok(out)
    }

    pub fn get_timeline_snapshot(&self, py: Python<'_>, timeline_id: u32) -> PyResult<Py<PyDict>> {
        let snap = timeline_snapshot(&self.workbook, timeline_id).map_err(to_py_err)?;
        timeline_snapshot_to_py_dict(py, &snap)
    }

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (timeline_id, start_date = None, end_date = None, granularity = None, default_col_px = DEFAULT_COL_WIDTH, default_row_px = DEFAULT_ROW_HEIGHT))]
    pub fn set_timeline_selection(
        &mut self,
        py: Python<'_>,
        timeline_id: u32,
        start_date: Option<&str>,
        end_date: Option<&str>,
        granularity: Option<&Bound<'_, PyAny>>,
        default_col_px: f64,
        default_row_px: f64,
    ) -> PyResult<Py<PyDict>> {
        let start_ymd = parse_optional_ymd_py(start_date)?;
        let end_ymd = parse_optional_ymd_py(end_date)?;
        let gran = match granularity.filter(|v| !v.is_none()) {
            Some(v) => Some(parse_timeline_granularity_py(v)?),
            None => None,
        };
        self.history
            .execute(
                Box::new(SetTimelineSelectionCommand::new(
                    timeline_id,
                    start_ymd,
                    end_ymd,
                    gran,
                )),
                &mut self.workbook,
            )
            .map_err(to_py_err)?;
        let tl = self
            .workbook
            .get_pivot_timeline(timeline_id)
            .ok_or_else(|| to_py_err(GridError::PivotTimelineNotFound(timeline_id)))?;
        pivot_timeline_to_py_dict(py, &self.workbook, tl, default_col_px, default_row_px)
    }

    #[pyo3(signature = (timeline_id, default_col_px = DEFAULT_COL_WIDTH, default_row_px = DEFAULT_ROW_HEIGHT))]
    pub fn clear_timeline_filter(
        &mut self,
        py: Python<'_>,
        timeline_id: u32,
        default_col_px: f64,
        default_row_px: f64,
    ) -> PyResult<Py<PyDict>> {
        self.history
            .execute(
                Box::new(SetTimelineSelectionCommand::new(
                    timeline_id,
                    None,
                    None,
                    None,
                )),
                &mut self.workbook,
            )
            .map_err(to_py_err)?;
        let tl = self
            .workbook
            .get_pivot_timeline(timeline_id)
            .ok_or_else(|| to_py_err(GridError::PivotTimelineNotFound(timeline_id)))?;
        pivot_timeline_to_py_dict(py, &self.workbook, tl, default_col_px, default_row_px)
    }

    pub fn delete_pivot_timeline(&mut self, timeline_id: u32) -> PyResult<()> {
        self.history
            .execute(
                Box::new(DeletePivotTimelineCommand::new(timeline_id)),
                &mut self.workbook,
            )
            .map_err(to_py_err)
    }

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (timeline_id, x = None, y = None, width = None, height = None, placement = None, anchor = None, caption = None, granularity = None, start_date = None, end_date = None, clear_selection = false, style_name = None, clear_style_name = false, target_pivot_ids = None, default_col_px = DEFAULT_COL_WIDTH, default_row_px = DEFAULT_ROW_HEIGHT))]
    pub fn update_pivot_timeline(
        &mut self,
        py: Python<'_>,
        timeline_id: u32,
        x: Option<f64>,
        y: Option<f64>,
        width: Option<f64>,
        height: Option<f64>,
        placement: Option<&Bound<'_, PyAny>>,
        anchor: Option<&Bound<'_, PyAny>>,
        caption: Option<String>,
        granularity: Option<&Bound<'_, PyAny>>,
        start_date: Option<&str>,
        end_date: Option<&str>,
        clear_selection: bool,
        style_name: Option<String>,
        clear_style_name: bool,
        target_pivot_ids: Option<Vec<u32>>,
        default_col_px: f64,
        default_row_px: f64,
    ) -> PyResult<Py<PyDict>> {
        let mut upd = PivotTimelineUpdate {
            caption,
            target_pivot_ids,
            ..Default::default()
        };
        if let Some(g) = granularity.filter(|v| !v.is_none()) {
            upd.granularity = Some(parse_timeline_granularity_py(g)?);
        }
        if clear_selection {
            upd.start_date = Some(None);
            upd.end_date = Some(None);
        } else {
            if let Some(sd) = start_date {
                upd.start_date = Some(parse_optional_ymd_py(Some(sd))?);
            }
            if let Some(ed) = end_date {
                upd.end_date = Some(parse_optional_ymd_py(Some(ed))?);
            }
        }
        if clear_style_name {
            upd.style_name = Some(None);
        } else if let Some(st) = style_name {
            upd.style_name = Some(Some(st));
        }
        if let Some(anc) = anchor.filter(|v| !v.is_none()) {
            upd.anchor = Some(parse_anchor_kind_py(anc)?);
        } else if x.is_some()
            || y.is_some()
            || width.is_some()
            || height.is_some()
            || placement.is_some_and(|v| !v.is_none())
        {
            let cur = self
                .workbook
                .get_pivot_timeline(timeline_id)
                .ok_or_else(|| to_py_err(GridError::PivotTimelineNotFound(timeline_id)))?;
            upd.anchor = Some(compute_updated_anchor_py(
                &self.workbook,
                &cur.sheet,
                cur.id,
                &cur.name,
                &cur.anchor,
                x,
                y,
                width,
                height,
                placement,
                default_col_px,
                default_row_px,
            )?);
        }

        self.history
            .execute(
                Box::new(UpdatePivotTimelineCommand::new(timeline_id, upd)),
                &mut self.workbook,
            )
            .map_err(to_py_err)?;
        let tl = self
            .workbook
            .get_pivot_timeline(timeline_id)
            .ok_or_else(|| to_py_err(GridError::PivotTimelineNotFound(timeline_id)))?;
        pivot_timeline_to_py_dict(py, &self.workbook, tl, default_col_px, default_row_px)
    }

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (sheet, data_range, location_range, spark_type = None, min_axis_type = None, max_axis_type = None, manual_min = None, manual_max = None, display_blanks_as = None, line_weight_pt = 0.75, date_axis = false, date_formula = None, right_to_left = false, display_x_axis = false, display_hidden = false, show_markers = false, show_high = false, show_low = false, show_first = false, show_last = false, show_negative = false, colors = None, orientation = None))]
    pub fn create_sparkline_group(
        &mut self,
        py: Python<'_>,
        sheet: &str,
        data_range: &Bound<'_, PyAny>,
        location_range: &Bound<'_, PyAny>,
        spark_type: Option<&Bound<'_, PyAny>>,
        min_axis_type: Option<&Bound<'_, PyAny>>,
        max_axis_type: Option<&Bound<'_, PyAny>>,
        manual_min: Option<f64>,
        manual_max: Option<f64>,
        display_blanks_as: Option<&Bound<'_, PyAny>>,
        line_weight_pt: f64,
        date_axis: bool,
        date_formula: Option<String>,
        right_to_left: bool,
        display_x_axis: bool,
        display_hidden: bool,
        show_markers: bool,
        show_high: bool,
        show_low: bool,
        show_first: bool,
        show_last: bool,
        show_negative: bool,
        colors: Option<&Bound<'_, PyAny>>,
        orientation: Option<&str>,
    ) -> PyResult<Py<PyDict>> {
        let (data_sh_opt, (dr0, dc0, dr1, dc1)) = parse_range_arg_py(Some(sheet), data_range)?;
        let data_sheet = self
            .workbook
            .sheet(data_sh_opt.as_deref().unwrap_or(sheet))
            .map_err(to_py_err)?
            .name()
            .to_string();
        let (loc_sh_opt, (lr0, lc0, lr1, lc1)) = parse_range_arg_py(Some(sheet), location_range)?;
        let loc_sheet = self
            .workbook
            .sheet(loc_sh_opt.as_deref().unwrap_or(sheet))
            .map_err(to_py_err)?
            .name()
            .to_string();
        let orient = orientation
            .map(SparklineOrientation::parse_flexible)
            .transpose()
            .map_err(to_py_err)?;
        let items = build_sparkline_items(
            &data_sheet,
            CellCoord::new(dr0, dc0).map_err(to_py_err)?,
            CellCoord::new(dr1, dc1).map_err(to_py_err)?,
            CellCoord::new(lr0, lc0).map_err(to_py_err)?,
            CellCoord::new(lr1, lc1).map_err(to_py_err)?,
            orient,
        )
        .map_err(to_py_err)?;
        let st = match spark_type.filter(|v| !v.is_none()) {
            Some(v) => parse_sparkline_type_py(v)?,
            None => SparklineType::Line,
        };
        let mut grp = SparklineGroup::new(items, st);
        if let Some(v) = min_axis_type.filter(|v| !v.is_none()) {
            grp.min_axis_type = parse_sparkline_scale_py(v)?;
        }
        if let Some(v) = max_axis_type.filter(|v| !v.is_none()) {
            grp.max_axis_type = parse_sparkline_scale_py(v)?;
        }
        grp.manual_min = manual_min;
        grp.manual_max = manual_max;
        if let Some(v) = display_blanks_as.filter(|v| !v.is_none()) {
            grp.display_blanks_as = parse_chart_display_blanks_py(v)?;
        }
        grp.line_weight_pt = line_weight_pt;
        grp.date_axis = date_axis;
        grp.date_formula = date_formula;
        grp.right_to_left = right_to_left;
        grp.display_x_axis = display_x_axis;
        grp.display_hidden = display_hidden;
        grp.show_markers = show_markers;
        grp.show_high = show_high;
        grp.show_low = show_low;
        grp.show_first = show_first;
        grp.show_last = show_last;
        grp.show_negative = show_negative;
        if let Some(c) = colors.filter(|v| !v.is_none()) {
            grp.colors = parse_sparkline_colors_py(c, grp.colors)?;
        }

        let prev_ids: std::collections::HashSet<u32> = self
            .workbook
            .sheet(&loc_sheet)
            .map_err(to_py_err)?
            .sparkline_groups()
            .iter()
            .map(|g| g.id)
            .collect();
        self.history
            .execute(
                Box::new(CreateSparklineGroupCommand::new(&loc_sheet, grp)),
                &mut self.workbook,
            )
            .map_err(to_py_err)?;
        let ws = self.workbook.sheet(&loc_sheet).map_err(to_py_err)?;
        let created = ws
            .sparkline_groups()
            .iter()
            .rev()
            .find(|g| !prev_ids.contains(&g.id))
            .or_else(|| ws.sparkline_groups().last())
            .ok_or_else(|| {
                to_py_err(GridError::InvalidSparkline(
                    "created sparkline missing".into(),
                ))
            })?;
        sparkline_group_to_py_dict(py, &loc_sheet, created)
    }

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (sheet, group_id, spark_type = None, min_axis_type = None, max_axis_type = None, manual_min = None, clear_manual_min = false, manual_max = None, clear_manual_max = false, display_blanks_as = None, line_weight_pt = None, date_axis = None, date_formula = None, clear_date_formula = false, right_to_left = None, display_x_axis = None, display_hidden = None, show_markers = None, show_high = None, show_low = None, show_first = None, show_last = None, show_negative = None, colors = None))]
    pub fn update_sparkline_group(
        &mut self,
        py: Python<'_>,
        sheet: &str,
        group_id: u32,
        spark_type: Option<&Bound<'_, PyAny>>,
        min_axis_type: Option<&Bound<'_, PyAny>>,
        max_axis_type: Option<&Bound<'_, PyAny>>,
        manual_min: Option<f64>,
        clear_manual_min: bool,
        manual_max: Option<f64>,
        clear_manual_max: bool,
        display_blanks_as: Option<&Bound<'_, PyAny>>,
        line_weight_pt: Option<f64>,
        date_axis: Option<bool>,
        date_formula: Option<String>,
        clear_date_formula: bool,
        right_to_left: Option<bool>,
        display_x_axis: Option<bool>,
        display_hidden: Option<bool>,
        show_markers: Option<bool>,
        show_high: Option<bool>,
        show_low: Option<bool>,
        show_first: Option<bool>,
        show_last: Option<bool>,
        show_negative: Option<bool>,
        colors: Option<&Bound<'_, PyAny>>,
    ) -> PyResult<Py<PyDict>> {
        let canonical = self
            .workbook
            .sheet(sheet)
            .map_err(to_py_err)?
            .name()
            .to_string();
        let existing_colors = self
            .workbook
            .sheet(&canonical)
            .map_err(to_py_err)?
            .sparkline_group_by_id(group_id)
            .ok_or_else(|| to_py_err(GridError::SparklineNotFound(group_id)))?
            .colors;
        let mut upd = SparklineGroupUpdate {
            line_weight_pt,
            date_axis,
            right_to_left,
            display_x_axis,
            display_hidden,
            show_markers,
            show_high,
            show_low,
            show_first,
            show_last,
            show_negative,
            ..Default::default()
        };
        if let Some(v) = spark_type.filter(|v| !v.is_none()) {
            upd.spark_type = Some(parse_sparkline_type_py(v)?);
        }
        if let Some(v) = min_axis_type.filter(|v| !v.is_none()) {
            upd.min_axis_type = Some(parse_sparkline_scale_py(v)?);
        }
        if let Some(v) = max_axis_type.filter(|v| !v.is_none()) {
            upd.max_axis_type = Some(parse_sparkline_scale_py(v)?);
        }
        if clear_manual_min {
            upd.manual_min = Some(None);
        } else if let Some(v) = manual_min {
            upd.manual_min = Some(Some(v));
        }
        if clear_manual_max {
            upd.manual_max = Some(None);
        } else if let Some(v) = manual_max {
            upd.manual_max = Some(Some(v));
        }
        if let Some(v) = display_blanks_as.filter(|v| !v.is_none()) {
            upd.display_blanks_as = Some(parse_chart_display_blanks_py(v)?);
        }
        if clear_date_formula {
            upd.date_formula = Some(None);
        } else if let Some(df) = date_formula {
            upd.date_formula = Some(Some(df));
        }
        if let Some(c) = colors.filter(|v| !v.is_none()) {
            upd.colors = Some(parse_sparkline_colors_py(c, existing_colors)?);
        }

        self.history
            .execute(
                Box::new(UpdateSparklineGroupCommand::new(&canonical, group_id, upd)),
                &mut self.workbook,
            )
            .map_err(to_py_err)?;
        let ws = self.workbook.sheet(&canonical).map_err(to_py_err)?;
        let updated = ws
            .sparkline_group_by_id(group_id)
            .ok_or_else(|| to_py_err(GridError::SparklineNotFound(group_id)))?;
        sparkline_group_to_py_dict(py, &canonical, updated)
    }

    #[pyo3(signature = (sheet, group_id = None, range = None))]
    pub fn delete_sparkline_group(
        &mut self,
        sheet: &str,
        group_id: Option<u32>,
        range: Option<&Bound<'_, PyAny>>,
    ) -> PyResult<()> {
        let cmd = match (group_id, range.filter(|v| !v.is_none())) {
            (Some(gid), _) => DeleteSparklineGroupCommand::by_id(sheet, gid),
            (None, Some(rng)) => {
                let (sh_opt, (r0, c0, r1, c1)) = parse_range_arg_py(Some(sheet), rng)?;
                let target_sheet = sh_opt.as_deref().unwrap_or(sheet);
                DeleteSparklineGroupCommand::in_range(
                    target_sheet,
                    CellCoord::new(r0, c0).map_err(to_py_err)?,
                    CellCoord::new(r1, c1).map_err(to_py_err)?,
                )
            }
            (None, None) => {
                return Err(PyValueError::new_err(
                    "delete_sparkline_group requires group_id or range",
                ));
            }
        };
        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)
    }

    pub fn list_sparkline_groups(&self, py: Python<'_>, sheet: &str) -> PyResult<Vec<Py<PyDict>>> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        let canonical = ws.name().to_string();
        ws.sparkline_groups()
            .iter()
            .map(|g| sparkline_group_to_py_dict(py, &canonical, g))
            .collect()
    }

    #[pyo3(signature = (sheet, r0 = 0, c0 = 0, r1 = 100, c1 = 50))]
    pub fn evaluate_sparkline_viewport(
        &self,
        py: Python<'_>,
        sheet: &str,
        r0: u32,
        c0: u16,
        r1: u32,
        c1: u16,
    ) -> PyResult<Py<PyDict>> {
        let vis = self
            .workbook
            .evaluate_sparkline_viewport(sheet, r0, c0, r1, c1)
            .map_err(to_py_err)?;
        let out = PyDict::new(py);
        for (coord, cell_vis) in vis {
            out.set_item(coord, sparkline_visual_to_py_dict(py, &cell_vis)?)?;
        }
        Ok(out.unbind())
    }

    #[pyo3(signature = (sheet, r0 = 0, c0 = 0, r1 = 100, c1 = 50))]
    pub fn evaluate_image_viewport(
        &self,
        py: Python<'_>,
        sheet: &str,
        r0: u32,
        c0: u16,
        r1: u32,
        c1: u16,
    ) -> PyResult<Py<PyDict>> {
        let entries = self
            .workbook
            .evaluate_image_viewport(sheet, r0, c0, r1, c1)
            .map_err(to_py_err)?;
        let out = PyDict::new(py);
        for (row, col, entry) in entries {
            out.set_item((row, col), image_viewport_entry_to_py_dict(py, &entry)?)?;
        }
        Ok(out.unbind())
    }

    // ---- Phase 7: Page Setup, Page Breaks, Header/Footer & Sheet Views ----

    pub fn get_page_setup(&self, py: Python<'_>, sheet: &str) -> PyResult<Py<PyDict>> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        page_setup_to_py_dict(py, ws.page_setup())
    }

    pub fn set_page_setup(
        &mut self,
        py: Python<'_>,
        sheet: &str,
        patch: &Bound<'_, PyAny>,
    ) -> PyResult<()> {
        let json_str = if let Ok(s) = patch.extract::<String>() {
            s
        } else {
            py.import("json")?
                .call_method1("dumps", (patch,))?
                .extract::<String>()?
        };
        let parsed = PageSetupPatch::from_json(&json_str).map_err(to_py_err)?;
        let current = self.workbook.sheet(sheet).map_err(to_py_err)?.page_setup();
        let next = parsed.apply_to(current).map_err(to_py_err)?;
        self.history
            .execute(
                Box::new(UpdatePageSetupCommand::new(sheet, next)),
                &mut self.workbook,
            )
            .map_err(to_py_err)
    }

    #[pyo3(signature = (sheet, page, total_pages, workbook_name = "Book1.xlsx", file_path = None, now = None, page_sequence = None))]
    #[allow(clippy::too_many_arguments)]
    pub fn format_header_footer(
        &self,
        py: Python<'_>,
        sheet: &str,
        page: u32,
        total_pages: u32,
        workbook_name: &str,
        file_path: Option<&str>,
        now: Option<(i32, u8, u8, u8, u8, u8)>,
        page_sequence: Option<u32>,
    ) -> PyResult<Py<PyDict>> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        let canonical = ws.name();
        let ts = now.map(
            |(year, month, day, hour, minute, second)| HeaderFooterTimestamp {
                year,
                month,
                day,
                hour,
                minute,
                second,
            },
        );
        let seq = page_sequence.unwrap_or(page);
        let formatted = format_header_footer_sections_with_sequence(
            &ws.page_setup().header_footer,
            seq,
            page,
            total_pages,
            workbook_name,
            canonical,
            file_path,
            ts.as_ref(),
        );
        let d = PyDict::new(py);
        d.set_item("header", hf_line_to_py_dict(py, &formatted.header)?)?;
        d.set_item("footer", hf_line_to_py_dict(py, &formatted.footer)?)?;
        Ok(d.unbind())
    }

    #[staticmethod]
    pub fn list_paper_sizes(py: Python<'_>) -> PyResult<Vec<Py<PyDict>>> {
        let mut out = Vec::with_capacity(PaperSize::all_variants().len());
        for &ps in PaperSize::all_variants() {
            let (w_in, h_in) = ps.dimensions_inches();
            let d = PyDict::new(py);
            d.set_item("name", ps.as_str())?;
            d.set_item("typelib_name", ps.typelib_name())?;
            d.set_item("code", ps.to_typelib_i32())?;
            d.set_item("display_name", ps.display_name())?;
            d.set_item("width_in", w_in)?;
            d.set_item("height_in", h_in)?;
            out.push(d.unbind());
        }
        Ok(out)
    }

    pub fn get_print_area(&self, sheet: &str) -> PyResult<Vec<(u32, u16, u32, u16)>> {
        let areas = self.workbook.get_print_area(sheet).map_err(to_py_err)?;
        Ok(areas
            .into_iter()
            .map(|(tl, br)| (tl.row, tl.col, br.row, br.col))
            .collect())
    }

    pub fn parse_print_area_str(
        &self,
        sheet: &str,
        raw: &str,
    ) -> PyResult<Vec<(u32, u16, u32, u16)>> {
        let areas = self
            .workbook
            .parse_print_area_str(sheet, raw)
            .map_err(to_py_err)?;
        Ok(areas
            .into_iter()
            .map(|(tl, br)| (tl.row, tl.col, br.row, br.col))
            .collect())
    }

    #[pyo3(signature = (sheet, areas = None))]
    pub fn set_print_area(
        &mut self,
        sheet: &str,
        areas: Option<Vec<(u32, u16, u32, u16)>>,
    ) -> PyResult<()> {
        let parsed = match areas {
            Some(list) => {
                let mut coords = Vec::with_capacity(list.len());
                for (r0, c0, r1, c1) in list {
                    let tl = CellCoord::new(r0.min(r1), c0.min(c1)).map_err(to_py_err)?;
                    let br = CellCoord::new(r0.max(r1), c0.max(c1)).map_err(to_py_err)?;
                    coords.push((tl, br));
                }
                Some(coords)
            }
            None => None,
        };
        self.history
            .execute(
                Box::new(SetPrintAreaCommand::new(sheet, parsed)),
                &mut self.workbook,
            )
            .map_err(to_py_err)
    }

    pub fn get_print_titles(&self, py: Python<'_>, sheet: &str) -> PyResult<Py<PyDict>> {
        let titles = self.workbook.get_print_titles(sheet).map_err(to_py_err)?;
        let d = PyDict::new(py);
        d.set_item("row_range", titles.row_range)?;
        d.set_item("col_range", titles.col_range)?;
        Ok(d.unbind())
    }

    #[pyo3(signature = (sheet, row_range = None, col_range = None))]
    pub fn set_print_titles(
        &mut self,
        sheet: &str,
        row_range: Option<(u32, u32)>,
        col_range: Option<(u16, u16)>,
    ) -> PyResult<()> {
        let spec = PrintTitlesSpec {
            row_range,
            col_range,
        };
        self.history
            .execute(
                Box::new(SetPrintTitlesCommand::new(sheet, spec)),
                &mut self.workbook,
            )
            .map_err(to_py_err)
    }

    pub fn get_page_breaks(&self, py: Python<'_>, sheet: &str) -> PyResult<Py<PyDict>> {
        let res = compute_print_pages(&self.workbook, sheet).map_err(to_py_err)?;
        let d = PyDict::new(py);
        d.set_item("manual_rows", res.manual_row_breaks)?;
        d.set_item("manual_cols", res.manual_col_breaks)?;
        d.set_item("auto_rows", res.auto_row_breaks)?;
        d.set_item("auto_cols", res.auto_col_breaks)?;
        Ok(d.unbind())
    }

    #[pyo3(signature = (sheet, axis, index, enabled = None))]
    pub fn set_manual_page_break(
        &mut self,
        sheet: &str,
        axis: &str,
        index: u32,
        enabled: Option<bool>,
    ) -> PyResult<()> {
        let cmd = match axis.trim().to_ascii_lowercase().as_str() {
            "row" | "rows" | "horizontal" => {
                ToggleManualPageBreakCommand::row(sheet, index, enabled)
            }
            "col" | "cols" | "column" | "columns" | "vertical" => {
                let col = u16::try_from(index).map_err(|_| {
                    to_py_err(GridError::ColOutOfBounds {
                        col: u16::MAX,
                        max: MAX_COLS,
                    })
                })?;
                ToggleManualPageBreakCommand::col(sheet, col, enabled)
            }
            other => {
                return Err(PyValueError::new_err(format!(
                    "unknown page break axis '{other}', expected 'row' or 'col'"
                )))
            }
        };
        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)
    }

    pub fn reset_all_page_breaks(&mut self, sheet: &str) -> PyResult<()> {
        self.history
            .execute(
                Box::new(ResetAllPageBreaksCommand::new(sheet)),
                &mut self.workbook,
            )
            .map_err(to_py_err)
    }

    #[pyo3(signature = (sheet, print_areas = None))]
    pub fn compute_print_pages(
        &self,
        py: Python<'_>,
        sheet: &str,
        print_areas: Option<Vec<(u32, u16, u32, u16)>>,
    ) -> PyResult<Py<PyDict>> {
        let areas_vec = print_areas.map(|rects| {
            rects
                .into_iter()
                .map(|(r0, c0, r1, c1)| ((r0, c0), (r1, c1)))
                .collect::<Vec<_>>()
        });
        let res = compute_print_pages_with_areas(&self.workbook, sheet, areas_vec.as_deref())
            .map_err(to_py_err)?;
        pagination_to_py_dict(py, &res)
    }

    pub fn get_window_view(&self, py: Python<'_>, sheet: &str) -> PyResult<Py<PyDict>> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        let d = PyDict::new(py);
        d.set_item("view_mode", ws.window_view().as_str())?;
        d.set_item("view_mode_code", ws.window_view().to_typelib_i32())?;
        d.set_item("show_gridlines", ws.show_gridlines())?;
        d.set_item("show_headings", ws.show_headings())?;
        d.set_item("right_to_left", ws.right_to_left())?;
        Ok(d.unbind())
    }

    #[pyo3(signature = (sheet, view_mode = None, show_gridlines = None, show_headings = None, right_to_left = None))]
    pub fn set_window_view(
        &mut self,
        sheet: &str,
        view_mode: Option<&Bound<'_, PyAny>>,
        show_gridlines: Option<bool>,
        show_headings: Option<bool>,
        right_to_left: Option<bool>,
    ) -> PyResult<()> {
        let parsed_view = view_mode.map(parse_window_view_py).transpose()?;
        self.history
            .execute(
                Box::new(SetWindowViewCommand::with_rtl(
                    sheet,
                    parsed_view,
                    show_gridlines,
                    show_headings,
                    right_to_left,
                )),
                &mut self.workbook,
            )
            .map_err(to_py_err)
    }

    pub fn list_custom_views(&self, py: Python<'_>) -> PyResult<Vec<Py<PyDict>>> {
        let mut out = Vec::with_capacity(self.workbook.custom_views().len());
        for cv in self.workbook.custom_views() {
            out.push(custom_view_to_py_dict(py, cv)?);
        }
        Ok(out)
    }

    #[pyo3(signature = (
        name,
        active_sheet,
        include_print_settings = true,
        include_hidden_rows_cols_filter = true,
        sheet_ui_meta = None
    ))]
    pub fn save_custom_view(
        &mut self,
        py: Python<'_>,
        name: &str,
        active_sheet: &str,
        include_print_settings: bool,
        include_hidden_rows_cols_filter: bool,
        sheet_ui_meta: Option<&Bound<'_, PyDict>>,
    ) -> PyResult<Py<PyDict>> {
        let ui_meta = match sheet_ui_meta {
            Some(d) => parse_sheet_ui_meta_py(d)?,
            None => HashMap::new(),
        };
        let cv = self
            .workbook
            .capture_custom_view(
                name,
                active_sheet,
                include_print_settings,
                include_hidden_rows_cols_filter,
                &ui_meta,
            )
            .map_err(to_py_err)?;
        self.history
            .execute(
                Box::new(SaveCustomViewCommand::new(cv.clone())),
                &mut self.workbook,
            )
            .map_err(to_py_err)?;
        let saved = self.workbook.custom_view(&cv.name).cloned().unwrap_or(cv);
        custom_view_to_py_dict(py, &saved)
    }

    pub fn show_custom_view(&mut self, py: Python<'_>, name: &str) -> PyResult<Py<PyDict>> {
        let view = self.workbook.custom_view(name).cloned().ok_or_else(|| {
            to_py_err(GridError::InvalidPageSetup(format!(
                "Custom view '{name}' not found"
            )))
        })?;
        self.history
            .execute(
                Box::new(ApplyCustomViewCommand::new(&view.name)),
                &mut self.workbook,
            )
            .map_err(to_py_err)?;
        self.workbook.eval_if_auto();
        custom_view_to_py_dict(py, &view)
    }

    pub fn delete_custom_view(&mut self, name: &str) -> PyResult<()> {
        self.history
            .execute(
                Box::new(DeleteCustomViewCommand::new(name)),
                &mut self.workbook,
            )
            .map_err(to_py_err)
    }

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (
        sheet,
        password = None,
        legacy_hash = false,
        objects = true,
        scenarios = true,
        allow_select_locked_cells = true,
        allow_select_unlocked_cells = true,
        allow_format_cells = false,
        allow_format_columns = false,
        allow_format_rows = false,
        allow_insert_columns = false,
        allow_insert_rows = false,
        allow_insert_hyperlinks = false,
        allow_delete_columns = false,
        allow_delete_rows = false,
        allow_sort = false,
        allow_auto_filter = false,
        allow_pivot_tables = false,
        protect_contents = true
    ))]
    pub fn protect_sheet(
        &mut self,
        sheet: &str,
        password: Option<&str>,
        legacy_hash: bool,
        objects: bool,
        scenarios: bool,
        allow_select_locked_cells: bool,
        allow_select_unlocked_cells: bool,
        allow_format_cells: bool,
        allow_format_columns: bool,
        allow_format_rows: bool,
        allow_insert_columns: bool,
        allow_insert_rows: bool,
        allow_insert_hyperlinks: bool,
        allow_delete_columns: bool,
        allow_delete_rows: bool,
        allow_sort: bool,
        allow_auto_filter: bool,
        allow_pivot_tables: bool,
        protect_contents: bool,
    ) -> PyResult<()> {
        let password_verifier = match password {
            Some(pw) if !pw.is_empty() => Some(if legacy_hash {
                PasswordVerifier::legacy_from_password(pw)
            } else {
                PasswordVerifier::sha512_from_password(pw).map_err(to_py_err)?
            }),
            _ => None,
        };
        let sp = SheetProtection {
            sheet: protect_contents,
            objects,
            scenarios,
            allow_select_locked_cells,
            allow_select_unlocked_cells,
            allow_format_cells,
            allow_format_columns,
            allow_format_rows,
            allow_insert_columns,
            allow_insert_rows,
            allow_insert_hyperlinks,
            allow_delete_columns,
            allow_delete_rows,
            allow_sort,
            allow_auto_filter,
            allow_pivot_tables,
            password_verifier,
        };
        self.history
            .execute(
                Box::new(ProtectSheetCommand::new(sheet, sp)),
                &mut self.workbook,
            )
            .map_err(to_py_err)
    }

    #[pyo3(signature = (sheet, password = None))]
    pub fn unprotect_sheet(&mut self, sheet: &str, password: Option<&str>) -> PyResult<()> {
        self.history
            .execute(
                Box::new(UnprotectSheetCommand::new(
                    sheet,
                    password.map(str::to_owned),
                )),
                &mut self.workbook,
            )
            .map_err(to_py_err)
    }

    pub fn set_protected_ranges(&mut self, sheet: &str, ranges: &Bound<'_, PyAny>) -> PyResult<()> {
        let existing_ranges: Vec<ProtectedRange> = self
            .workbook
            .sheet(sheet)
            .map(|ws| ws.protected_ranges().to_vec())
            .unwrap_or_default();
        let parsed = parse_protected_ranges_py_with_existing(ranges, &existing_ranges)?;
        self.history
            .execute(
                Box::new(SetProtectedRangesCommand::new(sheet, parsed)),
                &mut self.workbook,
            )
            .map_err(to_py_err)
    }

    pub fn get_protected_ranges(&self, py: Python<'_>, sheet: &str) -> PyResult<Vec<Py<PyDict>>> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        let mut out = Vec::with_capacity(ws.protected_ranges().len());
        for pr in ws.protected_ranges() {
            out.push(protected_range_to_py_dict(py, pr, ws)?);
        }
        Ok(out)
    }

    pub fn unlock_protected_range(
        &mut self,
        sheet: &str,
        title: &str,
        password: &str,
    ) -> PyResult<()> {
        self.workbook
            .unlock_protected_range(sheet, title, password)
            .map_err(to_py_err)
    }

    #[pyo3(signature = (password = None, lock_structure = true, lock_windows = false, lock_revision = false, legacy_hash = false))]
    pub fn protect_workbook(
        &mut self,
        password: Option<&str>,
        lock_structure: bool,
        lock_windows: bool,
        lock_revision: bool,
        legacy_hash: bool,
    ) -> PyResult<()> {
        let password_verifier = match password {
            Some(pw) if !pw.is_empty() => Some(if legacy_hash {
                PasswordVerifier::legacy_from_password(pw)
            } else {
                PasswordVerifier::sha512_from_password(pw).map_err(to_py_err)?
            }),
            _ => None,
        };
        let wp = WorkbookProtection {
            lock_structure,
            lock_windows,
            lock_revision,
            password_verifier,
            revisions_password_verifier: None,
        };
        self.history
            .execute(
                Box::new(ProtectWorkbookCommand::new(wp)),
                &mut self.workbook,
            )
            .map_err(to_py_err)
    }

    #[pyo3(signature = (password = None))]
    pub fn unprotect_workbook(&mut self, password: Option<&str>) -> PyResult<()> {
        self.history
            .execute(
                Box::new(UnprotectWorkbookCommand::new(password.map(str::to_owned))),
                &mut self.workbook,
            )
            .map_err(to_py_err)
    }

    #[pyo3(signature = (read_only_recommended = false, user_name = None, password = None, legacy_hash = false))]
    pub fn set_file_sharing(
        &mut self,
        read_only_recommended: bool,
        user_name: Option<&str>,
        password: Option<&str>,
        legacy_hash: bool,
    ) -> PyResult<()> {
        let password_verifier = match password {
            Some(pw) if !pw.is_empty() => Some(if legacy_hash {
                PasswordVerifier::legacy_from_password(pw)
            } else {
                PasswordVerifier::sha512_from_password(pw).map_err(to_py_err)?
            }),
            _ => None,
        };
        let spec = FileSharingSpec {
            read_only_recommended,
            user_name: user_name
                .map(|s| s.trim().to_string())
                .filter(|s| !s.is_empty()),
            password_verifier,
        };
        self.workbook.set_file_sharing(Some(spec));
        Ok(())
    }

    pub fn clear_file_sharing(&mut self) {
        self.workbook.set_file_sharing(None);
    }

    pub fn get_protection_status(&self, py: Python<'_>, sheet: &str) -> PyResult<Py<PyDict>> {
        protection_status_to_py_dict(py, &self.workbook, sheet)
    }

    pub fn is_cell_editable(&self, sheet: &str, row: u32, col: u16) -> PyResult<bool> {
        self.workbook
            .is_cell_editable(sheet, row, col)
            .map_err(to_py_err)
    }

    pub fn is_cell_formula_hidden(&self, sheet: &str, row: u32, col: u16) -> PyResult<bool> {
        self.workbook
            .is_cell_formula_hidden(sheet, row, col)
            .map_err(to_py_err)
    }

    pub fn ensure_range_selectable(
        &self,
        sheet: &str,
        r0: u32,
        c0: u16,
        r1: u32,
        c1: u16,
    ) -> PyResult<()> {
        let tl = CellCoord::new(r0, c0).map_err(to_py_err)?;
        let br = CellCoord::new(r1, c1).map_err(to_py_err)?;
        self.workbook
            .ensure_range_selectable(sheet, tl, br)
            .map_err(to_py_err)
    }

    pub fn get_cell_protection(
        &self,
        py: Python<'_>,
        sheet: &str,
        row: u32,
        col: u16,
    ) -> PyResult<Py<PyDict>> {
        let prot = self
            .workbook
            .get_cell_style(sheet, row, col)
            .map_err(to_py_err)?
            .protection;
        let d = PyDict::new(py);
        d.set_item("locked", prot.locked)?;
        d.set_item("hidden", prot.hidden)?;
        Ok(d.unbind())
    }

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (sheet, start_row, start_col, end_row, end_col, locked = None, hidden = None))]
    pub fn set_cell_protection(
        &mut self,
        sheet: &str,
        start_row: u32,
        start_col: u16,
        end_row: u32,
        end_col: u16,
        locked: Option<bool>,
        hidden: Option<bool>,
    ) -> PyResult<()> {
        let tl = CellCoord::new(start_row, start_col).map_err(to_py_err)?;
        let br = CellCoord::new(end_row, end_col).map_err(to_py_err)?;
        let patch = StylePatch {
            protection: Some(Some(ProtectionPatch { locked, hidden })),
            ..StylePatch::default()
        };
        self.history
            .execute(
                Box::new(SetStyleCommand::range(sheet, tl, br, patch)),
                &mut self.workbook,
            )
            .map_err(to_py_err)
    }

    pub fn get_sheet_visibility(&self, sheet: &str) -> PyResult<String> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        Ok(ws.visibility().as_ooxml_str().to_string())
    }

    pub fn set_sheet_visibility(&mut self, sheet: &str, visibility: &str) -> PyResult<()> {
        let canonical = self
            .workbook
            .sheet(sheet)
            .map_err(to_py_err)?
            .name()
            .to_string();
        let vis = SheetVisibility::parse_api(visibility).map_err(to_py_err)?;
        self.workbook
            .set_sheet_visibility(sheet, vis)
            .map_err(to_py_err)?;
        if self.history.is_macro_recording() {
            self.history.record_direct_macro_action(MacroAction::new(
                MacroActionKind::SetSheetVisibility {
                    sheet: canonical.clone(),
                    visibility: vis.as_ooxml_str().to_string(),
                },
                Some(canonical),
                None,
                format!("Set Sheet Visibility ({})", vis.as_ooxml_str()),
            ));
        }
        Ok(())
    }

    pub fn move_sheet(&mut self, sheet: &str, new_index: usize) -> PyResult<()> {
        let canonical = self
            .workbook
            .sheet(sheet)
            .map_err(to_py_err)?
            .name()
            .to_string();
        let old_index = self
            .workbook
            .move_sheet(sheet, new_index)
            .map_err(to_py_err)?;
        if self.history.is_macro_recording() {
            self.history.record_direct_macro_action(MacroAction::new(
                MacroActionKind::MoveSheet {
                    sheet: canonical.clone(),
                    old_index,
                    new_index,
                },
                Some(canonical),
                None,
                format!("Move Sheet to index {new_index}"),
            ));
        }
        Ok(())
    }

    #[pyo3(signature = (sheet, target_index, tab_color, hidden_row_ranges, hidden_col_ranges))]
    pub fn apply_duplicate_redo_metadata(
        &mut self,
        sheet: &str,
        target_index: Option<usize>,
        tab_color: Option<u32>,
        hidden_row_ranges: Vec<(u32, u32)>,
        hidden_col_ranges: Vec<(u16, u16)>,
    ) -> PyResult<()> {
        self.workbook
            .with_protection_bypass(|wb| -> Result<(), GridError> {
                if let Some(idx) = target_index {
                    wb.move_sheet(sheet, idx)?;
                }
                if let Some(rgb) = tab_color {
                    wb.set_tab_color(sheet, Some(rgb))?;
                }
                for (r0, r1) in hidden_row_ranges {
                    wb.set_rows_hidden_range(sheet, r0, r1, true)?;
                }
                for (c0, c1) in hidden_col_ranges {
                    wb.set_cols_hidden_range(sheet, c0, c1, true)?;
                }
                Ok(())
            })
            .map_err(to_py_err)
    }

    // ------------------------------------------------------------------------
    // Phase 8 Task 1: Macro Recorder & COM Object Model Helpers
    // ------------------------------------------------------------------------

    pub fn start_macro_recording(&mut self) {
        self.history.start_macro_recording();
    }

    pub fn stop_macro_recording(&mut self) -> String {
        self.history.stop_macro_recording()
    }

    pub fn is_macro_recording(&self) -> bool {
        self.history.is_macro_recording()
    }

    pub fn export_recorded_macro_script(&self) -> String {
        self.history.export_recorded_macro_script()
    }

    pub fn clear_recorded_macro(&mut self) {
        self.history.clear_recorded_macro();
    }

    pub fn recorded_macro_actions(&self, py: Python<'_>) -> PyResult<Vec<Py<PyDict>>> {
        let actions = self.history.recorded_macro_actions();
        let mut out = Vec::with_capacity(actions.len());
        for act in actions {
            let d = PyDict::new(py);
            let kind_json = serde_json::to_string(&act.kind)
                .map_err(|e| PyValueError::new_err(e.to_string()))?;
            let kind_type = serde_json::to_value(&act.kind)
                .ok()
                .and_then(|v| v.get("type").and_then(|t| t.as_str()).map(str::to_owned))
                .unwrap_or_else(|| "unknown".to_string());
            d.set_item("type", kind_type)?;
            d.set_item("sheet", act.sheet.as_deref())?;
            d.set_item("target", act.target.as_deref())?;
            d.set_item("description", &act.description)?;
            d.set_item("kind_json", kind_json)?;
            out.push(d.unbind());
        }
        Ok(out)
    }

    pub fn find_end_cell(
        &self,
        sheet: &str,
        row: u32,
        col: u16,
        direction: &Bound<'_, PyAny>,
    ) -> PyResult<(u32, u16)> {
        let dir = parse_end_direction_py(direction)?;
        let start = CellCoord::new(row, col).map_err(to_py_err)?;
        let res = self
            .workbook
            .find_end_coord(sheet, start, dir)
            .map_err(to_py_err)?;
        Ok((res.row, res.col))
    }

    pub fn evaluate_expression(
        &self,
        py: Python<'_>,
        sheet: &str,
        expr: &str,
    ) -> PyResult<PyObject> {
        let val = self
            .workbook
            .evaluate_expression(sheet, expr)
            .map_err(to_py_err)?;
        eval_value_to_py(py, val)
    }

    pub fn call_worksheet_function(
        &self,
        py: Python<'_>,
        sheet: &str,
        name: &str,
        args: Vec<Bound<'_, PyAny>>,
    ) -> PyResult<PyObject> {
        let mut expr_args = Vec::with_capacity(args.len());
        for arg in &args {
            expr_args.push(py_arg_to_expr(arg)?);
        }
        let val = self
            .workbook
            .call_worksheet_function(sheet, name, &expr_args)
            .map_err(to_py_err)?;
        eval_value_to_py(py, val)
    }

    // ------------------------------------------------------------------------
    // Phase 8 Task 2: VBA Project & Sandboxed UDFs + Native XLL Add-Ins
    // ------------------------------------------------------------------------

    pub fn vba_project_info(&self, py: Python<'_>) -> PyResult<PyObject> {
        match self.workbook.vba_project_info() {
            Some(info) => Ok(vba_project_to_py_dict(py, info)?.into_any()),
            None => Ok(py.None()),
        }
    }

    pub fn list_vba_modules(&self, py: Python<'_>) -> PyResult<Vec<Py<PyDict>>> {
        self.workbook
            .list_vba_modules()
            .into_iter()
            .map(|m| vba_module_to_py_dict(py, m))
            .collect()
    }

    pub fn get_vba_module_source(&self, name: &str) -> PyResult<String> {
        self.workbook.get_vba_module_source(name).map_err(to_py_err)
    }

    #[pyo3(signature = (name, kind = "Standard", source = ""))]
    pub fn set_vba_source_module(&mut self, name: &str, kind: &str, source: &str) -> PyResult<()> {
        let mod_kind = vba::VbaModuleKind::parse_flexible(kind).map_err(to_py_err)?;
        let cmd = SetVbaModuleCommand::new(name, mod_kind, source);
        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)
    }

    pub fn remove_vba_module(&mut self, name: &str) -> PyResult<()> {
        let cmd = RemoveVbaModuleCommand::new(name);
        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)
    }

    #[pyo3(signature = (name, args = None))]
    pub fn eval_vba_function(
        &self,
        py: Python<'_>,
        name: &str,
        args: Option<Vec<Bound<'_, PyAny>>>,
    ) -> PyResult<PyObject> {
        let mut eval_args = Vec::new();
        if let Some(arg_list) = args {
            eval_args.reserve(arg_list.len());
            for a in &arg_list {
                eval_args.push(py_any_to_eval_value(a)?);
            }
        }
        let val = self
            .workbook
            .eval_vba_function_opts(name, &eval_args)
            .map_err(to_py_err)?;
        eval_value_to_py(py, val)
    }

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (
        proc_name,
        args = None,
        active_sheet = None,
        module_name = None,
        target_sheet = None,
        target_range = None,
        form_controls = None,
        form_control_meta = None,
        sheet_arg = None,
        input_box_callback = None,
        trusted_external_com = false,
        fso_allowed_roots = None,
        external_com_handler = None,
    ))]
    pub fn run_vba_macro(
        &mut self,
        py: Python<'_>,
        proc_name: &str,
        args: Option<Vec<Bound<'_, PyAny>>>,
        active_sheet: Option<String>,
        module_name: Option<String>,
        target_sheet: Option<String>,
        target_range: Option<(u32, u16, u32, u16)>,
        form_controls: Option<HashMap<String, String>>,
        form_control_meta: Option<Bound<'_, PyDict>>,
        sheet_arg: Option<String>,
        input_box_callback: Option<Bound<'_, PyAny>>,
        trusted_external_com: bool,
        fso_allowed_roots: Option<Vec<String>>,
        external_com_handler: Option<Bound<'_, PyAny>>,
    ) -> PyResult<Py<PyDict>> {
        let mut eval_args = Vec::new();
        if let Some(arg_list) = args {
            eval_args.reserve(arg_list.len());
            for a in &arg_list {
                eval_args.push(py_any_to_eval_value(a)?);
            }
        }
        let parsed_form_meta = form_control_meta
            .as_ref()
            .map(py_dict_to_form_ctrl_meta)
            .transpose()?;
        let range_target = target_range.map(|(r0, c0, r1, c1)| {
            let sh = target_sheet
                .clone()
                .or_else(|| active_sheet.clone())
                .or_else(|| {
                    self.workbook
                        .sheet_names()
                        .first()
                        .map(|s| (*s).to_string())
                })
                .unwrap_or_else(|| "Sheet1".to_string());
            (sh, r0, c0, r1, c1)
        });
        let sink: std::sync::Arc<std::sync::Mutex<Option<VbaMacroOutput>>> =
            std::sync::Arc::new(std::sync::Mutex::new(None));
        let root_paths: Vec<std::path::PathBuf> = fso_allowed_roots
            .unwrap_or_default()
            .into_iter()
            .map(std::path::PathBuf::from)
            .collect();
        let cmd = RunVbaMacroCommand::new(proc_name, eval_args, active_sheet)
            .with_module(module_name)
            .with_sheet_arg(sheet_arg)
            .with_range_target(range_target)
            .with_form_controls(form_controls)
            .with_form_control_meta(parsed_form_meta)
            .with_input_box_cb(py_any_to_input_box_fn(input_box_callback))
            .with_trusted_external_com(trusted_external_com)
            .with_fso_allowed_roots(root_paths)
            .with_external_com_cb(py_any_to_external_com_fn(external_com_handler))
            .with_output_sink(sink.clone());
        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)?;
        let out = sink
            .lock()
            .ok()
            .and_then(|mut g| g.take())
            .unwrap_or(VbaMacroOutput {
                value: None,
                logs: Vec::new(),
                changed_cells: 0,
                form_controls: HashMap::new(),
                form_control_meta: HashMap::new(),
                shown_forms: Vec::new(),
                unloaded: false,
                out_args: Vec::new(),
                enable_events_final: true,
            });
        let cancelled = out
            .out_args
            .last()
            .and_then(|a| a.as_ref())
            .is_some_and(|ev| matches!(ev, EvalValue::Scalar(CellValue::Bool(true))));
        let mut args_py = Vec::with_capacity(out.out_args.len());
        for a in out.out_args {
            args_py.push(match a {
                Some(ev) => eval_value_to_py(py, ev)?,
                None => py.None(),
            });
        }
        let d = PyDict::new(py);
        let py_val = match out.value {
            Some(ev) => eval_value_to_py(py, ev)?,
            None => py.None(),
        };
        d.set_item("value", py_val)?;
        d.set_item("logs", out.logs)?;
        d.set_item("changed_cells", out.changed_cells)?;
        d.set_item("form_controls", out.form_controls)?;
        d.set_item(
            "form_control_meta",
            form_ctrl_meta_to_py_dict(py, &out.form_control_meta)?,
        )?;
        d.set_item("shown_forms", out.shown_forms)?;
        d.set_item("unloaded", out.unloaded)?;
        d.set_item("args", args_py)?;
        d.set_item("cancelled", cancelled)?;
        d.set_item("enable_events", out.enable_events_final)?;
        Ok(d.unbind())
    }

    pub fn has_vba_module_proc(&self, module_name: &str, proc_name: &str) -> bool {
        self.workbook.has_vba_module_proc(module_name, proc_name)
    }

    pub fn set_vba_userform_spec(&mut self, name: &str, spec: &Bound<'_, PyDict>) -> PyResult<()> {
        let caption: String = spec
            .get_item("caption")?
            .map(|v| v.extract::<String>())
            .transpose()?
            .unwrap_or_else(|| name.to_string());
        let width: i32 = spec
            .get_item("width")?
            .map(|v| v.extract::<i32>())
            .transpose()?
            .unwrap_or(340);
        let height: i32 = spec
            .get_item("height")?
            .map(|v| v.extract::<i32>())
            .transpose()?
            .unwrap_or(220);
        let mut controls = Vec::new();
        if let Some(raw_ctrls) = spec.get_item("controls")? {
            for item in raw_ctrls.try_iter()? {
                let cd = item?.downcast_into::<PyDict>()?;
                let cname: String = cd
                    .get_item("name")?
                    .ok_or_else(|| PyValueError::new_err("control dict missing 'name'"))?
                    .extract()?;
                let kind_raw: String = cd
                    .get_item("kind")?
                    .map(|v| v.extract::<String>())
                    .transpose()?
                    .unwrap_or_else(|| "Label".to_string());
                let c_cap: String = cd
                    .get_item("caption")?
                    .map(|v| v.extract::<String>())
                    .transpose()?
                    .unwrap_or_else(|| cname.clone());
                let c_val: String = cd
                    .get_item("value")?
                    .map(|v| v.extract::<String>())
                    .transpose()?
                    .unwrap_or_default();
                let left: i32 = cd
                    .get_item("left")?
                    .map(|v| v.extract())
                    .transpose()?
                    .unwrap_or(16);
                let top: i32 = cd
                    .get_item("top")?
                    .map(|v| v.extract())
                    .transpose()?
                    .unwrap_or(16);
                let c_w: i32 = cd
                    .get_item("width")?
                    .map(|v| v.extract())
                    .transpose()?
                    .unwrap_or(140);
                let c_h: i32 = cd
                    .get_item("height")?
                    .map(|v| v.extract())
                    .transpose()?
                    .unwrap_or(24);
                let items: Vec<String> = cd
                    .get_item("items")?
                    .map(|v| v.extract())
                    .transpose()?
                    .unwrap_or_default();
                let parent: Option<String> = cd
                    .get_item("parent")?
                    .map(|v| v.extract())
                    .transpose()?
                    .flatten();
                let page_index: Option<i32> = cd
                    .get_item("page_index")?
                    .map(|v| v.extract())
                    .transpose()?
                    .flatten();
                let min_val: Option<i32> = cd
                    .get_item("min_val")?
                    .map(|v| v.extract())
                    .transpose()?
                    .flatten();
                let max_val: Option<i32> = cd
                    .get_item("max_val")?
                    .map(|v| v.extract())
                    .transpose()?
                    .flatten();
                let small_change: Option<i32> = cd
                    .get_item("small_change")?
                    .map(|v| v.extract())
                    .transpose()?
                    .flatten();
                let large_change: Option<i32> = cd
                    .get_item("large_change")?
                    .map(|v| v.extract())
                    .transpose()?
                    .flatten();
                let picture_path: String = cd
                    .get_item("picture_path")?
                    .map(|v| v.extract())
                    .transpose()?
                    .unwrap_or_default();
                let picture_data_b64: String = cd
                    .get_item("picture_data_b64")?
                    .map(|v| v.extract())
                    .transpose()?
                    .unwrap_or_default();
                let picture_size_mode: i32 = cd
                    .get_item("picture_size_mode")?
                    .map(|v| v.extract())
                    .transpose()?
                    .unwrap_or(0);
                let enabled: bool = cd
                    .get_item("enabled")?
                    .map(|v| v.extract())
                    .transpose()?
                    .unwrap_or(true);
                let visible: bool = cd
                    .get_item("visible")?
                    .map(|v| v.extract())
                    .transpose()?
                    .unwrap_or(true);
                controls.push(vba::VbaUserFormControlSpec {
                    name: cname,
                    kind: vba::VbaUserFormControlKind::parse_flexible(&kind_raw),
                    caption: c_cap,
                    value: c_val,
                    left,
                    top,
                    width: c_w,
                    height: c_h,
                    items,
                    parent,
                    page_index,
                    min_val,
                    max_val,
                    small_change,
                    large_change,
                    picture_path,
                    picture_data_b64,
                    picture_size_mode,
                    enabled,
                    visible,
                });
            }
        }
        self.workbook
            .set_vba_userform_spec(
                name,
                vba::VbaUserFormSpec {
                    name: name.to_string(),
                    caption,
                    width,
                    height,
                    controls,
                },
            )
            .map_err(to_py_err)
    }

    pub fn format_vba_userform_source(&self, name: &str) -> PyResult<String> {
        self.workbook
            .format_vba_userform_source(name)
            .map_err(to_py_err)
    }

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (
        proc_name,
        module_name = None,
        args = None,
        active_sheet = None,
        breakpoints = None,
        input_box_callback = None,
        pause_on_entry = true,
    ))]
    pub fn vba_debug_start(
        &mut self,
        py: Python<'_>,
        proc_name: &str,
        module_name: Option<String>,
        args: Option<Vec<Bound<'_, PyAny>>>,
        active_sheet: Option<String>,
        breakpoints: Option<Vec<(String, u32)>>,
        input_box_callback: Option<Bound<'_, PyAny>>,
        pause_on_entry: bool,
    ) -> PyResult<Py<PyDict>> {
        let proj = self
            .workbook
            .vba_project_info()
            .ok_or_else(|| {
                to_py_err(GridError::VbaError(
                    "no VBA project loaded in workbook".into(),
                ))
            })?
            .clone();
        let sheet = match active_sheet {
            Some(s) => self
                .workbook
                .sheet(&s)
                .map_err(to_py_err)?
                .name()
                .to_string(),
            None => self
                .workbook
                .sheet_names()
                .into_iter()
                .next()
                .ok_or_else(|| to_py_err(GridError::VbaError("workbook has no sheets".into())))?
                .to_string(),
        };
        let mut eval_args = Vec::new();
        if let Some(arg_list) = args {
            eval_args.reserve(arg_list.len());
            for a in &arg_list {
                eval_args.push(py_any_to_eval_value(a)?);
            }
        }
        let bps = breakpoints.unwrap_or_default();
        let sess = vba::debugger::VbaDebugSession::start(
            &proj,
            self.workbook.clone(),
            sheet,
            proc_name,
            module_name.as_deref(),
            &eval_args,
            &bps,
            py_any_to_input_box_fn(input_box_callback),
            pause_on_entry,
        )
        .map_err(to_py_err)?;
        let snap = sess.snapshot();
        self.vba_debug_session = Some(sess);
        debug_snapshot_to_py_dict(py, &snap)
    }

    pub fn vba_debug_set_breakpoints(&mut self, breakpoints: Vec<(String, u32)>) -> PyResult<()> {
        let sess = self
            .vba_debug_session
            .as_mut()
            .ok_or_else(|| to_py_err(GridError::VbaError("no active VBA debug session".into())))?;
        sess.set_breakpoints(&breakpoints);
        Ok(())
    }

    pub fn vba_debug_step_into(&mut self, py: Python<'_>) -> PyResult<Py<PyDict>> {
        let sess = self
            .vba_debug_session
            .as_mut()
            .ok_or_else(|| to_py_err(GridError::VbaError("no active VBA debug session".into())))?;
        let snap = sess.step_into();
        debug_snapshot_to_py_dict(py, &snap)
    }

    pub fn vba_debug_step_over(&mut self, py: Python<'_>) -> PyResult<Py<PyDict>> {
        let sess = self
            .vba_debug_session
            .as_mut()
            .ok_or_else(|| to_py_err(GridError::VbaError("no active VBA debug session".into())))?;
        let snap = sess.step_over();
        debug_snapshot_to_py_dict(py, &snap)
    }

    pub fn vba_debug_step_out(&mut self, py: Python<'_>) -> PyResult<Py<PyDict>> {
        let sess = self
            .vba_debug_session
            .as_mut()
            .ok_or_else(|| to_py_err(GridError::VbaError("no active VBA debug session".into())))?;
        let snap = sess.step_out();
        debug_snapshot_to_py_dict(py, &snap)
    }

    pub fn vba_debug_continue(&mut self, py: Python<'_>) -> PyResult<Py<PyDict>> {
        let sess = self
            .vba_debug_session
            .as_mut()
            .ok_or_else(|| to_py_err(GridError::VbaError("no active VBA debug session".into())))?;
        let snap = sess.continue_run();
        debug_snapshot_to_py_dict(py, &snap)
    }

    pub fn vba_debug_snapshot(&self, py: Python<'_>) -> PyResult<Py<PyDict>> {
        let sess = self
            .vba_debug_session
            .as_ref()
            .ok_or_else(|| to_py_err(GridError::VbaError("no active VBA debug session".into())))?;
        let snap = sess.snapshot();
        debug_snapshot_to_py_dict(py, &snap)
    }

    pub fn vba_debug_eval_immediate(&mut self, snippet: &str) -> PyResult<String> {
        let sess = self
            .vba_debug_session
            .as_mut()
            .ok_or_else(|| to_py_err(GridError::VbaError("no active VBA debug session".into())))?;
        sess.eval_immediate(snippet).map_err(to_py_err)
    }

    pub fn vba_debug_eval_watches(
        &mut self,
        py: Python<'_>,
        exprs: Vec<String>,
    ) -> PyResult<Vec<Py<PyDict>>> {
        let sess = self
            .vba_debug_session
            .as_mut()
            .ok_or_else(|| to_py_err(GridError::VbaError("no active VBA debug session".into())))?;
        let items = sess.eval_watches(&exprs);
        let mut out = Vec::with_capacity(items.len());
        for w in items {
            let d = PyDict::new(py);
            d.set_item("expr", &w.expr)?;
            d.set_item("value", &w.value)?;
            d.set_item("type_name", &w.type_name)?;
            d.set_item("error", w.error.as_deref())?;
            out.push(d.unbind());
        }
        Ok(out)
    }

    pub fn vba_debug_commit(&mut self, py: Python<'_>) -> PyResult<Py<PyDict>> {
        let sess = self
            .vba_debug_session
            .take()
            .ok_or_else(|| to_py_err(GridError::VbaError("no active VBA debug session".into())))?;
        let enable_events = sess.enable_events();
        let by_sheet = sess.host.pending_edits_by_sheet();
        let active_sh = Some(sess.host.active_sheet.clone());
        let logs = sess.host.logs;
        let cmd = RunVbaMacroCommand::from_buffered_edits(active_sh, by_sheet, logs.clone());
        let changed_cells = cmd.changed_cells;
        if changed_cells > 0 {
            self.history
                .execute(Box::new(cmd), &mut self.workbook)
                .map_err(to_py_err)?;
        }
        let d = PyDict::new(py);
        d.set_item("changed_cells", changed_cells)?;
        d.set_item("logs", logs)?;
        d.set_item("enable_events", enable_events)?;
        Ok(d.unbind())
    }

    pub fn vba_debug_stop(&mut self) {
        self.vba_debug_session = None;
    }

    pub fn load_xll_addin(&mut self, py: Python<'_>, path: &str) -> PyResult<Py<PyDict>> {
        let info = self
            .workbook
            .load_xll_addin(Path::new(path))
            .map_err(to_py_err)?;
        xll_addin_to_py_dict(py, &info)
    }

    pub fn unload_xll_addin(&mut self, path_or_name: &str) -> PyResult<()> {
        self.workbook
            .unload_xll_addin(path_or_name)
            .map_err(to_py_err)
    }

    pub fn list_xll_addins(&self, py: Python<'_>) -> PyResult<Vec<Py<PyDict>>> {
        self.workbook
            .list_xll_addins()
            .iter()
            .map(|a| xll_addin_to_py_dict(py, a))
            .collect()
    }

    // --- Power Pivot Relational Data Model & DAX Engine ---

    #[pyo3(signature = (table_name, sheet, top_left, bottom_right, has_headers = true))]
    pub fn import_sheet_to_data_model(
        &mut self,
        table_name: &str,
        sheet: &str,
        top_left: &Bound<'_, PyAny>,
        bottom_right: &Bound<'_, PyAny>,
        has_headers: bool,
    ) -> PyResult<()> {
        let tl = parse_coord_arg_py(top_left)?;
        let br = parse_coord_arg_py(bottom_right)?;
        let cmd = ImportDataModelTableCommand::from_range(table_name, sheet, tl, br, has_headers);
        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)
    }

    #[pyo3(signature = (table_name, headers, rows, source_sheet = None, source_ref = None))]
    pub fn add_data_model_table(
        &mut self,
        table_name: &str,
        headers: Vec<String>,
        rows: &Bound<'_, PyAny>,
        source_sheet: Option<String>,
        source_ref: Option<String>,
    ) -> PyResult<()> {
        let mut parsed_rows = Vec::new();
        for row_any in rows.try_iter()? {
            let row_any = row_any?;
            let mut row_vals = Vec::new();
            for cell_any in row_any.try_iter()? {
                row_vals.push(py_any_to_data_model_value(&cell_any?)?);
            }
            parsed_rows.push(row_vals);
        }
        let table = DataModelTable::new(table_name, headers, parsed_rows, source_sheet, source_ref)
            .map_err(to_py_err)?;
        let cmd = ImportDataModelTableCommand::from_table(table);
        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)
    }

    pub fn remove_data_model_table(&mut self, table_name: &str) -> PyResult<bool> {
        if self.workbook.data_model().table(table_name).is_none() {
            return Ok(false);
        }
        let cmd = RemoveDataModelTableCommand::new(table_name);
        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)?;
        Ok(true)
    }

    #[pyo3(signature = (from_table, from_column, to_table, to_column, active = true))]
    pub fn add_model_relationship(
        &mut self,
        from_table: &str,
        from_column: &str,
        to_table: &str,
        to_column: &str,
        active: bool,
    ) -> PyResult<()> {
        let rel = DataModelRelationship {
            from_table: from_table.to_string(),
            from_column: from_column.to_string(),
            to_table: to_table.to_string(),
            to_column: to_column.to_string(),
            active,
        };
        let cmd = AddRelationshipCommand::new(rel);
        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)
    }

    pub fn remove_model_relationship(
        &mut self,
        from_table: &str,
        from_column: &str,
        to_table: &str,
        to_column: &str,
    ) -> PyResult<bool> {
        let exists = self.workbook.data_model().relationships.iter().any(|r| {
            r.from_table.eq_ignore_ascii_case(from_table.trim())
                && r.from_column.eq_ignore_ascii_case(from_column.trim())
                && r.to_table.eq_ignore_ascii_case(to_table.trim())
                && r.to_column.eq_ignore_ascii_case(to_column.trim())
        });
        if !exists {
            return Ok(false);
        }
        let cmd = RemoveRelationshipCommand::new(from_table, from_column, to_table, to_column);
        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)?;
        Ok(true)
    }

    #[pyo3(signature = (name, table, expression, num_format = None))]
    pub fn set_dax_measure(
        &mut self,
        name: &str,
        table: &str,
        expression: &str,
        num_format: Option<String>,
    ) -> PyResult<()> {
        let m = DaxMeasure {
            name: name.to_string(),
            table: table.to_string(),
            expression: expression.to_string(),
            num_format,
        };
        let cmd = SetDaxMeasureCommand::new(m);
        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)
    }

    pub fn remove_dax_measure(&mut self, name: &str) -> PyResult<bool> {
        if self.workbook.data_model().measure(name).is_none() {
            return Ok(false);
        }
        let cmd = RemoveDaxMeasureCommand::new(name);
        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)?;
        Ok(true)
    }

    pub fn add_dax_calculated_column(
        &mut self,
        table_name: &str,
        col_name: &str,
        expression: &str,
    ) -> PyResult<()> {
        let cmd = AddDaxCalcColumnCommand::new(table_name, col_name, expression);
        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)
    }

    #[pyo3(signature = (expression, default_table = None, filters = None, scope_columns = None))]
    pub fn evaluate_dax(
        &self,
        py: Python<'_>,
        expression: &str,
        default_table: Option<&str>,
        filters: Option<&Bound<'_, PyAny>>,
        scope_columns: Option<&Bound<'_, PyAny>>,
    ) -> PyResult<PyObject> {
        let filter_specs = parse_dax_filters_py(filters, default_table)?;
        let scope_specs = parse_dax_scope_py(scope_columns, default_table)?;
        let val = self
            .workbook
            .data_model()
            .evaluate_dax_with_scope(expression, default_table, &filter_specs, &scope_specs)
            .map_err(to_py_err)?;
        data_model_value_to_py(py, &val)
    }

    #[pyo3(signature = (measure_name, filters = None, scope_columns = None))]
    pub fn evaluate_dax_measure(
        &self,
        py: Python<'_>,
        measure_name: &str,
        filters: Option<&Bound<'_, PyAny>>,
        scope_columns: Option<&Bound<'_, PyAny>>,
    ) -> PyResult<PyObject> {
        let default_tbl = self
            .workbook
            .data_model()
            .measure(measure_name)
            .map(|m| m.table.clone());
        let filter_specs = parse_dax_filters_py(filters, default_tbl.as_deref())?;
        let scope_specs = parse_dax_scope_py(scope_columns, default_tbl.as_deref())?;
        let val = self
            .workbook
            .data_model()
            .evaluate_measure_with_scope(measure_name, &filter_specs, &scope_specs)
            .map_err(to_py_err)?;
        data_model_value_to_py(py, &val)
    }

    pub fn get_data_model(&self, py: Python<'_>) -> PyResult<Py<PyDict>> {
        data_model_to_py_dict(py, self.workbook.data_model())
    }

    pub fn expand_model_fields(&self, base_table: &str) -> Vec<(String, String, String)> {
        self.workbook
            .data_model()
            .expand_related_field_map(base_table)
    }

    pub fn recalculate_data_model(&mut self) -> PyResult<usize> {
        let cmd = RecalculateDataModelCommand::new();
        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)?;
        // Query actual recalculated count directly after execution
        Ok(self
            .workbook
            .data_model()
            .tables
            .iter()
            .flat_map(|t| t.columns.iter())
            .filter(|c| c.calculated_expr.is_some())
            .count())
    }

    // =========================================================================
    // Phase 10E: Threaded Comments, Track Changes, Ink, Inspector & Root Rels
    // =========================================================================

    pub fn list_persons(&self, py: Python<'_>) -> PyResult<Vec<Py<PyDict>>> {
        self.workbook
            .persons()
            .iter()
            .map(|p| person_to_py_dict(py, p))
            .collect()
    }

    #[pyo3(signature = (display_name, user_id = None, provider_id = None))]
    pub fn ensure_person(
        &mut self,
        py: Python<'_>,
        display_name: &str,
        user_id: Option<&str>,
        provider_id: Option<&str>,
    ) -> PyResult<Py<PyDict>> {
        let p = self
            .workbook
            .ensure_person(display_name, user_id, provider_id);
        person_to_py_dict(py, &p)
    }

    #[pyo3(signature = (sheet, row, col, text, author = "User", parent_id = None, d_t = None))]
    #[allow(clippy::too_many_arguments)]
    pub fn add_threaded_comment(
        &mut self,
        sheet: &str,
        row: u32,
        col: u16,
        text: &str,
        author: &str,
        parent_id: Option<String>,
        d_t: Option<String>,
    ) -> PyResult<String> {
        let coord = CellCoord::new(row, col).map_err(to_py_err)?;
        let cmd = AddThreadedCommentCommand::new(sheet, coord, text, author, parent_id, d_t);
        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)?;
        Ok(self
            .workbook
            .sheet(sheet)
            .map_err(to_py_err)?
            .threaded_comments()
            .last()
            .map(|c| c.id.clone())
            .unwrap_or_default())
    }

    #[pyo3(signature = (sheet = None))]
    pub fn list_threaded_comments(
        &self,
        py: Python<'_>,
        sheet: Option<&str>,
    ) -> PyResult<Vec<Py<PyDict>>> {
        let mut out = Vec::new();
        if let Some(s) = sheet {
            let ws = self.workbook.sheet(s).map_err(to_py_err)?;
            for tc in ws.threaded_comments() {
                out.push(threaded_comment_to_py_dict(
                    py,
                    &self.workbook,
                    ws.name(),
                    tc,
                )?);
            }
        } else {
            for idx in 0..self.workbook.sheet_count() {
                let ws = self.workbook.sheet_by_index(idx);
                for tc in ws.threaded_comments() {
                    out.push(threaded_comment_to_py_dict(
                        py,
                        &self.workbook,
                        ws.name(),
                        tc,
                    )?);
                }
            }
        }
        Ok(out)
    }

    #[pyo3(signature = (sheet, comment_id, done = true))]
    pub fn resolve_threaded_comment(
        &mut self,
        sheet: &str,
        comment_id: &str,
        done: bool,
    ) -> PyResult<()> {
        let cmd = ResolveThreadedCommentCommand::new(sheet, comment_id, done);
        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)
    }

    pub fn delete_threaded_comment(&mut self, sheet: &str, comment_id: &str) -> PyResult<()> {
        let cmd = DeleteThreadedCommentCommand::new(sheet, comment_id);
        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)
    }

    pub fn is_change_tracking_enabled(&self) -> bool {
        self.workbook.is_change_tracking_enabled()
    }

    #[pyo3(signature = (enabled, author = None))]
    pub fn set_change_tracking_enabled(&mut self, enabled: bool, author: Option<&str>) {
        self.workbook.set_change_tracking_enabled(enabled, author);
    }

    pub fn change_tracking_author(&self) -> String {
        self.workbook.change_tracking_author().to_string()
    }

    pub fn list_change_log(&self, py: Python<'_>) -> PyResult<Vec<Py<PyDict>>> {
        self.workbook
            .change_log()
            .iter()
            .map(|e| change_log_entry_to_py_dict(py, e))
            .collect()
    }

    pub fn accept_change(&mut self, change_id: u64) -> PyResult<()> {
        let cmd = ReviewChangeCommand::new(ReviewChangeAction::AcceptOne(change_id));
        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)
    }

    pub fn reject_change(&mut self, change_id: u64) -> PyResult<()> {
        let cmd = ReviewChangeCommand::new(ReviewChangeAction::RejectOne(change_id));
        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)
    }

    pub fn accept_all_changes(&mut self) -> PyResult<()> {
        let cmd = ReviewChangeCommand::new(ReviewChangeAction::AcceptAll);
        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)
    }

    pub fn reject_all_changes(&mut self) -> PyResult<()> {
        let cmd = ReviewChangeCommand::new(ReviewChangeAction::RejectAll);
        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)
    }

    #[pyo3(signature = (sheet, points, pen_kind = "pen", color_rgb = 0x000000, width_px = 2.5, opacity = 1.0))]
    #[allow(clippy::too_many_arguments)]
    pub fn add_ink_stroke(
        &mut self,
        sheet: &str,
        points: Vec<(f64, f64)>,
        pen_kind: &str,
        color_rgb: u32,
        width_px: f64,
        opacity: f64,
    ) -> PyResult<u32> {
        let kind = InkPenKind::parse_str(pen_kind).map_err(to_py_err)?;
        let cmd = AddInkStrokeCommand::new(sheet, kind, color_rgb, width_px, opacity, points);
        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)?;
        Ok(self
            .workbook
            .sheet(sheet)
            .map_err(to_py_err)?
            .ink_strokes()
            .last()
            .map(|s| s.id)
            .unwrap_or(0))
    }

    pub fn list_ink_strokes(&self, py: Python<'_>, sheet: &str) -> PyResult<Vec<Py<PyDict>>> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        ws.ink_strokes()
            .iter()
            .map(|s| ink_stroke_to_py_dict(py, s))
            .collect()
    }

    pub fn remove_ink_stroke(&mut self, sheet: &str, stroke_id: u32) -> PyResult<bool> {
        let exists = self
            .workbook
            .sheet(sheet)
            .map_err(to_py_err)?
            .ink_strokes()
            .iter()
            .any(|s| s.id == stroke_id);
        if !exists {
            return Ok(false);
        }
        let cmd = RemoveInkStrokeCommand::new(sheet, stroke_id);
        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)?;
        Ok(true)
    }

    pub fn clear_ink_strokes(&mut self, sheet: &str) -> PyResult<()> {
        let cmd = ClearInkStrokesCommand::new(sheet);
        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)
    }

    pub fn inspect_document(&self, py: Python<'_>) -> PyResult<Py<PyDict>> {
        let s = self.workbook.inspect_document();
        let d = PyDict::new(py);
        d.set_item("comments_count", s.comments_count)?;
        d.set_item("threaded_comments_count", s.threaded_comments_count)?;
        d.set_item("persons_count", s.persons_count)?;
        d.set_item("ink_strokes_count", s.ink_strokes_count)?;
        d.set_item("track_changes_count", s.track_changes_count)?;
        d.set_item("hidden_sheets_count", s.hidden_sheets_count)?;
        d.set_item("hidden_rows_cols_count", s.hidden_rows_cols_count)?;
        d.set_item("xml_signatures_count", s.xml_signatures_count)?;
        d.set_item("custom_xml_parts_count", s.custom_xml_parts_count)?;
        d.set_item("doc_props_parts_count", s.doc_props_parts_count)?;
        d.set_item("has_vba_project", s.has_vba_project)?;
        Ok(d.unbind())
    }

    pub fn scrub_document(
        &mut self,
        py: Python<'_>,
        categories: Vec<String>,
    ) -> PyResult<Py<PyDict>> {
        let before = self.workbook.inspect_document();
        let cmd = ScrubDocumentCommand::new(categories.clone());
        self.history
            .execute(Box::new(cmd), &mut self.workbook)
            .map_err(to_py_err)?;
        let after = self.workbook.inspect_document();
        let d = PyDict::new(py);
        d.set_item(
            "comments",
            before.comments_count.saturating_sub(after.comments_count),
        )?;
        d.set_item(
            "threaded_comments",
            before
                .threaded_comments_count
                .saturating_sub(after.threaded_comments_count),
        )?;
        d.set_item(
            "ink",
            before
                .ink_strokes_count
                .saturating_sub(after.ink_strokes_count),
        )?;
        d.set_item(
            "track_changes",
            before
                .track_changes_count
                .saturating_sub(after.track_changes_count),
        )?;
        d.set_item(
            "hidden_sheets",
            before
                .hidden_sheets_count
                .saturating_sub(after.hidden_sheets_count),
        )?;
        d.set_item(
            "hidden_rows_cols",
            before
                .hidden_rows_cols_count
                .saturating_sub(after.hidden_rows_cols_count),
        )?;
        d.set_item(
            "xml_signatures",
            before
                .xml_signatures_count
                .saturating_sub(after.xml_signatures_count),
        )?;
        d.set_item(
            "doc_props",
            before
                .doc_props_parts_count
                .saturating_sub(after.doc_props_parts_count),
        )?;
        d.set_item(
            "custom_xml",
            before
                .custom_xml_parts_count
                .saturating_sub(after.custom_xml_parts_count),
        )?;
        Ok(d.unbind())
    }

    pub fn get_cell_raw_input(&self, sheet: &str, row: u32, col: u16) -> PyResult<Option<String>> {
        let coord = CellCoord::new(row, col).map_err(to_py_err)?;
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        Ok(self.workbook.format_record_input(ws.get_record(coord)))
    }

    #[pyo3(signature = (key, value=None))]
    pub fn set_document_property(&mut self, key: &str, value: Option<String>) -> PyResult<()> {
        self.workbook
            .set_document_property(key, value)
            .map_err(to_py_err)
    }

    pub fn get_document_properties(&self, py: Python<'_>) -> PyResult<Py<PyDict>> {
        let p = self.workbook.doc_properties();
        let d = PyDict::new(py);
        d.set_item("title", p.title.as_deref())?;
        d.set_item("subject", p.subject.as_deref())?;
        d.set_item("creator", p.creator.as_deref())?;
        d.set_item("keywords", p.keywords.as_deref())?;
        d.set_item("description", p.description.as_deref())?;
        d.set_item("category", p.category.as_deref())?;
        d.set_item("last_modified_by", p.last_modified_by.as_deref())?;
        d.set_item("company", p.company.as_deref())?;
        d.set_item("manager", p.manager.as_deref())?;
        d.set_item("hyperlink_base", p.hyperlink_base.as_deref())?;
        d.set_item("content_status", p.content_status.as_deref())?;
        d.set_item("language", p.language.as_deref())?;
        d.set_item("version", p.version.as_deref())?;
        d.set_item("template", p.template.as_deref())?;
        d.set_item("identifier", p.identifier.as_deref())?;
        d.set_item("last_printed", p.last_printed.as_deref())?;
        d.set_item("revision", p.revision.as_deref())?;
        d.set_item("created", p.created_utc.as_deref())?;
        d.set_item("modified", p.modified_utc.as_deref())?;
        d.set_item("doc_security", p.doc_security)?;
        d.set_item("scale_crop", p.scale_crop)?;
        d.set_item("shared_doc", p.shared_doc)?;
        d.set_item("links_up_to_date", p.links_up_to_date)?;
        d.set_item("hyperlinks_changed", p.hyperlinks_changed)?;
        Ok(d.unbind())
    }

    pub fn set_custom_property(&mut self, name: &str, value: &Bound<'_, PyAny>) -> PyResult<()> {
        let cv = if value.is_instance_of::<PyBool>() {
            crate::grid::CustomPropertyValue::Bool(value.extract::<bool>()?)
        } else if let Ok(i) = value.extract::<i32>() {
            crate::grid::CustomPropertyValue::Int(i)
        } else if let Ok(f) = value.extract::<f64>() {
            crate::grid::CustomPropertyValue::Float(f)
        } else {
            crate::grid::CustomPropertyValue::Text(value.str()?.to_string())
        };
        self.workbook
            .set_custom_property(name, cv)
            .map_err(to_py_err)
    }

    pub fn get_custom_properties(&self, py: Python<'_>) -> PyResult<Py<PyDict>> {
        let d = PyDict::new(py);
        for (k, v) in &self.workbook.doc_properties().custom {
            match v {
                crate::grid::CustomPropertyValue::Text(s) => d.set_item(k, s)?,
                crate::grid::CustomPropertyValue::Int(i) => d.set_item(k, *i)?,
                crate::grid::CustomPropertyValue::Float(f) => d.set_item(k, *f)?,
                crate::grid::CustomPropertyValue::Bool(b) => d.set_item(k, *b)?,
            }
        }
        Ok(d.unbind())
    }

    pub fn delete_custom_property(&mut self, name: &str) -> bool {
        self.workbook.delete_custom_property(name)
    }

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (
        sheet,
        show_gridlines=None,
        show_headings=None,
        show_formulas=None,
        show_zeros=None,
        right_to_left=None,
        view_mode=None,
        zoom_scale=None,
        zoom_scale_normal=None,
        zoom_scale_page_layout=None,
        zoom_scale_page_break=None,
        show_outline_symbols=None,
        active_cell=None,
        selection_sqref=None,
        gridline_color_id=None,
        show_white_space=None,
        code_name=None,
        top_left_cell=None,
    ))]
    pub fn set_sheet_view_options(
        &mut self,
        sheet: &str,
        show_gridlines: Option<bool>,
        show_headings: Option<bool>,
        show_formulas: Option<bool>,
        show_zeros: Option<bool>,
        right_to_left: Option<bool>,
        view_mode: Option<&str>,
        zoom_scale: Option<u16>,
        zoom_scale_normal: Option<u16>,
        zoom_scale_page_layout: Option<u16>,
        zoom_scale_page_break: Option<u16>,
        show_outline_symbols: Option<bool>,
        active_cell: Option<&str>,
        selection_sqref: Option<&str>,
        gridline_color_id: Option<u8>,
        show_white_space: Option<bool>,
        code_name: Option<&str>,
        top_left_cell: Option<&str>,
    ) -> PyResult<()> {
        let ws = self.workbook.sheet_mut(sheet).map_err(to_py_err)?;
        if let Some(v) = show_gridlines {
            ws.set_show_gridlines(v);
        }
        if let Some(v) = show_headings {
            ws.set_show_headings(v);
        }
        if let Some(v) = show_outline_symbols {
            ws.set_show_outline_symbols(v);
        }
        if let Some(v) = show_formulas {
            ws.set_show_formulas(v);
        }
        if let Some(v) = show_zeros {
            ws.set_show_zeros(v);
        }
        if let Some(v) = right_to_left {
            ws.set_right_to_left(v);
        }
        if let Some(mode_str) = view_mode {
            let m = crate::grid::WindowViewMode::parse_ooxml(mode_str).ok_or_else(|| {
                PyValueError::new_err(format!("Unknown sheet view mode: {mode_str}"))
            })?;
            ws.set_window_view(m);
        }
        if let Some(z) = zoom_scale {
            ws.set_zoom_scale(Some(z));
        }
        if let Some(z) = zoom_scale_normal {
            ws.set_zoom_scale_normal(Some(z));
        }
        if let Some(z) = zoom_scale_page_layout {
            ws.set_zoom_scale_page_layout(Some(z));
        }
        if let Some(z) = zoom_scale_page_break {
            ws.set_zoom_scale_page_break(Some(z));
        }
        if let Some(ac) = active_cell {
            ws.set_active_cell(Some(ac.to_string()));
        }
        if let Some(sq) = selection_sqref {
            ws.set_selection_sqref(Some(sq.to_string()));
        }
        if let Some(cid) = gridline_color_id {
            ws.set_gridline_color_id(Some(cid));
        }
        if let Some(sws) = show_white_space {
            ws.set_show_white_space(sws);
        }
        if let Some(cn) = code_name {
            ws.set_code_name(Some(cn.to_string()));
        }
        if let Some(tl) = top_left_cell {
            ws.set_top_left_cell(Some(tl.to_string()));
        }
        Ok(())
    }

    pub fn get_sheet_view_options(&self, py: Python<'_>, sheet: &str) -> PyResult<Py<PyDict>> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        let d = PyDict::new(py);
        d.set_item("show_gridlines", ws.show_gridlines())?;
        d.set_item("show_headings", ws.show_headings())?;
        d.set_item("show_outline_symbols", ws.show_outline_symbols())?;
        d.set_item("show_formulas", ws.show_formulas())?;
        d.set_item("show_zeros", ws.show_zeros())?;
        d.set_item("right_to_left", ws.right_to_left())?;
        d.set_item("view_mode", ws.window_view().as_ooxml_str())?;
        d.set_item("zoom_scale", ws.zoom_scale())?;
        d.set_item("zoom_scale_normal", ws.zoom_scale_normal())?;
        d.set_item("zoom_scale_page_layout", ws.zoom_scale_page_layout())?;
        d.set_item("zoom_scale_page_break", ws.zoom_scale_page_break())?;
        d.set_item("active_cell", ws.active_cell())?;
        d.set_item("selection_sqref", ws.selection_sqref())?;
        d.set_item("top_left_cell", ws.top_left_cell())?;
        d.set_item("gridline_color_id", ws.gridline_color_id())?;
        d.set_item("show_white_space", ws.show_white_space())?;
        d.set_item("code_name", ws.code_name())?;
        Ok(d.unbind())
    }

    pub fn set_cell_rich_text(
        &mut self,
        sheet: &str,
        row: u32,
        col: u16,
        runs: Vec<Bound<'_, PyDict>>,
    ) -> PyResult<()> {
        let coord = CellCoord::new(row, col).map_err(to_py_err)?;
        self.workbook
            .set_cell_rich_text(sheet, coord, runs_from_py(runs)?)
            .map_err(to_py_err)
    }

    /// Undoable: gives the characters of cells, whose texts stay, formats of their own.
    pub fn set_rich_texts(
        &mut self,
        sheet: &str,
        edits: Vec<(u32, u16, Vec<Bound<'_, PyDict>>)>,
    ) -> PyResult<()> {
        let mut parsed = Vec::with_capacity(edits.len());
        for (row, col, runs) in edits {
            let coord = CellCoord::new(row, col).map_err(to_py_err)?;
            parsed.push((coord, runs_from_py(runs)?));
        }
        self.history
            .execute(
                Box::new(crate::commands::SetRichTextCommand::new(sheet, parsed)),
                &mut self.workbook,
            )
            .map_err(to_py_err)
    }

    pub fn get_cell_rich_text(
        &self,
        py: Python<'_>,
        sheet: &str,
        row: u32,
        col: u16,
    ) -> PyResult<Option<Py<pyo3::types::PyList>>> {
        let coord = CellCoord::new(row, col).map_err(to_py_err)?;
        let Some(runs) = self.workbook.cell_rich_text(sheet, coord) else {
            return Ok(None);
        };
        let out = pyo3::types::PyList::empty(py);
        for r in runs {
            let d = PyDict::new(py);
            d.set_item("text", &r.text)?;
            d.set_item("bold", r.bold)?;
            d.set_item("italic", r.italic)?;
            d.set_item("underline", r.underline)?;
            d.set_item("strike", r.strike)?;
            d.set_item("font_name", r.font_name.as_deref())?;
            d.set_item(
                "font_size",
                r.font_size_tenth_pt.map(|t| f64::from(t) / 10.0),
            )?;
            d.set_item("color", r.color_argb.as_deref())?;
            d.set_item("vert_align", r.vert_align.as_str())?;
            out.append(d)?;
        }
        Ok(Some(out.unbind()))
    }

    /// Cells inside the range whose characters have formats of their own.
    pub fn rich_text_cells(
        &self,
        sheet: &str,
        r0: u32,
        c0: u16,
        r1: u32,
        c1: u16,
    ) -> PyResult<Vec<(u32, u16)>> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        let sst = self.workbook.shared_strings();
        let mut out: Vec<(u32, u16)> = Vec::new();
        if !sst.has_extras() {
            return Ok(out);
        }
        let _ = ws.visit_range_records(r0, r1, c0, c1, |coord, rec| {
            if let crate::grid::StoredValue::SharedText(id) = rec.value {
                if sst
                    .extras(id)
                    .is_some_and(|x| x.runs.iter().any(|r| r.has_formatting()))
                {
                    out.push((coord.row, coord.col));
                }
            }
            std::ops::ControlFlow::<()>::Continue(())
        });
        out.sort_unstable();
        Ok(out)
    }

    /// The text of a number, date or logical value as if its column were wide enough.
    pub fn cell_text_unfitted(&self, sheet: &str, row: u32, col: u16) -> PyResult<Option<String>> {
        let coord = CellCoord::new(row, col).map_err(to_py_err)?;
        self.workbook
            .cell_text_unfitted(sheet, coord)
            .map_err(to_py_err)
    }

    pub fn upsert_root_relationship(&mut self, rel_type: &str, target_part: &str) -> PyResult<()> {
        let cache = self.workbook.ooxml_cache_mut_or_init();
        cache
            .upsert_root_relationship(rel_type, target_part)
            .map_err(to_py_err)?;
        Ok(())
    }

    pub fn strip_xml_signatures_cache(&mut self) -> PyResult<usize> {
        self.workbook
            .strip_xml_signatures_cache()
            .map_err(to_py_err)
    }

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (sheet, r0, c0, r1, c1, row_input = None, col_input = None))]
    pub fn set_data_table(
        &mut self,
        py: Python<'_>,
        sheet: &str,
        r0: u32,
        c0: u16,
        r1: u32,
        c1: u16,
        row_input: Option<(u32, u16)>,
        col_input: Option<(u32, u16)>,
    ) -> PyResult<Py<PyDict>> {
        let full_tl = CellCoord::new(r0, c0).map_err(to_py_err)?;
        let full_br = CellCoord::new(r1, c1).map_err(to_py_err)?;
        let row_in = row_input
            .map(|(r, c)| CellCoord::new(r, c))
            .transpose()
            .map_err(to_py_err)?;
        let col_in = col_input
            .map(|(r, c)| CellCoord::new(r, c))
            .transpose()
            .map_err(to_py_err)?;
        let spec: DataTableSpec = set_data_table(
            &mut self.workbook,
            &mut self.history,
            sheet,
            full_tl,
            full_br,
            row_in,
            col_in,
        )
        .map_err(to_py_err)?;
        data_table_spec_to_py_dict(py, &spec)
    }

    pub fn get_data_tables(&self, py: Python<'_>, sheet: &str) -> PyResult<Vec<Py<PyDict>>> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        ws.data_tables()
            .iter()
            .map(|spec| data_table_spec_to_py_dict(py, spec))
            .collect()
    }

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (sheet, name, changing_cells, comment = "", user = "", locked = true, hidden = false))]
    pub fn save_scenario(
        &mut self,
        sheet: &str,
        name: &str,
        changing_cells: Vec<(u32, u16, Bound<'_, PyAny>)>,
        comment: &str,
        user: &str,
        locked: bool,
        hidden: bool,
    ) -> PyResult<()> {
        let mut cells = Vec::with_capacity(changing_cells.len());
        for (r, c, val_obj) in changing_cells {
            let coord = CellCoord::new(r, c).map_err(to_py_err)?;
            let value = py_any_to_scenario_val(&val_obj)?;
            cells.push(ScenarioInputCell { coord, value });
        }
        let spec = ScenarioSpec {
            name: name.to_string(),
            changing_cells: cells,
            comment: comment.to_string(),
            user: user.to_string(),
            locked,
            hidden,
        };
        save_scenario(&mut self.workbook, &mut self.history, sheet, spec).map_err(to_py_err)
    }

    pub fn delete_scenario(&mut self, sheet: &str, name: &str) -> PyResult<()> {
        delete_scenario(&mut self.workbook, &mut self.history, sheet, name).map_err(to_py_err)
    }

    pub fn show_scenario(&mut self, sheet: &str, name: &str) -> PyResult<()> {
        show_scenario(&mut self.workbook, &mut self.history, sheet, name).map_err(to_py_err)
    }

    pub fn get_scenarios(&self, py: Python<'_>, sheet: &str) -> PyResult<Vec<Py<PyDict>>> {
        let ws = self.workbook.sheet(sheet).map_err(to_py_err)?;
        let active_idx = ws.current_scenario().or_else(|| ws.show_scenario());
        let mut out = Vec::with_capacity(ws.scenarios().len());
        for (idx, sc) in ws.scenarios().iter().enumerate() {
            let d = PyDict::new(py);
            d.set_item("name", &sc.name)?;
            d.set_item("comment", &sc.comment)?;
            d.set_item("user", &sc.user)?;
            d.set_item("locked", sc.locked)?;
            d.set_item("hidden", sc.hidden)?;
            d.set_item("active", active_idx == Some(idx))?;
            let mut cells = Vec::with_capacity(sc.changing_cells.len());
            for ic in &sc.changing_cells {
                let cd = PyDict::new(py);
                cd.set_item("row", ic.coord.row)?;
                cd.set_item("col", ic.coord.col)?;
                cd.set_item("a1", ic.coord.to_a1())?;
                cd.set_item("value", &ic.value)?;
                cells.push(cd.unbind());
            }
            d.set_item("changing_cells", cells)?;
            out.push(d.unbind());
        }
        Ok(out)
    }

    #[pyo3(signature = (source_sheet, result_cells = vec![]))]
    pub fn create_scenario_summary_sheet(
        &mut self,
        py: Python<'_>,
        source_sheet: &str,
        result_cells: Vec<(u32, u16)>,
    ) -> PyResult<Py<PyDict>> {
        let mut coords = Vec::with_capacity(result_cells.len());
        for (r, c) in result_cells {
            coords.push(CellCoord::new(r, c).map_err(to_py_err)?);
        }
        let res: ScenarioSummaryResult = create_scenario_summary_sheet(
            &mut self.workbook,
            &mut self.history,
            source_sheet,
            &coords,
        )
        .map_err(to_py_err)?;
        let d = PyDict::new(py);
        d.set_item("sheet_name", &res.sheet_name)?;
        d.set_item("scenario_count", res.scenario_count)?;
        d.set_item("changing_count", res.changing_count)?;
        d.set_item("result_count", res.result_count)?;
        Ok(d.unbind())
    }

    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (dest_sheet, dest_r0, dest_c0, sources, function = None, use_top_row = true, use_left_col = true, create_links = false))]
    pub fn consolidate_ranges(
        &mut self,
        py: Python<'_>,
        dest_sheet: &str,
        dest_r0: u32,
        dest_c0: u16,
        sources: Vec<(String, u32, u16, u32, u16)>,
        function: Option<&Bound<'_, PyAny>>,
        use_top_row: bool,
        use_left_col: bool,
        create_links: bool,
    ) -> PyResult<Py<PyDict>> {
        let dest_tl = CellCoord::new(dest_r0, dest_c0).map_err(to_py_err)?;
        let mut norm_sources = Vec::with_capacity(sources.len());
        for (s_name, r0, c0, r1, c1) in sources {
            norm_sources.push((
                s_name,
                CellCoord::new(r0, c0).map_err(to_py_err)?,
                CellCoord::new(r1, c1).map_err(to_py_err)?,
            ));
        }
        let func = match function {
            Some(v) if !v.is_none() => parse_pivot_consolidation_py(v)?,
            _ => ConsolidationFunction::Sum,
        };
        let res: ConsolidateResult = consolidate_ranges(
            &mut self.workbook,
            &mut self.history,
            dest_sheet,
            dest_tl,
            &norm_sources,
            func,
            use_top_row,
            use_left_col,
            create_links,
        )
        .map_err(to_py_err)?;
        let d = PyDict::new(py);
        d.set_item("dest_sheet", &res.dest_sheet)?;
        d.set_item("dest_tl", (res.dest_tl.row, res.dest_tl.col))?;
        d.set_item("dest_br", (res.dest_br.row, res.dest_br.col))?;
        d.set_item(
            "dest_range_a1",
            format!("{}:{}", res.dest_tl.to_a1(), res.dest_br.to_a1()),
        )?;
        d.set_item("rows_written", res.rows_written)?;
        d.set_item("cols_written", res.cols_written)?;
        d.set_item("linked_formulas", res.linked_formulas)?;
        Ok(d.unbind())
    }

    pub fn list_external_links(&self, py: Python<'_>) -> PyResult<Vec<Py<PyDict>>> {
        let mut out = Vec::with_capacity(self.workbook.external_links().len());
        for link in self.workbook.external_links() {
            out.push(external_link_to_py_dict(py, link)?);
        }
        Ok(out)
    }

    #[pyo3(signature = (name, target = "", sheet_names = vec![], cached_cells = None))]
    pub fn set_external_link_cache(
        &mut self,
        name: &str,
        target: &str,
        sheet_names: Vec<String>,
        cached_cells: Option<&Bound<'_, PyDict>>,
    ) -> PyResult<()> {
        let mut parsed_cache: HashMap<String, HashMap<CellCoord, CellValue>> = HashMap::new();
        if let Some(outer) = cached_cells {
            for (sh_obj, inner_obj) in outer.iter() {
                let sh_name: String = sh_obj.extract()?;
                let inner_dict = inner_obj.downcast::<PyDict>()?;
                let mut cell_map: HashMap<CellCoord, CellValue> = HashMap::new();
                for (k_obj, v_obj) in inner_dict.iter() {
                    let coord = if let Ok((r, c)) = k_obj.extract::<(u32, u16)>() {
                        CellCoord::new(r, c).map_err(to_py_err)?
                    } else {
                        let a1: String = k_obj.extract()?;
                        CellCoord::from_a1(&a1).map_err(to_py_err)?
                    };
                    let cv = py_scalar_to_cell_value(&v_obj)?;
                    cell_map.insert(coord, cv);
                }
                parsed_cache.insert(sh_name, cell_map);
            }
        }
        self.workbook
            .set_external_link_cache(name, target, sheet_names, parsed_cache);
        Ok(())
    }

    #[pyo3(signature = (book_name, file_path = None))]
    pub fn update_external_link(
        &mut self,
        book_name: &str,
        file_path: Option<&str>,
    ) -> PyResult<usize> {
        self.workbook
            .update_external_link_from_path(book_name, file_path)
            .map_err(to_py_err)
    }

    pub fn break_external_link(&mut self, book_name: &str) -> PyResult<usize> {
        break_external_link(&mut self.workbook, &mut self.history, book_name).map_err(to_py_err)
    }
}

fn data_table_spec_to_py_dict(py: Python<'_>, spec: &DataTableSpec) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("result_tl", (spec.result_tl.row, spec.result_tl.col))?;
    d.set_item("result_br", (spec.result_br.row, spec.result_br.col))?;
    d.set_item(
        "result_a1",
        format!("{}:{}", spec.result_tl.to_a1(), spec.result_br.to_a1()),
    )?;
    d.set_item("row_input", spec.row_input.map(|c| (c.row, c.col)))?;
    d.set_item("col_input", spec.col_input.map(|c| (c.row, c.col)))?;
    d.set_item(
        "is_2d",
        spec.row_input.is_some() && spec.col_input.is_some(),
    )?;
    d.set_item("dtr", spec.row_input.is_some() && spec.col_input.is_none())?;
    Ok(d.unbind())
}

fn py_any_to_scenario_val(val: &Bound<'_, PyAny>) -> PyResult<String> {
    if val.is_none() {
        return Ok(String::new());
    }
    if val.is_instance_of::<PyBool>() {
        return Ok(if val.extract::<bool>()? {
            "TRUE".to_string()
        } else {
            "FALSE".to_string()
        });
    }
    if let Ok(n) = val.extract::<f64>() {
        return Ok(format::eval::format_general_number(if n == 0.0 {
            0.0
        } else {
            n
        }));
    }
    val.extract::<String>()
}

fn external_link_to_py_dict(py: Python<'_>, link: &ExternalWorkbookLink) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("name", &link.name)?;
    d.set_item("target", &link.target)?;
    d.set_item("sheet_names", &link.sheet_names)?;
    let mut total_cached = 0usize;
    let cached_dict = PyDict::new(py);
    for (sname, cells) in &link.cached_cells {
        total_cached += cells.len();
        let cd = PyDict::new(py);
        for (coord, val) in cells {
            cd.set_item(coord.to_a1(), cell_value_to_py(py, val.clone())?)?;
        }
        cached_dict.set_item(sname, cd)?;
    }
    d.set_item("cached_cell_count", total_cached)?;
    d.set_item("cached_cells", cached_dict)?;
    Ok(d.unbind())
}

fn py_any_to_data_model_value(val: &Bound<'_, PyAny>) -> PyResult<DataModelValue> {
    if val.is_none() {
        return Ok(DataModelValue::Blank);
    }
    if val.is_instance_of::<PyBool>() {
        return Ok(DataModelValue::Bool(val.extract::<bool>()?));
    }
    if let Ok(n) = val.extract::<f64>() {
        return Ok(DataModelValue::Number(n));
    }
    if let Ok(s) = val.extract::<String>() {
        if matches!(
            s.as_str(),
            "#NULL!"
                | "#DIV/0!"
                | "#VALUE!"
                | "#REF!"
                | "#NAME?"
                | "#NUM!"
                | "#N/A"
                | "#SPILL!"
                | "#CALC!"
        ) {
            return Ok(DataModelValue::Error(s));
        }
        return Ok(DataModelValue::Text(s));
    }
    Err(PyValueError::new_err(
        "Data Model cell must be None, bool, number, or str",
    ))
}

fn data_model_value_to_py(py: Python<'_>, val: &DataModelValue) -> PyResult<PyObject> {
    match val {
        DataModelValue::Blank => Ok(py.None()),
        DataModelValue::Number(n) => n.into_py_any(py),
        DataModelValue::Text(s) => s.clone().into_py_any(py),
        DataModelValue::Bool(b) => b.into_py_any(py),
        DataModelValue::Error(e) => e.clone().into_py_any(py),
    }
}

fn split_model_filter_key(key: &str, default_table: Option<&str>) -> PyResult<(String, String)> {
    let trimmed = key.trim();
    if let Some(open) = trimmed.find('[') {
        if trimmed.ends_with(']') && open > 0 {
            let tbl = trimmed[..open].trim().trim_matches('\'').to_string();
            let col = trimmed[open + 1..trimmed.len() - 1].trim().to_string();
            if !tbl.is_empty() && !col.is_empty() {
                return Ok((tbl, col));
            }
        }
    }
    if let Some(dt) = default_table {
        if !trimmed.is_empty() {
            return Ok((dt.to_string(), trimmed.to_string()));
        }
    }
    Err(PyValueError::new_err(format!(
        "filter key '{key}' must be 'Table[Column]'"
    )))
}

fn parse_dax_filter_values_py(val: &Bound<'_, PyAny>) -> PyResult<Vec<DataModelValue>> {
    if val.is_instance_of::<pyo3::types::PyList>()
        || val.is_instance_of::<pyo3::types::PyTuple>()
        || val.is_instance_of::<pyo3::types::PySet>()
    {
        let mut out = Vec::new();
        for item in val.try_iter()? {
            out.push(py_any_to_data_model_value(&item?)?);
        }
        return Ok(out);
    }
    Ok(vec![py_any_to_data_model_value(val)?])
}

fn parse_dax_filters_py(
    filters: Option<&Bound<'_, PyAny>>,
    default_table: Option<&str>,
) -> PyResult<Vec<(String, String, Vec<DataModelValue>)>> {
    let Some(flt) = filters.filter(|v| !v.is_none()) else {
        return Ok(Vec::new());
    };
    let mut out = Vec::new();
    if let Ok(d) = flt.downcast::<PyDict>() {
        for (k, v) in d.iter() {
            let key_str: String = k.extract()?;
            let (t, c) = split_model_filter_key(&key_str, default_table)?;
            let vals = parse_dax_filter_values_py(&v)?;
            out.push((t, c, vals));
        }
        return Ok(out);
    }
    for item in flt.try_iter()? {
        let item = item?;
        let (t, c, v_any): (String, String, Bound<'_, PyAny>) = item.extract()?;
        let vals = parse_dax_filter_values_py(&v_any)?;
        out.push((t, c, vals));
    }
    Ok(out)
}

fn parse_dax_scope_py(
    scope_columns: Option<&Bound<'_, PyAny>>,
    default_table: Option<&str>,
) -> PyResult<Vec<(String, String)>> {
    let Some(sc) = scope_columns.filter(|v| !v.is_none()) else {
        return Ok(Vec::new());
    };
    let mut out = Vec::new();
    for item in sc.try_iter()? {
        let item = item?;
        if let Ok((t, c)) = item.extract::<(String, String)>() {
            out.push((t, c));
        } else {
            let s: String = item.extract()?;
            let (t, c) = split_model_filter_key(&s, default_table)?;
            out.push((t, c));
        }
    }
    Ok(out)
}

fn data_model_to_py_dict(py: Python<'_>, dm: &DataModel) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    let mut tables_py = Vec::with_capacity(dm.tables.len());
    for tbl in &dm.tables {
        let td = PyDict::new(py);
        td.set_item("name", &tbl.name)?;
        td.set_item("row_count", tbl.row_count)?;
        td.set_item("source_sheet", &tbl.source_sheet)?;
        td.set_item("source_ref", &tbl.source_ref)?;
        let mut cols_py = Vec::with_capacity(tbl.columns.len());
        for col in &tbl.columns {
            let cd = PyDict::new(py);
            cd.set_item("name", &col.name)?;
            cd.set_item("calculated_expr", &col.calculated_expr)?;
            let mut preview = Vec::with_capacity(col.values.len().min(5));
            for v in col.values.iter().take(5) {
                preview.push(data_model_value_to_py(py, v)?);
            }
            cd.set_item("sample_values", preview)?;
            cols_py.push(cd.unbind());
        }
        td.set_item("columns", cols_py)?;
        let col_names: Vec<String> = tbl.columns.iter().map(|c| c.name.clone()).collect();
        td.set_item("column_names", col_names)?;
        td.set_item("related_fields", dm.expand_related_field_map(&tbl.name))?;
        tables_py.push(td.unbind());
    }
    d.set_item("tables", tables_py)?;

    let mut rels_py = Vec::with_capacity(dm.relationships.len());
    for r in &dm.relationships {
        let rd = PyDict::new(py);
        rd.set_item("from_table", &r.from_table)?;
        rd.set_item("from_column", &r.from_column)?;
        rd.set_item("to_table", &r.to_table)?;
        rd.set_item("to_column", &r.to_column)?;
        rd.set_item("active", r.active)?;
        rels_py.push(rd.unbind());
    }
    d.set_item("relationships", rels_py)?;

    let mut measures_py = Vec::with_capacity(dm.measures.len());
    for m in &dm.measures {
        let md = PyDict::new(py);
        md.set_item("name", &m.name)?;
        md.set_item("table", &m.table)?;
        md.set_item("expression", &m.expression)?;
        md.set_item("num_format", &m.num_format)?;
        measures_py.push(md.unbind());
    }
    d.set_item("measures", measures_py)?;
    Ok(d.unbind())
}

fn parse_end_direction_py(val: &Bound<'_, PyAny>) -> PyResult<EndDirection> {
    if val.is_instance_of::<PyBool>() {
        return Err(PyValueError::new_err("direction cannot be bool"));
    }
    if let Ok(code) = val.extract::<i32>() {
        return match code {
            -4121 => Ok(EndDirection::Down),
            -4162 => Ok(EndDirection::Up),
            -4159 => Ok(EndDirection::ToLeft),
            -4161 => Ok(EndDirection::ToRight),
            _ => Err(PyValueError::new_err(format!(
                "unknown XlDirection code: {code}"
            ))),
        };
    }
    if let Ok(s) = val.extract::<String>() {
        return match s.trim().to_ascii_lowercase().as_str() {
            "down" | "xldown" | "to_down" => Ok(EndDirection::Down),
            "up" | "xlup" | "to_up" => Ok(EndDirection::Up),
            "left" | "to_left" | "toleft" | "xltoleft" => Ok(EndDirection::ToLeft),
            "right" | "to_right" | "toright" | "xltoright" => Ok(EndDirection::ToRight),
            _ => Err(PyValueError::new_err(format!("unknown EndDirection '{s}'"))),
        };
    }
    Err(PyValueError::new_err(
        "direction must be XlDirection int or str",
    ))
}

/// P36-T15: Losslessly converts internal Excel text (including lone UTF-16 surrogates
/// escaped via `U+FDD0..=U+FDEF`) into a Python `str` matching Excel COM `BSTR` semantics.
fn excel_text_to_py(py: Python<'_>, s: &str) -> PyResult<PyObject> {
    if !s.contains('\u{FDD0}') {
        return s.into_py_any(py);
    }
    let units = crate::formula::excel_formula_xll_calc::excel_str_to_utf16(s);
    let mut le = Vec::with_capacity(units.len() * 2);
    for u in units {
        le.extend_from_slice(&u.to_le_bytes());
    }
    let py_bytes = pyo3::types::PyBytes::new(py, &le);
    let decoded = py_bytes.call_method1("decode", ("utf-16-le", "surrogatepass"))?;
    Ok(decoded.unbind())
}

fn cell_value_to_py(py: Python<'_>, val: CellValue) -> PyResult<PyObject> {
    match val {
        CellValue::Empty => Ok(py.None()),
        CellValue::Number(n) => n.into_py_any(py),
        CellValue::Text(s) => excel_text_to_py(py, &s),
        CellValue::Bool(b) => b.into_py_any(py),
        CellValue::Error(e) => e.as_str().into_py_any(py),
    }
}

fn eval_value_to_py(py: Python<'_>, val: EvalValue) -> PyResult<PyObject> {
    match val {
        EvalValue::Missing => cell_value_to_py(py, CellValue::Empty),
        EvalValue::Scalar(cv) => cell_value_to_py(py, cv),
        EvalValue::Array(rows) => {
            let mut py_rows = Vec::with_capacity(rows.len());
            for row in rows {
                let mut py_cells = Vec::with_capacity(row.len());
                for cell in row {
                    py_cells.push(cell_value_to_py(py, cell)?);
                }
                py_rows.push(py_cells);
            }
            py_rows.into_py_any(py)
        }
        EvalValue::Ref(_) | EvalValue::RefArray { .. } | EvalValue::Lambda(_) => {
            "#VALUE!".into_py_any(py)
        }
    }
}

fn py_scalar_to_expr(val: &Bound<'_, PyAny>) -> PyResult<Expr> {
    if val.is_none() {
        return Ok(Expr::Number(0.0));
    }
    if val.is_instance_of::<PyBool>() {
        return Ok(Expr::Bool(val.extract::<bool>()?));
    }
    if let Ok(n) = val.extract::<f64>() {
        return Ok(Expr::Number(if n == 0.0 { 0.0 } else { n }));
    }
    if let Ok(s) = val.extract::<String>() {
        return Ok(Expr::Text(s));
    }
    Err(PyValueError::new_err(
        "unsupported scalar value inside WorksheetFunction array argument",
    ))
}

fn py_arg_to_expr(val: &Bound<'_, PyAny>) -> PyResult<Option<Expr>> {
    if val.is_none() {
        return Ok(None);
    }
    if val.is_instance_of::<PyBool>() {
        return Ok(Some(Expr::Bool(val.extract::<bool>()?)));
    }
    if let Ok(n) = val.extract::<f64>() {
        return Ok(Some(Expr::Number(if n == 0.0 { 0.0 } else { n })));
    }
    if let Ok(s) = val.extract::<String>() {
        return Ok(Some(Expr::Text(s)));
    }
    if let Ok(d) = val.downcast::<PyDict>() {
        if let Some(ref_obj) = d.get_item("__hms_ref__")? {
            let rd = ref_obj.downcast::<PyDict>()?;
            let sheet: String = rd
                .get_item("sheet")?
                .ok_or_else(|| PyValueError::new_err("missing sheet in range ref"))?
                .extract()?;
            let r0: u32 = rd
                .get_item("r0")?
                .ok_or_else(|| PyValueError::new_err("missing r0 in range ref"))?
                .extract()?;
            let c0: u16 = rd
                .get_item("c0")?
                .ok_or_else(|| PyValueError::new_err("missing c0 in range ref"))?
                .extract()?;
            let r1: u32 = rd
                .get_item("r1")?
                .ok_or_else(|| PyValueError::new_err("missing r1 in range ref"))?
                .extract()?;
            let c1: u16 = rd
                .get_item("c1")?
                .ok_or_else(|| PyValueError::new_err("missing c1 in range ref"))?
                .extract()?;
            let start = RefCoord {
                row: r0.min(r1),
                col: c0.min(c1),
                abs_row: true,
                abs_col: true,
            };
            let end = RefCoord {
                row: r0.max(r1),
                col: c0.max(c1),
                abs_row: true,
                abs_col: true,
            };
            if start.row == end.row && start.col == end.col {
                return Ok(Some(Expr::CellRef {
                    sheet: SheetRefTarget::Sheet(sheet),
                    coord: start,
                }));
            }
            return Ok(Some(Expr::RangeRef {
                sheet: SheetRefTarget::Sheet(sheet),
                start,
                end,
            }));
        }
    }
    if let Ok(seq) = val.extract::<Vec<Bound<'_, PyAny>>>() {
        if seq.is_empty() {
            return Ok(Some(Expr::ArrayLit(Vec::new())));
        }
        let is_2d = seq[0].extract::<Vec<Bound<'_, PyAny>>>().is_ok();
        if is_2d {
            let mut rows = Vec::with_capacity(seq.len());
            for row_item in &seq {
                let row_vec: Vec<Bound<'_, PyAny>> = row_item.extract()?;
                let mut expr_row = Vec::with_capacity(row_vec.len());
                for cell in &row_vec {
                    expr_row.push(py_scalar_to_expr(cell)?);
                }
                rows.push(expr_row);
            }
            return Ok(Some(Expr::ArrayLit(rows)));
        }
        let mut single_row = Vec::with_capacity(seq.len());
        for cell in &seq {
            single_row.push(py_scalar_to_expr(cell)?);
        }
        return Ok(Some(Expr::ArrayLit(vec![single_row])));
    }
    Err(PyValueError::new_err(
        "unsupported argument type for WorksheetFunction",
    ))
}

fn py_scalar_to_cell_value(val: &Bound<'_, PyAny>) -> PyResult<CellValue> {
    if val.is_none() {
        return Ok(CellValue::Empty);
    }
    if val.is_instance_of::<PyBool>() {
        return Ok(CellValue::Bool(val.extract::<bool>()?));
    }
    if let Ok(n) = val.extract::<f64>() {
        return Ok(CellValue::Number(if n == 0.0 { 0.0 } else { n }));
    }
    if let Ok(s) = val.extract::<String>() {
        return Ok(CellValue::Text(s));
    }
    Err(PyValueError::new_err(
        "unsupported scalar value for VBA argument",
    ))
}

fn py_any_to_eval_value(val: &Bound<'_, PyAny>) -> PyResult<Option<EvalValue>> {
    if val.is_none() {
        return Ok(None);
    }
    if val.is_instance_of::<PyBool>()
        || val.extract::<f64>().is_ok()
        || val.extract::<String>().is_ok()
    {
        return Ok(Some(EvalValue::Scalar(py_scalar_to_cell_value(val)?)));
    }
    if let Ok(seq) = val.extract::<Vec<Bound<'_, PyAny>>>() {
        if seq.is_empty() {
            return Ok(Some(EvalValue::Array(Vec::new())));
        }
        if seq[0].extract::<Vec<Bound<'_, PyAny>>>().is_ok() {
            let mut rows = Vec::with_capacity(seq.len());
            let mut expected_cols: Option<usize> = None;
            for (idx, row_item) in seq.iter().enumerate() {
                let row_vec: Vec<Bound<'_, PyAny>> = row_item.extract()?;
                if let Some(cols) = expected_cols {
                    if row_vec.len() != cols {
                        return Err(PyValueError::new_err(format!(
                            "jagged 2D VBA array at row {idx}: expected {cols} columns, got {}",
                            row_vec.len()
                        )));
                    }
                } else {
                    expected_cols = Some(row_vec.len());
                }
                let mut row_cells = Vec::with_capacity(row_vec.len());
                for c in &row_vec {
                    row_cells.push(py_scalar_to_cell_value(c)?);
                }
                rows.push(row_cells);
            }
            return Ok(Some(EvalValue::Array(rows)));
        }
        let mut single_row = Vec::with_capacity(seq.len());
        for c in &seq {
            single_row.push(py_scalar_to_cell_value(c)?);
        }
        return Ok(Some(EvalValue::Array(vec![single_row])));
    }
    Err(PyValueError::new_err("unsupported VBA argument type"))
}

fn vba_module_to_py_dict(py: Python<'_>, m: &vba::VbaModuleInfo) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("name", &m.name)?;
    d.set_item("stream_name", &m.stream_name)?;
    d.set_item("kind", m.kind.as_str())?;
    d.set_item("text_offset", m.text_offset)?;
    d.set_item("source", &m.source)?;
    d.set_item("attributes", &m.attributes)?;
    d.set_item("user_edited", m.user_edited)?;
    let mut procs = Vec::with_capacity(m.procedures.len());
    for p in &m.procedures {
        let pd = PyDict::new(py);
        pd.set_item("name", &p.name)?;
        pd.set_item("kind", p.kind.as_str())?;
        pd.set_item("is_public", p.is_public)?;
        pd.set_item("return_type", p.return_type.as_deref())?;
        let mut params = Vec::with_capacity(p.params.len());
        for pr in &p.params {
            let prd = PyDict::new(py);
            prd.set_item("name", &pr.name)?;
            prd.set_item("by_val", pr.by_val)?;
            prd.set_item("by_ref", pr.by_ref)?;
            prd.set_item("optional", pr.optional)?;
            prd.set_item("param_array", pr.param_array)?;
            prd.set_item("type_name", pr.type_name.as_deref())?;
            prd.set_item("default_value", pr.default_value.as_deref())?;
            params.push(prd.unbind());
        }
        pd.set_item("params", params)?;
        procs.push(pd.unbind());
    }
    d.set_item("procedures", procs)?;
    if let Some(ref uf) = m.userform_spec {
        let ufd = PyDict::new(py);
        ufd.set_item("name", &uf.name)?;
        ufd.set_item("caption", &uf.caption)?;
        ufd.set_item("width", uf.width)?;
        ufd.set_item("height", uf.height)?;
        let mut ctrls = Vec::with_capacity(uf.controls.len());
        for c in &uf.controls {
            let cd = PyDict::new(py);
            cd.set_item("name", &c.name)?;
            cd.set_item("kind", c.kind.as_str())?;
            cd.set_item("caption", &c.caption)?;
            cd.set_item("value", &c.value)?;
            cd.set_item("left", c.left)?;
            cd.set_item("top", c.top)?;
            cd.set_item("width", c.width)?;
            cd.set_item("height", c.height)?;
            cd.set_item("items", &c.items)?;
            cd.set_item("parent", c.parent.as_deref())?;
            cd.set_item("page_index", c.page_index)?;
            cd.set_item("min_val", c.min_val)?;
            cd.set_item("max_val", c.max_val)?;
            cd.set_item("small_change", c.small_change)?;
            cd.set_item("large_change", c.large_change)?;
            cd.set_item("picture_path", &c.picture_path)?;
            cd.set_item("picture_data_b64", &c.picture_data_b64)?;
            cd.set_item("picture_size_mode", c.picture_size_mode)?;
            cd.set_item("enabled", c.enabled)?;
            cd.set_item("visible", c.visible)?;
            ctrls.push(cd.unbind());
        }
        ufd.set_item("controls", ctrls)?;
        d.set_item("userform_spec", ufd)?;
    } else {
        d.set_item("userform_spec", py.None())?;
    }
    Ok(d.unbind())
}

fn py_any_to_input_box_fn(cb: Option<Bound<'_, PyAny>>) -> Option<vba::VbaInputBoxFn> {
    cb.map(|bound_cb| {
        let cb_obj = std::sync::Arc::new(bound_cb.unbind());
        vba::VbaInputBoxFn(std::sync::Arc::new(
            move |prompt: &str, title: &str, default_val: &str| {
                Python::with_gil(|py| {
                    let res = cb_obj
                        .bind(py)
                        .call1((prompt, title, default_val))
                        .map_err(|e| {
                            GridError::VbaError(format!("InputBox callback error: {e}"))
                        })?;
                    if res.is_none() {
                        Ok(None)
                    } else {
                        let s = res.extract::<String>().map_err(|e| {
                            GridError::VbaError(format!(
                                "InputBox callback must return str or None: {e}"
                            ))
                        })?;
                        Ok(Some(s))
                    }
                })
            },
        ))
    })
}

fn py_res_to_com_result(res: &Bound<'_, PyAny>) -> Result<vba::VbaExternalComResult, GridError> {
    if res.is_none() {
        return Ok(vba::VbaExternalComResult::Value(EvalValue::Scalar(
            CellValue::Empty,
        )));
    }
    if let Ok(d) = res.downcast::<PyDict>() {
        if let Some(h) = d
            .get_item("__com_handle__")
            .map_err(|e| GridError::VbaError(format!("COM handle dict error: {e}")))?
        {
            let hid = h
                .extract::<usize>()
                .map_err(|e| GridError::VbaError(format!("invalid __com_handle__: {e}")))?;
            return Ok(vba::VbaExternalComResult::ObjectHandle(hid));
        }
    }
    let ev = py_any_to_eval_value(res)
        .map_err(|e| GridError::VbaError(format!("COM return value conversion error: {e}")))?
        .unwrap_or(EvalValue::Scalar(CellValue::Empty));
    Ok(vba::VbaExternalComResult::Value(ev))
}

fn py_any_to_external_com_fn(cb: Option<Bound<'_, PyAny>>) -> Option<vba::VbaExternalComFn> {
    cb.map(|bound_cb| {
        let cb_obj = std::sync::Arc::new(bound_cb.unbind());
        vba::VbaExternalComFn(std::sync::Arc::new(
            move |req: vba::VbaExternalComRequest| {
                Python::with_gil(|py| {
                    let evals_to_list =
                        |args: Vec<EvalValue>| -> Result<Py<pyo3::types::PyList>, GridError> {
                            let mut out = Vec::with_capacity(args.len());
                            for a in args {
                                out.push(eval_value_to_py(py, a).map_err(|e| {
                                    GridError::VbaError(format!("COM arg error: {e}"))
                                })?);
                            }
                            Ok(pyo3::types::PyList::new(py, out)
                                .map_err(|e| GridError::VbaError(format!("COM list error: {e}")))?
                                .unbind())
                        };
                    match req {
                        vba::VbaExternalComRequest::Create { prog_id } => {
                            let empty = pyo3::types::PyList::empty(py);
                            let res = cb_obj
                                .bind(py)
                                .call1(("create", prog_id, "", empty))
                                .map_err(|e| {
                                    GridError::VbaError(format!("External COM create error: {e}"))
                                })?;
                            if let Ok(hid) = res.extract::<usize>() {
                                return Ok(vba::VbaExternalComResult::ObjectHandle(hid));
                            }
                            py_res_to_com_result(&res)
                        }
                        vba::VbaExternalComRequest::Get {
                            handle,
                            member,
                            args,
                        } => {
                            let py_args = evals_to_list(args)?;
                            let res = cb_obj
                                .bind(py)
                                .call1(("get", handle, member, py_args))
                                .map_err(|e| {
                                    GridError::VbaError(format!("External COM get error: {e}"))
                                })?;
                            py_res_to_com_result(&res)
                        }
                        vba::VbaExternalComRequest::Set {
                            handle,
                            member,
                            args,
                            val,
                        } => {
                            let py_args = evals_to_list(args)?;
                            let py_val = eval_value_to_py(py, val).map_err(|e| {
                                GridError::VbaError(format!("COM set arg error: {e}"))
                            })?;
                            let payload = PyDict::new(py);
                            payload
                                .set_item("args", py_args)
                                .and_then(|_| payload.set_item("value", py_val))
                                .map_err(|e| {
                                    GridError::VbaError(format!("COM set dict error: {e}"))
                                })?;
                            let _ = cb_obj
                                .bind(py)
                                .call1(("set", handle, member, payload))
                                .map_err(|e| {
                                    GridError::VbaError(format!("External COM set error: {e}"))
                                })?;
                            Ok(vba::VbaExternalComResult::Value(EvalValue::Scalar(
                                CellValue::Empty,
                            )))
                        }
                        vba::VbaExternalComRequest::Call {
                            handle,
                            member,
                            args,
                        } => {
                            let py_args = evals_to_list(args)?;
                            let res = cb_obj
                                .bind(py)
                                .call1(("call", handle, member, py_args))
                                .map_err(|e| {
                                    GridError::VbaError(format!("External COM call error: {e}"))
                                })?;
                            py_res_to_com_result(&res)
                        }
                    }
                })
            },
        ))
    })
}

fn py_dict_to_form_ctrl_meta(
    dict: &Bound<'_, PyDict>,
) -> PyResult<HashMap<String, vba::VbaFormCtrlMeta>> {
    let mut out = HashMap::new();
    for (k, v) in dict.iter() {
        let ck = k.extract::<String>()?;
        let Ok(md) = v.downcast::<PyDict>() else {
            continue;
        };
        let caption = md
            .get_item("caption")?
            .map(|x| x.extract::<String>())
            .transpose()?
            .unwrap_or_default();
        let items = md
            .get_item("items")?
            .map(|x| x.extract::<Vec<String>>())
            .transpose()?
            .unwrap_or_default();
        let min_val = md.get_item("min_val")?.and_then(|x| {
            if x.is_none() {
                None
            } else {
                x.extract::<i32>().ok()
            }
        });
        let max_val = md.get_item("max_val")?.and_then(|x| {
            if x.is_none() {
                None
            } else {
                x.extract::<i32>().ok()
            }
        });
        let small_change = md.get_item("small_change")?.and_then(|x| {
            if x.is_none() {
                None
            } else {
                x.extract::<i32>().ok()
            }
        });
        let large_change = md.get_item("large_change")?.and_then(|x| {
            if x.is_none() {
                None
            } else {
                x.extract::<i32>().ok()
            }
        });
        let enabled = md
            .get_item("enabled")?
            .map(|x| x.extract::<bool>())
            .transpose()?
            .unwrap_or(true);
        let visible = md
            .get_item("visible")?
            .map(|x| x.extract::<bool>())
            .transpose()?
            .unwrap_or(true);
        let name = md
            .get_item("name")?
            .and_then(|x| {
                if x.is_none() {
                    None
                } else {
                    x.extract::<String>().ok()
                }
            })
            .unwrap_or_default();
        let kind = md
            .get_item("kind")?
            .and_then(|x| {
                if x.is_none() {
                    None
                } else {
                    x.extract::<String>().ok()
                }
            })
            .unwrap_or_default();
        let left = md
            .get_item("left")?
            .and_then(|x| {
                if x.is_none() {
                    None
                } else {
                    x.extract::<i32>().ok()
                }
            })
            .unwrap_or(0);
        let top = md
            .get_item("top")?
            .and_then(|x| {
                if x.is_none() {
                    None
                } else {
                    x.extract::<i32>().ok()
                }
            })
            .unwrap_or(0);
        let width = md
            .get_item("width")?
            .and_then(|x| {
                if x.is_none() {
                    None
                } else {
                    x.extract::<i32>().ok()
                }
            })
            .unwrap_or(0);
        let height = md
            .get_item("height")?
            .and_then(|x| {
                if x.is_none() {
                    None
                } else {
                    x.extract::<i32>().ok()
                }
            })
            .unwrap_or(0);
        let parent = md.get_item("parent")?.and_then(|x| {
            if x.is_none() {
                None
            } else {
                x.extract::<String>().ok()
            }
        });
        let page_index = md.get_item("page_index")?.and_then(|x| {
            if x.is_none() {
                None
            } else {
                x.extract::<i32>().ok()
            }
        });
        let order = md
            .get_item("order")?
            .and_then(|x| {
                if x.is_none() {
                    None
                } else {
                    x.extract::<usize>().ok()
                }
            })
            .unwrap_or(0);
        let removed = md
            .get_item("removed")?
            .map(|x| x.extract::<bool>())
            .transpose()?
            .unwrap_or(false);
        out.insert(
            ck,
            vba::VbaFormCtrlMeta {
                name,
                kind,
                caption,
                items,
                min_val,
                max_val,
                small_change,
                large_change,
                enabled,
                visible,
                left,
                top,
                width,
                height,
                parent,
                page_index,
                order,
                removed,
            },
        );
    }
    Ok(out)
}

fn form_ctrl_meta_to_py_dict(
    py: Python<'_>,
    meta: &HashMap<String, vba::VbaFormCtrlMeta>,
) -> PyResult<Py<PyDict>> {
    let out = PyDict::new(py);
    for (k, m) in meta {
        let md = PyDict::new(py);
        md.set_item("name", &m.name)?;
        md.set_item("kind", &m.kind)?;
        md.set_item("caption", &m.caption)?;
        md.set_item("items", &m.items)?;
        md.set_item("min_val", m.min_val)?;
        md.set_item("max_val", m.max_val)?;
        md.set_item("small_change", m.small_change)?;
        md.set_item("large_change", m.large_change)?;
        md.set_item("enabled", m.enabled)?;
        md.set_item("visible", m.visible)?;
        md.set_item("left", m.left)?;
        md.set_item("top", m.top)?;
        md.set_item("width", m.width)?;
        md.set_item("height", m.height)?;
        md.set_item("parent", m.parent.as_deref())?;
        md.set_item("page_index", m.page_index)?;
        md.set_item("order", m.order)?;
        md.set_item("removed", m.removed)?;
        out.set_item(k, md)?;
    }
    Ok(out.unbind())
}

fn debug_snapshot_to_py_dict(py: Python<'_>, snap: &vba::VbaDebugSnapshot) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("paused", snap.paused)?;
    d.set_item("finished", snap.finished)?;
    d.set_item("line", snap.line)?;
    d.set_item("module_name", snap.module_name.as_deref())?;
    d.set_item("proc_name", snap.proc_name.as_deref())?;
    let mut stack = Vec::with_capacity(snap.call_stack.len());
    for fr in &snap.call_stack {
        let fd = PyDict::new(py);
        fd.set_item("module_name", &fr.module_name)?;
        fd.set_item("proc_name", &fr.proc_name)?;
        fd.set_item("line", fr.line)?;
        stack.push(fd.unbind());
    }
    d.set_item("call_stack", stack)?;
    let mut locals = Vec::with_capacity(snap.locals.len());
    for lv in &snap.locals {
        let ld = PyDict::new(py);
        ld.set_item("name", &lv.name)?;
        ld.set_item("value", &lv.value)?;
        ld.set_item("type_name", &lv.type_name)?;
        locals.push(ld.unbind());
    }
    d.set_item("locals", locals)?;
    d.set_item("logs", &snap.logs)?;
    d.set_item("changed_cells", snap.changed_cells)?;
    d.set_item("err_number", snap.err_number)?;
    d.set_item("err_description", &snap.err_description)?;
    d.set_item("error", snap.error.as_deref())?;
    Ok(d.unbind())
}

fn vba_project_to_py_dict(py: Python<'_>, info: &vba::VbaProjectInfo) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("project_name", &info.project_name)?;
    d.set_item("sys_kind", info.sys_kind)?;
    d.set_item("lcid", info.lcid)?;
    d.set_item("codepage", info.codepage)?;
    d.set_item("doc_string", &info.doc_string)?;
    d.set_item("parse_error", info.parse_error.as_deref())?;
    let mut refs = Vec::with_capacity(info.references.len());
    for r in &info.references {
        let rd = PyDict::new(py);
        rd.set_item("name", &r.name)?;
        rd.set_item("libid", &r.libid)?;
        refs.push(rd.unbind());
    }
    d.set_item("references", refs)?;
    let mut mods = Vec::with_capacity(info.modules.len());
    for m in &info.modules {
        mods.push(vba_module_to_py_dict(py, m)?);
    }
    d.set_item("modules", mods)?;
    Ok(d.unbind())
}

fn xll_addin_to_py_dict(py: Python<'_>, info: &xll::XllAddinInfo) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("name", &info.name)?;
    d.set_item("path", &info.path)?;
    d.set_item("arch", &info.arch)?;
    let mut fns = Vec::with_capacity(info.functions.len());
    for f in &info.functions {
        let fd = PyDict::new(py);
        fd.set_item("reg_id", f.reg_id)?;
        fd.set_item("name", &f.name)?;
        fd.set_item("export_symbol", &f.export_symbol)?;
        fd.set_item("type_text", &f.type_text)?;
        fd.set_item("arg_names", &f.arg_names)?;
        fd.set_item("category", &f.category)?;
        fd.set_item("help_text", &f.help_text)?;
        fd.set_item("is_volatile", f.is_volatile)?;
        fd.set_item("is_thread_safe", f.is_thread_safe)?;
        fd.set_item("is_macro_sheet", f.is_macro_sheet)?;
        fns.push(fd.unbind());
    }
    d.set_item("functions", fns)?;
    Ok(d.unbind())
}

fn parse_underline_py(val: &Bound<'_, PyAny>) -> PyResult<UnderlineStyle> {
    if let Ok(b) = val.extract::<bool>() {
        return Ok(if b {
            UnderlineStyle::Single
        } else {
            UnderlineStyle::None
        });
    }
    if let Ok(code) = val.extract::<i32>() {
        return UnderlineStyle::from_typelib_i32(code)
            .ok_or_else(|| PyValueError::new_err(format!("unknown UnderlineStyle code {code}")));
    }
    if let Ok(s) = val.extract::<String>() {
        return UnderlineStyle::parse_str(&s)
            .ok_or_else(|| PyValueError::new_err(format!("unknown UnderlineStyle '{s}'")));
    }
    Err(PyValueError::new_err("underline must be bool, str, or int"))
}

fn parse_fill_pattern_py(val: &Bound<'_, PyAny>) -> PyResult<FillPattern> {
    if val.is_instance_of::<PyBool>() {
        return Err(PyValueError::new_err("fill pattern cannot be bool"));
    }
    if let Ok(code) = val.extract::<i32>() {
        return FillPattern::from_typelib_i32(code)
            .ok_or_else(|| PyValueError::new_err(format!("unknown FillPattern code {code}")));
    }
    if let Ok(s) = val.extract::<String>() {
        return FillPattern::parse_str(&s)
            .ok_or_else(|| PyValueError::new_err(format!("unknown FillPattern '{s}'")));
    }
    Err(PyValueError::new_err("fill pattern must be str or int"))
}

fn parse_border_line_style_py(val: &Bound<'_, PyAny>) -> PyResult<BorderLineStyle> {
    if val.is_instance_of::<PyBool>() {
        return Err(PyValueError::new_err("border line_style cannot be bool"));
    }
    if let Ok(code) = val.extract::<i32>() {
        return BorderLineStyle::from_typelib_i32(code)
            .ok_or_else(|| PyValueError::new_err(format!("unknown BorderLineStyle code {code}")));
    }
    if let Ok(s) = val.extract::<String>() {
        return BorderLineStyle::parse_str(&s)
            .ok_or_else(|| PyValueError::new_err(format!("unknown BorderLineStyle '{s}'")));
    }
    Err(PyValueError::new_err(
        "border line_style must be str or int",
    ))
}

fn parse_border_weight_py(val: &Bound<'_, PyAny>) -> PyResult<BorderWeight> {
    if val.is_instance_of::<PyBool>() {
        return Err(PyValueError::new_err("border weight cannot be bool"));
    }
    if let Ok(code) = val.extract::<i32>() {
        return BorderWeight::from_typelib_i32(code)
            .ok_or_else(|| PyValueError::new_err(format!("unknown BorderWeight code {code}")));
    }
    if let Ok(s) = val.extract::<String>() {
        return BorderWeight::parse_str(&s)
            .ok_or_else(|| PyValueError::new_err(format!("unknown BorderWeight '{s}'")));
    }
    Err(PyValueError::new_err("border weight must be str or int"))
}

fn parse_dxf_border_edge_py(obj: &Bound<'_, PyAny>) -> PyResult<DxfBorderEdge> {
    let d = obj
        .downcast::<PyDict>()
        .map_err(|_| PyValueError::new_err("dxf border edge must be a dict"))?;
    let line_style = d
        .get_item("line_style")?
        .filter(|v| !v.is_none())
        .map(|v| parse_border_line_style_py(&v))
        .transpose()?;
    let weight = d
        .get_item("weight")?
        .filter(|v| !v.is_none())
        .map(|v| parse_border_weight_py(&v))
        .transpose()?;
    let color_rgb = parse_rgb_py_opt(d.get_item("color_rgb")?.as_ref())?;
    let mut edge = DxfBorderEdge {
        line_style,
        weight,
        color_rgb,
    };
    edge.canonicalize();
    Ok(edge)
}

fn parse_dxf_style_py(val: &Bound<'_, PyAny>) -> PyResult<DxfStyle> {
    if let Ok(json_str) = val.extract::<String>() {
        return DxfStyle::from_json(&json_str).map_err(to_py_err);
    }
    let dict = val
        .downcast::<PyDict>()
        .map_err(|_| PyValueError::new_err("dxf style must be a dict or JSON string"))?;

    let font = if let Some(f_obj) = dict.get_item("font")?.filter(|v| !v.is_none()) {
        let fd = f_obj
            .downcast::<PyDict>()
            .map_err(|_| PyValueError::new_err("dxf font must be a dict"))?;
        let name: Option<String> = fd
            .get_item("name")?
            .filter(|v| !v.is_none())
            .map(|v| v.extract())
            .transpose()?;
        let bold: Option<bool> = fd
            .get_item("bold")?
            .filter(|v| !v.is_none())
            .map(|v| v.extract())
            .transpose()?;
        let italic: Option<bool> = fd
            .get_item("italic")?
            .filter(|v| !v.is_none())
            .map(|v| v.extract())
            .transpose()?;
        let underline: Option<UnderlineStyle> = fd
            .get_item("underline")?
            .filter(|v| !v.is_none())
            .map(|v| parse_underline_py(&v))
            .transpose()?;
        let strikethrough: Option<bool> = fd
            .get_item("strikethrough")?
            .filter(|v| !v.is_none())
            .map(|v| v.extract())
            .transpose()?;
        let color_rgb = parse_rgb_py_opt(fd.get_item("color_rgb")?.as_ref())?;
        Some(DxfFont {
            name,
            bold,
            italic,
            underline,
            strikethrough,
            color_rgb,
        })
    } else {
        None
    };

    let fill = if let Some(fl_obj) = dict.get_item("fill")?.filter(|v| !v.is_none()) {
        let fld = fl_obj
            .downcast::<PyDict>()
            .map_err(|_| PyValueError::new_err("dxf fill must be a dict"))?;
        let pattern = fld
            .get_item("pattern")?
            .filter(|v| !v.is_none())
            .map(|v| parse_fill_pattern_py(&v))
            .transpose()?;
        let fg_rgb = parse_rgb_py_opt(fld.get_item("fg_rgb")?.as_ref())?;
        let bg_rgb = parse_rgb_py_opt(fld.get_item("bg_rgb")?.as_ref())?;
        Some(DxfFill {
            pattern,
            fg_rgb,
            bg_rgb,
        })
    } else {
        None
    };

    let borders = if let Some(b_obj) = dict.get_item("borders")?.filter(|v| !v.is_none()) {
        let bd = b_obj
            .downcast::<PyDict>()
            .map_err(|_| PyValueError::new_err("dxf borders must be a dict"))?;
        let get_edge = |k: &str| -> PyResult<Option<DxfBorderEdge>> {
            bd.get_item(k)?
                .filter(|v| !v.is_none())
                .map(|v| parse_dxf_border_edge_py(&v))
                .transpose()
        };
        Some(DxfBorders {
            left: get_edge("left")?,
            right: get_edge("right")?,
            top: get_edge("top")?,
            bottom: get_edge("bottom")?,
            diagonal_down: get_edge("diagonal_down")?,
            diagonal_up: get_edge("diagonal_up")?,
        })
    } else {
        None
    };

    let num_fmt: Option<String> = dict
        .get_item("num_fmt")?
        .or_else(|| dict.get_item("num_format").ok().flatten())
        .filter(|v| !v.is_none())
        .map(|v| v.extract())
        .transpose()?;

    let mut style = DxfStyle {
        font,
        fill,
        borders,
        num_fmt,
    };
    style.canonicalize();
    style.validate().map_err(to_py_err)?;
    Ok(style)
}

fn dxf_border_edge_to_py_dict(py: Python<'_>, edge: DxfBorderEdge) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("line_style", edge.line_style.map(|s| s.as_str()))?;
    d.set_item("weight", edge.weight.map(|w| w.as_str()))?;
    d.set_item("color_rgb", edge.color_rgb)?;
    Ok(d.unbind())
}

fn dxf_borders_to_py_dict(py: Python<'_>, borders: &DxfBorders) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item(
        "left",
        borders
            .left
            .map(|e| dxf_border_edge_to_py_dict(py, e))
            .transpose()?,
    )?;
    d.set_item(
        "right",
        borders
            .right
            .map(|e| dxf_border_edge_to_py_dict(py, e))
            .transpose()?,
    )?;
    d.set_item(
        "top",
        borders
            .top
            .map(|e| dxf_border_edge_to_py_dict(py, e))
            .transpose()?,
    )?;
    d.set_item(
        "bottom",
        borders
            .bottom
            .map(|e| dxf_border_edge_to_py_dict(py, e))
            .transpose()?,
    )?;
    d.set_item(
        "diagonal_down",
        borders
            .diagonal_down
            .map(|e| dxf_border_edge_to_py_dict(py, e))
            .transpose()?,
    )?;
    d.set_item(
        "diagonal_up",
        borders
            .diagonal_up
            .map(|e| dxf_border_edge_to_py_dict(py, e))
            .transpose()?,
    )?;
    Ok(d.unbind())
}

fn dxf_style_to_py_dict(py: Python<'_>, style: &DxfStyle) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    let font_dict = style
        .font
        .as_ref()
        .map(|f| -> PyResult<Py<PyDict>> {
            let fd = PyDict::new(py);
            fd.set_item("name", &f.name)?;
            fd.set_item("bold", f.bold)?;
            fd.set_item("italic", f.italic)?;
            fd.set_item("underline", f.underline.map(|u| u.as_str()))?;
            fd.set_item("strikethrough", f.strikethrough)?;
            fd.set_item("color_rgb", f.color_rgb)?;
            Ok(fd.unbind())
        })
        .transpose()?;
    let fill_dict = style
        .fill
        .as_ref()
        .map(|fl| -> PyResult<Py<PyDict>> {
            let fld = PyDict::new(py);
            fld.set_item("pattern", fl.pattern.map(|p| p.as_str()))?;
            fld.set_item("fg_rgb", fl.fg_rgb)?;
            fld.set_item("bg_rgb", fl.bg_rgb)?;
            Ok(fld.unbind())
        })
        .transpose()?;
    let borders_dict = style
        .borders
        .as_ref()
        .map(|b| dxf_borders_to_py_dict(py, b))
        .transpose()?;
    d.set_item("font", font_dict)?;
    d.set_item("fill", fill_dict)?;
    d.set_item("borders", borders_dict)?;
    d.set_item("num_fmt", &style.num_fmt)?;
    Ok(d.unbind())
}

fn parse_sqref_py(val: &Bound<'_, PyAny>) -> PyResult<Vec<(CellCoord, CellCoord)>> {
    if let Ok(s) = val.extract::<String>() {
        return parse_sqref_str(&s).map_err(to_py_err);
    }
    if let Ok((r0, c0, r1, c1)) = val.extract::<(u32, u16, u32, u16)>() {
        let tl = CellCoord::new(r0, c0).map_err(to_py_err)?;
        let br = CellCoord::new(r1, c1).map_err(to_py_err)?;
        return normalize_sqref(vec![(tl, br)]).map_err(to_py_err);
    }
    let mut ranges = Vec::new();
    for item in val.try_iter()? {
        let item = item?;
        if let Ok(s) = item.extract::<String>() {
            ranges.extend(parse_sqref_str(&s).map_err(to_py_err)?);
        } else if let Ok((r0, c0, r1, c1)) = item.extract::<(u32, u16, u32, u16)>() {
            let tl = CellCoord::new(r0, c0).map_err(to_py_err)?;
            let br = CellCoord::new(r1, c1).map_err(to_py_err)?;
            ranges.push((tl, br));
        } else if let Ok(((r0, c0), (r1, c1))) = item.extract::<((u32, u16), (u32, u16))>() {
            let tl = CellCoord::new(r0, c0).map_err(to_py_err)?;
            let br = CellCoord::new(r1, c1).map_err(to_py_err)?;
            ranges.push((tl, br));
        } else {
            return Err(PyValueError::new_err(
                "sqref entries must be A1 string, (r0, c0, r1, c1), or ((r0, c0), (r1, c1))",
            ));
        }
    }
    normalize_sqref(ranges).map_err(to_py_err)
}

fn parse_scalar_string_py(val: &Bound<'_, PyAny>) -> PyResult<String> {
    if val.is_instance_of::<PyBool>() {
        return Err(PyValueError::new_err(
            "formula/threshold value cannot be bool",
        ));
    }
    if let Ok(s) = val.extract::<String>() {
        return Ok(s);
    }
    if let Ok(n) = val.extract::<i64>() {
        return Ok(n.to_string());
    }
    if let Ok(f) = val.extract::<f64>() {
        return Ok(if f == 0.0 { 0.0 } else { f }.to_string());
    }
    Err(PyValueError::new_err(
        "formula/threshold value must be str, int, or float",
    ))
}

fn parse_cfvo_py(val: &Bound<'_, PyAny>) -> PyResult<Cfvo> {
    let d = val
        .downcast::<PyDict>()
        .map_err(|_| PyValueError::new_err("cfvo entry must be a dict"))?;
    let t_obj = d
        .get_item("cfvo_type")?
        .or_else(|| d.get_item("type").ok().flatten())
        .ok_or_else(|| PyValueError::new_err("cfvo requires 'cfvo_type'"))?;
    let cfvo_type = if !t_obj.is_instance_of::<PyBool>() {
        if let Ok(code) = t_obj.extract::<i32>() {
            CfvoType::from_typelib_i32(code)
                .ok_or_else(|| PyValueError::new_err(format!("unknown CfvoType code {code}")))?
        } else {
            let s: String = t_obj.extract()?;
            CfvoType::parse_flexible(&s).map_err(to_py_err)?
        }
    } else {
        return Err(PyValueError::new_err("cfvo_type cannot be bool"));
    };
    let val_str = d
        .get_item("val")?
        .or_else(|| d.get_item("value").ok().flatten())
        .filter(|v| !v.is_none())
        .map(|v| parse_scalar_string_py(&v))
        .transpose()?;
    let gte: bool = d
        .get_item("gte")?
        .filter(|v| !v.is_none())
        .map(|v| v.extract())
        .transpose()?
        .unwrap_or(true);
    Ok(Cfvo {
        cfvo_type,
        val: val_str,
        gte,
    })
}

fn cfvo_to_py_dict(py: Python<'_>, cfvo: &Cfvo) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("cfvo_type", cfvo.cfvo_type.as_str())?;
    d.set_item("val", &cfvo.val)?;
    d.set_item("gte", cfvo.gte)?;
    Ok(d.unbind())
}

fn extract_dxf_spec_py(
    dict: &Bound<'_, PyDict>,
    pending_dxf: &mut Option<DxfStyle>,
) -> PyResult<Option<u32>> {
    if let Some(id_obj) = dict.get_item("dxf_id")? {
        if id_obj.is_none() {
            return Ok(None);
        }
        if id_obj.is_instance_of::<PyBool>() {
            return Err(PyValueError::new_err("dxf_id cannot be bool"));
        }
        return id_obj.extract::<u32>().map(Some);
    }
    if let Some(dxf_obj) = dict
        .get_item("dxf")?
        .or_else(|| dict.get_item("style").ok().flatten())
        .filter(|v| !v.is_none())
    {
        let parsed = parse_dxf_style_py(&dxf_obj)?;
        *pending_dxf = Some(parsed);
        return Ok(None);
    }
    Ok(None)
}

struct ParsedPyCfRule {
    kind: CfRuleKind,
    pending_dxf: Option<DxfStyle>,
    priority: Option<u32>,
    stop_if_true: Option<bool>,
}

fn parse_cf_rule_kind_py(val: &Bound<'_, PyAny>) -> PyResult<ParsedPyCfRule> {
    if let Ok(json_str) = val.extract::<String>() {
        let kind: CfRuleKind = serde_json::from_str(&json_str)
            .map_err(|e| PyValueError::new_err(format!("invalid CF rule JSON: {e}")))?;
        return Ok(ParsedPyCfRule {
            kind,
            pending_dxf: None,
            priority: None,
            stop_if_true: None,
        });
    }
    let dict = val
        .downcast::<PyDict>()
        .map_err(|_| PyValueError::new_err("CF rule must be a dict or JSON string"))?;

    let opt_priority: Option<u32> = dict
        .get_item("priority")?
        .filter(|v| !v.is_none())
        .map(|v| v.extract())
        .transpose()?;
    let opt_stop: Option<bool> = dict
        .get_item("stop_if_true")?
        .filter(|v| !v.is_none())
        .map(|v| v.extract())
        .transpose()?;

    let kind_raw: String = dict
        .get_item("kind")?
        .or_else(|| dict.get_item("type").ok().flatten())
        .ok_or_else(|| PyValueError::new_err("CF rule dict requires 'kind'"))?
        .extract()?;
    let kind_norm = kind_raw.trim().to_ascii_lowercase().replace('-', "_");
    let mut pending_dxf: Option<DxfStyle> = None;

    let parsed = match kind_norm.as_str() {
        "cell_is" | "cell_value" | "cellis" => {
            let op_obj = dict
                .get_item("operator")?
                .or_else(|| dict.get_item("op").ok().flatten())
                .ok_or_else(|| PyValueError::new_err("cell_is rule requires 'operator'"))?;
            let operator = if !op_obj.is_instance_of::<PyBool>() {
                if let Ok(code) = op_obj.extract::<i32>() {
                    CfOperator::from_typelib_i32(code).ok_or_else(|| {
                        PyValueError::new_err(format!("unknown CfOperator code {code}"))
                    })?
                } else {
                    let s: String = op_obj.extract()?;
                    CfOperator::parse_flexible(&s).map_err(to_py_err)?
                }
            } else {
                return Err(PyValueError::new_err("operator cannot be bool"));
            };
            let f1_obj = dict
                .get_item("formula1")?
                .ok_or_else(|| PyValueError::new_err("cell_is rule requires 'formula1'"))?;
            let formula1 = parse_scalar_string_py(&f1_obj)?;
            let formula2 = dict
                .get_item("formula2")?
                .filter(|v| !v.is_none())
                .map(|v| parse_scalar_string_py(&v))
                .transpose()?;
            let dxf_id = extract_dxf_spec_py(dict, &mut pending_dxf)?;
            CfRuleKind::CellIs {
                operator,
                formula1,
                formula2,
                dxf_id,
            }
        }
        "expression" => {
            let formula: String = dict
                .get_item("formula")?
                .ok_or_else(|| PyValueError::new_err("expression rule requires 'formula'"))?
                .extract()?;
            let dxf_id = extract_dxf_spec_py(dict, &mut pending_dxf)?;
            CfRuleKind::Expression { formula, dxf_id }
        }
        "text_rule" | "text" | "contains_text" | "not_contains_text" | "begins_with"
        | "ends_with" => {
            let op = if let Some(op_obj) = dict
                .get_item("op")?
                .or_else(|| dict.get_item("operator").ok().flatten())
                .filter(|v| !v.is_none())
            {
                if op_obj.is_instance_of::<PyBool>() {
                    return Err(PyValueError::new_err("text op cannot be bool"));
                }
                if let Ok(code) = op_obj.extract::<i32>() {
                    CfTextOperator::from_typelib_i32(code).ok_or_else(|| {
                        PyValueError::new_err(format!("unknown CfTextOperator code {code}"))
                    })?
                } else {
                    let s: String = op_obj.extract()?;
                    CfTextOperator::parse_flexible(&s).map_err(to_py_err)?
                }
            } else {
                match kind_norm.as_str() {
                    "not_contains_text" => CfTextOperator::NotContains,
                    "begins_with" => CfTextOperator::BeginsWith,
                    "ends_with" => CfTextOperator::EndsWith,
                    _ => CfTextOperator::ContainsText,
                }
            };
            let text: String = dict
                .get_item("text")?
                .ok_or_else(|| PyValueError::new_err("text CF rule requires 'text'"))?
                .extract()?;
            let dxf_id = extract_dxf_spec_py(dict, &mut pending_dxf)?;
            CfRuleKind::TextRule { op, text, dxf_id }
        }
        "blanks" | "contains_blanks" | "not_contains_blanks" | "no_blanks" => {
            let default_invert = matches!(kind_norm.as_str(), "not_contains_blanks" | "no_blanks");
            let invert: bool = dict
                .get_item("invert")?
                .filter(|v| !v.is_none())
                .map(|v| v.extract())
                .transpose()?
                .unwrap_or(default_invert);
            let dxf_id = extract_dxf_spec_py(dict, &mut pending_dxf)?;
            CfRuleKind::Blanks { invert, dxf_id }
        }
        "errors" | "contains_errors" | "not_contains_errors" | "no_errors" => {
            let default_invert = matches!(kind_norm.as_str(), "not_contains_errors" | "no_errors");
            let invert: bool = dict
                .get_item("invert")?
                .filter(|v| !v.is_none())
                .map(|v| v.extract())
                .transpose()?
                .unwrap_or(default_invert);
            let dxf_id = extract_dxf_spec_py(dict, &mut pending_dxf)?;
            CfRuleKind::Errors { invert, dxf_id }
        }
        "time_period" | "timeperiod" => {
            let p_obj = dict
                .get_item("period")?
                .ok_or_else(|| PyValueError::new_err("time_period rule requires 'period'"))?;
            let period = if !p_obj.is_instance_of::<PyBool>() {
                if let Ok(code) = p_obj.extract::<i32>() {
                    CfTimePeriod::from_typelib_i32(code).ok_or_else(|| {
                        PyValueError::new_err(format!("unknown CfTimePeriod code {code}"))
                    })?
                } else {
                    let s: String = p_obj.extract()?;
                    CfTimePeriod::parse_flexible(&s).map_err(to_py_err)?
                }
            } else {
                return Err(PyValueError::new_err("period cannot be bool"));
            };
            let dxf_id = extract_dxf_spec_py(dict, &mut pending_dxf)?;
            CfRuleKind::TimePeriod { period, dxf_id }
        }
        "top_bottom" | "top10" => {
            let bottom: bool =
                if let Some(b_obj) = dict.get_item("bottom")?.filter(|v| !v.is_none()) {
                    b_obj.extract()?
                } else if let Some(t_obj) = dict.get_item("top")?.filter(|v| !v.is_none()) {
                    !t_obj.extract::<bool>()?
                } else {
                    false
                };
            let percent: bool = dict
                .get_item("percent")?
                .filter(|v| !v.is_none())
                .map(|v| v.extract())
                .transpose()?
                .unwrap_or(false);
            let rank: u32 = dict
                .get_item("rank")?
                .filter(|v| !v.is_none())
                .map(|v| v.extract())
                .transpose()?
                .unwrap_or(10);
            let dxf_id = extract_dxf_spec_py(dict, &mut pending_dxf)?;
            CfRuleKind::TopBottom {
                bottom,
                percent,
                rank,
                dxf_id,
            }
        }
        "above_average" | "aboveaverage" => {
            let above: bool = dict
                .get_item("above")?
                .filter(|v| !v.is_none())
                .map(|v| v.extract())
                .transpose()?
                .unwrap_or(true);
            let equal_average: bool = dict
                .get_item("equal_average")?
                .filter(|v| !v.is_none())
                .map(|v| v.extract())
                .transpose()?
                .unwrap_or(false);
            let std_dev: Option<u8> = dict
                .get_item("std_dev")?
                .filter(|v| !v.is_none())
                .map(|v| v.extract())
                .transpose()?;
            let dxf_id = extract_dxf_spec_py(dict, &mut pending_dxf)?;
            CfRuleKind::AboveAverage {
                above,
                equal_average,
                std_dev,
                dxf_id,
            }
        }
        "unique_duplicate" | "unique_values" | "duplicate_values" => {
            let default_unique = kind_norm == "unique_values";
            let unique: bool = dict
                .get_item("unique")?
                .filter(|v| !v.is_none())
                .map(|v| v.extract())
                .transpose()?
                .unwrap_or(default_unique);
            let dxf_id = extract_dxf_spec_py(dict, &mut pending_dxf)?;
            CfRuleKind::UniqueDuplicate { unique, dxf_id }
        }
        "data_bar" | "databar" => {
            let min_cfvo = if let Some(m_obj) = dict.get_item("min_cfvo")?.filter(|v| !v.is_none())
            {
                parse_cfvo_py(&m_obj)?
            } else {
                Cfvo::min()
            };
            let max_cfvo = if let Some(m_obj) = dict.get_item("max_cfvo")?.filter(|v| !v.is_none())
            {
                parse_cfvo_py(&m_obj)?
            } else {
                Cfvo::max()
            };
            let color_rgb =
                parse_rgb_py_opt(dict.get_item("color_rgb")?.as_ref())?.unwrap_or(0x638EC6);
            let negative_color_rgb =
                parse_rgb_py_opt(dict.get_item("negative_color_rgb")?.as_ref())?;
            let gradient: bool = dict
                .get_item("gradient")?
                .filter(|v| !v.is_none())
                .map(|v| v.extract())
                .transpose()?
                .unwrap_or(true);
            let show_value: bool = dict
                .get_item("show_value")?
                .filter(|v| !v.is_none())
                .map(|v| v.extract())
                .transpose()?
                .unwrap_or(true);
            let border_color_rgb = parse_rgb_py_opt(dict.get_item("border_color_rgb")?.as_ref())?;
            CfRuleKind::DataBar {
                min_cfvo,
                max_cfvo,
                color_rgb,
                negative_color_rgb,
                gradient,
                show_value,
                border_color_rgb,
            }
        }
        "color_scale" | "colorscale" => {
            let pts_obj = dict
                .get_item("points")?
                .ok_or_else(|| PyValueError::new_err("color_scale rule requires 'points'"))?;
            let mut points = Vec::new();
            for item in pts_obj.try_iter()? {
                let item = item?;
                if let Ok(pd) = item.downcast::<PyDict>() {
                    let cfvo_obj = pd.get_item("cfvo")?.ok_or_else(|| {
                        PyValueError::new_err("color_scale point dict requires 'cfvo'")
                    })?;
                    let cfvo = parse_cfvo_py(&cfvo_obj)?;
                    let rgb =
                        parse_rgb_py_opt(pd.get_item("color_rgb")?.as_ref())?.ok_or_else(|| {
                            PyValueError::new_err("color_scale point dict requires 'color_rgb'")
                        })?;
                    points.push((cfvo, rgb));
                } else {
                    let (cfvo_obj, rgb_obj): (Py<PyAny>, Py<PyAny>) = item.extract()?;
                    let cfvo = parse_cfvo_py(cfvo_obj.bind(item.py()))?;
                    let rgb =
                        parse_rgb_py_opt(Some(rgb_obj.bind(item.py())))?.ok_or_else(|| {
                            PyValueError::new_err("color_scale tuple color cannot be None")
                        })?;
                    points.push((cfvo, rgb));
                }
            }
            CfRuleKind::ColorScale { points }
        }
        "icon_set" | "iconset" => {
            let icon_set = if let Some(is_obj) = dict.get_item("icon_set")?.filter(|v| !v.is_none())
            {
                if is_obj.is_instance_of::<PyBool>() {
                    return Err(PyValueError::new_err("icon_set cannot be bool"));
                }
                if let Ok(code) = is_obj.extract::<i32>() {
                    CfIconSetType::from_typelib_i32(code).ok_or_else(|| {
                        PyValueError::new_err(format!("unknown CfIconSetType code {code}"))
                    })?
                } else {
                    let s: String = is_obj.extract()?;
                    CfIconSetType::parse_flexible(&s).map_err(to_py_err)?
                }
            } else {
                CfIconSetType::TrafficLights1_3
            };
            let thresholds =
                if let Some(t_obj) = dict.get_item("thresholds")?.filter(|v| !v.is_none()) {
                    let mut list = Vec::new();
                    for item in t_obj.try_iter()? {
                        list.push(parse_cfvo_py(&item?)?);
                    }
                    list
                } else {
                    icon_set.default_thresholds()
                };
            let reverse: bool = dict
                .get_item("reverse")?
                .filter(|v| !v.is_none())
                .map(|v| v.extract())
                .transpose()?
                .unwrap_or(false);
            let show_value: bool = dict
                .get_item("show_value")?
                .filter(|v| !v.is_none())
                .map(|v| v.extract())
                .transpose()?
                .unwrap_or(true);
            CfRuleKind::IconSet {
                icon_set,
                thresholds,
                reverse,
                show_value,
            }
        }
        other => {
            return Err(PyValueError::new_err(format!(
                "unknown CF rule kind '{other}'"
            )))
        }
    };

    Ok(ParsedPyCfRule {
        kind: parsed,
        pending_dxf,
        priority: opt_priority,
        stop_if_true: opt_stop,
    })
}

fn cf_rule_to_py_dict(py: Python<'_>, rule: &ConditionalFormatRule) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("id", rule.id)?;
    d.set_item("sqref", format_sqref_str(&rule.sqref))?;
    let ranges: Vec<(u32, u16, u32, u16)> = rule
        .sqref
        .iter()
        .map(|&(tl, br)| (tl.row, tl.col, br.row, br.col))
        .collect();
    d.set_item("ranges", ranges)?;
    d.set_item("priority", rule.priority)?;
    d.set_item("stop_if_true", rule.stop_if_true)?;
    d.set_item("cf_type", rule.kind.cf_type().as_str())?;

    match &rule.kind {
        CfRuleKind::CellIs {
            operator,
            formula1,
            formula2,
            dxf_id,
        } => {
            d.set_item("kind", "cell_is")?;
            d.set_item("operator", operator.as_str())?;
            d.set_item("formula1", formula1)?;
            d.set_item("formula2", formula2)?;
            d.set_item("dxf_id", *dxf_id)?;
        }
        CfRuleKind::Expression { formula, dxf_id } => {
            d.set_item("kind", "expression")?;
            d.set_item("formula", formula)?;
            d.set_item("dxf_id", *dxf_id)?;
        }
        CfRuleKind::TextRule { op, text, dxf_id } => {
            d.set_item("kind", "text_rule")?;
            d.set_item("op", op.as_str())?;
            d.set_item("text", text)?;
            d.set_item("dxf_id", *dxf_id)?;
        }
        CfRuleKind::Blanks { invert, dxf_id } => {
            d.set_item("kind", "blanks")?;
            d.set_item("invert", *invert)?;
            d.set_item("dxf_id", *dxf_id)?;
        }
        CfRuleKind::Errors { invert, dxf_id } => {
            d.set_item("kind", "errors")?;
            d.set_item("invert", *invert)?;
            d.set_item("dxf_id", *dxf_id)?;
        }
        CfRuleKind::TimePeriod { period, dxf_id } => {
            d.set_item("kind", "time_period")?;
            d.set_item("period", period.as_str())?;
            d.set_item("dxf_id", *dxf_id)?;
        }
        CfRuleKind::TopBottom {
            bottom,
            percent,
            rank,
            dxf_id,
        } => {
            d.set_item("kind", "top_bottom")?;
            d.set_item("bottom", *bottom)?;
            d.set_item("percent", *percent)?;
            d.set_item("rank", *rank)?;
            d.set_item("dxf_id", *dxf_id)?;
        }
        CfRuleKind::AboveAverage {
            above,
            equal_average,
            std_dev,
            dxf_id,
        } => {
            d.set_item("kind", "above_average")?;
            d.set_item("above", *above)?;
            d.set_item("equal_average", *equal_average)?;
            d.set_item("std_dev", *std_dev)?;
            d.set_item("dxf_id", *dxf_id)?;
        }
        CfRuleKind::UniqueDuplicate { unique, dxf_id } => {
            d.set_item("kind", "unique_duplicate")?;
            d.set_item("unique", *unique)?;
            d.set_item("dxf_id", *dxf_id)?;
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
            d.set_item("kind", "data_bar")?;
            d.set_item("min_cfvo", cfvo_to_py_dict(py, min_cfvo)?)?;
            d.set_item("max_cfvo", cfvo_to_py_dict(py, max_cfvo)?)?;
            d.set_item("color_rgb", *color_rgb)?;
            d.set_item("negative_color_rgb", *negative_color_rgb)?;
            d.set_item("gradient", *gradient)?;
            d.set_item("show_value", *show_value)?;
            d.set_item("border_color_rgb", *border_color_rgb)?;
        }
        CfRuleKind::ColorScale { points } => {
            d.set_item("kind", "color_scale")?;
            let mut py_pts = Vec::with_capacity(points.len());
            for (cfvo, rgb) in points {
                py_pts.push((cfvo_to_py_dict(py, cfvo)?, *rgb));
            }
            d.set_item("points", py_pts)?;
        }
        CfRuleKind::IconSet {
            icon_set,
            thresholds,
            reverse,
            show_value,
        } => {
            d.set_item("kind", "icon_set")?;
            d.set_item("icon_set", icon_set.as_str())?;
            let mut py_thresh = Vec::with_capacity(thresholds.len());
            for cfvo in thresholds {
                py_thresh.push(cfvo_to_py_dict(py, cfvo)?);
            }
            d.set_item("thresholds", py_thresh)?;
            d.set_item("reverse", *reverse)?;
            d.set_item("show_value", *show_value)?;
        }
    }
    Ok(d.unbind())
}

fn cf_visual_to_py_dict(py: Python<'_>, vis: &CfCellVisual) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("font_bold", vis.font_bold)?;
    d.set_item("font_italic", vis.font_italic)?;
    d.set_item("font_underline", vis.font_underline.map(|u| u.as_str()))?;
    d.set_item("font_strikethrough", vis.font_strikethrough)?;
    d.set_item("font_color_rgb", vis.font_color_rgb)?;
    d.set_item("fill_pattern", vis.fill_pattern.map(|p| p.as_str()))?;
    d.set_item("fill_fg_rgb", vis.fill_fg_rgb)?;
    d.set_item("fill_bg_rgb", vis.fill_bg_rgb)?;
    d.set_item(
        "borders",
        vis.borders
            .as_ref()
            .map(|b| dxf_borders_to_py_dict(py, b))
            .transpose()?,
    )?;
    d.set_item("num_fmt", &vis.num_fmt)?;
    let bar_dict = vis
        .data_bar
        .as_ref()
        .map(|bar| -> PyResult<Py<PyDict>> {
            let bd = PyDict::new(py);
            bd.set_item("ratio", bar.ratio)?;
            bd.set_item("axis_ratio", bar.axis_ratio)?;
            bd.set_item("is_negative", bar.is_negative)?;
            bd.set_item("color_rgb", bar.color_rgb)?;
            bd.set_item("gradient", bar.gradient)?;
            bd.set_item("border_color_rgb", bar.border_color_rgb)?;
            Ok(bd.unbind())
        })
        .transpose()?;
    d.set_item("data_bar", bar_dict)?;
    d.set_item("color_scale_rgb", vis.color_scale_rgb)?;
    let icon_dict = vis
        .icon_set
        .as_ref()
        .map(|ic| -> PyResult<Py<PyDict>> {
            let id = PyDict::new(py);
            id.set_item("icon_set", ic.icon_set.as_str())?;
            id.set_item("icon_index", ic.icon_index)?;
            Ok(id.unbind())
        })
        .transpose()?;
    d.set_item("icon_set", icon_dict)?;
    d.set_item("show_value", vis.show_value)?;
    Ok(d.unbind())
}

fn parse_validation_rule_py(
    sqref: Vec<(CellCoord, CellCoord)>,
    val: &Bound<'_, PyAny>,
) -> PyResult<ValidationRule> {
    let dict = val
        .downcast::<PyDict>()
        .map_err(|_| PyValueError::new_err("validation rule must be a dict"))?;
    let mut rule = ValidationRule::new(sqref);

    if let Some(t_obj) = dict
        .get_item("dv_type")?
        .or_else(|| dict.get_item("type").ok().flatten())
        .filter(|v| !v.is_none())
    {
        if t_obj.is_instance_of::<PyBool>() {
            return Err(PyValueError::new_err("dv_type cannot be bool"));
        }
        rule.dv_type = if let Ok(code) = t_obj.extract::<i32>() {
            ValidationType::from_typelib_i32(code).ok_or_else(|| {
                PyValueError::new_err(format!("unknown ValidationType code {code}"))
            })?
        } else {
            let s: String = t_obj.extract()?;
            ValidationType::parse_flexible(&s).map_err(to_py_err)?
        };
    }

    if let Some(op_obj) = dict.get_item("operator")?.filter(|v| !v.is_none()) {
        if op_obj.is_instance_of::<PyBool>() {
            return Err(PyValueError::new_err("operator cannot be bool"));
        }
        rule.operator = if let Ok(code) = op_obj.extract::<i32>() {
            CfOperator::from_typelib_i32(code)
                .ok_or_else(|| PyValueError::new_err(format!("unknown CfOperator code {code}")))?
        } else {
            let s: String = op_obj.extract()?;
            CfOperator::parse_flexible(&s).map_err(to_py_err)?
        };
    }

    if let Some(ab) = dict.get_item("allow_blank")?.filter(|v| !v.is_none()) {
        rule.allow_blank = ab.extract()?;
    }
    if let Some(sd) = dict.get_item("show_dropdown")?.filter(|v| !v.is_none()) {
        rule.show_dropdown = sd.extract()?;
    }
    if let Some(f1) = dict.get_item("formula1")?.filter(|v| !v.is_none()) {
        rule.formula1 = Some(parse_scalar_string_py(&f1)?);
    }
    if let Some(f2) = dict.get_item("formula2")?.filter(|v| !v.is_none()) {
        rule.formula2 = Some(parse_scalar_string_py(&f2)?);
    }
    if let Some(si) = dict.get_item("show_input")?.filter(|v| !v.is_none()) {
        rule.show_input = si.extract()?;
    }
    if let Some(it) = dict.get_item("input_title")?.filter(|v| !v.is_none()) {
        rule.input_title = it.extract()?;
    }
    if let Some(im) = dict.get_item("input_message")?.filter(|v| !v.is_none()) {
        rule.input_message = im.extract()?;
    }
    if let Some(se) = dict.get_item("show_error")?.filter(|v| !v.is_none()) {
        rule.show_error = se.extract()?;
    }
    if let Some(as_obj) = dict.get_item("alert_style")?.filter(|v| !v.is_none()) {
        if as_obj.is_instance_of::<PyBool>() {
            return Err(PyValueError::new_err("alert_style cannot be bool"));
        }
        rule.alert_style = if let Ok(code) = as_obj.extract::<i32>() {
            ValidationAlertStyle::from_typelib_i32(code).ok_or_else(|| {
                PyValueError::new_err(format!("unknown ValidationAlertStyle code {code}"))
            })?
        } else {
            let s: String = as_obj.extract()?;
            ValidationAlertStyle::parse_flexible(&s).map_err(to_py_err)?
        };
    }
    if let Some(et) = dict.get_item("error_title")?.filter(|v| !v.is_none()) {
        rule.error_title = et.extract()?;
    }
    if let Some(em) = dict.get_item("error_message")?.filter(|v| !v.is_none()) {
        rule.error_message = em.extract()?;
    }
    if let Some(im) = dict.get_item("ime_mode")?.filter(|v| !v.is_none()) {
        let s: String = im.extract()?;
        let t = s.trim();
        if !t.is_empty() {
            rule.ime_mode = Some(t.to_string());
        }
    }

    Ok(rule)
}

fn validation_rule_to_py_dict(py: Python<'_>, rule: &ValidationRule) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    let rects: Vec<(u32, u16, u32, u16)> = rule
        .sqref
        .iter()
        .map(|&(tl, br)| (tl.row, tl.col, br.row, br.col))
        .collect();
    d.set_item("sqref", format_sqref_str(&rule.sqref))?;
    d.set_item("ranges", rects)?;
    d.set_item("dv_type", rule.dv_type.as_str())?;
    d.set_item("operator", rule.operator.as_str())?;
    d.set_item("allow_blank", rule.allow_blank)?;
    d.set_item("show_dropdown", rule.show_dropdown)?;
    d.set_item("formula1", &rule.formula1)?;
    d.set_item("formula2", &rule.formula2)?;
    d.set_item("show_input", rule.show_input)?;
    d.set_item("input_title", &rule.input_title)?;
    d.set_item("input_message", &rule.input_message)?;
    d.set_item("show_error", rule.show_error)?;
    d.set_item("alert_style", rule.alert_style.as_str())?;
    d.set_item("error_title", &rule.error_title)?;
    d.set_item("error_message", &rule.error_message)?;
    d.set_item("ime_mode", &rule.ime_mode)?;
    Ok(d.unbind())
}

fn parse_anchor_placement_py(val: &Bound<'_, PyAny>) -> PyResult<AnchorPlacement> {
    if val.is_instance_of::<PyBool>() {
        return Err(PyValueError::new_err("placement cannot be bool"));
    }
    if let Ok(code) = val.extract::<i32>() {
        return AnchorPlacement::from_typelib_i32(code)
            .ok_or_else(|| PyValueError::new_err(format!("unknown AnchorPlacement code {code}")));
    }
    if let Ok(s) = val.extract::<String>() {
        return AnchorPlacement::parse_flexible(&s).map_err(to_py_err);
    }
    Err(PyValueError::new_err("placement must be str or int"))
}

fn parse_horizontal_align_py(val: &Bound<'_, PyAny>) -> PyResult<HorizontalAlign> {
    if val.is_instance_of::<PyBool>() {
        return Err(PyValueError::new_err("h_align cannot be bool"));
    }
    if let Ok(code) = val.extract::<i32>() {
        return HorizontalAlign::from_typelib_i32(code)
            .ok_or_else(|| PyValueError::new_err(format!("unknown HorizontalAlign code {code}")));
    }
    if let Ok(s) = val.extract::<String>() {
        return HorizontalAlign::parse_str(&s)
            .ok_or_else(|| PyValueError::new_err(format!("unknown HorizontalAlign '{s}'")));
    }
    Err(PyValueError::new_err("h_align must be str or int"))
}

fn parse_anchor_point_py(val: &Bound<'_, PyAny>) -> PyResult<AnchorPoint> {
    if let Ok(d) = val.downcast::<PyDict>() {
        let col: u16 = d
            .get_item("col")?
            .ok_or_else(|| PyValueError::new_err("anchor point requires 'col'"))?
            .extract()?;
        let row: u32 = d
            .get_item("row")?
            .ok_or_else(|| PyValueError::new_err("anchor point requires 'row'"))?
            .extract()?;
        let col_off_emu: i64 = d
            .get_item("col_off_emu")?
            .filter(|v| !v.is_none())
            .map(|v| v.extract())
            .transpose()?
            .unwrap_or(0);
        let row_off_emu: i64 = d
            .get_item("row_off_emu")?
            .filter(|v| !v.is_none())
            .map(|v| v.extract())
            .transpose()?
            .unwrap_or(0);
        return Ok(AnchorPoint {
            col,
            col_off_emu,
            row,
            row_off_emu,
        });
    }
    if let Ok((col, col_off_emu, row, row_off_emu)) = val.extract::<(u16, i64, u32, i64)>() {
        return Ok(AnchorPoint {
            col,
            col_off_emu,
            row,
            row_off_emu,
        });
    }
    Err(PyValueError::new_err(
        "anchor point must be dict or (col, col_off_emu, row, row_off_emu)",
    ))
}

fn parse_anchor_kind_py(val: &Bound<'_, PyAny>) -> PyResult<AnchorKind> {
    let d = val
        .downcast::<PyDict>()
        .map_err(|_| PyValueError::new_err("anchor must be a dict"))?;
    let kind_raw: String = d
        .get_item("kind")?
        .or_else(|| d.get_item("type").ok().flatten())
        .ok_or_else(|| PyValueError::new_err("anchor dict requires 'kind'"))?
        .extract()?;
    match kind_raw
        .trim()
        .to_ascii_lowercase()
        .replace('-', "_")
        .as_str()
    {
        "two_cell" | "twocell" => {
            let from_obj = d
                .get_item("from")?
                .ok_or_else(|| PyValueError::new_err("two_cell anchor requires 'from'"))?;
            let to_obj = d
                .get_item("to")?
                .ok_or_else(|| PyValueError::new_err("two_cell anchor requires 'to'"))?;
            let edit_as = match d.get_item("edit_as")?.filter(|v| !v.is_none()) {
                Some(v) => parse_anchor_placement_py(&v)?,
                None => AnchorPlacement::MoveAndSize,
            };
            Ok(AnchorKind::TwoCell {
                from: parse_anchor_point_py(&from_obj)?,
                to: parse_anchor_point_py(&to_obj)?,
                edit_as,
            })
        }
        "one_cell" | "onecell" => {
            let from_obj = d
                .get_item("from")?
                .ok_or_else(|| PyValueError::new_err("one_cell anchor requires 'from'"))?;
            let width_emu: i64 = d
                .get_item("width_emu")?
                .ok_or_else(|| PyValueError::new_err("one_cell anchor requires 'width_emu'"))?
                .extract()?;
            let height_emu: i64 = d
                .get_item("height_emu")?
                .ok_or_else(|| PyValueError::new_err("one_cell anchor requires 'height_emu'"))?
                .extract()?;
            Ok(AnchorKind::OneCell {
                from: parse_anchor_point_py(&from_obj)?,
                width_emu,
                height_emu,
            })
        }
        "absolute" => {
            let x_emu: i64 = d
                .get_item("x_emu")?
                .ok_or_else(|| PyValueError::new_err("absolute anchor requires 'x_emu'"))?
                .extract()?;
            let y_emu: i64 = d
                .get_item("y_emu")?
                .ok_or_else(|| PyValueError::new_err("absolute anchor requires 'y_emu'"))?
                .extract()?;
            let width_emu: i64 = d
                .get_item("width_emu")?
                .ok_or_else(|| PyValueError::new_err("absolute anchor requires 'width_emu'"))?
                .extract()?;
            let height_emu: i64 = d
                .get_item("height_emu")?
                .ok_or_else(|| PyValueError::new_err("absolute anchor requires 'height_emu'"))?
                .extract()?;
            Ok(AnchorKind::Absolute {
                x_emu,
                y_emu,
                width_emu,
                height_emu,
            })
        }
        other => Err(PyValueError::new_err(format!(
            "unknown anchor kind '{other}'"
        ))),
    }
}

fn apply_shape_style_dict_py(val: &Bound<'_, PyAny>, style: &mut ShapeStyle) -> PyResult<()> {
    let mut upd = DrawingUpdate::default();
    apply_shape_style_patch_dict_py(val, &mut upd)?;
    if let Some(fr) = upd.fill_rgb {
        style.fill_rgb = fr;
    }
    if let Some(fa) = upd.fill_alpha {
        style.fill_alpha = fa;
    }
    if let Some(sr) = upd.stroke_rgb {
        style.stroke_rgb = sr;
    }
    if let Some(sw) = upd.stroke_width_pt {
        style.stroke_width_pt = sw;
    }
    if let Some(ftr) = upd.font_rgb {
        style.font_rgb = ftr;
    }
    if let Some(fs) = upd.font_size_pt {
        style.font_size_pt = fs;
    }
    if let Some(b) = upd.bold {
        style.bold = b;
    }
    if let Some(ha) = upd.h_align {
        style.h_align = ha;
    }
    Ok(())
}

fn apply_shape_style_patch_dict_py(
    val: &Bound<'_, PyAny>,
    upd: &mut DrawingUpdate,
) -> PyResult<()> {
    let d = val
        .downcast::<PyDict>()
        .map_err(|_| PyValueError::new_err("shape style must be a dict"))?;
    if d.contains("fill_rgb")? {
        upd.fill_rgb = Some(parse_rgb_py_opt(d.get_item("fill_rgb")?.as_ref())?);
    }
    if let Some(v) = d.get_item("fill_alpha")?.filter(|v| !v.is_none()) {
        upd.fill_alpha = Some(v.extract()?);
    }
    if d.contains("stroke_rgb")? {
        upd.stroke_rgb = Some(parse_rgb_py_opt(d.get_item("stroke_rgb")?.as_ref())?);
    }
    if let Some(v) = d.get_item("stroke_width_pt")?.filter(|v| !v.is_none()) {
        upd.stroke_width_pt = Some(v.extract()?);
    }
    if d.contains("font_rgb")? {
        upd.font_rgb = Some(parse_rgb_py_opt(d.get_item("font_rgb")?.as_ref())?);
    }
    if let Some(v) = d.get_item("font_size_pt")?.filter(|v| !v.is_none()) {
        upd.font_size_pt = Some(v.extract()?);
    }
    if let Some(v) = d.get_item("bold")?.filter(|v| !v.is_none()) {
        upd.bold = Some(v.extract()?);
    }
    if let Some(v) = d.get_item("h_align")?.filter(|v| !v.is_none()) {
        upd.h_align = Some(parse_horizontal_align_py(&v)?);
    }
    Ok(())
}

fn anchor_point_to_py_dict(py: Python<'_>, pt: &AnchorPoint) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("col", pt.col)?;
    d.set_item("col_off_emu", pt.col_off_emu)?;
    d.set_item("row", pt.row)?;
    d.set_item("row_off_emu", pt.row_off_emu)?;
    Ok(d.unbind())
}

fn anchor_to_py_dict(py: Python<'_>, anchor: &AnchorKind) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    match anchor {
        AnchorKind::TwoCell { from, to, edit_as } => {
            d.set_item("kind", "two_cell")?;
            d.set_item("from", anchor_point_to_py_dict(py, from)?)?;
            d.set_item("to", anchor_point_to_py_dict(py, to)?)?;
            d.set_item("edit_as", edit_as.as_str())?;
        }
        AnchorKind::OneCell {
            from,
            width_emu,
            height_emu,
        } => {
            d.set_item("kind", "one_cell")?;
            d.set_item("from", anchor_point_to_py_dict(py, from)?)?;
            d.set_item("width_emu", *width_emu)?;
            d.set_item("height_emu", *height_emu)?;
        }
        AnchorKind::Absolute {
            x_emu,
            y_emu,
            width_emu,
            height_emu,
        } => {
            d.set_item("kind", "absolute")?;
            d.set_item("x_emu", *x_emu)?;
            d.set_item("y_emu", *y_emu)?;
            d.set_item("width_emu", *width_emu)?;
            d.set_item("height_emu", *height_emu)?;
        }
    }
    Ok(d.unbind())
}

fn drawing_to_py_dict(
    py: Python<'_>,
    ws: &grid::Worksheet,
    obj: &DrawingObject,
    default_col_px: f64,
    default_row_px: f64,
) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    let rect = resolve_drawing_rect(ws, obj, default_col_px, default_row_px);
    d.set_item("id", obj.id)?;
    d.set_item("name", &obj.name)?;
    d.set_item("z_order", obj.z_order)?;
    d.set_item("rotation_deg", obj.rotation_deg)?;
    d.set_item("hidden", obj.hidden)?;
    d.set_item("locked", obj.locked)?;
    d.set_item("placement", obj.anchor.placement().as_str())?;
    d.set_item("placement_code", obj.anchor.placement().to_typelib_i32())?;
    d.set_item("anchor", anchor_to_py_dict(py, &obj.anchor)?)?;
    d.set_item("rect", rect)?;
    if let Some(source) = obj.source.as_deref() {
        d.set_item("source", &source.xml)?;
        let media = PyDict::new(py);
        for rel in &source.rels {
            if let Some(id) = rel.media_id {
                media.set_item(&rel.id, id)?;
            }
        }
        d.set_item("source_media", media)?;
        if let Some(xml) = &source.diagram_xml {
            d.set_item("diagram", xml)?;
        }
    }
    match &obj.kind {
        DrawingKind::Picture {
            media_id,
            description,
        } => {
            d.set_item("kind", "picture")?;
            d.set_item("media_id", *media_id)?;
            d.set_item("description", description)?;
        }
        DrawingKind::CameraPicture {
            media_id,
            description,
            formula,
        } => {
            d.set_item("kind", "picture")?;
            d.set_item("media_id", *media_id)?;
            d.set_item("description", description)?;
            d.set_item("camera_range", formula)?;
        }
        DrawingKind::Shape {
            preset,
            text,
            style,
        } => {
            d.set_item("kind", "shape")?;
            d.set_item("preset", preset.as_str())?;
            d.set_item("text", text)?;
            let st = PyDict::new(py);
            st.set_item("fill_rgb", style.fill_rgb)?;
            st.set_item("fill_alpha", style.fill_alpha)?;
            st.set_item("stroke_rgb", style.stroke_rgb)?;
            st.set_item("stroke_width_pt", style.stroke_width_pt)?;
            st.set_item("font_rgb", style.font_rgb)?;
            st.set_item("font_size_pt", style.font_size_pt)?;
            st.set_item("bold", style.bold)?;
            st.set_item("h_align", style.h_align.as_str())?;
            st.set_item("v_align", style.v_align.as_str())?;
            d.set_item("style", st)?;
        }
        DrawingKind::ChartRef { chart_id } => {
            d.set_item("kind", "chart")?;
            d.set_item("chart_id", *chart_id)?;
        }
        DrawingKind::FormControl {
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
        } => {
            d.set_item("kind", "form_control")?;
            d.set_item("control_kind", control_kind.as_str())?;
            d.set_item("label", label)?;
            d.set_item("text", label)?;
            d.set_item("macro_name", macro_name.clone())?;
            d.set_item("linked_cell", linked_cell.clone())?;
            d.set_item("input_range", input_range.clone())?;
            d.set_item("checked", *checked)?;
            d.set_item("value", *value)?;
            d.set_item("min", *min)?;
            d.set_item("max", *max)?;
            d.set_item("step", *step)?;
        }
    }
    Ok(d.unbind())
}

fn parse_chart_enum_py<T>(
    val: &Bound<'_, PyAny>,
    from_i32: fn(i32) -> Option<T>,
    parse_flex: fn(&str) -> Result<T, GridError>,
    label: &str,
) -> PyResult<T> {
    if val.is_instance_of::<PyBool>() {
        return Err(PyValueError::new_err(format!(
            "{label} must be str or int, not bool"
        )));
    }
    if let Ok(code) = val.extract::<i32>() {
        return from_i32(code)
            .ok_or_else(|| PyValueError::new_err(format!("unknown {label} code {code}")));
    }
    if let Ok(s) = val.extract::<String>() {
        return parse_flex(&s).map_err(to_py_err);
    }
    Err(PyValueError::new_err(format!("{label} must be str or int")))
}

fn parse_chart_type_py(val: &Bound<'_, PyAny>) -> PyResult<ChartType> {
    parse_chart_enum_py(
        val,
        ChartType::from_typelib_i32,
        ChartType::parse_flexible,
        "chart_type",
    )
}

fn parse_chart_row_col_py(val: &Bound<'_, PyAny>) -> PyResult<ChartRowCol> {
    parse_chart_enum_py(
        val,
        ChartRowCol::from_typelib_i32,
        ChartRowCol::parse_flexible,
        "row_col",
    )
}

fn parse_chart_legend_pos_py(val: &Bound<'_, PyAny>) -> PyResult<ChartLegendPos> {
    parse_chart_enum_py(
        val,
        ChartLegendPos::from_typelib_i32,
        ChartLegendPos::parse_flexible,
        "legend_pos",
    )
}

fn parse_chart_display_blanks_py(val: &Bound<'_, PyAny>) -> PyResult<ChartDisplayBlanksAs> {
    parse_chart_enum_py(
        val,
        ChartDisplayBlanksAs::from_typelib_i32,
        ChartDisplayBlanksAs::parse_flexible,
        "display_blanks_as",
    )
}

fn parse_chart_axis_type_py(val: &Bound<'_, PyAny>) -> PyResult<ChartAxisType> {
    parse_chart_enum_py(
        val,
        ChartAxisType::from_typelib_i32,
        ChartAxisType::parse_flexible,
        "axis_type",
    )
}

fn parse_chart_axis_group_py(val: &Bound<'_, PyAny>) -> PyResult<ChartAxisGroup> {
    parse_chart_enum_py(
        val,
        ChartAxisGroup::from_typelib_i32,
        ChartAxisGroup::parse_flexible,
        "axis_group",
    )
}

fn parse_chart_tick_mark_py(val: &Bound<'_, PyAny>) -> PyResult<ChartTickMark> {
    parse_chart_enum_py(
        val,
        ChartTickMark::from_typelib_i32,
        ChartTickMark::parse_flexible,
        "tick_mark",
    )
}

fn parse_chart_tick_label_pos_py(val: &Bound<'_, PyAny>) -> PyResult<ChartTickLabelPos> {
    parse_chart_enum_py(
        val,
        ChartTickLabelPos::from_typelib_i32,
        ChartTickLabelPos::parse_flexible,
        "tick_label_pos",
    )
}

fn parse_chart_trendline_type_py(val: &Bound<'_, PyAny>) -> PyResult<ChartTrendlineType> {
    parse_chart_enum_py(
        val,
        ChartTrendlineType::from_typelib_i32,
        ChartTrendlineType::parse_flexible,
        "trend_type",
    )
}

fn parse_chart_data_labels_py(val: &Bound<'_, PyAny>) -> PyResult<ChartDataLabels> {
    let d = val
        .downcast::<PyDict>()
        .map_err(|_| PyValueError::new_err("data_labels must be a dict"))?;
    let mut dl = ChartDataLabels::default();
    if let Some(v) = d.get_item("show_value")?.filter(|v| !v.is_none()) {
        dl.show_value = v.extract()?;
    }
    if let Some(v) = d.get_item("show_category")?.filter(|v| !v.is_none()) {
        dl.show_category = v.extract()?;
    }
    if let Some(v) = d.get_item("show_series_name")?.filter(|v| !v.is_none()) {
        dl.show_series_name = v.extract()?;
    }
    if let Some(v) = d.get_item("show_percent")?.filter(|v| !v.is_none()) {
        dl.show_percent = v.extract()?;
    }
    if let Some(v) = d.get_item("show_legend_key")?.filter(|v| !v.is_none()) {
        dl.show_legend_key = v.extract()?;
    }
    if let Some(v) = d.get_item("position")?.filter(|v| !v.is_none()) {
        dl.position = Some(v.extract()?);
    }
    if let Some(v) = d.get_item("show_leader_lines")?.filter(|v| !v.is_none()) {
        dl.show_leader_lines = v.extract()?;
    }
    if d.contains("leader_lines_color_rgb")? {
        dl.leader_lines_color_rgb =
            parse_rgb_py_opt(d.get_item("leader_lines_color_rgb")?.as_ref())?;
    }
    if let Some(v) = d.get_item("separator")?.filter(|v| !v.is_none()) {
        dl.separator = Some(v.extract()?);
    }
    if let Some(v) = d.get_item("point_labels")?.filter(|v| !v.is_none()) {
        let seq = v
            .downcast::<PyList>()
            .map_err(|_| PyValueError::new_err("point_labels must be a list of dicts"))?;
        for item in seq.iter() {
            let pd = item
                .downcast::<PyDict>()
                .map_err(|_| PyValueError::new_err("each point_label must be a dict"))?;
            let idx: u32 = pd
                .get_item("idx")?
                .ok_or_else(|| PyValueError::new_err("point_label requires 'idx'"))?
                .extract()?;
            let mut pl = crate::grid::chart::ChartPointDataLabel {
                idx,
                ..Default::default()
            };
            if let Some(pv) = pd.get_item("text")?.filter(|v| !v.is_none()) {
                pl.text = Some(pv.extract()?);
            }
            if let Some(pv) = pd.get_item("show_value")?.filter(|v| !v.is_none()) {
                pl.show_value = Some(pv.extract()?);
            }
            if let Some(pv) = pd.get_item("show_category")?.filter(|v| !v.is_none()) {
                pl.show_category = Some(pv.extract()?);
            }
            if let Some(pv) = pd.get_item("show_series_name")?.filter(|v| !v.is_none()) {
                pl.show_series_name = Some(pv.extract()?);
            }
            if let Some(pv) = pd.get_item("show_percent")?.filter(|v| !v.is_none()) {
                pl.show_percent = Some(pv.extract()?);
            }
            if let Some(pv) = pd.get_item("show_legend_key")?.filter(|v| !v.is_none()) {
                pl.show_legend_key = Some(pv.extract()?);
            }
            if let Some(pv) = pd.get_item("position")?.filter(|v| !v.is_none()) {
                pl.position = Some(pv.extract()?);
            }
            dl.point_labels.push(pl);
        }
    }
    Ok(dl)
}

fn parse_chart_manual_layout_py(val: &Bound<'_, PyAny>) -> PyResult<ChartManualLayout> {
    let d = val
        .downcast::<PyDict>()
        .map_err(|_| PyValueError::new_err("manual layout must be a dict"))?;
    let mut ml = ChartManualLayout::default();
    if let Some(v) = d.get_item("layout_target")?.filter(|v| !v.is_none()) {
        ml.layout_target = Some(v.extract()?);
    }
    if let Some(v) = d.get_item("x_mode")?.filter(|v| !v.is_none()) {
        ml.x_mode = Some(v.extract()?);
    }
    if let Some(v) = d.get_item("y_mode")?.filter(|v| !v.is_none()) {
        ml.y_mode = Some(v.extract()?);
    }
    if let Some(v) = d.get_item("x")?.filter(|v| !v.is_none()) {
        ml.x = Some(v.extract()?);
    }
    if let Some(v) = d.get_item("y")?.filter(|v| !v.is_none()) {
        ml.y = Some(v.extract()?);
    }
    if let Some(v) = d.get_item("w")?.filter(|v| !v.is_none()) {
        ml.w = Some(v.extract()?);
    }
    if let Some(v) = d.get_item("h")?.filter(|v| !v.is_none()) {
        ml.h = Some(v.extract()?);
    }
    ml.validate().map_err(to_py_err)?;
    Ok(ml)
}

fn chart_manual_layout_to_py_dict(py: Python<'_>, ml: &ChartManualLayout) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("layout_target", &ml.layout_target)?;
    d.set_item("x_mode", &ml.x_mode)?;
    d.set_item("y_mode", &ml.y_mode)?;
    d.set_item("x", ml.x)?;
    d.set_item("y", ml.y)?;
    d.set_item("w", ml.w)?;
    d.set_item("h", ml.h)?;
    Ok(d.unbind())
}

fn parse_chart_trendline_py(val: &Bound<'_, PyAny>) -> PyResult<ChartTrendline> {
    let d = val
        .downcast::<PyDict>()
        .map_err(|_| PyValueError::new_err("trendline entry must be a dict"))?;
    let mut tl = ChartTrendline::default();
    if let Some(v) = d
        .get_item("trend_type")?
        .or(d.get_item("type")?)
        .filter(|v| !v.is_none())
    {
        tl.trend_type = parse_chart_trendline_type_py(&v)?;
    }
    if let Some(v) = d.get_item("order")?.filter(|v| !v.is_none()) {
        tl.order = v.extract()?;
    }
    if let Some(v) = d.get_item("period")?.filter(|v| !v.is_none()) {
        tl.period = v.extract()?;
    }
    if let Some(v) = d.get_item("name")?.filter(|v| !v.is_none()) {
        tl.name = Some(v.extract()?);
    }
    if let Some(v) = d.get_item("forward")?.filter(|v| !v.is_none()) {
        tl.forward = v.extract()?;
    }
    if let Some(v) = d.get_item("backward")?.filter(|v| !v.is_none()) {
        tl.backward = v.extract()?;
    }
    if let Some(v) = d.get_item("intercept")?.filter(|v| !v.is_none()) {
        tl.intercept = Some(v.extract()?);
    }
    if let Some(v) = d
        .get_item("display_equation")?
        .or(d.get_item("display_eq")?)
        .filter(|v| !v.is_none())
    {
        tl.display_equation = v.extract()?;
    }
    if let Some(v) = d
        .get_item("display_r_squared")?
        .or(d.get_item("display_r_sqr")?)
        .filter(|v| !v.is_none())
    {
        tl.display_r_squared = v.extract()?;
    }
    if d.contains("color_rgb")? {
        tl.color_rgb = parse_rgb_py_opt(d.get_item("color_rgb")?.as_ref())?;
    }
    if let Some(v) = d.get_item("label_num_format")?.filter(|v| !v.is_none()) {
        tl.label_num_format = Some(v.extract()?);
    }
    tl.validate().map_err(to_py_err)?;
    Ok(tl)
}

fn parse_chart_error_bars_py(val: &Bound<'_, PyAny>) -> PyResult<ChartErrorBars> {
    let d = val
        .downcast::<PyDict>()
        .map_err(|_| PyValueError::new_err("error_bars must be a dict"))?;
    let mut eb = ChartErrorBars::default();
    if let Some(v) = d
        .get_item("error_type")?
        .or(d.get_item("type")?)
        .filter(|v| !v.is_none())
    {
        if let Ok(code) = v.extract::<i32>() {
            eb.error_type = ChartErrorBarType::from_typelib_i32(code).ok_or_else(|| {
                PyValueError::new_err(format!("unknown error bar type code {code}"))
            })?;
        } else {
            let s: String = v.extract()?;
            eb.error_type = ChartErrorBarType::parse_flexible(&s).map_err(to_py_err)?;
        }
    }
    if let Some(v) = d.get_item("direction")?.filter(|v| !v.is_none()) {
        if let Ok(code) = v.extract::<i32>() {
            eb.direction = ChartErrorBarDirection::from_typelib_i32(code).ok_or_else(|| {
                PyValueError::new_err(format!("unknown error bar direction code {code}"))
            })?;
        } else {
            let s: String = v.extract()?;
            eb.direction = ChartErrorBarDirection::parse_flexible(&s).map_err(to_py_err)?;
        }
    }
    if let Some(v) = d.get_item("value")?.filter(|v| !v.is_none()) {
        eb.value = v.extract()?;
    }
    if let Some(v) = d.get_item("no_end_cap")?.filter(|v| !v.is_none()) {
        eb.no_end_cap = v.extract()?;
    }
    eb.validate().map_err(to_py_err)?;
    Ok(eb)
}

fn chart_error_bars_to_py_dict(py: Python<'_>, eb: &ChartErrorBars) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("error_type", eb.error_type.as_str())?;
    d.set_item("error_type_code", eb.error_type.to_typelib_i32())?;
    d.set_item("direction", eb.direction.as_str())?;
    d.set_item("direction_code", eb.direction.to_typelib_i32())?;
    d.set_item("value", eb.value)?;
    d.set_item("no_end_cap", eb.no_end_cap)?;
    Ok(d.unbind())
}

fn parse_chart_series_py(val: &Bound<'_, PyAny>) -> PyResult<ChartSeries> {
    let d = val
        .downcast::<PyDict>()
        .map_err(|_| PyValueError::new_err("chart series entry must be a dict"))?;
    let mut ser = ChartSeries::default();
    if let Some(v) = d.get_item("name")?.filter(|v| !v.is_none()) {
        ser.name = Some(v.extract()?);
    }
    if let Some(v) = d.get_item("name_formula")?.filter(|v| !v.is_none()) {
        ser.name_formula = Some(v.extract()?);
    }
    if let Some(v) = d.get_item("categories_formula")?.filter(|v| !v.is_none()) {
        ser.categories_formula = Some(v.extract()?);
    }
    if let Some(v) = d.get_item("values_formula")?.filter(|v| !v.is_none()) {
        ser.values_formula = v.extract()?;
    }
    if let Some(v) = d.get_item("bubble_sizes_formula")?.filter(|v| !v.is_none()) {
        ser.bubble_sizes_formula = Some(v.extract()?);
    }
    if let Some(v) = d.get_item("chart_type")?.filter(|v| !v.is_none()) {
        ser.chart_type = Some(parse_chart_type_py(&v)?);
    }
    if let Some(v) = d.get_item("axis_group")?.filter(|v| !v.is_none()) {
        ser.axis_group = parse_chart_axis_group_py(&v)?;
    }
    if d.contains("color_rgb")? {
        ser.color_rgb = parse_rgb_py_opt(d.get_item("color_rgb")?.as_ref())?;
    }
    if let Some(v) = d.get_item("marker_style")?.filter(|v| !v.is_none()) {
        ser.marker_style = Some(v.extract()?);
    }
    if let Some(v) = d.get_item("marker_size")?.filter(|v| !v.is_none()) {
        ser.marker_size = Some(v.extract()?);
    }
    if let Some(v) = d.get_item("smooth")?.filter(|v| !v.is_none()) {
        ser.smooth = Some(v.extract()?);
    }
    if let Some(v) = d.get_item("explosion_pct")?.filter(|v| !v.is_none()) {
        ser.explosion_pct = Some(v.extract()?);
    }
    if let Some(v) = d.get_item("point_colors")?.filter(|v| !v.is_none()) {
        ser.point_colors = v.extract()?;
    }
    if let Some(v) = d.get_item("waterfall_totals")?.filter(|v| !v.is_none()) {
        ser.waterfall_totals = v.extract()?;
    }
    if let Some(v) = d.get_item("data_labels")?.filter(|v| !v.is_none()) {
        ser.data_labels = Some(parse_chart_data_labels_py(&v)?);
    }
    if let Some(v) = d.get_item("error_bars")?.filter(|v| !v.is_none()) {
        ser.error_bars = Some(parse_chart_error_bars_py(&v)?);
    }
    if let Some(v) = d.get_item("trendlines")?.filter(|v| !v.is_none()) {
        let mut tls = Vec::new();
        for item in v.try_iter()? {
            tls.push(parse_chart_trendline_py(&item?)?);
        }
        ser.trendlines = tls;
    }
    if let Some(v) = d.get_item("cached_categories")?.filter(|v| !v.is_none()) {
        ser.cached_categories = v.extract()?;
    }
    if let Some(v) = d.get_item("cached_values")?.filter(|v| !v.is_none()) {
        ser.cached_values = v.extract()?;
    }
    if let Some(v) = d.get_item("cached_bubble_sizes")?.filter(|v| !v.is_none()) {
        ser.cached_bubble_sizes = v.extract()?;
    }
    ser.validate().map_err(to_py_err)?;
    Ok(ser)
}

fn parse_chart_series_list_py(val: &Bound<'_, PyAny>) -> PyResult<Vec<ChartSeries>> {
    let mut out = Vec::new();
    for item in val.try_iter()? {
        out.push(parse_chart_series_py(&item?)?);
    }
    Ok(out)
}

#[allow(clippy::too_many_arguments)]
fn build_chart_update_py(
    wb: &Workbook,
    prev: &ChartSpec,
    chart_type: Option<&Bound<'_, PyAny>>,
    title: Option<String>,
    clear_title: bool,
    title_formula: Option<String>,
    clear_title_formula: bool,
    show_legend: Option<bool>,
    legend_pos: Option<&Bound<'_, PyAny>>,
    plot_visible_only: Option<bool>,
    display_blanks_as: Option<&Bound<'_, PyAny>>,
    row_col: Option<&Bound<'_, PyAny>>,
    source_range: Option<String>,
    clear_source_range: bool,
    pivot_source: Option<&Bound<'_, PyAny>>,
    clear_pivot_source: bool,
    style_id: Option<u32>,
    clear_style_id: bool,
    hole_size_pct: Option<u8>,
    gap_width_pct: Option<u16>,
    overlap_pct: Option<i16>,
    vary_colors: Option<bool>,
    show_data_table: Option<bool>,
    data_table_show_keys: Option<bool>,
    data_table_show_horz_border: Option<bool>,
    data_table_show_vert_border: Option<bool>,
    data_table_show_outline: Option<bool>,
    drop_lines: Option<bool>,
    gap_depth_pct: Option<u16>,
    show_dlbls_over_max: Option<bool>,
    plot_area_layout: Option<&Bound<'_, PyAny>>,
    legend_layout: Option<&Bound<'_, PyAny>>,
    bubble_scale_pct: Option<u16>,
    bubble_size_represents: Option<String>,
    show_neg_bubbles: Option<bool>,
    bar_shape: Option<String>,
    up_down_bars: Option<bool>,
    up_down_bars_gap_width: Option<u16>,
    up_bars_fill_rgb: Option<&Bound<'_, PyAny>>,
    down_bars_fill_rgb: Option<&Bound<'_, PyAny>>,
    of_pie_custom_split_pts: Option<Vec<u32>>,
    series: Option<&Bound<'_, PyAny>>,
    x_axis: Option<&Bound<'_, PyAny>>,
    y_axis: Option<&Bound<'_, PyAny>>,
    secondary_x_axis: Option<&Bound<'_, PyAny>>,
    clear_secondary_x_axis: bool,
    secondary_y_axis: Option<&Bound<'_, PyAny>>,
    clear_secondary_y_axis: bool,
) -> PyResult<ChartUpdate> {
    let mut upd = ChartUpdate::default();
    if let Some(v) = chart_type.filter(|v| !v.is_none()) {
        upd.chart_type = Some(parse_chart_type_py(v)?);
    }
    if clear_title {
        upd.title = Some(None);
    } else if let Some(t) = title {
        upd.title = Some(Some(t));
    }
    if clear_title_formula {
        upd.title_formula = Some(None);
    } else if let Some(tf) = title_formula {
        upd.title_formula = Some(Some(tf));
    }
    upd.show_legend = show_legend;
    if let Some(v) = legend_pos.filter(|v| !v.is_none()) {
        upd.legend_pos = Some(parse_chart_legend_pos_py(v)?);
    }
    upd.plot_visible_only = plot_visible_only;
    if let Some(v) = display_blanks_as.filter(|v| !v.is_none()) {
        upd.display_blanks_as = Some(parse_chart_display_blanks_py(v)?);
    }
    if let Some(v) = row_col.filter(|v| !v.is_none()) {
        upd.row_col = Some(parse_chart_row_col_py(v)?);
    }
    if clear_source_range {
        upd.source_range = Some(None);
    } else if let Some(sr) = source_range {
        upd.source_range = Some(Some(sr));
    }
    if clear_pivot_source {
        upd.pivot_source = Some(None);
    } else if let Some(ps) = pivot_source.filter(|v| !v.is_none()) {
        upd.pivot_source = Some(Some(parse_pivot_chart_source_py(wb, ps)?));
    }
    if clear_style_id {
        upd.style_id = Some(None);
    } else if let Some(si) = style_id {
        upd.style_id = Some(Some(si));
    }
    upd.hole_size_pct = hole_size_pct;
    if let Some(gw) = gap_width_pct {
        upd.gap_width_pct = Some(Some(gw));
    }
    if let Some(ov) = overlap_pct {
        upd.overlap_pct = Some(Some(ov));
    }
    if let Some(vc) = vary_colors {
        upd.vary_colors = Some(Some(vc));
    }
    upd.show_data_table = show_data_table;
    upd.data_table_show_keys = data_table_show_keys;
    upd.data_table_show_horz_border = data_table_show_horz_border;
    upd.data_table_show_vert_border = data_table_show_vert_border;
    upd.data_table_show_outline = data_table_show_outline;
    upd.drop_lines = drop_lines;
    if let Some(gd) = gap_depth_pct {
        upd.gap_depth_pct = Some(Some(gd));
    }
    if let Some(sd) = show_dlbls_over_max {
        upd.show_dlbls_over_max = Some(Some(sd));
    }
    if let Some(pl) = plot_area_layout.filter(|v| !v.is_none()) {
        upd.plot_area_layout = Some(Some(parse_chart_manual_layout_py(pl)?));
    }
    if let Some(ll) = legend_layout.filter(|v| !v.is_none()) {
        upd.legend_layout = Some(Some(parse_chart_manual_layout_py(ll)?));
    }
    if let Some(bs) = bubble_scale_pct {
        upd.bubble_scale_pct = Some(Some(bs));
    }
    if let Some(bsr) = bubble_size_represents {
        let norm = crate::grid::chart::normalize_bubble_size_represents(&bsr)
            .map(str::to_string)
            .unwrap_or(bsr);
        upd.bubble_size_represents = Some(Some(norm));
    }
    if let Some(snb) = show_neg_bubbles {
        upd.show_neg_bubbles = Some(Some(snb));
    }
    if let Some(sh) = bar_shape {
        let norm = crate::grid::chart::normalize_bar_shape(&sh)
            .map(str::to_string)
            .unwrap_or(sh);
        upd.bar_shape = Some(Some(norm));
    }
    upd.up_down_bars = up_down_bars;
    if let Some(ugw) = up_down_bars_gap_width {
        upd.up_down_bars_gap_width = Some(Some(ugw));
    }
    if up_bars_fill_rgb.is_some() {
        upd.up_bars_fill_rgb = Some(parse_rgb_py_opt(up_bars_fill_rgb)?);
    }
    if down_bars_fill_rgb.is_some() {
        upd.down_bars_fill_rgb = Some(parse_rgb_py_opt(down_bars_fill_rgb)?);
    }
    if let Some(pts) = of_pie_custom_split_pts {
        upd.of_pie_custom_split_pts = Some(pts);
    }
    if let Some(ser_any) = series.filter(|v| !v.is_none()) {
        upd.series = Some(parse_chart_series_list_py(ser_any)?);
    }
    if let Some(ax) = x_axis.filter(|v| !v.is_none()) {
        upd.x_axis = Some(parse_chart_axis_py(ax, prev.x_axis.clone())?);
    }
    if let Some(ay) = y_axis.filter(|v| !v.is_none()) {
        upd.y_axis = Some(parse_chart_axis_py(ay, prev.y_axis.clone())?);
    }
    if clear_secondary_x_axis {
        upd.secondary_x_axis = Some(None);
    } else if let Some(sax) = secondary_x_axis.filter(|v| !v.is_none()) {
        let def = prev
            .secondary_x_axis
            .clone()
            .unwrap_or_else(|| ChartAxisSpec {
                axis_group: ChartAxisGroup::Secondary,
                ..ChartAxisSpec::default()
            });
        upd.secondary_x_axis = Some(Some(parse_chart_axis_py(sax, def)?));
    }
    if clear_secondary_y_axis {
        upd.secondary_y_axis = Some(None);
    } else if let Some(say) = secondary_y_axis.filter(|v| !v.is_none()) {
        let def = prev
            .secondary_y_axis
            .clone()
            .unwrap_or_else(|| ChartAxisSpec::default_value(ChartAxisGroup::Secondary));
        upd.secondary_y_axis = Some(Some(parse_chart_axis_py(say, def)?));
    }
    Ok(upd)
}

fn parse_chart_axis_py(val: &Bound<'_, PyAny>, mut ax: ChartAxisSpec) -> PyResult<ChartAxisSpec> {
    let d = val
        .downcast::<PyDict>()
        .map_err(|_| PyValueError::new_err("chart axis spec must be a dict"))?;
    if let Some(v) = d.get_item("axis_type")?.filter(|v| !v.is_none()) {
        ax.axis_type = parse_chart_axis_type_py(&v)?;
    }
    if let Some(v) = d.get_item("axis_group")?.filter(|v| !v.is_none()) {
        ax.axis_group = parse_chart_axis_group_py(&v)?;
    }
    if d.contains("title")? {
        ax.title = d
            .get_item("title")?
            .filter(|v| !v.is_none())
            .map(|v| v.extract())
            .transpose()?;
    }
    if let Some(v) = d.get_item("visible")?.filter(|v| !v.is_none()) {
        ax.visible = v.extract()?;
    }
    if d.contains("min")? {
        ax.min = d
            .get_item("min")?
            .filter(|v| !v.is_none())
            .map(|v| v.extract())
            .transpose()?;
    }
    if d.contains("max")? {
        ax.max = d
            .get_item("max")?
            .filter(|v| !v.is_none())
            .map(|v| v.extract())
            .transpose()?;
    }
    if d.contains("major_unit")? {
        ax.major_unit = d
            .get_item("major_unit")?
            .filter(|v| !v.is_none())
            .map(|v| v.extract())
            .transpose()?;
    }
    if d.contains("minor_unit")? {
        ax.minor_unit = d
            .get_item("minor_unit")?
            .filter(|v| !v.is_none())
            .map(|v| v.extract())
            .transpose()?;
    }
    if let Some(v) = d.get_item("major_gridlines")?.filter(|v| !v.is_none()) {
        ax.major_gridlines = v.extract()?;
    }
    if let Some(v) = d.get_item("minor_gridlines")?.filter(|v| !v.is_none()) {
        ax.minor_gridlines = v.extract()?;
    }
    if let Some(v) = d.get_item("major_tick_mark")?.filter(|v| !v.is_none()) {
        ax.major_tick_mark = parse_chart_tick_mark_py(&v)?;
    }
    if let Some(v) = d.get_item("minor_tick_mark")?.filter(|v| !v.is_none()) {
        ax.minor_tick_mark = parse_chart_tick_mark_py(&v)?;
    }
    if let Some(v) = d.get_item("tick_label_pos")?.filter(|v| !v.is_none()) {
        ax.tick_label_pos = parse_chart_tick_label_pos_py(&v)?;
    }
    if d.contains("num_format")? {
        ax.num_format = d
            .get_item("num_format")?
            .filter(|v| !v.is_none())
            .map(|v| v.extract())
            .transpose()?;
    }
    if d.contains("crosses")? {
        ax.crosses = d
            .get_item("crosses")?
            .filter(|v| !v.is_none())
            .map(|v| v.extract())
            .transpose()?;
    }
    if d.contains("crosses_at")? {
        ax.crosses_at = d
            .get_item("crosses_at")?
            .filter(|v| !v.is_none())
            .map(|v| v.extract())
            .transpose()?;
    }
    if d.contains("log_base")? {
        ax.log_base = d
            .get_item("log_base")?
            .filter(|v| !v.is_none())
            .map(|v| v.extract())
            .transpose()?;
    }
    if let Some(v) = d.get_item("reversed")?.filter(|v| !v.is_none()) {
        ax.reversed = v.extract()?;
    }
    if d.contains("display_units")? {
        ax.display_units = d
            .get_item("display_units")?
            .filter(|v| !v.is_none())
            .map(|v| v.extract::<String>())
            .transpose()?
            .map(|s| {
                crate::grid::chart::normalize_display_units(&s)
                    .map(str::to_string)
                    .unwrap_or(s)
            });
    }
    if let Some(v) = d
        .get_item("show_display_units_label")?
        .filter(|v| !v.is_none())
    {
        ax.show_display_units_label = v.extract()?;
    }
    if d.contains("custom_display_unit")? {
        ax.custom_display_unit = d
            .get_item("custom_display_unit")?
            .filter(|v| !v.is_none())
            .map(|v| v.extract())
            .transpose()?;
    }
    if d.contains("tick_label_skip")? {
        ax.tick_label_skip = d
            .get_item("tick_label_skip")?
            .filter(|v| !v.is_none())
            .map(|v| v.extract())
            .transpose()?;
    }
    if d.contains("tick_mark_skip")? {
        ax.tick_mark_skip = d
            .get_item("tick_mark_skip")?
            .filter(|v| !v.is_none())
            .map(|v| v.extract())
            .transpose()?;
    }
    if d.contains("label_offset_pct")? {
        ax.label_offset_pct = d
            .get_item("label_offset_pct")?
            .filter(|v| !v.is_none())
            .map(|v| v.extract())
            .transpose()?;
    }
    if d.contains("no_multi_level_lbl")? {
        ax.no_multi_level_lbl = d
            .get_item("no_multi_level_lbl")?
            .filter(|v| !v.is_none())
            .map(|v| v.extract())
            .transpose()?;
    }
    ax.validate().map_err(to_py_err)?;
    Ok(ax)
}

fn find_chart_drawing<'a>(
    wb: &'a Workbook,
    sheet_hint: &str,
    chart_id: u32,
) -> Option<(&'a grid::Worksheet, &'a DrawingObject)> {
    if let Ok(ws) = wb.sheet(sheet_hint) {
        if let Some(d) = ws
            .drawings()
            .iter()
            .find(|d| matches!(d.kind, DrawingKind::ChartRef { chart_id: cid } if cid == chart_id))
        {
            return Some((ws, d));
        }
    }
    for sname in wb.sheet_names() {
        if let Ok(ws) = wb.sheet(sname) {
            if let Some(d) = ws.drawings().iter().find(
                |d| matches!(d.kind, DrawingKind::ChartRef { chart_id: cid } if cid == chart_id),
            ) {
                return Some((ws, d));
            }
        }
    }
    None
}

fn chart_data_labels_to_py_dict(py: Python<'_>, dl: &ChartDataLabels) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("show_value", dl.show_value)?;
    d.set_item("show_category", dl.show_category)?;
    d.set_item("show_series_name", dl.show_series_name)?;
    d.set_item("show_percent", dl.show_percent)?;
    d.set_item("show_legend_key", dl.show_legend_key)?;
    d.set_item("position", &dl.position)?;
    d.set_item("show_leader_lines", dl.show_leader_lines)?;
    d.set_item("leader_lines_color_rgb", dl.leader_lines_color_rgb)?;
    d.set_item("separator", &dl.separator)?;
    let pls: Vec<Py<PyDict>> = dl
        .point_labels
        .iter()
        .map(|p| {
            let pd = PyDict::new(py);
            pd.set_item("idx", p.idx)?;
            pd.set_item("text", &p.text)?;
            pd.set_item("show_value", p.show_value)?;
            pd.set_item("show_category", p.show_category)?;
            pd.set_item("show_series_name", p.show_series_name)?;
            pd.set_item("show_percent", p.show_percent)?;
            pd.set_item("show_legend_key", p.show_legend_key)?;
            pd.set_item("position", &p.position)?;
            Ok(pd.unbind())
        })
        .collect::<PyResult<_>>()?;
    d.set_item("point_labels", pls)?;
    Ok(d.unbind())
}

fn chart_trendline_spec_to_py_dict(py: Python<'_>, tl: &ChartTrendline) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("trend_type", tl.trend_type.as_str())?;
    d.set_item("trend_type_code", tl.trend_type.to_typelib_i32())?;
    d.set_item("order", tl.order)?;
    d.set_item("period", tl.period)?;
    d.set_item("name", &tl.name)?;
    d.set_item("forward", tl.forward)?;
    d.set_item("backward", tl.backward)?;
    d.set_item("intercept", tl.intercept)?;
    d.set_item("display_equation", tl.display_equation)?;
    d.set_item("display_r_squared", tl.display_r_squared)?;
    d.set_item("color_rgb", tl.color_rgb)?;
    d.set_item("label_num_format", &tl.label_num_format)?;
    Ok(d.unbind())
}

fn chart_series_spec_to_py_dict(py: Python<'_>, ser: &ChartSeries) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("name", &ser.name)?;
    d.set_item("name_formula", &ser.name_formula)?;
    d.set_item("categories_formula", &ser.categories_formula)?;
    d.set_item("values_formula", &ser.values_formula)?;
    d.set_item("bubble_sizes_formula", &ser.bubble_sizes_formula)?;
    d.set_item("chart_type", ser.chart_type.map(|ct| ct.as_str()))?;
    d.set_item(
        "chart_type_code",
        ser.chart_type.map(|ct| ct.to_typelib_i32()),
    )?;
    d.set_item("axis_group", ser.axis_group.as_str())?;
    d.set_item("axis_group_code", ser.axis_group.to_typelib_i32())?;
    d.set_item("color_rgb", ser.color_rgb)?;
    d.set_item("marker_style", &ser.marker_style)?;
    d.set_item("marker_size", ser.marker_size)?;
    d.set_item("smooth", ser.smooth)?;
    d.set_item("explosion_pct", ser.explosion_pct)?;
    d.set_item("point_colors", ser.point_colors.clone())?;
    d.set_item("waterfall_totals", &ser.waterfall_totals)?;
    let dl = match &ser.data_labels {
        Some(v) => Some(chart_data_labels_to_py_dict(py, v)?),
        None => None,
    };
    d.set_item("data_labels", dl)?;
    let eb = match &ser.error_bars {
        Some(v) => Some(chart_error_bars_to_py_dict(py, v)?),
        None => None,
    };
    d.set_item("error_bars", eb)?;
    let tls: Vec<Py<PyDict>> = ser
        .trendlines
        .iter()
        .map(|tl| chart_trendline_spec_to_py_dict(py, tl))
        .collect::<PyResult<_>>()?;
    d.set_item("trendlines", tls)?;
    d.set_item("cached_categories", &ser.cached_categories)?;
    d.set_item("cached_values", &ser.cached_values)?;
    d.set_item("cached_bubble_sizes", &ser.cached_bubble_sizes)?;
    Ok(d.unbind())
}

fn populate_chart_axis_dict(d: &Bound<'_, PyDict>, ax: &ChartAxisSpec) -> PyResult<()> {
    d.set_item("axis_type", ax.axis_type.as_str())?;
    d.set_item("axis_type_code", ax.axis_type.to_typelib_i32())?;
    d.set_item("axis_group", ax.axis_group.as_str())?;
    d.set_item("axis_group_code", ax.axis_group.to_typelib_i32())?;
    d.set_item("title", &ax.title)?;
    d.set_item("visible", ax.visible)?;
    d.set_item("min", ax.min)?;
    d.set_item("max", ax.max)?;
    d.set_item("major_unit", ax.major_unit)?;
    d.set_item("minor_unit", ax.minor_unit)?;
    d.set_item("major_gridlines", ax.major_gridlines)?;
    d.set_item("minor_gridlines", ax.minor_gridlines)?;
    d.set_item("major_tick_mark", ax.major_tick_mark.as_str())?;
    d.set_item("minor_tick_mark", ax.minor_tick_mark.as_str())?;
    d.set_item("tick_label_pos", ax.tick_label_pos.as_str())?;
    d.set_item("num_format", &ax.num_format)?;
    d.set_item("crosses", &ax.crosses)?;
    d.set_item("crosses_at", ax.crosses_at)?;
    d.set_item("log_base", ax.log_base)?;
    d.set_item("reversed", ax.reversed)?;
    d.set_item("display_units", ax.display_units.as_deref())?;
    d.set_item("custom_display_unit", ax.custom_display_unit)?;
    d.set_item("show_display_units_label", ax.show_display_units_label)?;
    d.set_item("tick_label_skip", ax.tick_label_skip)?;
    d.set_item("tick_mark_skip", ax.tick_mark_skip)?;
    d.set_item("label_offset_pct", ax.label_offset_pct)?;
    d.set_item("no_multi_level_lbl", ax.no_multi_level_lbl)?;
    Ok(())
}

fn chart_axis_spec_to_py_dict(py: Python<'_>, ax: &ChartAxisSpec) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    populate_chart_axis_dict(&d, ax)?;
    Ok(d.unbind())
}

fn chart_spec_to_py_dict(
    py: Python<'_>,
    wb: &Workbook,
    ch: &ChartSpec,
    default_col_px: f64,
    default_row_px: f64,
) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("id", ch.id)?;
    d.set_item("sheet", &ch.sheet)?;
    d.set_item("chart_type", ch.chart_type.as_str())?;
    d.set_item("chart_type_code", ch.chart_type.to_typelib_i32())?;
    d.set_item("title", &ch.title)?;
    d.set_item("title_formula", &ch.title_formula)?;
    d.set_item("show_legend", ch.show_legend)?;
    d.set_item("legend_pos", ch.legend_pos.as_str())?;
    d.set_item("legend_pos_code", ch.legend_pos.to_typelib_i32())?;
    d.set_item("plot_visible_only", ch.plot_visible_only)?;
    d.set_item("display_blanks_as", ch.display_blanks_as.as_str())?;
    d.set_item(
        "display_blanks_as_code",
        ch.display_blanks_as.to_typelib_i32(),
    )?;
    d.set_item("row_col", ch.row_col.as_str())?;
    d.set_item("row_col_code", ch.row_col.to_typelib_i32())?;
    d.set_item("source_range", &ch.source_range)?;
    let ps_py = match &ch.pivot_source {
        Some(ps) => {
            let pd = PyDict::new(py);
            pd.set_item("pivot_table_id", ps.pivot_table_id)?;
            pd.set_item("pivot_name", &ps.pivot_name)?;
            pd.set_item("fmt_id", ps.fmt_id)?;
            Some(pd.unbind())
        }
        None => None,
    };
    d.set_item("pivot_source", ps_py)?;
    d.set_item("style_id", ch.style_id)?;
    d.set_item("hole_size_pct", ch.hole_size_pct)?;
    d.set_item("gap_width_pct", ch.gap_width_pct)?;
    d.set_item("overlap_pct", ch.overlap_pct)?;
    d.set_item("vary_colors", ch.vary_colors)?;
    d.set_item("of_pie_split_type", ch.of_pie_split_type.as_deref())?;
    d.set_item("of_pie_split_pos", ch.of_pie_split_pos)?;
    d.set_item("of_pie_second_size_pct", ch.of_pie_second_size_pct)?;
    d.set_item("of_pie_custom_split_pts", &ch.of_pie_custom_split_pts)?;
    d.set_item("show_data_table", ch.show_data_table)?;
    d.set_item("data_table_show_keys", ch.data_table_show_keys)?;
    d.set_item(
        "data_table_show_horz_border",
        ch.data_table_show_horz_border,
    )?;
    d.set_item(
        "data_table_show_vert_border",
        ch.data_table_show_vert_border,
    )?;
    d.set_item("data_table_show_outline", ch.data_table_show_outline)?;
    d.set_item("drop_lines", ch.drop_lines)?;
    d.set_item("gap_depth_pct", ch.gap_depth_pct)?;
    d.set_item("show_dlbls_over_max", ch.show_dlbls_over_max)?;
    let pal = match &ch.plot_area_layout {
        Some(v) => Some(chart_manual_layout_to_py_dict(py, v)?),
        None => None,
    };
    let lgl = match &ch.legend_layout {
        Some(v) => Some(chart_manual_layout_to_py_dict(py, v)?),
        None => None,
    };
    d.set_item("plot_area_layout", pal)?;
    d.set_item("legend_layout", lgl)?;
    d.set_item("bubble_scale_pct", ch.bubble_scale_pct)?;
    d.set_item(
        "bubble_size_represents",
        ch.bubble_size_represents.as_deref(),
    )?;
    d.set_item("show_neg_bubbles", ch.show_neg_bubbles)?;
    d.set_item("bar_shape", ch.bar_shape.as_deref())?;
    d.set_item("up_down_bars", ch.up_down_bars)?;
    d.set_item("up_down_bars_gap_width", ch.up_down_bars_gap_width)?;
    d.set_item("up_bars_fill_rgb", ch.up_bars_fill_rgb)?;
    d.set_item("down_bars_fill_rgb", ch.down_bars_fill_rgb)?;
    d.set_item("has_secondary_axis", ch.has_secondary_axis())?;

    let ser_list: Vec<Py<PyDict>> = ch
        .series
        .iter()
        .map(|s| chart_series_spec_to_py_dict(py, s))
        .collect::<PyResult<_>>()?;
    d.set_item("series", ser_list)?;
    d.set_item("x_axis", chart_axis_spec_to_py_dict(py, &ch.x_axis)?)?;
    d.set_item("y_axis", chart_axis_spec_to_py_dict(py, &ch.y_axis)?)?;
    let sx = match &ch.secondary_x_axis {
        Some(ax) => Some(chart_axis_spec_to_py_dict(py, ax)?),
        None => None,
    };
    let sy = match &ch.secondary_y_axis {
        Some(ax) => Some(chart_axis_spec_to_py_dict(py, ax)?),
        None => None,
    };
    d.set_item("secondary_x_axis", sx)?;
    d.set_item("secondary_y_axis", sy)?;

    if let Some((ws, dr)) = find_chart_drawing(wb, &ch.sheet, ch.id) {
        d.set_item("drawing_id", dr.id)?;
        d.set_item("drawing_name", &dr.name)?;
        d.set_item(
            "rect",
            resolve_drawing_rect(ws, dr, default_col_px, default_row_px),
        )?;
        d.set_item("anchor", anchor_to_py_dict(py, &dr.anchor)?)?;
    } else {
        d.set_item("drawing_id", py.None())?;
        d.set_item("drawing_name", py.None())?;
        d.set_item("rect", py.None())?;
        d.set_item("anchor", py.None())?;
    }
    Ok(d.unbind())
}

fn waterfall_step_to_py_dict(py: Python<'_>, st: &WaterfallStep) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("index", st.index)?;
    d.set_item("category", &st.category)?;
    d.set_item("value", st.value)?;
    d.set_item("start", st.start)?;
    d.set_item("end", st.end)?;
    d.set_item("is_total", st.is_total)?;
    d.set_item("kind", st.kind.as_str())?;
    Ok(d.unbind())
}

fn histogram_bin_to_py_dict(py: Python<'_>, b: &HistogramBin) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("start", b.start)?;
    d.set_item("end", b.end)?;
    d.set_item("count", b.count)?;
    d.set_item("label", &b.label)?;
    Ok(d.unbind())
}

fn box_whisker_group_to_py_dict(py: Python<'_>, g: &BoxWhiskerGroup) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("label", &g.label)?;
    d.set_item("min", g.min)?;
    d.set_item("whisker_low", g.whisker_low)?;
    d.set_item("q1", g.q1)?;
    d.set_item("median", g.median)?;
    d.set_item("mean", g.mean)?;
    d.set_item("q3", g.q3)?;
    d.set_item("whisker_high", g.whisker_high)?;
    d.set_item("max", g.max)?;
    d.set_item("outliers", &g.outliers)?;
    Ok(d.unbind())
}

fn pareto_point_to_py_dict(py: Python<'_>, p: &ParetoPoint) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("category", &p.category)?;
    d.set_item("value", p.value)?;
    d.set_item("cumulative_pct", p.cumulative_pct)?;
    Ok(d.unbind())
}

fn chart_trendline_snapshot_to_py_dict(
    py: Python<'_>,
    tl: &ChartTrendlineSnapshot,
) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("trend_type", tl.trend_type.as_str())?;
    d.set_item("order", tl.order)?;
    d.set_item("period", tl.period)?;
    d.set_item("name", &tl.name)?;
    d.set_item("coefficients", &tl.coefficients)?;
    d.set_item("slope", tl.slope)?;
    d.set_item("intercept", tl.intercept)?;
    d.set_item("r_squared", tl.r_squared)?;
    d.set_item("r_squared_text", &tl.r_squared_text)?;
    d.set_item("label_text", &tl.label_text)?;
    d.set_item("equation", &tl.equation)?;
    d.set_item("points", &tl.points)?;
    d.set_item("color_rgb", tl.color_rgb)?;
    d.set_item("display_equation", tl.display_equation)?;
    d.set_item("display_r_squared", tl.display_r_squared)?;
    Ok(d.unbind())
}

fn chart_series_snapshot_to_py_dict(
    py: Python<'_>,
    s: &ChartSeriesSnapshot,
) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("index", s.index)?;
    d.set_item("name", &s.name)?;
    d.set_item("chart_type", s.chart_type.as_str())?;
    d.set_item("chart_type_code", s.chart_type.to_typelib_i32())?;
    d.set_item("axis_group", s.axis_group.as_str())?;
    d.set_item("axis_group_code", s.axis_group.to_typelib_i32())?;
    d.set_item("color_rgb", s.color_rgb)?;
    d.set_item("marker_style", &s.marker_style)?;
    d.set_item("marker_size", s.marker_size)?;
    d.set_item("smooth", s.smooth)?;
    d.set_item("explosion_pct", s.explosion_pct)?;
    d.set_item("point_colors", s.point_colors.clone())?;
    d.set_item("categories", &s.categories)?;
    d.set_item("x_values", &s.x_values)?;
    d.set_item("values", &s.values)?;
    d.set_item("pct_values", &s.pct_values)?;
    d.set_item("bubble_sizes", &s.bubble_sizes)?;
    let eb = match &s.error_bars {
        Some(v) => Some(chart_error_bars_to_py_dict(py, v)?),
        None => None,
    };
    d.set_item("error_bars", eb)?;
    d.set_item("error_deltas", &s.error_deltas)?;
    d.set_item("error_centers", &s.error_centers)?;
    d.set_item("error_minus_ends", &s.error_minus_ends)?;
    d.set_item("error_plus_ends", &s.error_plus_ends)?;
    let wf: Vec<Py<PyDict>> = s
        .waterfall_steps
        .iter()
        .map(|w| waterfall_step_to_py_dict(py, w))
        .collect::<PyResult<_>>()?;
    d.set_item("waterfall_steps", wf)?;
    let hb: Vec<Py<PyDict>> = s
        .histogram_bins
        .iter()
        .map(|b| histogram_bin_to_py_dict(py, b))
        .collect::<PyResult<_>>()?;
    d.set_item("histogram_bins", hb)?;
    let bg: Vec<Py<PyDict>> = s
        .box_groups
        .iter()
        .map(|g| box_whisker_group_to_py_dict(py, g))
        .collect::<PyResult<_>>()?;
    d.set_item("box_groups", bg)?;
    let pp: Vec<Py<PyDict>> = s
        .pareto_points
        .iter()
        .map(|p| pareto_point_to_py_dict(py, p))
        .collect::<PyResult<_>>()?;
    d.set_item("pareto_points", pp)?;
    let tls: Vec<Py<PyDict>> = s
        .trendlines
        .iter()
        .map(|tl| chart_trendline_snapshot_to_py_dict(py, tl))
        .collect::<PyResult<_>>()?;
    d.set_item("trendlines", tls)?;
    let dl = match &s.data_labels {
        Some(v) => Some(chart_data_labels_to_py_dict(py, v)?),
        None => None,
    };
    d.set_item("data_labels", dl)?;
    Ok(d.unbind())
}

fn chart_axis_snapshot_to_py_dict(py: Python<'_>, ax: &ChartAxisSnapshot) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    populate_chart_axis_dict(&d, &ax.spec)?;
    d.set_item("auto_min", ax.auto_min)?;
    d.set_item("auto_max", ax.auto_max)?;
    d.set_item("auto_major_unit", ax.auto_major_unit)?;
    d.set_item("auto_minor_unit", ax.auto_minor_unit)?;
    d.set_item("auto_crosses_at", ax.auto_crosses_at)?;
    Ok(d.unbind())
}

fn chart_snapshot_to_py_dict(
    py: Python<'_>,
    wb: &Workbook,
    snap: &ChartSnapshot,
    default_col_px: f64,
    default_row_px: f64,
) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("chart_id", snap.chart_id)?;
    d.set_item("sheet", &snap.sheet)?;
    d.set_item("chart_type", snap.chart_type.as_str())?;
    d.set_item("chart_type_code", snap.chart_type.to_typelib_i32())?;
    d.set_item("title", &snap.title)?;
    d.set_item("show_legend", snap.show_legend)?;
    d.set_item("legend_pos", snap.legend_pos.as_str())?;
    d.set_item("plot_visible_only", snap.plot_visible_only)?;
    d.set_item("display_blanks_as", snap.display_blanks_as.as_str())?;
    d.set_item("row_col", snap.row_col.as_str())?;
    d.set_item("has_secondary_axis", snap.has_secondary_axis)?;
    d.set_item("hole_size_pct", snap.hole_size_pct)?;
    d.set_item("gap_width_pct", snap.gap_width_pct)?;
    d.set_item("overlap_pct", snap.overlap_pct)?;
    d.set_item("vary_colors", snap.vary_colors)?;
    d.set_item("show_data_table", snap.show_data_table)?;
    d.set_item("data_table_show_keys", snap.data_table_show_keys)?;
    d.set_item(
        "data_table_show_horz_border",
        snap.data_table_show_horz_border,
    )?;
    d.set_item(
        "data_table_show_vert_border",
        snap.data_table_show_vert_border,
    )?;
    d.set_item("data_table_show_outline", snap.data_table_show_outline)?;
    d.set_item("drop_lines", snap.drop_lines)?;
    d.set_item("gap_depth_pct", snap.gap_depth_pct)?;
    d.set_item("show_dlbls_over_max", snap.show_dlbls_over_max)?;
    let pal = match &snap.plot_area_layout {
        Some(v) => Some(chart_manual_layout_to_py_dict(py, v)?),
        None => None,
    };
    let lgl = match &snap.legend_layout {
        Some(v) => Some(chart_manual_layout_to_py_dict(py, v)?),
        None => None,
    };
    d.set_item("plot_area_layout", pal)?;
    d.set_item("legend_layout", lgl)?;
    d.set_item("of_pie_secondary_indices", &snap.of_pie_secondary_indices)?;
    d.set_item("of_pie_second_size_pct", snap.of_pie_second_size_pct)?;
    let ofpie_lay = match &snap.of_pie_default_layout {
        Some(lay) => {
            let ld = PyDict::new(py);
            ld.set_item("primary_radius", lay.primary_radius)?;
            ld.set_item("secondary_radius_px", lay.secondary_radius_px)?;
            ld.set_item("gap_px", lay.gap_px)?;
            Some(ld.unbind())
        }
        None => None,
    };
    d.set_item("of_pie_default_layout", ofpie_lay)?;
    d.set_item("x_axis", chart_axis_snapshot_to_py_dict(py, &snap.x_axis)?)?;
    d.set_item("y_axis", chart_axis_snapshot_to_py_dict(py, &snap.y_axis)?)?;
    let sx = match &snap.secondary_x_axis {
        Some(ax) => Some(chart_axis_snapshot_to_py_dict(py, ax)?),
        None => None,
    };
    let sy = match &snap.secondary_y_axis {
        Some(ax) => Some(chart_axis_snapshot_to_py_dict(py, ax)?),
        None => None,
    };
    d.set_item("secondary_x_axis", sx)?;
    d.set_item("secondary_y_axis", sy)?;
    let sers: Vec<Py<PyDict>> = snap
        .series
        .iter()
        .map(|s| chart_series_snapshot_to_py_dict(py, s))
        .collect::<PyResult<_>>()?;
    d.set_item("series", sers)?;
    if let Some((ws, dr)) = find_chart_drawing(wb, &snap.sheet, snap.chart_id) {
        d.set_item("drawing_id", dr.id)?;
        d.set_item(
            "rect",
            resolve_drawing_rect(ws, dr, default_col_px, default_row_px),
        )?;
    } else {
        d.set_item("drawing_id", py.None())?;
        d.set_item("rect", py.None())?;
    }
    Ok(d.unbind())
}

fn parse_coord_arg_py(val: &Bound<'_, PyAny>) -> PyResult<CellCoord> {
    if let Ok((r, c)) = val.extract::<(u32, u16)>() {
        return CellCoord::new(r, c).map_err(to_py_err);
    }
    if let Ok(s) = val.extract::<String>() {
        let clean = s.trim().replace('$', "");
        let rc = formula::parser::parse_a1_ref(&clean)
            .ok_or_else(|| PyValueError::new_err(format!("invalid cell reference '{s}'")))?;
        return CellCoord::new(rc.row, rc.col).map_err(to_py_err);
    }
    Err(PyValueError::new_err(
        "coordinate must be (row, col) or A1 string",
    ))
}

type ParsedSheetRange = (Option<String>, (u32, u16, u32, u16));

fn parse_range_arg_py(
    default_sheet: Option<&str>,
    val: &Bound<'_, PyAny>,
) -> PyResult<ParsedSheetRange> {
    if let Ok((r0, c0, r1, c1)) = val.extract::<(u32, u16, u32, u16)>() {
        return Ok((
            default_sheet.map(str::to_string),
            (r0.min(r1), c0.min(c1), r0.max(r1), c0.max(c1)),
        ));
    }
    if let Ok(s) = val.extract::<String>() {
        let trimmed = s.trim();
        let (sheet_part, range_part) = if let Some((sh, rest)) = trimmed.rsplit_once('!') {
            let unq = sh.trim().trim_matches('\'').replace("''", "'");
            (Some(unq), rest.trim())
        } else {
            (default_sheet.map(str::to_string), trimmed)
        };
        let clean = range_part.replace('$', "");
        let (tl, br) = if let Some((a, b)) = clean.split_once(':') {
            let ra = formula::parser::parse_a1_ref(a.trim())
                .ok_or_else(|| PyValueError::new_err(format!("invalid range '{s}'")))?;
            let rb = formula::parser::parse_a1_ref(b.trim())
                .ok_or_else(|| PyValueError::new_err(format!("invalid range '{s}'")))?;
            (
                (ra.row.min(rb.row), ra.col.min(rb.col)),
                (ra.row.max(rb.row), ra.col.max(rb.col)),
            )
        } else {
            let ra = formula::parser::parse_a1_ref(clean.trim())
                .ok_or_else(|| PyValueError::new_err(format!("invalid range '{s}'")))?;
            ((ra.row, ra.col), (ra.row, ra.col))
        };
        return Ok((sheet_part, (tl.0, tl.1, br.0, br.1)));
    }
    Err(PyValueError::new_err(
        "range must be (r0, c0, r1, c1) or A1 range string",
    ))
}

fn parse_pivot_consolidation_py(val: &Bound<'_, PyAny>) -> PyResult<ConsolidationFunction> {
    parse_chart_enum_py(
        val,
        ConsolidationFunction::from_typelib_i32,
        ConsolidationFunction::parse_flexible,
        "consolidation_function",
    )
}

fn parse_pivot_orientation_py(val: &Bound<'_, PyAny>) -> PyResult<PivotFieldOrientation> {
    parse_chart_enum_py(
        val,
        PivotFieldOrientation::from_typelib_i32,
        PivotFieldOrientation::parse_flexible,
        "orientation",
    )
}

fn parse_pivot_calculation_py(val: &Bound<'_, PyAny>) -> PyResult<PivotFieldCalculation> {
    parse_chart_enum_py(
        val,
        PivotFieldCalculation::from_typelib_i32,
        PivotFieldCalculation::parse_flexible,
        "calculation",
    )
}

fn parse_slicer_cross_filter_py(val: &Bound<'_, PyAny>) -> PyResult<SlicerCrossFilterType> {
    parse_chart_enum_py(
        val,
        SlicerCrossFilterType::from_typelib_i32,
        SlicerCrossFilterType::parse_flexible,
        "cross_filter",
    )
}

fn parse_slicer_sort_py(val: &Bound<'_, PyAny>) -> PyResult<SlicerSort> {
    parse_chart_enum_py(
        val,
        SlicerSort::from_typelib_i32,
        SlicerSort::parse_flexible,
        "sort_order",
    )
}

fn parse_timeline_granularity_py(val: &Bound<'_, PyAny>) -> PyResult<TimelineGranularity> {
    parse_chart_enum_py(
        val,
        TimelineGranularity::from_typelib_i32,
        TimelineGranularity::parse_flexible,
        "granularity",
    )
}

fn parse_optional_ymd_py(raw: Option<&str>) -> PyResult<Option<(i32, u32, u32)>> {
    let Some(s) = raw.map(str::trim).filter(|s| !s.is_empty()) else {
        return Ok(None);
    };
    parse_ymd_iso(s).map(Some).map_err(to_py_err)
}

fn resolve_pivot_cache_id_py(
    wb: &Workbook,
    cache_id: Option<u32>,
    pivot_id: Option<u32>,
    caller: &str,
) -> PyResult<u32> {
    match (cache_id, pivot_id) {
        (Some(cid), _) => Ok(cid),
        (None, Some(pid)) => wb
            .get_pivot_table(pid)
            .map(|pt| pt.cache_id)
            .ok_or_else(|| to_py_err(GridError::PivotTableNotFound(pid))),
        (None, None) => Err(PyValueError::new_err(format!(
            "{caller} requires cache_id or pivot_id"
        ))),
    }
}

#[allow(clippy::too_many_arguments)]
fn resolve_floating_anchor_arg_py(
    wb: &Workbook,
    sheet: &str,
    anchor: Option<&Bound<'_, PyAny>>,
    x: f64,
    y: f64,
    width: f64,
    height: f64,
    placement: Option<&Bound<'_, PyAny>>,
    default_col_px: f64,
    default_row_px: f64,
) -> PyResult<AnchorKind> {
    if let Some(a_obj) = anchor.filter(|v| !v.is_none()) {
        return parse_anchor_kind_py(a_obj);
    }
    let ws = wb.sheet(sheet).map_err(to_py_err)?;
    let pl = match placement.filter(|v| !v.is_none()) {
        Some(p) => parse_anchor_placement_py(p)?,
        None => AnchorPlacement::MoveAndSize,
    };
    Ok(rect_to_anchor(
        ws,
        x,
        y,
        width,
        height,
        pl,
        default_col_px,
        default_row_px,
    ))
}

#[allow(clippy::too_many_arguments)]
fn compute_updated_anchor_py(
    wb: &Workbook,
    sheet: &str,
    id: u32,
    name: &str,
    cur_anchor: &AnchorKind,
    x: Option<f64>,
    y: Option<f64>,
    width: Option<f64>,
    height: Option<f64>,
    placement: Option<&Bound<'_, PyAny>>,
    default_col_px: f64,
    default_row_px: f64,
) -> PyResult<AnchorKind> {
    let ws = wb.sheet(sheet).map_err(to_py_err)?;
    let dummy = DrawingObject {
        source: None,
        id,
        name: name.to_string(),
        anchor: cur_anchor.clone(),
        z_order: 0,
        rotation_deg: 0.0,
        hidden: false,
        locked: false,
        kind: DrawingKind::ChartRef { chart_id: 0 },
    };
    let (cx, cy, cw, ch) = resolve_drawing_rect(ws, &dummy, default_col_px, default_row_px);
    let next_placement = match placement {
        Some(v) if !v.is_none() => parse_anchor_placement_py(v)?,
        _ => cur_anchor.placement(),
    };
    Ok(rect_to_anchor(
        ws,
        x.unwrap_or(cx),
        y.unwrap_or(cy),
        width.unwrap_or(cw),
        height.unwrap_or(ch),
        next_placement,
        default_col_px,
        default_row_px,
    ))
}

fn parse_pivot_sort_order_py(val: &Bound<'_, PyAny>) -> PyResult<SortOrder> {
    if val.is_instance_of::<PyBool>() {
        return Err(PyValueError::new_err("sort_order cannot be bool"));
    }
    if let Ok(code) = val.extract::<i32>() {
        return SortOrder::from_typelib_i32(code)
            .ok_or_else(|| PyValueError::new_err(format!("unknown SortOrder code {code}")));
    }
    if let Ok(s) = val.extract::<String>() {
        return match s.trim().to_ascii_lowercase().as_str() {
            "asc" | "ascending" | "xlascending" => Ok(SortOrder::Ascending),
            "desc" | "descending" | "xldescending" => Ok(SortOrder::Descending),
            _ => Err(PyValueError::new_err(format!("unknown SortOrder '{s}'"))),
        };
    }
    Err(PyValueError::new_err("sort_order must be str or int"))
}

fn parse_pivot_grouping_py(val: &Bound<'_, PyAny>) -> PyResult<PivotGroupingSpec> {
    let d = val
        .downcast::<PyDict>()
        .map_err(|_| PyValueError::new_err("grouping must be a dict"))?;
    let kind_opt: Option<String> = d
        .get_item("kind")?
        .filter(|v| !v.is_none())
        .map(|v| v.extract())
        .transpose()?;
    let is_numeric = matches!(kind_opt.as_deref(), Some(k) if k.eq_ignore_ascii_case("numeric") || k.eq_ignore_ascii_case("range"))
        || (kind_opt.is_none() && d.contains("by")?);
    if is_numeric {
        let start = d
            .get_item("start")?
            .filter(|v| !v.is_none())
            .map(|v| v.extract::<f64>())
            .transpose()?;
        let end = d
            .get_item("end")?
            .filter(|v| !v.is_none())
            .map(|v| v.extract::<f64>())
            .transpose()?;
        let by: f64 = d
            .get_item("by")?
            .filter(|v| !v.is_none())
            .ok_or_else(|| PyValueError::new_err("numeric grouping requires 'by'"))?
            .extract()?;
        let spec = PivotGroupingSpec::Numeric { start, end, by };
        spec.validate().map_err(to_py_err)?;
        return Ok(spec);
    }
    let raw_levels: Vec<String> = d
        .get_item("levels")?
        .filter(|v| !v.is_none())
        .ok_or_else(|| PyValueError::new_err("date grouping requires 'levels'"))?
        .extract()?;
    let levels = raw_levels
        .into_iter()
        .map(|s| PivotDateGroupingKind::parse_flexible(&s).map_err(to_py_err))
        .collect::<PyResult<Vec<_>>>()?;
    let start_serial = d
        .get_item("start_serial")?
        .filter(|v| !v.is_none())
        .map(|v| v.extract::<f64>())
        .transpose()?;
    let end_serial = d
        .get_item("end_serial")?
        .filter(|v| !v.is_none())
        .map(|v| v.extract::<f64>())
        .transpose()?;
    let spec = PivotGroupingSpec::Date {
        levels,
        start_serial,
        end_serial,
    };
    spec.validate().map_err(to_py_err)?;
    Ok(spec)
}

fn parse_pivot_field_list_py(val: &Bound<'_, PyAny>) -> PyResult<Vec<PivotFieldSpec>> {
    let mut out = Vec::new();
    for (idx, item) in val.try_iter()?.enumerate() {
        let item = item?;
        let d = item
            .downcast::<PyDict>()
            .map_err(|_| PyValueError::new_err("field spec must be a dict"))?;
        let name: String = d
            .get_item("name")?
            .ok_or_else(|| PyValueError::new_err("field spec requires 'name'"))?
            .extract()?;
        let orientation = match d.get_item("orientation")?.filter(|v| !v.is_none()) {
            Some(v) => parse_pivot_orientation_py(&v)?,
            None => PivotFieldOrientation::RowField,
        };
        let mut spec = PivotFieldSpec::new(name, orientation);
        spec.position = d
            .get_item("position")?
            .filter(|v| !v.is_none())
            .map(|v| v.extract::<usize>())
            .transpose()?
            .unwrap_or(idx);
        spec.custom_name = d
            .get_item("custom_name")?
            .filter(|v| !v.is_none())
            .map(|v| v.extract())
            .transpose()?;
        if let Some(v) = d.get_item("show_subtotals")?.filter(|v| !v.is_none()) {
            spec.show_subtotals = v.extract()?;
        }
        if let Some(v) = d.get_item("subtotal_functions")?.filter(|v| !v.is_none()) {
            let mut fns = Vec::new();
            for sf in v.try_iter()? {
                fns.push(parse_pivot_consolidation_py(&sf?)?);
            }
            spec.subtotal_functions = fns;
        }
        if let Some(v) = d.get_item("hidden_items")?.filter(|v| !v.is_none()) {
            let items: Vec<String> = v.extract()?;
            spec.hidden_items = items.into_iter().collect();
        }
        if let Some(v) = d.get_item("selected_items")?.filter(|v| !v.is_none()) {
            let items: Vec<String> = v.extract()?;
            spec.selected_items = Some(items.into_iter().collect());
        }
        if let Some(v) = d.get_item("sort_order")?.filter(|v| !v.is_none()) {
            spec.sort_order = Some(parse_pivot_sort_order_py(&v)?);
        }
        spec.sort_by_data_field = d
            .get_item("sort_by_data_field")?
            .filter(|v| !v.is_none())
            .map(|v| v.extract())
            .transpose()?;
        spec.num_format = d
            .get_item("num_format")?
            .filter(|v| !v.is_none())
            .map(|v| v.extract())
            .transpose()?;
        if let Some(v) = d.get_item("subtotals_below")?.filter(|v| !v.is_none()) {
            spec.subtotals_below = v.extract()?;
        }
        if let Some(v) = d.get_item("repeat_labels")?.filter(|v| !v.is_none()) {
            spec.repeat_labels = v.extract()?;
        }
        if let Some(v) = d.get_item("item_order")?.filter(|v| !v.is_none()) {
            spec.item_order = v.extract()?;
        }
        if let Some(v) = d.get_item("insert_blank_line")?.filter(|v| !v.is_none()) {
            spec.insert_blank_line = v.extract()?;
        }
        if let Some(v) = d.get_item("collapsed_items")?.filter(|v| !v.is_none()) {
            let items: Vec<String> = v.extract()?;
            spec.collapsed_items = items.into_iter().collect();
        }
        if let Some(v) = d.get_item("filters")?.filter(|v| !v.is_none()) {
            let mut flts = Vec::new();
            for item in v.try_iter()? {
                let fd = item?
                    .downcast::<PyDict>()
                    .map_err(|_| PyValueError::new_err("pivot field filter must be a dict"))?
                    .clone();
                let ft_any = fd
                    .get_item("filter_type")?
                    .or_else(|| fd.get_item("type").ok().flatten())
                    .ok_or_else(|| PyValueError::new_err("filter requires 'filter_type'"))?;
                let filter_type = if let Ok(code) = ft_any.extract::<i32>() {
                    PivotFilterType::from_typelib_i32(code).ok_or_else(|| {
                        PyValueError::new_err(format!("unknown PivotFilterType code {code}"))
                    })?
                } else {
                    let s: String = ft_any.extract()?;
                    PivotFilterType::parse_flexible(&s).map_err(to_py_err)?
                };
                let data_field = fd
                    .get_item("data_field")?
                    .filter(|x| !x.is_none())
                    .map(|x| x.extract())
                    .transpose()?;
                let value1: String = fd
                    .get_item("value1")?
                    .map(|x| x.str().map(|s| s.to_string_lossy().into_owned()))
                    .transpose()?
                    .unwrap_or_default();
                let value2: Option<String> = fd
                    .get_item("value2")?
                    .filter(|x| !x.is_none())
                    .map(|x| x.str().map(|s| s.to_string_lossy().into_owned()))
                    .transpose()?;
                flts.push(PivotFieldFilter {
                    filter_type,
                    data_field,
                    value1,
                    value2,
                });
            }
            spec.filters = flts;
        }
        if let Some(v) = d.get_item("grouping")?.filter(|v| !v.is_none()) {
            spec.grouping = Some(parse_pivot_grouping_py(&v)?);
        }
        out.push(spec);
    }
    Ok(out)
}

fn parse_pivot_data_field_list_py(val: &Bound<'_, PyAny>) -> PyResult<Vec<PivotDataField>> {
    let mut out = Vec::new();
    for item in val.try_iter()? {
        let item = item?;
        let d = item
            .downcast::<PyDict>()
            .map_err(|_| PyValueError::new_err("data field spec must be a dict"))?;
        let measure_name = d
            .get_item("measure_name")?
            .or_else(|| d.get_item("measure").ok().flatten())
            .filter(|v| !v.is_none())
            .map(|v| v.extract::<String>())
            .transpose()?;
        let mut df = if let Some(ref mname) = measure_name {
            PivotDataField::new_measure(mname.clone())
        } else {
            let field_name: String = d
                .get_item("field_name")?
                .or_else(|| d.get_item("field").ok().flatten())
                .ok_or_else(|| {
                    PyValueError::new_err("data field requires 'field_name' or 'measure_name'")
                })?
                .extract()?;
            let function = match d
                .get_item("function")?
                .or_else(|| d.get_item("consolidation").ok().flatten())
                .filter(|v| !v.is_none())
            {
                Some(v) => parse_pivot_consolidation_py(&v)?,
                None => ConsolidationFunction::Sum,
            };
            PivotDataField::new(field_name, function)
        };
        if let Some(v) = d.get_item("caption")?.filter(|v| !v.is_none()) {
            df.caption = v.extract()?;
        }
        if let Some(v) = d
            .get_item("calculation")?
            .or_else(|| d.get_item("show_values_as").ok().flatten())
            .filter(|v| !v.is_none())
        {
            df.calculation = parse_pivot_calculation_py(&v)?;
        }
        df.base_field = d
            .get_item("base_field")?
            .filter(|v| !v.is_none())
            .map(|v| v.extract())
            .transpose()?;
        df.base_item = d
            .get_item("base_item")?
            .filter(|v| !v.is_none())
            .map(|v| v.extract())
            .transpose()?;
        df.num_format = d
            .get_item("num_format")?
            .filter(|v| !v.is_none())
            .map(|v| v.extract())
            .transpose()?;
        out.push(df);
    }
    Ok(out)
}

fn parse_pivot_calc_field_list_py(val: &Bound<'_, PyAny>) -> PyResult<Vec<PivotCalculatedField>> {
    let mut out = Vec::new();
    for item in val.try_iter()? {
        let item = item?;
        let d = item
            .downcast::<PyDict>()
            .map_err(|_| PyValueError::new_err("calculated field must be a dict"))?;
        let name: String = d
            .get_item("name")?
            .ok_or_else(|| PyValueError::new_err("calculated field requires 'name'"))?
            .extract()?;
        let formula: String = d
            .get_item("formula")?
            .ok_or_else(|| PyValueError::new_err("calculated field requires 'formula'"))?
            .extract()?;
        out.push(PivotCalculatedField { name, formula });
    }
    Ok(out)
}

fn parse_pivot_calc_item_list_py(val: &Bound<'_, PyAny>) -> PyResult<Vec<PivotCalculatedItem>> {
    let mut out = Vec::new();
    for item in val.try_iter()? {
        let item = item?;
        let d = item
            .downcast::<PyDict>()
            .map_err(|_| PyValueError::new_err("calculated item must be a dict"))?;
        let field_name: String = d
            .get_item("field_name")?
            .or_else(|| d.get_item("field").ok().flatten())
            .ok_or_else(|| PyValueError::new_err("calculated item requires 'field_name'"))?
            .extract()?;
        let name: String = d
            .get_item("name")?
            .ok_or_else(|| PyValueError::new_err("calculated item requires 'name'"))?
            .extract()?;
        let formula: String = d
            .get_item("formula")?
            .ok_or_else(|| PyValueError::new_err("calculated item requires 'formula'"))?
            .extract()?;
        out.push(PivotCalculatedItem {
            field_name,
            name,
            formula,
        });
    }
    Ok(out)
}

fn parse_pivot_report_layout_py(val: &Bound<'_, PyAny>) -> PyResult<PivotReportLayout> {
    if val.is_instance_of::<PyBool>() {
        return Err(PyValueError::new_err("report_layout cannot be bool"));
    }
    if let Ok(code) = val.extract::<i32>() {
        return PivotReportLayout::from_typelib_i32(code).ok_or_else(|| {
            PyValueError::new_err(format!("unknown PivotReportLayout code {code}"))
        });
    }
    if let Ok(s) = val.extract::<String>() {
        return PivotReportLayout::parse_flexible(&s).map_err(to_py_err);
    }
    Err(PyValueError::new_err("report_layout must be str or int"))
}

fn parse_pivot_chart_source_py(
    wb: &Workbook,
    val: &Bound<'_, PyAny>,
) -> PyResult<PivotChartSource> {
    if let Ok(pid) = val.extract::<u32>() {
        let pt = wb
            .get_pivot_table(pid)
            .ok_or_else(|| to_py_err(GridError::PivotTableNotFound(pid)))?;
        return Ok(PivotChartSource {
            pivot_table_id: pt.id,
            pivot_name: pt.name.clone(),
            fmt_id: 0,
        });
    }
    if let Ok(pname) = val.extract::<String>() {
        let pt = wb
            .pivot_tables()
            .iter()
            .find(|p| p.name.eq_ignore_ascii_case(pname.trim()))
            .ok_or_else(|| PyValueError::new_err(format!("PivotTable '{pname}' not found")))?;
        return Ok(PivotChartSource {
            pivot_table_id: pt.id,
            pivot_name: pt.name.clone(),
            fmt_id: 0,
        });
    }
    let d = val
        .downcast::<PyDict>()
        .map_err(|_| PyValueError::new_err("pivot_source must be int, str, or dict"))?;
    let pid_opt: Option<u32> = d
        .get_item("pivot_table_id")?
        .or_else(|| d.get_item("pivot_id").ok().flatten())
        .filter(|v| !v.is_none())
        .map(|v| v.extract())
        .transpose()?;
    let pname_opt: Option<String> = d
        .get_item("pivot_name")?
        .filter(|v| !v.is_none())
        .map(|v| v.extract())
        .transpose()?;
    let fmt_id: u32 = d
        .get_item("fmt_id")?
        .filter(|v| !v.is_none())
        .map(|v| v.extract())
        .transpose()?
        .unwrap_or(0);
    if let Some(pid) = pid_opt {
        let pt = wb
            .get_pivot_table(pid)
            .ok_or_else(|| to_py_err(GridError::PivotTableNotFound(pid)))?;
        return Ok(PivotChartSource {
            pivot_table_id: pt.id,
            pivot_name: pname_opt.unwrap_or_else(|| pt.name.clone()),
            fmt_id,
        });
    }
    if let Some(pname) = pname_opt {
        let pt = wb
            .pivot_tables()
            .iter()
            .find(|p| p.name.eq_ignore_ascii_case(pname.trim()))
            .ok_or_else(|| PyValueError::new_err(format!("PivotTable '{pname}' not found")))?;
        return Ok(PivotChartSource {
            pivot_table_id: pt.id,
            pivot_name: pt.name.clone(),
            fmt_id,
        });
    }
    Err(PyValueError::new_err(
        "pivot_source dict requires 'pivot_table_id' or 'pivot_name'",
    ))
}

fn parse_pivot_style_py(val: &Bound<'_, PyAny>) -> PyResult<PivotTableStyleInfo> {
    if let Ok(s) = val.extract::<String>() {
        return Ok(PivotTableStyleInfo {
            name: s,
            ..PivotTableStyleInfo::default()
        });
    }
    let d = val
        .downcast::<PyDict>()
        .map_err(|_| PyValueError::new_err("pivot style must be str or dict"))?;
    let mut st = PivotTableStyleInfo::default();
    if let Some(v) = d.get_item("name")?.filter(|v| !v.is_none()) {
        st.name = v.extract()?;
    }
    if let Some(v) = d.get_item("show_row_headers")?.filter(|v| !v.is_none()) {
        st.show_row_headers = v.extract()?;
    }
    if let Some(v) = d.get_item("show_col_headers")?.filter(|v| !v.is_none()) {
        st.show_col_headers = v.extract()?;
    }
    if let Some(v) = d.get_item("show_row_stripes")?.filter(|v| !v.is_none()) {
        st.show_row_stripes = v.extract()?;
    }
    if let Some(v) = d.get_item("show_col_stripes")?.filter(|v| !v.is_none()) {
        st.show_col_stripes = v.extract()?;
    }
    if let Some(v) = d.get_item("show_last_column")?.filter(|v| !v.is_none()) {
        st.show_last_column = v.extract()?;
    }
    Ok(st)
}

fn pivot_grouping_to_py_dict(py: Python<'_>, grp: &PivotGroupingSpec) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    match grp {
        PivotGroupingSpec::Date {
            levels,
            start_serial,
            end_serial,
        } => {
            d.set_item("kind", "date")?;
            let lvls: Vec<&str> = levels.iter().map(|l| l.as_str()).collect();
            d.set_item("levels", lvls)?;
            d.set_item("start_serial", start_serial)?;
            d.set_item("end_serial", end_serial)?;
        }
        PivotGroupingSpec::Numeric { start, end, by } => {
            d.set_item("kind", "numeric")?;
            d.set_item("start", start)?;
            d.set_item("end", end)?;
            d.set_item("by", *by)?;
        }
    }
    Ok(d.unbind())
}

fn pivot_cache_value_to_py(
    py: Python<'_>,
    val: &PivotCacheValue,
    date_1904: bool,
) -> PyResult<PyObject> {
    match val {
        PivotCacheValue::Missing => Ok(py.None()),
        PivotCacheValue::String(s) => s.into_py_any(py),
        PivotCacheValue::Number(n) | PivotCacheValue::DateTime(n) => {
            let _ = date_1904;
            n.into_py_any(py)
        }
        PivotCacheValue::Boolean(b) => b.into_py_any(py),
        PivotCacheValue::Error(e) => e.as_str().into_py_any(py),
    }
}

fn pivot_cache_to_py_dict(
    py: Python<'_>,
    cache: &PivotCache,
    date_1904: bool,
) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("id", cache.id)?;
    d.set_item("source_type", cache.source_type.as_str())?;
    d.set_item("source_type_code", cache.source_type.to_typelib_i32())?;
    d.set_item("source_sheet", &cache.source_sheet)?;
    d.set_item(
        "source_range",
        cache
            .source_range
            .map(|(tl, br)| (tl.row, tl.col, br.row, br.col)),
    )?;
    d.set_item("source_table", &cache.source_table)?;
    d.set_item("source_model_table", &cache.source_model_table)?;
    d.set_item("record_count", cache.records.len())?;
    let fields: Vec<Py<PyDict>> = cache
        .fields
        .iter()
        .map(|f| {
            let fd = PyDict::new(py);
            fd.set_item("name", &f.name)?;
            fd.set_item("num_format", &f.num_format)?;
            fd.set_item("contains_date", f.contains_date)?;
            fd.set_item("contains_number", f.contains_number)?;
            fd.set_item("contains_string", f.contains_string)?;
            fd.set_item("contains_blank", f.contains_blank)?;
            fd.set_item("database_field", f.database_field)?;
            let items: Vec<PyObject> = f
                .shared_items
                .iter()
                .map(|it| pivot_cache_value_to_py(py, it, date_1904))
                .collect::<PyResult<_>>()?;
            fd.set_item("shared_items", items)?;
            let grp = f
                .grouping
                .as_ref()
                .map(|g| pivot_grouping_to_py_dict(py, g))
                .transpose()?;
            fd.set_item("grouping", grp)?;
            Ok(fd.unbind())
        })
        .collect::<PyResult<_>>()?;
    d.set_item("fields", fields)?;
    Ok(d.unbind())
}

fn pivot_table_to_py_dict(py: Python<'_>, pt: &PivotTable) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("id", pt.id)?;
    d.set_item("name", &pt.name)?;
    d.set_item("cache_id", pt.cache_id)?;
    d.set_item("sheet", &pt.sheet)?;
    d.set_item("top_left", (pt.top_left.row, pt.top_left.col))?;
    d.set_item("row_grand_totals", pt.row_grand_totals)?;
    d.set_item("col_grand_totals", pt.col_grand_totals)?;
    d.set_item("compact_layout", pt.compact_layout)?;
    let eff_layout = if pt.compact_layout {
        PivotReportLayout::Compact
    } else {
        pt.report_layout
    };
    d.set_item("report_layout", eff_layout.as_str())?;
    d.set_item("report_layout_code", eff_layout.to_typelib_i32())?;
    d.set_item("repeat_all_labels", pt.repeat_all_labels)?;
    d.set_item("insert_blank_rows", pt.insert_blank_rows)?;
    d.set_item("values_in_rows", pt.values_in_rows)?;
    d.set_item(
        "location_bounds",
        pt.location_bounds
            .map(|(tl, br)| (tl.row, tl.col, br.row, br.col)),
    )?;
    d.set_item(
        "occupied_bounds",
        pt.occupied_bounds
            .map(|(tl, br)| (tl.row, tl.col, br.row, br.col)),
    )?;
    let fields: Vec<Py<PyDict>> = pt
        .fields
        .iter()
        .map(|f| {
            let fd = PyDict::new(py);
            fd.set_item("name", &f.name)?;
            fd.set_item("orientation", f.orientation.as_str())?;
            fd.set_item("orientation_code", f.orientation.to_typelib_i32())?;
            fd.set_item("position", f.position)?;
            fd.set_item("custom_name", &f.custom_name)?;
            fd.set_item("show_subtotals", f.show_subtotals)?;
            let mut hidden: Vec<String> = f.hidden_items.iter().cloned().collect();
            hidden.sort();
            fd.set_item("hidden_items", hidden)?;
            let mut collapsed: Vec<String> = f.collapsed_items.iter().cloned().collect();
            collapsed.sort();
            fd.set_item("collapsed_items", collapsed)?;
            fd.set_item("insert_blank_line", f.insert_blank_line)?;
            let flts: Vec<Py<PyDict>> = f
                .filters
                .iter()
                .map(|flt| {
                    let fld = PyDict::new(py);
                    fld.set_item("filter_type", flt.filter_type.as_str())?;
                    fld.set_item("filter_type_code", flt.filter_type.to_typelib_i32())?;
                    fld.set_item("data_field", &flt.data_field)?;
                    fld.set_item("value1", &flt.value1)?;
                    fld.set_item("value2", &flt.value2)?;
                    Ok(fld.unbind())
                })
                .collect::<PyResult<_>>()?;
            fd.set_item("filters", flts)?;
            let selected = f.selected_items.as_ref().map(|s| {
                let mut v: Vec<String> = s.iter().cloned().collect();
                v.sort();
                v
            });
            fd.set_item("selected_items", selected)?;
            fd.set_item(
                "sort_order",
                f.sort_order.map(|so| match so {
                    SortOrder::Ascending => "ascending",
                    SortOrder::Descending => "descending",
                }),
            )?;
            fd.set_item("sort_by_data_field", &f.sort_by_data_field)?;
            fd.set_item("num_format", &f.num_format)?;
            fd.set_item("repeat_labels", f.repeat_labels)?;
            fd.set_item("subtotals_below", f.subtotals_below)?;
            fd.set_item("item_order", &f.item_order)?;
            let grp = f
                .grouping
                .as_ref()
                .map(|g| pivot_grouping_to_py_dict(py, g))
                .transpose()?;
            fd.set_item("grouping", grp)?;
            Ok(fd.unbind())
        })
        .collect::<PyResult<_>>()?;
    d.set_item("fields", fields)?;

    let data_fields: Vec<Py<PyDict>> = pt
        .data_fields
        .iter()
        .map(|df| {
            let dd = PyDict::new(py);
            dd.set_item("field_name", &df.field_name)?;
            dd.set_item("measure_name", &df.measure_name)?;
            dd.set_item("caption", &df.caption)?;
            dd.set_item("function", df.function.as_str())?;
            dd.set_item("function_code", df.function.to_typelib_i32())?;
            dd.set_item("calculation", df.calculation.as_str())?;
            dd.set_item("calculation_code", df.calculation.to_typelib_i32())?;
            dd.set_item("base_field", &df.base_field)?;
            dd.set_item("base_item", &df.base_item)?;
            dd.set_item("num_format", &df.num_format)?;
            Ok(dd.unbind())
        })
        .collect::<PyResult<_>>()?;
    d.set_item("data_fields", data_fields)?;

    let calc_fields: Vec<Py<PyDict>> = pt
        .calculated_fields
        .iter()
        .map(|cf| {
            let cd = PyDict::new(py);
            cd.set_item("name", &cf.name)?;
            cd.set_item("formula", &cf.formula)?;
            Ok(cd.unbind())
        })
        .collect::<PyResult<_>>()?;
    d.set_item("calculated_fields", calc_fields)?;

    let calc_items: Vec<Py<PyDict>> = pt
        .calculated_items
        .iter()
        .map(|ci| {
            let cid = PyDict::new(py);
            cid.set_item("field_name", &ci.field_name)?;
            cid.set_item("name", &ci.name)?;
            cid.set_item("formula", &ci.formula)?;
            Ok(cid.unbind())
        })
        .collect::<PyResult<_>>()?;
    d.set_item("calculated_items", calc_items)?;

    let expand_btns: Vec<Py<PyDict>> = pt
        .expand_buttons
        .iter()
        .map(|eb| {
            let ed = PyDict::new(py);
            ed.set_item("row", eb.coord.row)?;
            ed.set_item("col", eb.coord.col)?;
            ed.set_item("axis", eb.axis.as_str())?;
            ed.set_item("field_name", &eb.field_name)?;
            ed.set_item("item_label", &eb.item_label)?;
            ed.set_item("path", &eb.path)?;
            ed.set_item("depth", eb.depth)?;
            ed.set_item("collapsed", eb.collapsed)?;
            Ok(ed.unbind())
        })
        .collect::<PyResult<_>>()?;
    d.set_item("expand_buttons", expand_btns)?;
    // Rows, first and last of each run, whose names leave room for the buttons of the groups.
    let mut beside: Vec<(u32, u32)> = Vec::new();
    if let Some((tl, br)) = pt.location_bounds {
        for row in tl.row..=br.row {
            if pt.is_beside_buttons(CellCoord { row, col: tl.col }) {
                match beside.last_mut() {
                    Some(run) if run.1 + 1 == row => run.1 = row,
                    _ => beside.push((row, row)),
                }
            }
        }
    }
    d.set_item("beside_buttons", beside)?;

    let st = PyDict::new(py);
    st.set_item("name", &pt.style.name)?;
    st.set_item("show_row_headers", pt.style.show_row_headers)?;
    st.set_item("show_col_headers", pt.style.show_col_headers)?;
    st.set_item("show_row_stripes", pt.style.show_row_stripes)?;
    st.set_item("show_col_stripes", pt.style.show_col_stripes)?;
    st.set_item("show_last_column", pt.style.show_last_column)?;
    d.set_item("style", st)?;
    Ok(d.unbind())
}

fn slicer_item_to_py_dict(py: Python<'_>, it: &PivotSlicerItemState) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("value", &it.value)?;
    d.set_item("selected", it.selected)?;
    d.set_item("has_data", it.has_data)?;
    Ok(d.unbind())
}

fn pivot_slicer_to_py_dict(
    py: Python<'_>,
    wb: &Workbook,
    sl: &PivotSlicer,
    default_col_px: f64,
    default_row_px: f64,
) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("id", sl.id)?;
    d.set_item("name", &sl.name)?;
    d.set_item("caption", &sl.caption)?;
    d.set_item("cache_name", &sl.cache_name)?;
    d.set_item("cache_id", sl.pivot_cache_id)?;
    d.set_item("field_name", &sl.field_name)?;
    d.set_item("target_pivot_ids", &sl.target_pivot_ids)?;
    let selected = sl.selected_items.as_ref().map(|s| {
        let mut v: Vec<String> = s.iter().cloned().collect();
        v.sort();
        v
    });
    d.set_item("selected_items", selected)?;
    d.set_item("cross_filter", sl.cross_filter.as_str())?;
    d.set_item("cross_filter_code", sl.cross_filter.to_typelib_i32())?;
    d.set_item("sort_order", sl.sort_order.as_str())?;
    d.set_item("sort_order_code", sl.sort_order.to_typelib_i32())?;
    d.set_item("sheet", &sl.sheet)?;
    d.set_item("anchor", anchor_to_py_dict(py, &sl.anchor)?)?;
    d.set_item("style_name", &sl.style_name)?;
    d.set_item("column_count", sl.column_count)?;
    d.set_item("row_height_emu", sl.row_height_emu)?;
    if let Ok(ws) = wb.sheet(&sl.sheet) {
        let dummy = DrawingObject {
            source: None,
            id: sl.id,
            name: sl.name.clone(),
            anchor: sl.anchor.clone(),
            z_order: 0,
            rotation_deg: 0.0,
            hidden: false,
            locked: false,
            kind: DrawingKind::ChartRef { chart_id: 0 },
        };
        d.set_item(
            "rect",
            resolve_drawing_rect(ws, &dummy, default_col_px, default_row_px),
        )?;
    } else {
        d.set_item("rect", py.None())?;
    }
    let items: Vec<Py<PyDict>> = slicer_items_snapshot(wb, sl.id)
        .unwrap_or_default()
        .iter()
        .map(|it| slicer_item_to_py_dict(py, it))
        .collect::<PyResult<_>>()?;
    d.set_item("items", items)?;
    Ok(d.unbind())
}

fn timeline_snapshot_to_py_dict(
    py: Python<'_>,
    snap: &PivotTimelineSnapshot,
) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("timeline_id", snap.timeline_id)?;
    d.set_item("granularity", snap.granularity.as_str())?;
    d.set_item("granularity_code", snap.granularity.to_typelib_i32())?;
    d.set_item("min_date", &snap.min_date)?;
    d.set_item("max_date", &snap.max_date)?;
    d.set_item("start_date", &snap.start_date)?;
    d.set_item("end_date", &snap.end_date)?;
    let buckets: Vec<Py<PyDict>> = snap
        .buckets
        .iter()
        .map(|b| {
            let bd = PyDict::new(py);
            bd.set_item("label", &b.label)?;
            bd.set_item("start_date", &b.start_date)?;
            bd.set_item("end_date", &b.end_date)?;
            bd.set_item("selected", b.selected)?;
            bd.set_item("has_data", b.has_data)?;
            Ok(bd.unbind())
        })
        .collect::<PyResult<_>>()?;
    d.set_item("buckets", buckets)?;
    Ok(d.unbind())
}

fn pivot_timeline_to_py_dict(
    py: Python<'_>,
    wb: &Workbook,
    tl: &PivotTimeline,
    default_col_px: f64,
    default_row_px: f64,
) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("id", tl.id)?;
    d.set_item("name", &tl.name)?;
    d.set_item("caption", &tl.caption)?;
    d.set_item("cache_name", &tl.cache_name)?;
    d.set_item("cache_id", tl.pivot_cache_id)?;
    d.set_item("field_name", &tl.field_name)?;
    d.set_item("target_pivot_ids", &tl.target_pivot_ids)?;
    d.set_item("granularity", tl.granularity.as_str())?;
    d.set_item("granularity_code", tl.granularity.to_typelib_i32())?;
    d.set_item("start_date", tl.start_date.map(format_ymd_iso))?;
    d.set_item("end_date", tl.end_date.map(format_ymd_iso))?;
    d.set_item("sheet", &tl.sheet)?;
    d.set_item("anchor", anchor_to_py_dict(py, &tl.anchor)?)?;
    d.set_item("style_name", &tl.style_name)?;
    if let Ok(ws) = wb.sheet(&tl.sheet) {
        let dummy = DrawingObject {
            source: None,
            id: tl.id,
            name: tl.name.clone(),
            anchor: tl.anchor.clone(),
            z_order: 0,
            rotation_deg: 0.0,
            hidden: false,
            locked: false,
            kind: DrawingKind::ChartRef { chart_id: 0 },
        };
        d.set_item(
            "rect",
            resolve_drawing_rect(ws, &dummy, default_col_px, default_row_px),
        )?;
    } else {
        d.set_item("rect", py.None())?;
    }
    if let Ok(snap) = timeline_snapshot(wb, tl.id) {
        d.set_item("min_date", &snap.min_date)?;
        d.set_item("max_date", &snap.max_date)?;
        let snap_dict = timeline_snapshot_to_py_dict(py, &snap)?;
        let buckets = snap_dict.bind(py).get_item("buckets")?;
        d.set_item("buckets", buckets)?;
        d.set_item("snapshot", snap_dict)?;
    } else {
        d.set_item("min_date", py.None())?;
        d.set_item("max_date", py.None())?;
        d.set_item("buckets", Vec::<Py<PyDict>>::new())?;
        d.set_item("snapshot", py.None())?;
    }
    Ok(d.unbind())
}

fn person_to_py_dict(py: Python<'_>, p: &PersonRecord) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("id", &p.id)?;
    d.set_item("display_name", &p.display_name)?;
    d.set_item("user_id", p.user_id.as_deref())?;
    d.set_item("provider_id", p.provider_id.as_deref())?;
    Ok(d.unbind())
}

fn threaded_comment_to_py_dict(
    py: Python<'_>,
    wb: &Workbook,
    sheet: &str,
    tc: &ThreadedComment,
) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("id", &tc.id)?;
    d.set_item("sheet", sheet)?;
    d.set_item("row", tc.coord.row)?;
    d.set_item("col", tc.coord.col)?;
    d.set_item("ref", tc.coord.to_a1())?;
    d.set_item("parent_id", tc.parent_id.as_deref())?;
    d.set_item("person_id", &tc.person_id)?;
    let author = wb
        .person_by_id(&tc.person_id)
        .map(|p| p.display_name.as_str())
        .unwrap_or("User");
    d.set_item("author", author)?;
    d.set_item("done", tc.done)?;
    d.set_item("d_t", &tc.d_t)?;
    d.set_item("text", &tc.text)?;
    Ok(d.unbind())
}

fn change_log_entry_to_py_dict(
    py: Python<'_>,
    entry: &crate::grid::ChangeLogEntry,
) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("id", entry.id)?;
    d.set_item("sheet", &entry.sheet)?;
    d.set_item("row", entry.coord.row)?;
    d.set_item("col", entry.coord.col)?;
    d.set_item("ref", entry.coord.to_a1())?;
    d.set_item("old_input", entry.old_input.as_deref())?;
    d.set_item("new_input", &entry.new_input)?;
    d.set_item("author", &entry.author)?;
    d.set_item("timestamp_utc", &entry.timestamp_utc)?;
    d.set_item("status", entry.status.as_str())?;
    Ok(d.unbind())
}

fn ink_stroke_to_py_dict(py: Python<'_>, s: &InkStroke) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("id", s.id)?;
    d.set_item("pen_kind", s.pen_kind.as_str())?;
    d.set_item("color_rgb", s.color_rgb)?;
    d.set_item("width_px", s.width_px)?;
    d.set_item("opacity", s.opacity)?;
    d.set_item("points", s.points.clone())?;
    Ok(d.unbind())
}

fn comment_to_py_dict(py: Python<'_>, coord: CellCoord, cmt: &CellComment) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("row", coord.row)?;
    d.set_item("col", coord.col)?;
    d.set_item("a1", coord.to_a1())?;
    d.set_item("text", &cmt.text)?;
    d.set_item("author", &cmt.author)?;
    Ok(d.unbind())
}

fn hyperlink_to_py_dict(
    py: Python<'_>,
    coord: CellCoord,
    link: &CellHyperlink,
) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("row", coord.row)?;
    d.set_item("col", coord.col)?;
    d.set_item("a1", coord.to_a1())?;
    d.set_item("target", &link.target)?;
    d.set_item("location", &link.location)?;
    d.set_item("display", &link.display)?;
    d.set_item("tooltip", &link.tooltip)?;
    d.set_item("effective_target", link.effective_target())?;
    Ok(d.unbind())
}

fn parse_sparkline_type_py(val: &Bound<'_, PyAny>) -> PyResult<SparklineType> {
    parse_chart_enum_py(
        val,
        SparklineType::from_typelib_i32,
        SparklineType::parse_flexible,
        "spark_type",
    )
}

fn parse_sparkline_scale_py(val: &Bound<'_, PyAny>) -> PyResult<SparklineScale> {
    parse_chart_enum_py(
        val,
        SparklineScale::from_typelib_i32,
        SparklineScale::parse_flexible,
        "sparkline_scale",
    )
}

fn parse_sparkline_colors_py(
    val: &Bound<'_, PyAny>,
    base: SparklineColors,
) -> PyResult<SparklineColors> {
    let d = val
        .downcast::<PyDict>()
        .map_err(|_| PyValueError::new_err("sparkline colors must be a dict"))?;
    let mut c = base;
    if let Some(v) = parse_rgb_py_opt(d.get_item("series_rgb")?.as_ref())? {
        c.series_rgb = v;
    }
    if let Some(v) = parse_rgb_py_opt(d.get_item("negative_rgb")?.as_ref())? {
        c.negative_rgb = v;
    }
    if let Some(v) = parse_rgb_py_opt(d.get_item("axis_rgb")?.as_ref())? {
        c.axis_rgb = v;
    }
    if let Some(v) = parse_rgb_py_opt(d.get_item("markers_rgb")?.as_ref())? {
        c.markers_rgb = v;
    }
    if let Some(v) = parse_rgb_py_opt(d.get_item("first_rgb")?.as_ref())? {
        c.first_rgb = v;
    }
    if let Some(v) = parse_rgb_py_opt(d.get_item("last_rgb")?.as_ref())? {
        c.last_rgb = v;
    }
    if let Some(v) = parse_rgb_py_opt(d.get_item("high_rgb")?.as_ref())? {
        c.high_rgb = v;
    }
    if let Some(v) = parse_rgb_py_opt(d.get_item("low_rgb")?.as_ref())? {
        c.low_rgb = v;
    }
    Ok(c)
}

fn sparkline_colors_to_py_dict(py: Python<'_>, c: &SparklineColors) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("series_rgb", c.series_rgb)?;
    d.set_item("negative_rgb", c.negative_rgb)?;
    d.set_item("axis_rgb", c.axis_rgb)?;
    d.set_item("markers_rgb", c.markers_rgb)?;
    d.set_item("first_rgb", c.first_rgb)?;
    d.set_item("last_rgb", c.last_rgb)?;
    d.set_item("high_rgb", c.high_rgb)?;
    d.set_item("low_rgb", c.low_rgb)?;
    Ok(d.unbind())
}

fn sparkline_group_to_py_dict(
    py: Python<'_>,
    sheet: &str,
    grp: &SparklineGroup,
) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("id", grp.id)?;
    d.set_item("sheet", sheet)?;
    d.set_item("spark_type", grp.spark_type.as_str())?;
    d.set_item("spark_type_code", grp.spark_type.to_typelib_i32())?;
    d.set_item("min_axis_type", grp.min_axis_type.as_str())?;
    d.set_item("min_axis_type_code", grp.min_axis_type.to_typelib_i32())?;
    d.set_item("max_axis_type", grp.max_axis_type.as_str())?;
    d.set_item("max_axis_type_code", grp.max_axis_type.to_typelib_i32())?;
    d.set_item("manual_min", grp.manual_min)?;
    d.set_item("manual_max", grp.manual_max)?;
    d.set_item("display_blanks_as", grp.display_blanks_as.as_str())?;
    d.set_item("line_weight_pt", grp.line_weight_pt)?;
    d.set_item("date_axis", grp.date_axis)?;
    d.set_item("date_formula", &grp.date_formula)?;
    d.set_item("right_to_left", grp.right_to_left)?;
    d.set_item("display_x_axis", grp.display_x_axis)?;
    d.set_item("display_hidden", grp.display_hidden)?;
    d.set_item("show_markers", grp.show_markers)?;
    d.set_item("show_high", grp.show_high)?;
    d.set_item("show_low", grp.show_low)?;
    d.set_item("show_first", grp.show_first)?;
    d.set_item("show_last", grp.show_last)?;
    d.set_item("show_negative", grp.show_negative)?;
    d.set_item("colors", sparkline_colors_to_py_dict(py, &grp.colors)?)?;
    let mut items = Vec::with_capacity(grp.items.len());
    for it in &grp.items {
        let id = PyDict::new(py);
        id.set_item("row", it.location.row)?;
        id.set_item("col", it.location.col)?;
        id.set_item("a1", it.location.to_a1())?;
        id.set_item("data_formula", &it.data_formula)?;
        items.push(id.unbind());
    }
    d.set_item("items", items)?;
    Ok(d.unbind())
}

fn sparkline_visual_to_py_dict(py: Python<'_>, vis: &SparklineCellVisual) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("group_id", vis.group_id)?;
    d.set_item("row", vis.row)?;
    d.set_item("col", vis.col)?;
    d.set_item("spark_type", vis.spark_type.as_str())?;
    d.set_item("display_blanks_as", vis.display_blanks_as.as_str())?;
    d.set_item("y_min", vis.y_min)?;
    d.set_item("y_max", vis.y_max)?;
    d.set_item("line_weight_pt", vis.line_weight_pt)?;
    d.set_item("date_axis", vis.date_axis)?;
    d.set_item("right_to_left", vis.right_to_left)?;
    d.set_item("display_x_axis", vis.display_x_axis)?;
    d.set_item("show_markers", vis.show_markers)?;
    d.set_item("show_high", vis.show_high)?;
    d.set_item("show_low", vis.show_low)?;
    d.set_item("show_first", vis.show_first)?;
    d.set_item("show_last", vis.show_last)?;
    d.set_item("show_negative", vis.show_negative)?;
    d.set_item("colors", sparkline_colors_to_py_dict(py, &vis.colors)?)?;
    let mut pts = Vec::with_capacity(vis.points.len());
    for pt in &vis.points {
        let pd = PyDict::new(py);
        pd.set_item("index", pt.index)?;
        pd.set_item("value", pt.value)?;
        pd.set_item("date_x", pt.date_x)?;
        pd.set_item("is_high", pt.is_high)?;
        pd.set_item("is_low", pt.is_low)?;
        pd.set_item("is_first", pt.is_first)?;
        pd.set_item("is_last", pt.is_last)?;
        pd.set_item("is_negative", pt.is_negative)?;
        pts.push(pd.unbind());
    }
    d.set_item("points", pts)?;
    Ok(d.unbind())
}

fn image_viewport_entry_to_py_dict(
    py: Python<'_>,
    entry: &ImageViewportEntry,
) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("row", entry.row)?;
    d.set_item("col", entry.col)?;
    d.set_item("source", &entry.source)?;
    d.set_item("alt_text", &entry.alt_text)?;
    d.set_item("sizing", entry.sizing)?;
    d.set_item("height", entry.height)?;
    d.set_item("width", entry.width)?;
    d.set_item("blocked", entry.blocked)?;
    Ok(d.unbind())
}

fn parse_window_view_py(val: &Bound<'_, PyAny>) -> PyResult<WindowViewMode> {
    if val.is_instance_of::<PyBool>() {
        return Err(PyValueError::new_err(
            "view_mode must be str or int, not bool",
        ));
    }
    if let Ok(code) = val.extract::<i32>() {
        return WindowViewMode::from_typelib_i32(code)
            .ok_or_else(|| PyValueError::new_err(format!("unknown WindowViewMode code: {code}")));
    }
    if let Ok(s) = val.extract::<String>() {
        return WindowViewMode::parse_ooxml(&s)
            .ok_or_else(|| PyValueError::new_err(format!("unknown WindowViewMode: '{s}'")));
    }
    Err(PyValueError::new_err("view_mode must be str or int"))
}

fn page_setup_to_py_dict(py: Python<'_>, ps: &PageSetupSpec) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    let (w_in, h_in) = ps.effective_paper_dimensions_inches();
    d.set_item("orientation", ps.orientation.as_str())?;
    d.set_item("orientation_code", ps.orientation.to_typelib_i32())?;
    d.set_item("paper_size", ps.paper_size.as_str())?;
    d.set_item("paper_size_code", ps.paper_size.to_typelib_i32())?;
    d.set_item("paper_size_name", ps.paper_size.display_name())?;
    d.set_item("paper_width_in", w_in)?;
    d.set_item("paper_height_in", h_in)?;
    d.set_item("scale", ps.scale)?;
    d.set_item("fit_to_page", ps.fit_to_page)?;
    d.set_item("fit_to_width", ps.fit_to_width)?;
    d.set_item("fit_to_height", ps.fit_to_height)?;
    d.set_item("page_order", ps.page_order.as_str())?;
    d.set_item("page_order_code", ps.page_order.to_typelib_i32())?;
    d.set_item("black_and_white", ps.black_and_white)?;
    d.set_item("draft", ps.draft)?;
    d.set_item("print_comments", ps.print_comments.as_str())?;
    d.set_item("print_comments_code", ps.print_comments.to_typelib_i32())?;
    d.set_item("print_errors", ps.print_errors.as_str())?;
    d.set_item("print_errors_code", ps.print_errors.to_typelib_i32())?;
    d.set_item("first_page_number", ps.first_page_number)?;
    d.set_item("horizontal_dpi", ps.horizontal_dpi)?;
    d.set_item("vertical_dpi", ps.vertical_dpi)?;
    d.set_item("copies", ps.copies)?;

    let m = PyDict::new(py);
    m.set_item("left", ps.margins.left)?;
    m.set_item("right", ps.margins.right)?;
    m.set_item("top", ps.margins.top)?;
    m.set_item("bottom", ps.margins.bottom)?;
    m.set_item("header", ps.margins.header)?;
    m.set_item("footer", ps.margins.footer)?;
    d.set_item("margins", m)?;

    let o = PyDict::new(py);
    o.set_item("gridlines", ps.options.gridlines)?;
    o.set_item("headings", ps.options.headings)?;
    o.set_item("horizontal_centered", ps.options.horizontal_centered)?;
    o.set_item("vertical_centered", ps.options.vertical_centered)?;
    d.set_item("options", o)?;

    let hf = &ps.header_footer;
    let hd = PyDict::new(py);
    hd.set_item("different_odd_even", hf.different_odd_even)?;
    hd.set_item("different_first", hf.different_first)?;
    hd.set_item("scale_with_doc", hf.scale_with_doc)?;
    hd.set_item("align_with_margins", hf.align_with_margins)?;
    hd.set_item("odd_header", &hf.odd_header)?;
    hd.set_item("odd_footer", &hf.odd_footer)?;
    hd.set_item("even_header", &hf.even_header)?;
    hd.set_item("even_footer", &hf.even_footer)?;
    hd.set_item("first_header", &hf.first_header)?;
    hd.set_item("first_footer", &hf.first_footer)?;
    d.set_item("header_footer", hd)?;
    Ok(d.unbind())
}

type SheetUiMetaTuple = (u16, Option<(u32, u16)>, Option<(u32, u16)>);

fn parse_rc_pair_py(val: &Bound<'_, PyAny>) -> PyResult<Option<(u32, u16)>> {
    if val.is_none() {
        return Ok(None);
    }
    let (r, c) = val.extract::<(u32, u16)>()?;
    Ok(Some((r, c)))
}

fn parse_sheet_ui_meta_py(d: &Bound<'_, PyDict>) -> PyResult<HashMap<String, SheetUiMetaTuple>> {
    let mut out = HashMap::new();
    for (k, v) in d.iter() {
        let sheet_name: String = k.extract()?;
        if let Ok(sub) = v.downcast::<PyDict>() {
            let scale: u16 = match sub.get_item("scale")? {
                Some(item) if !item.is_none() => item.extract::<u16>()?.clamp(10, 400),
                _ => 100,
            };
            let top_left = match sub.get_item("top_left_cell")? {
                Some(item) => parse_rc_pair_py(&item)?,
                None => None,
            };
            let selection = match sub.get_item("selection")? {
                Some(item) => parse_rc_pair_py(&item)?,
                None => None,
            };
            out.insert(sheet_name, (scale, top_left, selection));
        }
    }
    Ok(out)
}

fn custom_view_to_py_dict(py: Python<'_>, cv: &CustomWorkbookViewSpec) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("name", &cv.name)?;
    d.set_item("guid", &cv.guid)?;
    d.set_item("active_sheet", &cv.active_sheet)?;
    d.set_item("include_print_settings", cv.include_print_settings)?;
    d.set_item(
        "include_hidden_rows_cols_filter",
        cv.include_hidden_rows_cols_filter,
    )?;
    d.set_item("show_formula_bar", cv.show_formula_bar)?;
    d.set_item("show_status_bar", cv.show_status_bar)?;
    d.set_item("show_horizontal_scroll", cv.show_horizontal_scroll)?;
    d.set_item("show_vertical_scroll", cv.show_vertical_scroll)?;
    d.set_item("show_sheet_tabs", cv.show_sheet_tabs)?;

    let sheets_dict = PyDict::new(py);
    for (sname, sv) in &cv.sheets {
        let sd = PyDict::new(py);
        sd.set_item("guid", &sv.guid)?;
        sd.set_item("scale", sv.scale)?;
        sd.set_item("view_mode", sv.window_view.as_str())?;
        sd.set_item("view_mode_code", sv.window_view.to_typelib_i32())?;
        sd.set_item("show_gridlines", sv.show_gridlines)?;
        sd.set_item("show_headings", sv.show_headings)?;
        sd.set_item("show_outline_symbols", sv.show_outline_symbols)?;
        sd.set_item("right_to_left", sv.right_to_left)?;
        sd.set_item("freeze_panes", sv.freeze_panes)?;
        sd.set_item("split_panes", sv.split_panes)?;
        sd.set_item("split_active_pane", sv.split_active_pane.as_deref())?;
        sd.set_item("top_left_cell", sv.top_left_cell)?;
        sd.set_item("selection", sv.selection)?;
        sd.set_item("has_hidden_rows", sv.hidden_state.has_hidden_rows())?;
        sd.set_item("has_hidden_cols", sv.hidden_state.has_hidden_cols())?;
        sd.set_item("has_auto_filter", sv.auto_filter.is_some())?;
        sd.set_item("has_page_setup", sv.page_setup.is_some())?;
        sheets_dict.set_item(sname, sd)?;
    }
    d.set_item("sheets", sheets_dict)?;
    Ok(d.unbind())
}

fn hf_runs_to_py_list(py: Python<'_>, runs: &[HeaderFooterRun]) -> PyResult<Vec<Py<PyDict>>> {
    let mut out = Vec::with_capacity(runs.len());
    for r in runs {
        let d = PyDict::new(py);
        d.set_item("text", &r.text)?;
        d.set_item("font_name", &r.font_name)?;
        d.set_item("font_size_pt", r.font_size_pt)?;
        d.set_item("bold", r.bold)?;
        d.set_item("italic", r.italic)?;
        d.set_item("underline", r.underline)?;
        d.set_item("double_underline", r.double_underline)?;
        d.set_item("strikethrough", r.strikethrough)?;
        d.set_item("superscript", r.superscript)?;
        d.set_item("subscript", r.subscript)?;
        d.set_item("color_rgb", r.color_rgb)?;
        out.push(d.unbind());
    }
    Ok(out)
}

fn hf_line_to_py_dict(py: Python<'_>, line: &FormattedHeaderFooterLine) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("left", &line.left)?;
    d.set_item("center", &line.center)?;
    d.set_item("right", &line.right)?;
    d.set_item("left_runs", hf_runs_to_py_list(py, &line.left_runs)?)?;
    d.set_item("center_runs", hf_runs_to_py_list(py, &line.center_runs)?)?;
    d.set_item("right_runs", hf_runs_to_py_list(py, &line.right_runs)?)?;
    Ok(d.unbind())
}

fn pagination_to_py_dict(py: Python<'_>, res: &PrintPaginationResult) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("total_pages", res.total_pages)?;
    d.set_item("effective_scale", res.effective_scale)?;
    d.set_item("col_factor", res.col_factor)?;
    d.set_item("row_factor", res.row_factor)?;
    d.set_item("heading_size_pt", res.heading_size_pt)?;
    d.set_item("printable_width_pt", res.printable_width_pt)?;
    d.set_item("printable_height_pt", res.printable_height_pt)?;
    d.set_item("manual_row_breaks", &res.manual_row_breaks)?;
    d.set_item("manual_col_breaks", &res.manual_col_breaks)?;
    d.set_item("auto_row_breaks", &res.auto_row_breaks)?;
    d.set_item("auto_col_breaks", &res.auto_col_breaks)?;
    let mut pages = Vec::with_capacity(res.pages.len());
    for p in &res.pages {
        let pd = PyDict::new(py);
        pd.set_item("page_number", p.page_number)?;
        pd.set_item("area_index", p.area_index)?;
        pd.set_item("row_range", p.row_range)?;
        pd.set_item("col_range", p.col_range)?;
        pd.set_item("repeat_rows", p.repeat_rows)?;
        pd.set_item("repeat_cols", p.repeat_cols)?;
        pd.set_item("effective_scale", p.effective_scale)?;
        pages.push(pd.unbind());
    }
    d.set_item("pages", pages)?;
    Ok(d.unbind())
}

#[pyfunction]
fn is_offcrypto_ole2(bytes: &[u8]) -> bool {
    crypto::is_offcrypto_ole2(bytes)
}

#[pyfunction]
#[pyo3(signature = (path, password = None))]
fn read_xlsx_path_with_password(path: &str, password: Option<&str>) -> PyResult<PyWorkbook> {
    PyWorkbook::from_file(path, password)
}

#[pyfunction]
#[pyo3(signature = (bytes, password = None))]
fn read_xlsx_bytes_with_password(bytes: &[u8], password: Option<&str>) -> PyResult<PyWorkbook> {
    PyWorkbook::from_file_bytes(bytes, password)
}

#[pyfunction]
#[pyo3(signature = (path, password = None))]
fn read_workbook_path_with_password(path: &str, password: Option<&str>) -> PyResult<PyWorkbook> {
    PyWorkbook::from_file(path, password)
}

#[pyfunction]
#[pyo3(signature = (bytes, password = None))]
fn read_workbook_bytes_with_password(bytes: &[u8], password: Option<&str>) -> PyResult<PyWorkbook> {
    PyWorkbook::from_file_bytes(bytes, password)
}

#[pyfunction]
#[pyo3(signature = (wb, path, password = None))]
fn write_xlsx_path_with_password(
    wb: &PyWorkbook,
    path: &str,
    password: Option<&str>,
) -> PyResult<()> {
    wb.save_xlsx(path, password)
}

#[pyfunction]
#[pyo3(signature = (wb, password = None))]
fn write_xlsx_bytes_with_password(wb: &PyWorkbook, password: Option<&str>) -> PyResult<Vec<u8>> {
    wb.save_xlsx_bytes(password)
}

fn parse_protected_ranges_py_with_existing(
    val: &Bound<'_, PyAny>,
    existing: &[ProtectedRange],
) -> PyResult<Vec<ProtectedRange>> {
    let mut out = Vec::new();
    for item in val.try_iter()? {
        let item = item?;
        let d = item
            .downcast::<PyDict>()
            .map_err(|_| PyValueError::new_err("protected range entry must be a dict"))?;
        let title: String = d
            .get_item("title")?
            .or_else(|| d.get_item("name").ok().flatten())
            .ok_or_else(|| PyValueError::new_err("protected range requires 'title'"))?
            .extract()?;
        let sqref_obj = d
            .get_item("sqref")?
            .ok_or_else(|| PyValueError::new_err("protected range requires 'sqref'"))?;
        let sqref = parse_sqref_py(&sqref_obj)?;
        let legacy_hash: bool = d
            .get_item("legacy_hash")?
            .filter(|v| !v.is_none())
            .map(|v| v.extract::<bool>())
            .transpose()?
            .unwrap_or(false);
        let pw_opt: Option<String> = d
            .get_item("password")?
            .filter(|v| !v.is_none())
            .map(|v| v.extract())
            .transpose()?;
        let keep_existing: bool = d
            .get_item("keep_existing_password")?
            .filter(|v| !v.is_none())
            .map(|v| v.extract::<bool>())
            .transpose()?
            .unwrap_or(false);
        let prev_title: Option<String> = d
            .get_item("previous_title")?
            .filter(|v| !v.is_none())
            .map(|v| v.extract())
            .transpose()?;
        let password_verifier = match pw_opt {
            Some(ref pw) if !pw.is_empty() => Some(if legacy_hash {
                PasswordVerifier::legacy_from_password(pw)
            } else {
                PasswordVerifier::sha512_from_password(pw).map_err(to_py_err)?
            }),
            _ if keep_existing => {
                let lookup = prev_title.as_deref().unwrap_or(title.as_str());
                existing
                    .iter()
                    .find(|pr| pr.title.eq_ignore_ascii_case(lookup))
                    .and_then(|pr| pr.password_verifier.clone())
            }
            _ => None,
        };
        let security_descriptor: Option<String> = d
            .get_item("security_descriptor")?
            .filter(|v| !v.is_none())
            .map(|v| v.extract())
            .transpose()?;
        let mut pr = ProtectedRange {
            title,
            sqref,
            password_verifier,
            security_descriptor,
        };
        pr.validate_and_normalize().map_err(to_py_err)?;
        out.push(pr);
    }
    Ok(out)
}

fn protected_range_to_py_dict(
    py: Python<'_>,
    pr: &ProtectedRange,
    ws: &grid::Worksheet,
) -> PyResult<Py<PyDict>> {
    let d = PyDict::new(py);
    d.set_item("title", &pr.title)?;
    d.set_item("sqref", pr.sqref_string())?;
    let rects: Vec<(u32, u16, u32, u16)> = pr
        .sqref
        .iter()
        .map(|&(tl, br)| (tl.row, tl.col, br.row, br.col))
        .collect();
    d.set_item("rects", rects)?;
    d.set_item("has_password", pr.password_verifier.is_some())?;
    d.set_item(
        "unlocked",
        pr.password_verifier.is_none() || ws.is_protected_range_unlocked(&pr.title),
    )?;
    d.set_item("security_descriptor", pr.security_descriptor.as_deref())?;
    Ok(d.unbind())
}

fn protection_status_to_py_dict(
    py: Python<'_>,
    wb: &Workbook,
    sheet: &str,
) -> PyResult<Py<PyDict>> {
    let ws = wb.sheet(sheet).map_err(to_py_err)?;
    let d = PyDict::new(py);
    d.set_item("sheet", ws.name())?;
    let sp_opt = ws.sheet_protection();
    d.set_item("sheet_protected", sp_opt.is_some_and(|p| p.sheet))?;
    d.set_item(
        "sheet_protection_active",
        sp_opt.is_some_and(grid::SheetProtection::is_active),
    )?;
    d.set_item(
        "has_sheet_password",
        sp_opt.is_some_and(|p| p.password_verifier.is_some()),
    )?;

    if let Some(sp) = sp_opt {
        let spd = PyDict::new(py);
        spd.set_item("sheet", sp.sheet)?;
        spd.set_item("objects", sp.objects)?;
        spd.set_item("scenarios", sp.scenarios)?;
        spd.set_item("allow_select_locked_cells", sp.allow_select_locked_cells)?;
        spd.set_item(
            "allow_select_unlocked_cells",
            sp.allow_select_unlocked_cells,
        )?;
        let sel = sp.enable_selection();
        spd.set_item("enable_selection", sel.as_str())?;
        spd.set_item("enable_selection_code", sel.to_typelib_i32())?;
        spd.set_item("allow_format_cells", sp.allow_format_cells)?;
        spd.set_item("allow_format_columns", sp.allow_format_columns)?;
        spd.set_item("allow_format_rows", sp.allow_format_rows)?;
        spd.set_item("allow_insert_columns", sp.allow_insert_columns)?;
        spd.set_item("allow_insert_rows", sp.allow_insert_rows)?;
        spd.set_item("allow_insert_hyperlinks", sp.allow_insert_hyperlinks)?;
        spd.set_item("allow_delete_columns", sp.allow_delete_columns)?;
        spd.set_item("allow_delete_rows", sp.allow_delete_rows)?;
        spd.set_item("allow_sort", sp.allow_sort)?;
        spd.set_item("allow_auto_filter", sp.allow_auto_filter)?;
        spd.set_item("allow_pivot_tables", sp.allow_pivot_tables)?;
        spd.set_item("has_password", sp.password_verifier.is_some())?;
        spd.set_item(
            "algorithm",
            sp.password_verifier
                .as_ref()
                .map(PasswordVerifier::algorithm_name),
        )?;
        d.set_item("sheet_protection", spd)?;
    } else {
        d.set_item("sheet_protection", py.None())?;
    }

    let mut pr_list = Vec::with_capacity(ws.protected_ranges().len());
    for pr in ws.protected_ranges() {
        pr_list.push(protected_range_to_py_dict(py, pr, ws)?);
    }
    d.set_item("protected_ranges", pr_list)?;

    let wp_opt = wb.workbook_protection();
    d.set_item(
        "workbook_protected",
        wp_opt.is_some_and(WorkbookProtection::is_active),
    )?;
    if let Some(wp) = wp_opt {
        let wpd = PyDict::new(py);
        wpd.set_item("lock_structure", wp.lock_structure)?;
        wpd.set_item("lock_windows", wp.lock_windows)?;
        wpd.set_item("lock_revision", wp.lock_revision)?;
        wpd.set_item("has_password", wp.password_verifier.is_some())?;
        wpd.set_item(
            "has_revisions_password",
            wp.revisions_password_verifier.is_some(),
        )?;
        d.set_item("workbook_protection", wpd)?;
    } else {
        d.set_item("workbook_protection", py.None())?;
    }

    if let Some(fs) = wb.file_sharing() {
        let fsd = PyDict::new(py);
        fsd.set_item("read_only_recommended", fs.read_only_recommended)?;
        fsd.set_item("user_name", fs.user_name.as_deref())?;
        fsd.set_item("has_password", fs.password_verifier.is_some())?;
        d.set_item("file_sharing", fsd)?;
    } else {
        d.set_item("file_sharing", py.None())?;
    }
    let _ = EnableSelection::NoRestrictions;
    Ok(d.unbind())
}

#[pyfunction]
fn parse_header_footer_sections_py(raw: &str) -> (String, String, String) {
    parse_header_footer_sections(raw)
}

#[pyfunction]
fn is_date_number_format(fmt: &str) -> bool {
    is_date_num_format(fmt)
}

#[pyfunction]
fn a1_formula_to_r1c1_py(formula_str: &str, row0: u32, col0: u16) -> String {
    formula::a1_formula_to_r1c1(formula_str, row0, col0)
}

#[pyfunction]
fn r1c1_formula_to_a1_py(formula_str: &str, row0: u32, col0: u16) -> String {
    formula::r1c1_formula_to_a1(formula_str, row0, col0)
}

#[pyfunction]
#[pyo3(signature = (serial, date_1904 = false))]
fn serial_to_datetime_parts(
    serial: f64,
    date_1904: bool,
) -> PyResult<(i32, u32, u32, u32, u32, u32)> {
    serial_to_date_hms(serial, date_1904)
        .map_err(|_| PyValueError::new_err("serial date/time out of range"))
}

#[pyfunction]
#[pyo3(signature = (year, month, day, hour = 0, minute = 0, second = 0, date_1904 = false))]
fn datetime_parts_to_serial(
    year: i64,
    month: i64,
    day: i64,
    hour: u32,
    minute: u32,
    second: u32,
    date_1904: bool,
) -> PyResult<f64> {
    let d_serial = date_to_serial(year, month, day, date_1904)
        .map_err(|_| PyValueError::new_err("date out of Excel serial range"))?;
    if hour >= 24 || minute >= 60 || second >= 60 {
        return Err(PyValueError::new_err("invalid time components"));
    }
    let frac = ((hour as f64) * 3600.0 + (minute as f64) * 60.0 + (second as f64)) / 86_400.0;
    Ok((d_serial as f64) + frac)
}

#[pymodule]
fn hms_excel_core(m: &Bound<'_, PyModule>) -> PyResult<()> {
    m.add("MAX_ROWS", MAX_ROWS)?;
    m.add("MAX_COLS", MAX_COLS)?;
    m.add("VbaSecurityError", m.py().get_type::<VbaSecurityError>())?;
    m.add_function(wrap_pyfunction!(version, m)?)?;
    m.add_function(wrap_pyfunction!(grid_limits, m)?)?;
    m.add_function(wrap_pyfunction!(shift_formula, m)?)?;
    m.add_function(wrap_pyfunction!(xls_parts_not_read, m)?)?;
    m.add_function(wrap_pyfunction!(is_offcrypto_ole2, m)?)?;
    m.add_function(wrap_pyfunction!(parse_header_footer_sections_py, m)?)?;
    m.add_function(wrap_pyfunction!(is_date_number_format, m)?)?;
    m.add_function(wrap_pyfunction!(a1_formula_to_r1c1_py, m)?)?;
    m.add_function(wrap_pyfunction!(r1c1_formula_to_a1_py, m)?)?;
    m.add_function(wrap_pyfunction!(serial_to_datetime_parts, m)?)?;
    m.add_function(wrap_pyfunction!(datetime_parts_to_serial, m)?)?;
    m.add_function(wrap_pyfunction!(read_xlsx_path_with_password, m)?)?;
    m.add_function(wrap_pyfunction!(read_xlsx_bytes_with_password, m)?)?;
    m.add_function(wrap_pyfunction!(read_workbook_path_with_password, m)?)?;
    m.add_function(wrap_pyfunction!(read_workbook_bytes_with_password, m)?)?;
    m.add_function(wrap_pyfunction!(write_xlsx_path_with_password, m)?)?;
    m.add_function(wrap_pyfunction!(write_xlsx_bytes_with_password, m)?)?;
    m.add_class::<PyWorkbook>()?;
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_grid_limits_match_excel() {
        assert_eq!(MAX_ROWS, 1_048_576);
        assert_eq!(MAX_COLS, 16_384);
        assert_eq!(grid_limits(), (1_048_576, 16_384));
        assert_eq!(version(), "0.1.11");
    }
}
