use std::collections::BTreeMap;

use serde::{Deserialize, Serialize};

use crate::grid::{
    col_to_letters, parse_header_footer_sections, BorderEdgePatch, BorderLineStyle, BorderWeight,
    CellCoord, CfRuleKind, ConditionalFormatRule, CustomFilterOp, DxfStyle, FillPattern,
    FilterColumnRule, HorizontalAlign, PageSetupSpec, StylePatch, TotalsCalculation,
    UnderlineStyle, VerticalAlign,
};
use crate::{MAX_COLS, MAX_ROWS};

/// Structured macro action emitted by reversible (or explicit direct) workbook mutations.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct MacroAction {
    pub kind: MacroActionKind,
    pub sheet: Option<String>,
    pub target: Option<String>,
    pub description: String,
}

impl MacroAction {
    pub fn new(
        kind: MacroActionKind,
        sheet: Option<String>,
        target: Option<String>,
        description: impl Into<String>,
    ) -> Self {
        Self {
            kind,
            sheet,
            target,
            description: description.into(),
        }
    }
}

/// Typed payload describing a recorded macro step.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(tag = "type", rename_all = "snake_case")]
pub enum MacroActionKind {
    SetRange {
        sheet: String,
        edits: Vec<(CellCoord, String)>,
    },
    SetStyle {
        sheet: String,
        tl: CellCoord,
        br: CellCoord,
        patch: StylePatch,
    },
    MergeRange {
        sheet: String,
        tl: CellCoord,
        br: CellCoord,
        unmerge: bool,
    },
    ResizeAxis {
        sheet: String,
        is_col: bool,
        index: u32,
        size: Option<f64>,
    },
    ResizeAxisRange {
        sheet: String,
        is_col: bool,
        start: u32,
        end: u32,
        size: Option<f64>,
    },
    SetAxisHidden {
        sheet: String,
        is_col: bool,
        index: u32,
        hidden: bool,
    },
    SetAxisHiddenRange {
        sheet: String,
        is_col: bool,
        start: u32,
        end: u32,
        hidden: bool,
    },
    AddSheet {
        name: String,
    },
    RenameSheet {
        old_name: String,
        new_name: String,
    },
    DeleteSheet {
        name: String,
    },
    SetTabColor {
        sheet: String,
        color_rgb: Option<u32>,
    },
    SetSheetVisibility {
        sheet: String,
        visibility: String,
    },
    MoveSheet {
        sheet: String,
        #[serde(default)]
        old_index: usize,
        new_index: usize,
    },
    SetDefinedName {
        name: String,
        scope: Option<String>,
        formula_or_ref: String,
        comment: String,
        hidden: bool,
    },
    DeleteDefinedName {
        name: String,
        scope: Option<String>,
    },
    FreezePanes {
        sheet: String,
        rows: u32,
        cols: u16,
    },
    CreateTable {
        sheet: String,
        name: String,
        tl: CellCoord,
        br: CellCoord,
        has_headers: bool,
        style_name: String,
    },
    DeleteTable {
        sheet: String,
        name: String,
    },
    UpdateTable {
        sheet: String,
        name: String,
        new_name: Option<String>,
        style_name: Option<String>,
        show_totals: Option<bool>,
        show_headers: Option<bool>,
        show_first_column: Option<bool>,
        show_last_column: Option<bool>,
        show_row_stripes: Option<bool>,
        show_column_stripes: Option<bool>,
    },
    ResizeTable {
        sheet: String,
        name: String,
        tl: CellCoord,
        br: CellCoord,
    },
    SetTableColumnTotal {
        sheet: String,
        table_name: String,
        column: String,
        calc: String,
        custom_formula: Option<String>,
    },
    SortRange {
        sheet: String,
        tl: CellCoord,
        br: CellCoord,
        has_header: bool,
        case_sensitive: bool,
        keys: Vec<(u16, i32)>,
    },
    ToggleAutoFilter {
        sheet: String,
        range: Option<(CellCoord, CellCoord)>,
        enable: Option<bool>,
        table_name: Option<String>,
    },
    ApplyColumnFilter {
        sheet: String,
        table_name: Option<String>,
        #[serde(default)]
        range: Option<(CellCoord, CellCoord)>,
        col_id: u16,
        rule_json: Option<String>,
    },
    ClearAutoFilter {
        sheet: String,
        table_name: Option<String>,
    },
    ReapplyAutoFilter {
        sheet: String,
        table_name: Option<String>,
    },
    AddCfRule {
        sheet: String,
        sqref: Vec<(CellCoord, CellCoord)>,
        cf_type: i32,
        operator: Option<i32>,
        formula1: Option<String>,
        formula2: Option<String>,
        #[serde(default)]
        extra_json: Option<String>,
        summary: String,
    },
    UpdateCfRule {
        sheet: String,
        rule_id: u32,
        #[serde(default)]
        rule_index_1: usize,
        #[serde(default)]
        sqref: Vec<(CellCoord, CellCoord)>,
        #[serde(default)]
        prev_rule_json: Option<String>,
        #[serde(default)]
        next_rule_json: Option<String>,
        #[serde(default)]
        prev_dxf_json: Option<String>,
        #[serde(default)]
        next_dxf_json: Option<String>,
    },
    DeleteCfRule {
        sheet: String,
        rule_id: u32,
    },
    ReorderCfRules {
        sheet: String,
        ordered_ids: Vec<u32>,
    },
    ClearCfRules {
        sheet: String,
        range: Option<(CellCoord, CellCoord)>,
    },
    SetValidation {
        sheet: String,
        sqref: Vec<(CellCoord, CellCoord)>,
        summary: String,
    },
    DeleteValidation {
        sheet: String,
        range: Option<(CellCoord, CellCoord)>,
    },
    RemoveDuplicates {
        sheet: String,
        tl: CellCoord,
        br: CellCoord,
        col_offsets: Vec<u16>,
        has_header: bool,
    },
    OutlineOp {
        sheet: String,
        action: String,
        is_col: bool,
        start: u32,
        end: u32,
        value: i32,
    },
    ShiftRowsBelow {
        sheet: String,
        start_row: u32,
        delta: i32,
    },
    ShiftCells {
        sheet: String,
        range: String,
        insert: bool,
        down: bool,
    },
    ShiftColsRight {
        sheet: String,
        start_col: u16,
        delta: i32,
    },
    AddDrawing {
        sheet: String,
        name: String,
        kind: String,
        preset: String,
        text: String,
        x_px: f64,
        y_px: f64,
        w_px: f64,
        h_px: f64,
    },
    UpdateDrawing {
        sheet: String,
        drawing_id: u32,
    },
    DeleteDrawing {
        sheet: String,
        drawing_id: u32,
    },
    ReorderDrawing {
        sheet: String,
        drawing_id: u32,
        op: String,
    },
    SetComment {
        sheet: String,
        coord: CellCoord,
        text: Option<String>,
        author: Option<String>,
    },
    SetHyperlink {
        sheet: String,
        coord: CellCoord,
        target: Option<String>,
        location: Option<String>,
        display: Option<String>,
        tooltip: Option<String>,
    },
    CreateChart {
        sheet: String,
        #[serde(default)]
        drawing_name: String,
        chart_type: i32,
        title: Option<String>,
        source_range: Option<String>,
        x_px: f64,
        y_px: f64,
        w_px: f64,
        h_px: f64,
    },
    UpdateChart {
        sheet: String,
        chart_id: u32,
        #[serde(default)]
        drawing_name: String,
        #[serde(default)]
        new_drawing_name: Option<String>,
        chart_type: Option<i32>,
        title: Option<String>,
        source_range: Option<String>,
    },
    DeleteChart {
        sheet: String,
        chart_id: u32,
        #[serde(default)]
        drawing_name: String,
    },
    UpdatePageSetup {
        sheet: String,
        spec: Box<PageSetupSpec>,
    },
    TogglePageBreak {
        sheet: String,
        is_col: bool,
        index: u32,
        enabled: bool,
    },
    ResetPageBreaks {
        sheet: String,
    },
    SetWindowView {
        sheet: String,
        view_mode: Option<String>,
        show_gridlines: Option<bool>,
        show_headings: Option<bool>,
        #[serde(default)]
        right_to_left: Option<bool>,
    },
    SplitPanes {
        sheet: String,
        rows: u32,
        cols: u16,
    },
    SaveCustomView {
        name: String,
        print_settings: bool,
        hidden_rows_cols: bool,
    },
    ShowCustomView {
        name: String,
    },
    DeleteCustomView {
        name: String,
    },
    SetPrintArea {
        sheet: String,
        areas: Option<Vec<(CellCoord, CellCoord)>>,
    },
    SetPrintTitles {
        sheet: String,
        row_range: Option<(u32, u32)>,
        col_range: Option<(u16, u16)>,
    },
    ProtectSheet {
        sheet: String,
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
        objects: bool,
        scenarios: bool,
    },
    UnprotectSheet {
        sheet: String,
    },
    SetProtectedRanges {
        sheet: String,
        count: usize,
    },
    ProtectWorkbook {
        lock_structure: bool,
        lock_windows: bool,
    },
    UnprotectWorkbook,
    PivotOp {
        sheet: String,
        op: String,
        detail: String,
    },
    SparklineOp {
        sheet: String,
        op: String,
        detail: String,
    },
}

/// Command-stack macro action recorder with undo/redo & group checkpoint tracking.
#[derive(Debug, Clone, Default)]
pub struct MacroRecorder {
    recording: bool,
    actions: Vec<MacroAction>,
    base_undo_depth: usize,
    /// `(start_idx, count)` spans in `actions` corresponding to undo stack entries >= `base_undo_depth`.
    recorded_spans: Vec<(usize, usize)>,
}

impl MacroRecorder {
    pub fn new() -> Self {
        Self::default()
    }

    pub fn is_recording(&self) -> bool {
        self.recording
    }

    pub fn actions(&self) -> &[MacroAction] {
        &self.actions
    }

    pub fn action_len(&self) -> usize {
        self.actions.len()
    }

    pub fn start(&mut self, current_undo_depth: usize) {
        self.recording = true;
        self.actions.clear();
        self.base_undo_depth = current_undo_depth;
        self.recorded_spans.clear();
    }

    pub fn stop(&mut self) -> String {
        self.recording = false;
        self.recorded_spans.clear();
        self.export_python_script()
    }

    pub fn clear(&mut self) {
        self.actions.clear();
        self.recorded_spans.clear();
    }

    pub fn export_python_script(&self) -> String {
        render_actions_to_python(&self.actions)
    }

    pub fn on_execute(&mut self, actions: Vec<MacroAction>, in_group: bool) {
        if !self.recording || actions.is_empty() {
            if self.recording && !in_group {
                self.recorded_spans.push((self.actions.len(), 0));
            }
            return;
        }
        let start = self.actions.len();
        let len = actions.len();
        self.actions.extend(actions);
        if !in_group {
            self.recorded_spans.push((start, len));
        }
    }

    pub fn on_group_committed(&mut self, checkpoint: usize) {
        if !self.recording {
            return;
        }
        let clamped = checkpoint.min(self.actions.len());
        let len = self.actions.len().saturating_sub(clamped);
        self.recorded_spans.push((clamped, len));
    }

    pub fn on_group_cancelled(&mut self, checkpoint: usize) {
        if !self.recording {
            return;
        }
        let clamped = checkpoint.min(self.actions.len());
        self.actions.truncate(clamped);
        self.recorded_spans
            .retain(|&(start, len)| start + len <= clamped);
    }

    pub fn on_undo(&mut self, new_undo_depth: usize) {
        if !self.recording {
            return;
        }
        if new_undo_depth >= self.base_undo_depth {
            if let Some((start, len)) = self.recorded_spans.pop() {
                if len > 0 && start < self.actions.len() {
                    let end = (start + len).min(self.actions.len());
                    self.actions.drain(start..end);
                }
            }
        } else {
            self.base_undo_depth = new_undo_depth;
        }
    }

    pub fn on_redo(&mut self, actions: Vec<MacroAction>) {
        if !self.recording {
            return;
        }
        let start = self.actions.len();
        let len = actions.len();
        self.actions.extend(actions);
        self.recorded_spans.push((start, len));
    }

    pub fn on_clear_history(&mut self) {
        self.base_undo_depth = 0;
        self.recorded_spans.clear();
    }

    pub fn record_direct(&mut self, actions: Vec<MacroAction>) {
        if !self.recording || actions.is_empty() {
            return;
        }
        self.actions.extend(actions);
    }
}

/// Formats a Rust string as a safe double-quoted Python string literal.
pub fn py_str(s: &str) -> String {
    let mut out = String::with_capacity(s.len() + 2);
    out.push('"');
    for ch in s.chars() {
        match ch {
            '\\' => out.push_str("\\\\"),
            '"' => out.push_str("\\\""),
            '\n' => out.push_str("\\n"),
            '\r' => out.push_str("\\r"),
            '\t' => out.push_str("\\t"),
            c if (c as u32) < 0x20 => {
                out.push_str(&format!("\\x{:02x}", c as u32));
            }
            c => out.push(c),
        }
    }
    out.push('"');
    out
}

/// Formats a 24-bit `0xRRGGBB` color as Excel COM Win32 BGR hex literal `0xBBGGRR`.
fn rgb_to_bgr_hex(rgb: u32) -> String {
    let bgr = ((rgb & 0xFF) << 16) | (rgb & 0xFF00) | ((rgb >> 16) & 0xFF);
    format!("0x{bgr:06X}")
}

fn format_range_a1(tl: CellCoord, br: CellCoord) -> String {
    if tl == br {
        tl.to_a1()
    } else {
        format!("{}:{}", tl.to_a1(), br.to_a1())
    }
}

fn format_sqref_a1(sqref: &[(CellCoord, CellCoord)]) -> String {
    sqref
        .iter()
        .map(|&(tl, br)| format_range_a1(tl, br))
        .collect::<Vec<_>>()
        .join(",")
}

fn py_scalar_from_raw(raw: &str) -> String {
    if raw.is_empty() {
        return "None".to_string();
    }
    if raw.starts_with('=') {
        return py_str(raw);
    }
    let trimmed = raw.trim();
    if trimmed.eq_ignore_ascii_case("TRUE") {
        return "True".to_string();
    }
    if trimmed.eq_ignore_ascii_case("FALSE") {
        return "False".to_string();
    }
    if let Ok(num) = trimmed.parse::<f64>() {
        if num.is_finite() {
            if trimmed.bytes().all(|b| b.is_ascii_digit() || b == b'-') {
                if let Ok(int_val) = trimmed.parse::<i64>() {
                    return int_val.to_string();
                }
            }
            let norm = if num == 0.0 { 0.0 } else { num };
            return format!("{norm:?}");
        }
    }
    py_str(raw)
}

fn py_bool(v: bool) -> &'static str {
    if v {
        "True"
    } else {
        "False"
    }
}

fn ensure_sheet_var(lines: &mut Vec<String>, current_ws: &mut Option<String>, sheet: &str) {
    if current_ws.as_deref() != Some(sheet) {
        lines.push(format!("ws = wb.Worksheets({})", py_str(sheet)));
        *current_ws = Some(sheet.to_string());
    }
}

fn emit_border_edge_lines(
    lines: &mut Vec<String>,
    var: &str,
    xl_index: i32,
    edge_opt: &Option<Option<BorderEdgePatch>>,
) {
    match edge_opt {
        Some(None) => {
            lines.push(format!("{var}.Borders({xl_index}).LineStyle = -4142"));
        }
        Some(Some(ep)) => {
            if let Some(ls) = ep.line_style {
                lines.push(format!(
                    "{var}.Borders({xl_index}).LineStyle = {}",
                    ls.to_typelib_i32()
                ));
            }
            if let Some(w) = ep.weight {
                lines.push(format!(
                    "{var}.Borders({xl_index}).Weight = {}",
                    w.to_typelib_i32()
                ));
            }
            if let Some(color_opt) = ep.color_rgb {
                match color_opt {
                    Some(rgb) => lines.push(format!(
                        "{var}.Borders({xl_index}).Color = {}",
                        rgb_to_bgr_hex(rgb)
                    )),
                    None => lines.push(format!("{var}.Borders({xl_index}).Color = None")),
                }
            }
        }
        None => {}
    }
}

fn emit_style_patch_lines(lines: &mut Vec<String>, target_expr: &str, patch: &StylePatch) {
    let var = "rng";
    lines.push(format!("{var} = {target_expr}"));
    match &patch.font {
        Some(None) => {
            lines.push(format!("{var}.Font.Name = \"Calibri\""));
            lines.push(format!("{var}.Font.Size = 11.0"));
            lines.push(format!("{var}.Font.Bold = False"));
            lines.push(format!("{var}.Font.Italic = False"));
            lines.push(format!(
                "{var}.Font.Underline = {}",
                UnderlineStyle::None.to_typelib_i32()
            ));
            lines.push(format!("{var}.Font.Strikethrough = False"));
            lines.push(format!("{var}.Font.Color = None"));
        }
        Some(Some(fp)) => {
            if let Some(name) = &fp.name {
                lines.push(format!("{var}.Font.Name = {}", py_str(name.trim())));
            }
            if let Some(size) = fp.size {
                lines.push(format!("{var}.Font.Size = {size:?}"));
            }
            if let Some(bold) = fp.bold {
                lines.push(format!("{var}.Font.Bold = {}", py_bool(bold)));
            }
            if let Some(italic) = fp.italic {
                lines.push(format!("{var}.Font.Italic = {}", py_bool(italic)));
            }
            if let Some(ul) = fp.underline {
                lines.push(format!("{var}.Font.Underline = {}", ul.to_typelib_i32()));
            }
            if let Some(strike) = fp.strikethrough {
                lines.push(format!("{var}.Font.Strikethrough = {}", py_bool(strike)));
            }
            if let Some(color_opt) = fp.color_rgb {
                match color_opt {
                    Some(rgb) => {
                        lines.push(format!("{var}.Font.Color = {}", rgb_to_bgr_hex(rgb)));
                    }
                    None => {
                        lines.push(format!("{var}.Font.Color = None"));
                    }
                }
            }
        }
        None => {}
    }

    match &patch.fill {
        Some(None) => {
            lines.push(format!(
                "{var}.Interior.Pattern = {}",
                FillPattern::None.to_typelib_i32()
            ));
        }
        Some(Some(fl)) => {
            if let Some(pat) = fl.pattern {
                lines.push(format!("{var}.Interior.Pattern = {}", pat.to_typelib_i32()));
            }
            if let Some(fg_opt) = fl.fg_rgb {
                match fg_opt {
                    Some(rgb) => {
                        lines.push(format!("{var}.Interior.Color = {}", rgb_to_bgr_hex(rgb)));
                    }
                    None => {
                        lines.push(format!("{var}.Interior.Color = None"));
                    }
                }
            }
        }
        None => {}
    }

    match &patch.borders {
        Some(None) => {
            for idx in [5, 6, 7, 8, 9, 10] {
                lines.push(format!(
                    "{var}.Borders({idx}).LineStyle = {}",
                    BorderLineStyle::None.to_typelib_i32()
                ));
            }
        }
        Some(Some(bp)) => {
            emit_border_edge_lines(lines, var, 7, &bp.left);
            emit_border_edge_lines(lines, var, 8, &bp.top);
            emit_border_edge_lines(lines, var, 9, &bp.bottom);
            emit_border_edge_lines(lines, var, 10, &bp.right);
            emit_border_edge_lines(lines, var, 5, &bp.diagonal_down);
            emit_border_edge_lines(lines, var, 6, &bp.diagonal_up);
        }
        None => {}
    }

    match &patch.alignment {
        Some(None) => {
            lines.push(format!(
                "{var}.HorizontalAlignment = {}",
                HorizontalAlign::General.to_typelib_i32()
            ));
            lines.push(format!(
                "{var}.VerticalAlignment = {}",
                VerticalAlign::Bottom.to_typelib_i32()
            ));
            lines.push(format!("{var}.WrapText = False"));
            lines.push(format!("{var}.ShrinkToFit = False"));
            lines.push(format!("{var}.IndentLevel = 0"));
            lines.push(format!("{var}.Orientation = 0"));
        }
        Some(Some(ap)) => {
            if let Some(h) = ap.horizontal {
                lines.push(format!(
                    "{var}.HorizontalAlignment = {}",
                    h.to_typelib_i32()
                ));
            }
            if let Some(v) = ap.vertical {
                lines.push(format!("{var}.VerticalAlignment = {}", v.to_typelib_i32()));
            }
            if let Some(w) = ap.wrap_text {
                lines.push(format!("{var}.WrapText = {}", py_bool(w)));
            }
            if let Some(s) = ap.shrink_to_fit {
                lines.push(format!("{var}.ShrinkToFit = {}", py_bool(s)));
            }
            if let Some(i) = ap.indent {
                lines.push(format!("{var}.IndentLevel = {i}"));
            }
            if let Some(rot) = ap.text_rotation {
                let com_rot = if rot == 255 { -4166 } else { rot as i32 };
                lines.push(format!("{var}.Orientation = {com_rot}"));
            }
        }
        None => {}
    }

    match &patch.num_format {
        Some(None) => {
            lines.push(format!("{var}.NumberFormat = \"General\""));
        }
        Some(Some(fmt)) => {
            let eff = if fmt.is_empty() {
                "General"
            } else {
                fmt.as_str()
            };
            lines.push(format!("{var}.NumberFormat = {}", py_str(eff)));
        }
        None => {}
    }

    match &patch.protection {
        Some(None) => {
            lines.push(format!("{var}.Locked = True"));
            lines.push(format!("{var}.FormulaHidden = False"));
        }
        Some(Some(pp)) => {
            if let Some(locked) = pp.locked {
                lines.push(format!("{var}.Locked = {}", py_bool(locked)));
            }
            if let Some(hidden) = pp.hidden {
                lines.push(format!("{var}.FormulaHidden = {}", py_bool(hidden)));
            }
        }
        None => {}
    }

    // Keep unused import check clean when BorderWeight is imported
    let _ = BorderWeight::Thin;
}

/// Renders recorded `MacroAction` items into a standalone runnable `hms_excel.automation` Python script.
pub fn render_actions_to_python(actions: &[MacroAction]) -> String {
    let mut lines = vec![
        "# Recorded by HMS-ECELL Macro Recorder".to_string(),
        "wb = app.ActiveWorkbook".to_string(),
    ];
    let mut current_ws: Option<String> = None;

    for act in actions {
        match &act.kind {
            MacroActionKind::SetRange { sheet, edits } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                let mut map: BTreeMap<(u32, u16), &str> = BTreeMap::new();
                for (c, raw) in edits {
                    map.insert((c.row, c.col), raw.as_str());
                }
                if map.is_empty() {
                    continue;
                }
                if map.len() == 1 {
                    let ((r, c), raw) = map.into_iter().next().expect("len == 1");
                    let a1 = CellCoord { row: r, col: c }.to_a1();
                    if raw.is_empty() {
                        lines.push(format!("ws.Range({}).ClearContents()", py_str(&a1)));
                    } else if raw.starts_with('=') {
                        lines.push(format!(
                            "ws.Range({}).Formula = {}",
                            py_str(&a1),
                            py_str(raw)
                        ));
                    } else {
                        lines.push(format!(
                            "ws.Range({}).Value = {}",
                            py_str(&a1),
                            py_scalar_from_raw(raw)
                        ));
                    }
                    continue;
                }
                let r0 = map.keys().map(|k| k.0).min().unwrap_or(0);
                let r1 = map.keys().map(|k| k.0).max().unwrap_or(0);
                let c0 = map.keys().map(|k| k.1).min().unwrap_or(0);
                let c1 = map.keys().map(|k| k.1).max().unwrap_or(0);
                let area = (r1 - r0 + 1) as u64 * (c1 - c0 + 1) as u64;
                if map.len() as u64 == area && area <= 10_000 {
                    let tl = CellCoord { row: r0, col: c0 };
                    let br = CellCoord { row: r1, col: c1 };
                    let a1 = format_range_a1(tl, br);
                    let mut row_tuples = Vec::with_capacity((r1 - r0 + 1) as usize);
                    for r in r0..=r1 {
                        let mut cols = Vec::with_capacity((c1 - c0 + 1) as usize);
                        for c in c0..=c1 {
                            let raw = map.get(&(r, c)).copied().unwrap_or("");
                            cols.push(py_scalar_from_raw(raw));
                        }
                        if cols.len() == 1 {
                            row_tuples.push(format!("({},)", cols[0]));
                        } else {
                            row_tuples.push(format!("({})", cols.join(", ")));
                        }
                    }
                    let tuple_lit = if row_tuples.len() == 1 {
                        format!("({},)", row_tuples[0])
                    } else {
                        format!("({})", row_tuples.join(", "))
                    };
                    lines.push(format!("ws.Range({}).Value = {}", py_str(&a1), tuple_lit));
                } else {
                    for ((r, c), raw) in map {
                        let a1 = CellCoord { row: r, col: c }.to_a1();
                        if raw.is_empty() {
                            lines.push(format!("ws.Range({}).ClearContents()", py_str(&a1)));
                        } else if raw.starts_with('=') {
                            lines.push(format!(
                                "ws.Range({}).Formula = {}",
                                py_str(&a1),
                                py_str(raw)
                            ));
                        } else {
                            lines.push(format!(
                                "ws.Range({}).Value = {}",
                                py_str(&a1),
                                py_scalar_from_raw(raw)
                            ));
                        }
                    }
                }
            }
            MacroActionKind::SetStyle {
                sheet,
                tl,
                br,
                patch,
            } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                let target_expr = if tl.row == 0
                    && tl.col == 0
                    && br.row == MAX_ROWS - 1
                    && br.col == MAX_COLS - 1
                {
                    "ws.Cells".to_string()
                } else if tl.row == 0 && br.row == MAX_ROWS - 1 {
                    if tl.col == br.col {
                        format!("ws.Columns({})", tl.col + 1)
                    } else {
                        format!(
                            "ws.Columns({})",
                            py_str(&format!(
                                "{}:{}",
                                col_to_letters(tl.col),
                                col_to_letters(br.col)
                            ))
                        )
                    }
                } else if tl.col == 0 && br.col == MAX_COLS - 1 {
                    if tl.row == br.row {
                        format!("ws.Rows({})", tl.row + 1)
                    } else {
                        format!(
                            "ws.Rows({})",
                            py_str(&format!("{}:{}", tl.row + 1, br.row + 1))
                        )
                    }
                } else {
                    format!("ws.Range({})", py_str(&format_range_a1(*tl, *br)))
                };
                emit_style_patch_lines(&mut lines, &target_expr, patch);
            }
            MacroActionKind::MergeRange {
                sheet,
                tl,
                br,
                unmerge,
            } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                let a1 = format_range_a1(*tl, *br);
                if *unmerge {
                    lines.push(format!("ws.Range({}).UnMerge()", py_str(&a1)));
                } else {
                    lines.push(format!("ws.Range({}).Merge()", py_str(&a1)));
                }
            }
            MacroActionKind::ResizeAxis {
                sheet,
                is_col,
                index,
                size,
            } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                let idx_1 = index + 1;
                if *is_col {
                    match size {
                        Some(w) => lines.push(format!("ws.Columns({idx_1}).ColumnWidth = {w:?}")),
                        None => lines.push(format!("ws.Columns({idx_1}).ColumnWidth = None")),
                    }
                } else {
                    match size {
                        Some(h) => lines.push(format!("ws.Rows({idx_1}).RowHeight = {h:?}")),
                        None => lines.push(format!("ws.Rows({idx_1}).RowHeight = None")),
                    }
                }
            }
            MacroActionKind::ResizeAxisRange {
                sheet,
                is_col,
                start,
                end,
                size,
            } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                let val_str = size.map_or_else(|| "None".to_string(), |s| format!("{s:?}"));
                if *is_col {
                    let tgt = if *start == 0 && *end >= MAX_COLS as u32 - 1 {
                        "ws.Cells".to_string()
                    } else if start == end {
                        format!("ws.Columns({})", start + 1)
                    } else {
                        let a1 = format!(
                            "{}:{}",
                            col_to_letters(*start as u16),
                            col_to_letters(*end as u16)
                        );
                        format!("ws.Columns({})", py_str(&a1))
                    };
                    lines.push(format!("{tgt}.ColumnWidth = {val_str}"));
                } else {
                    let tgt = if *start == 0 && *end >= MAX_ROWS - 1 {
                        "ws.Cells".to_string()
                    } else if start == end {
                        format!("ws.Rows({})", start + 1)
                    } else {
                        let a1 = format!("{}:{}", start + 1, end + 1);
                        format!("ws.Rows({})", py_str(&a1))
                    };
                    lines.push(format!("{tgt}.RowHeight = {val_str}"));
                }
            }
            MacroActionKind::SetAxisHidden {
                sheet,
                is_col,
                index,
                hidden,
            } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                let idx_1 = index + 1;
                if *is_col {
                    lines.push(format!("ws.Columns({idx_1}).Hidden = {}", py_bool(*hidden)));
                } else {
                    lines.push(format!("ws.Rows({idx_1}).Hidden = {}", py_bool(*hidden)));
                }
            }
            MacroActionKind::SetAxisHiddenRange {
                sheet,
                is_col,
                start,
                end,
                hidden,
            } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                let flag = py_bool(*hidden);
                if *is_col {
                    let tgt = if *start == 0 && *end >= MAX_COLS as u32 - 1 {
                        "ws.Columns".to_string()
                    } else if start == end {
                        format!("ws.Columns({})", start + 1)
                    } else {
                        let a1 = format!(
                            "{}:{}",
                            col_to_letters(*start as u16),
                            col_to_letters(*end as u16)
                        );
                        format!("ws.Columns({})", py_str(&a1))
                    };
                    lines.push(format!("{tgt}.Hidden = {flag}"));
                } else {
                    let tgt = if *start == 0 && *end >= MAX_ROWS - 1 {
                        "ws.Rows".to_string()
                    } else if start == end {
                        format!("ws.Rows({})", start + 1)
                    } else {
                        let a1 = format!("{}:{}", start + 1, end + 1);
                        format!("ws.Rows({})", py_str(&a1))
                    };
                    lines.push(format!("{tgt}.Hidden = {flag}"));
                }
            }
            MacroActionKind::AddSheet { name } => {
                lines.push("ws = wb.Worksheets.Add()".to_string());
                lines.push(format!("ws.Name = {}", py_str(name)));
                current_ws = Some(name.clone());
            }
            MacroActionKind::RenameSheet { old_name, new_name } => {
                lines.push(format!(
                    "wb.Worksheets({}).Name = {}",
                    py_str(old_name),
                    py_str(new_name)
                ));
                if current_ws
                    .as_deref()
                    .is_some_and(|s| s.eq_ignore_ascii_case(old_name))
                {
                    current_ws = Some(new_name.clone());
                }
            }
            MacroActionKind::DeleteSheet { name } => {
                lines.push(format!("wb.Worksheets({}).Delete()", py_str(name)));
                if current_ws
                    .as_deref()
                    .is_some_and(|s| s.eq_ignore_ascii_case(name))
                {
                    current_ws = None;
                }
            }
            MacroActionKind::SetTabColor { sheet, color_rgb } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                match color_rgb {
                    Some(rgb) => lines.push(format!("ws.Tab.Color = {}", rgb_to_bgr_hex(*rgb))),
                    None => lines.push("ws.Tab.Color = None".to_string()),
                }
            }
            MacroActionKind::SetSheetVisibility { sheet, visibility } => {
                let vis_code = match visibility.as_str() {
                    "hidden" => 0,
                    "veryHidden" | "very_hidden" => 2,
                    _ => -1,
                };
                lines.push(format!(
                    "wb.Worksheets({}).Visible = {vis_code}",
                    py_str(sheet)
                ));
            }
            MacroActionKind::MoveSheet {
                sheet,
                old_index,
                new_index,
            } => {
                let idx_1 = new_index + 1;
                if new_index > old_index {
                    lines.push(format!(
                        "wb.Worksheets({}).Move(After=wb.Worksheets({idx_1}))",
                        py_str(sheet)
                    ));
                } else {
                    lines.push(format!(
                        "wb.Worksheets({}).Move(Before=wb.Worksheets({idx_1}))",
                        py_str(sheet)
                    ));
                }
            }
            MacroActionKind::SetDefinedName {
                name,
                scope,
                formula_or_ref,
                comment,
                hidden,
            } => {
                let target = if let Some(sh) = scope {
                    ensure_sheet_var(&mut lines, &mut current_ws, sh);
                    "ws.Names"
                } else {
                    "wb.Names"
                };
                lines.push(format!(
                    "{target}.Add(Name={}, RefersTo={}, Visible={}, Comment={})",
                    py_str(name),
                    py_str(formula_or_ref),
                    py_bool(!hidden),
                    py_str(comment),
                ));
            }
            MacroActionKind::DeleteDefinedName { name, scope } => {
                if let Some(sh) = scope {
                    ensure_sheet_var(&mut lines, &mut current_ws, sh);
                    lines.push(format!("ws.Names({}).Delete()", py_str(name)));
                } else {
                    lines.push(format!("wb.Names({}).Delete()", py_str(name)));
                }
            }
            MacroActionKind::FreezePanes { sheet, rows, cols } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                lines.push("ws.Activate()".to_string());
                lines.push(format!("app.ActiveWindow.SplitRow = {rows}"));
                lines.push(format!("app.ActiveWindow.SplitColumn = {cols}"));
                lines.push(format!(
                    "app.ActiveWindow.FreezePanes = {}",
                    py_bool(*rows > 0 || *cols > 0)
                ));
            }
            MacroActionKind::CreateTable {
                sheet,
                name,
                tl,
                br,
                has_headers,
                style_name,
            } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                let a1 = format_range_a1(*tl, *br);
                let hdr_code = if *has_headers { 1 } else { 2 };
                lines.push(format!(
                    "ws.ListObjects.Add(1, ws.Range({}), None, {hdr_code}, Name={}, TableStyleName={})",
                    py_str(&a1),
                    py_str(name),
                    py_str(style_name),
                ));
            }
            MacroActionKind::DeleteTable { sheet, name } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                lines.push(format!("ws.ListObjects({}).Unlist()", py_str(name)));
            }
            MacroActionKind::UpdateTable {
                sheet,
                name,
                new_name,
                style_name,
                show_totals,
                show_headers,
                show_first_column,
                show_last_column,
                show_row_stripes,
                show_column_stripes,
            } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                lines.push(format!("lo = ws.ListObjects({})", py_str(name)));
                if let Some(st) = style_name {
                    lines.push(format!("lo.TableStyle = {}", py_str(st)));
                }
                if let Some(v) = show_headers {
                    lines.push(format!("lo.ShowHeaders = {}", py_bool(*v)));
                }
                if let Some(v) = show_totals {
                    lines.push(format!("lo.ShowTotals = {}", py_bool(*v)));
                }
                if let Some(v) = show_first_column {
                    lines.push(format!("lo.ShowTableStyleFirstColumn = {}", py_bool(*v)));
                }
                if let Some(v) = show_last_column {
                    lines.push(format!("lo.ShowTableStyleLastColumn = {}", py_bool(*v)));
                }
                if let Some(v) = show_row_stripes {
                    lines.push(format!("lo.ShowTableStyleRowStripes = {}", py_bool(*v)));
                }
                if let Some(v) = show_column_stripes {
                    lines.push(format!("lo.ShowTableStyleColumnStripes = {}", py_bool(*v)));
                }
                if let Some(nn) = new_name {
                    lines.push(format!("lo.Name = {}", py_str(nn)));
                }
            }
            MacroActionKind::ResizeTable {
                sheet,
                name,
                tl,
                br,
            } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                let a1 = format_range_a1(*tl, *br);
                lines.push(format!(
                    "ws.ListObjects({}).Resize(ws.Range({}))",
                    py_str(name),
                    py_str(&a1)
                ));
            }
            MacroActionKind::SetTableColumnTotal {
                sheet,
                table_name,
                column,
                calc,
                custom_formula,
            } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                let calc_code =
                    TotalsCalculation::parse_str(calc).map_or(0, |c| c.to_typelib_i32());
                lines.push(format!(
                    "ws.ListObjects({}).ListColumns({}).TotalsCalculation = {calc_code}",
                    py_str(table_name),
                    py_str(column),
                ));
                if let Some(cf) = custom_formula {
                    lines.push(format!(
                        "ws.ListObjects({}).ListColumns({}).Total.Formula = {}",
                        py_str(table_name),
                        py_str(column),
                        py_str(cf),
                    ));
                }
            }
            MacroActionKind::SortRange {
                sheet,
                tl,
                br,
                has_header,
                case_sensitive,
                keys,
            } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                let a1 = format_range_a1(*tl, *br);
                let mut args = Vec::new();
                for (idx, (col_off, ord)) in keys.iter().take(3).enumerate() {
                    let k_num = idx + 1;
                    let key_a1 = CellCoord {
                        row: tl.row,
                        col: tl.col.saturating_add(*col_off),
                    }
                    .to_a1();
                    args.push(format!("Key{k_num}=ws.Range({})", py_str(&key_a1)));
                    args.push(format!("Order{k_num}={ord}"));
                }
                args.push(format!("Header={}", if *has_header { 1 } else { 2 }));
                args.push(format!("MatchCase={}", py_bool(*case_sensitive)));
                lines.push(format!(
                    "ws.Range({}).Sort({})",
                    py_str(&a1),
                    args.join(", ")
                ));
            }
            MacroActionKind::ToggleAutoFilter {
                sheet,
                range,
                enable,
                table_name,
            } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                if let Some(tname) = table_name {
                    let flag = enable.unwrap_or(true);
                    lines.push(format!(
                        "ws.ListObjects({}).ShowAutoFilter = {}",
                        py_str(tname),
                        py_bool(flag)
                    ));
                } else if *enable == Some(false) {
                    lines.push("ws.AutoFilterMode = False".to_string());
                } else if let Some((tl, br)) = range {
                    let a1 = format_range_a1(*tl, *br);
                    lines.push(format!("ws.Range({}).AutoFilter()", py_str(&a1)));
                } else {
                    lines.push("ws.AutoFilterMode = False".to_string());
                }
            }
            MacroActionKind::ApplyColumnFilter {
                sheet,
                table_name,
                range,
                col_id,
                rule_json,
            } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                let target_expr = match (table_name, range) {
                    (Some(tname), _) => format!("ws.ListObjects({}).Range", py_str(tname)),
                    (None, Some((tl, br))) => {
                        format!("ws.Range({})", py_str(&format_range_a1(*tl, *br)))
                    }
                    (None, None) => "ws.UsedRange".to_string(),
                };
                let args = build_autofilter_com_args(*col_id, rule_json.as_deref());
                lines.push(format!("{target_expr}.AutoFilter({args})"));
            }
            MacroActionKind::ClearAutoFilter { sheet, table_name } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                if let Some(tname) = table_name {
                    lines.push(format!(
                        "ws.ListObjects({}).AutoFilter.ShowAllData()",
                        py_str(tname)
                    ));
                } else {
                    lines.push("ws.ShowAllData()".to_string());
                }
            }
            MacroActionKind::ReapplyAutoFilter { sheet, table_name } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                if let Some(tname) = table_name {
                    lines.push(format!(
                        "ws.ListObjects({}).AutoFilter.ApplyFilter()",
                        py_str(tname)
                    ));
                } else {
                    lines.push("ws.AutoFilter.ApplyFilter()".to_string());
                }
            }
            MacroActionKind::AddCfRule {
                sheet,
                sqref,
                cf_type,
                operator,
                formula1,
                formula2,
                extra_json,
                ..
            } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                let a1 = format_sqref_a1(sqref);
                emit_cf_rule_lines(
                    &mut lines,
                    &a1,
                    *cf_type,
                    *operator,
                    formula1.as_deref(),
                    formula2.as_deref(),
                    extra_json.as_deref(),
                );
            }
            MacroActionKind::UpdateCfRule {
                sheet,
                rule_id,
                rule_index_1,
                sqref,
                prev_rule_json,
                next_rule_json,
                prev_dxf_json,
                next_dxf_json,
            } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                let a1 = format_sqref_a1(sqref);
                emit_update_cf_rule_lines(
                    &mut lines,
                    *rule_id,
                    *rule_index_1,
                    &a1,
                    prev_rule_json.as_deref(),
                    next_rule_json.as_deref(),
                    prev_dxf_json.as_deref(),
                    next_dxf_json.as_deref(),
                );
            }
            MacroActionKind::DeleteCfRule { sheet, rule_id } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                lines.push(format!("# Delete conditional format rule id={rule_id}"));
            }
            MacroActionKind::ReorderCfRules { sheet, ordered_ids } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                lines.push(format!(
                    "# Reorder conditional format rules: {ordered_ids:?}"
                ));
            }
            MacroActionKind::ClearCfRules { sheet, range } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                if let Some((tl, br)) = range {
                    let a1 = format_range_a1(*tl, *br);
                    lines.push(format!(
                        "ws.Range({}).FormatConditions.Delete()",
                        py_str(&a1)
                    ));
                } else {
                    lines.push("ws.Cells.FormatConditions.Delete()".to_string());
                }
            }
            MacroActionKind::SetValidation {
                sheet,
                sqref,
                summary,
            } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                let a1 = format_sqref_a1(sqref);
                lines.push(format!("# Data Validation on {a1}: {summary}"));
            }
            MacroActionKind::DeleteValidation { sheet, range } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                match range {
                    Some((tl, br)) => {
                        let a1 = format_range_a1(*tl, *br);
                        lines.push(format!("ws.Range({}).Validation.Delete()", py_str(&a1)));
                    }
                    None => {
                        lines.push("ws.Cells.Validation.Delete()".to_string());
                    }
                }
            }
            MacroActionKind::RemoveDuplicates {
                sheet,
                tl,
                br,
                col_offsets,
                has_header,
            } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                let a1 = format_range_a1(*tl, *br);
                let cols_1: Vec<String> = col_offsets.iter().map(|c| (c + 1).to_string()).collect();
                lines.push(format!(
                    "ws.Range({}).RemoveDuplicates(Columns=[{}], Header={})",
                    py_str(&a1),
                    cols_1.join(", "),
                    if *has_header { 1 } else { 2 },
                ));
            }
            MacroActionKind::OutlineOp {
                sheet,
                action,
                is_col,
                start,
                end,
                value,
            } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                lines.push(format!(
                    "# Outline {action} (is_col={is_col}, start={start}, end={end}, value={value})"
                ));
            }
            MacroActionKind::ShiftRowsBelow {
                sheet,
                start_row,
                delta,
            } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                lines.push(format!("# Shift rows >= {} by {delta}", start_row + 1));
            }
            MacroActionKind::ShiftCells {
                sheet,
                range,
                insert,
                down,
            } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                lines.push(format!(
                    "# {} cells {range}, shift {}",
                    if *insert { "Insert" } else { "Delete" },
                    match (insert, down) {
                        (true, true) => "down",
                        (true, false) => "right",
                        (false, true) => "up",
                        (false, false) => "left",
                    }
                ));
            }
            MacroActionKind::ShiftColsRight {
                sheet,
                start_col,
                delta,
            } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                lines.push(format!("# Shift cols >= {} by {delta}", start_col + 1));
            }
            MacroActionKind::AddDrawing {
                sheet,
                name,
                kind,
                preset,
                text,
                x_px,
                y_px,
                w_px,
                h_px,
            } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                lines.push(format!(
                    "shp = ws.Shapes.AddShape({}, {x_px:?}, {y_px:?}, {w_px:?}, {h_px:?}, Name={}, Text={})",
                    py_str(preset),
                    py_str(name),
                    py_str(text),
                ));
                if kind == "picture" {
                    lines.push("# Picture shape added".to_string());
                }
            }
            MacroActionKind::UpdateDrawing { sheet, drawing_id } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                lines.push(format!("# Update drawing id={drawing_id}"));
            }
            MacroActionKind::DeleteDrawing { sheet, drawing_id } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                lines.push(format!("# Delete drawing id={drawing_id}"));
            }
            MacroActionKind::ReorderDrawing {
                sheet,
                drawing_id,
                op,
            } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                lines.push(format!("# Reorder drawing id={drawing_id}: {op}"));
            }
            MacroActionKind::SetComment {
                sheet,
                coord,
                text,
                author: _,
            } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                let a1 = coord.to_a1();
                match text {
                    Some(t) => {
                        lines.push(format!(
                            "ws.Range({}).AddComment({})",
                            py_str(&a1),
                            py_str(t)
                        ));
                    }
                    None => {
                        lines.push(format!("ws.Range({}).ClearComments()", py_str(&a1)));
                    }
                }
            }
            MacroActionKind::SetHyperlink {
                sheet,
                coord,
                target,
                location,
                display,
                tooltip,
            } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                let a1 = coord.to_a1();
                let addr = target.as_deref().unwrap_or("");
                let sub = location.as_deref().unwrap_or("");
                if addr.is_empty() && sub.is_empty() {
                    lines.push(format!("ws.Range({}).Hyperlinks.Delete()", py_str(&a1)));
                } else {
                    lines.push(format!(
                        "# Hyperlink at {}: target={}, location={}, display={:?}, tooltip={:?}",
                        a1, addr, sub, display, tooltip
                    ));
                }
            }
            MacroActionKind::CreateChart {
                sheet,
                drawing_name,
                chart_type,
                title,
                source_range,
                x_px,
                y_px,
                w_px,
                h_px,
            } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                lines.push(format!(
                    "co = ws.ChartObjects.Add({x_px:?}, {y_px:?}, {w_px:?}, {h_px:?})"
                ));
                if !drawing_name.is_empty() {
                    lines.push(format!("co.Name = {}", py_str(drawing_name)));
                }
                lines.push(format!("co.Chart.ChartType = {chart_type}"));
                if let Some(src) = source_range {
                    let full_src = if src.starts_with('=') {
                        src.clone()
                    } else {
                        format!("={src}")
                    };
                    lines.push(format!("co.Chart.SetSourceData({})", py_str(&full_src)));
                }
                if let Some(t) = title {
                    lines.push("co.Chart.HasTitle = True".to_string());
                    lines.push(format!("co.Chart.ChartTitle = {}", py_str(t)));
                }
            }
            MacroActionKind::UpdateChart {
                sheet,
                chart_id,
                drawing_name,
                new_drawing_name,
                chart_type,
                title,
                source_range,
            } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                let chart_key = if drawing_name.is_empty() {
                    format!("Chart {chart_id}")
                } else {
                    drawing_name.clone()
                };
                let target_co = format!("ws.ChartObjects({})", py_str(&chart_key));
                if let Some(ct) = chart_type {
                    lines.push(format!("{target_co}.Chart.ChartType = {ct}"));
                }
                if let Some(t) = title {
                    lines.push(format!("{target_co}.Chart.ChartTitle = {}", py_str(t)));
                }
                if let Some(src) = source_range {
                    let full_src = if src.starts_with('=') {
                        src.clone()
                    } else {
                        format!("={src}")
                    };
                    lines.push(format!(
                        "{target_co}.Chart.SetSourceData({})",
                        py_str(&full_src)
                    ));
                }
                if let Some(nn) = new_drawing_name {
                    lines.push(format!("{target_co}.Name = {}", py_str(nn)));
                }
            }
            MacroActionKind::DeleteChart {
                sheet,
                chart_id,
                drawing_name,
            } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                let chart_key = if drawing_name.is_empty() {
                    format!("Chart {chart_id}")
                } else {
                    drawing_name.clone()
                };
                lines.push(format!("ws.ChartObjects({}).Delete()", py_str(&chart_key)));
            }
            MacroActionKind::UpdatePageSetup { sheet, spec } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                lines.push("ps = ws.PageSetup".to_string());
                lines.push(format!(
                    "ps.Orientation = {}",
                    spec.orientation.to_typelib_i32()
                ));
                lines.push(format!(
                    "ps.PaperSize = {}",
                    spec.paper_size.to_typelib_i32()
                ));
                if spec.fit_to_page {
                    lines.push("ps.Zoom = False".to_string());
                    lines.push(format!("ps.FitToPagesWide = {}", spec.fit_to_width));
                    lines.push(format!("ps.FitToPagesTall = {}", spec.fit_to_height));
                } else {
                    lines.push(format!("ps.Zoom = {}", spec.scale));
                }
                lines.push(format!("ps.LeftMargin = {:?}", spec.margins.left * 72.0));
                lines.push(format!("ps.RightMargin = {:?}", spec.margins.right * 72.0));
                lines.push(format!("ps.TopMargin = {:?}", spec.margins.top * 72.0));
                lines.push(format!(
                    "ps.BottomMargin = {:?}",
                    spec.margins.bottom * 72.0
                ));
                lines.push(format!(
                    "ps.HeaderMargin = {:?}",
                    spec.margins.header * 72.0
                ));
                lines.push(format!(
                    "ps.FooterMargin = {:?}",
                    spec.margins.footer * 72.0
                ));
                lines.push(format!(
                    "ps.PrintGridlines = {}",
                    py_bool(spec.options.gridlines)
                ));
                lines.push(format!(
                    "ps.PrintHeadings = {}",
                    py_bool(spec.options.headings)
                ));
                lines.push(format!(
                    "ps.CenterHorizontally = {}",
                    py_bool(spec.options.horizontal_centered)
                ));
                lines.push(format!(
                    "ps.CenterVertically = {}",
                    py_bool(spec.options.vertical_centered)
                ));
                if !spec.header_footer.odd_header.is_empty() {
                    let (l, c, r) = parse_header_footer_sections(&spec.header_footer.odd_header);
                    if !l.is_empty() {
                        lines.push(format!("ps.LeftHeader = {}", py_str(&l)));
                    }
                    if !c.is_empty() {
                        lines.push(format!("ps.CenterHeader = {}", py_str(&c)));
                    }
                    if !r.is_empty() {
                        lines.push(format!("ps.RightHeader = {}", py_str(&r)));
                    }
                }
                if !spec.header_footer.odd_footer.is_empty() {
                    let (l, c, r) = parse_header_footer_sections(&spec.header_footer.odd_footer);
                    if !l.is_empty() {
                        lines.push(format!("ps.LeftFooter = {}", py_str(&l)));
                    }
                    if !c.is_empty() {
                        lines.push(format!("ps.CenterFooter = {}", py_str(&c)));
                    }
                    if !r.is_empty() {
                        lines.push(format!("ps.RightFooter = {}", py_str(&r)));
                    }
                }
            }
            MacroActionKind::TogglePageBreak {
                sheet,
                is_col,
                index,
                enabled,
            } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                let axis = if *is_col { "col" } else { "row" };
                lines.push(format!(
                    "# PageBreak axis={axis} index={} enabled={}",
                    index + 1,
                    py_bool(*enabled)
                ));
            }
            MacroActionKind::ResetPageBreaks { sheet } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                lines.push("ws.ResetAllPageBreaks()".to_string());
            }
            MacroActionKind::SetWindowView {
                sheet,
                view_mode,
                show_gridlines,
                show_headings,
                right_to_left,
            } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                if let Some(vm) = view_mode {
                    lines.push(format!("# Window view mode = {vm}"));
                }
                if let Some(g) = show_gridlines {
                    lines.push(format!(
                        "app.ActiveWindow.DisplayGridlines = {}",
                        py_bool(*g)
                    ));
                }
                if let Some(h) = show_headings {
                    lines.push(format!(
                        "app.ActiveWindow.DisplayHeadings = {}",
                        py_bool(*h)
                    ));
                }
                if let Some(rtl) = right_to_left {
                    lines.push(format!(
                        "app.ActiveWindow.DisplayRightToLeft = {}",
                        py_bool(*rtl)
                    ));
                }
            }
            MacroActionKind::SplitPanes { sheet, rows, cols } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                lines.push(format!("app.ActiveWindow.SplitRow = {rows}"));
                lines.push(format!("app.ActiveWindow.SplitColumn = {cols}"));
            }
            MacroActionKind::SaveCustomView {
                name,
                print_settings,
                hidden_rows_cols,
            } => {
                lines.push(format!(
                    "wb.CustomViews.Add(ViewName={}, PrintSettings={}, RowColSettings={})",
                    py_str(name),
                    py_bool(*print_settings),
                    py_bool(*hidden_rows_cols)
                ));
            }
            MacroActionKind::ShowCustomView { name } => {
                lines.push(format!("wb.CustomViews({}).Show()", py_str(name)));
            }
            MacroActionKind::DeleteCustomView { name } => {
                lines.push(format!("wb.CustomViews({}).Delete()", py_str(name)));
            }
            MacroActionKind::SetPrintArea { sheet, areas } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                match areas {
                    Some(list) if !list.is_empty() => {
                        let pa = list
                            .iter()
                            .map(|&(tl, br)| {
                                if tl == br {
                                    format!("${}${}", col_to_letters(tl.col), tl.row + 1)
                                } else {
                                    format!(
                                        "${}${}:${}${}",
                                        col_to_letters(tl.col),
                                        tl.row + 1,
                                        col_to_letters(br.col),
                                        br.row + 1
                                    )
                                }
                            })
                            .collect::<Vec<_>>()
                            .join(",");
                        lines.push(format!("ws.PageSetup.PrintArea = {}", py_str(&pa)));
                    }
                    _ => {
                        lines.push("ws.PageSetup.PrintArea = \"\"".to_string());
                    }
                }
            }
            MacroActionKind::SetPrintTitles {
                sheet,
                row_range,
                col_range,
            } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                match row_range {
                    Some((r0, r1)) => {
                        let s = format!("${}:${}", r0 + 1, r1 + 1);
                        lines.push(format!("ws.PageSetup.PrintTitleRows = {}", py_str(&s)));
                    }
                    None => lines.push("ws.PageSetup.PrintTitleRows = \"\"".to_string()),
                }
                match col_range {
                    Some((c0, c1)) => {
                        let s = format!("${}:${}", col_to_letters(*c0), col_to_letters(*c1));
                        lines.push(format!("ws.PageSetup.PrintTitleColumns = {}", py_str(&s)));
                    }
                    None => lines.push("ws.PageSetup.PrintTitleColumns = \"\"".to_string()),
                }
            }
            MacroActionKind::ProtectSheet {
                sheet,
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
                protect_contents,
                objects,
                scenarios,
            } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                lines.push(format!(
                    "ws.Protect(DrawingObjects={}, Contents={}, Scenarios={}, AllowFormattingCells={}, AllowFormattingColumns={}, AllowFormattingRows={}, AllowInsertingColumns={}, AllowInsertingRows={}, AllowInsertingHyperlinks={}, AllowDeletingColumns={}, AllowDeletingRows={}, AllowSorting={}, AllowFiltering={}, AllowUsingPivotTables={})",
                    py_bool(*objects),
                    py_bool(*protect_contents),
                    py_bool(*scenarios),
                    py_bool(*allow_format_cells),
                    py_bool(*allow_format_columns),
                    py_bool(*allow_format_rows),
                    py_bool(*allow_insert_columns),
                    py_bool(*allow_insert_rows),
                    py_bool(*allow_insert_hyperlinks),
                    py_bool(*allow_delete_columns),
                    py_bool(*allow_delete_rows),
                    py_bool(*allow_sort),
                    py_bool(*allow_auto_filter),
                    py_bool(*allow_pivot_tables),
                ));
            }
            MacroActionKind::UnprotectSheet { sheet } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                lines.push("ws.Unprotect()".to_string());
            }
            MacroActionKind::SetProtectedRanges { sheet, count } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                lines.push(format!("# Set {count} AllowEditRange entries"));
            }
            MacroActionKind::ProtectWorkbook {
                lock_structure,
                lock_windows,
            } => {
                lines.push(format!(
                    "wb.Protect(Structure={}, Windows={})",
                    py_bool(*lock_structure),
                    py_bool(*lock_windows)
                ));
            }
            MacroActionKind::UnprotectWorkbook => {
                lines.push("wb.Unprotect()".to_string());
            }
            MacroActionKind::PivotOp { sheet, op, detail } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                lines.push(format!("# Pivot {op}: {detail}"));
            }
            MacroActionKind::SparklineOp { sheet, op, detail } => {
                ensure_sheet_var(&mut lines, &mut current_ws, sheet);
                lines.push(format!("# Sparkline {op}: {detail}"));
            }
        }
    }

    lines.push(String::new());
    lines.join("\n")
}

fn format_custom_crit(op: CustomFilterOp, val: &str) -> String {
    let prefix = match op {
        CustomFilterOp::Equals => "=",
        CustomFilterOp::NotEquals => "<>",
        CustomFilterOp::Greater => ">",
        CustomFilterOp::GreaterEqual => ">=",
        CustomFilterOp::Less => "<",
        CustomFilterOp::LessEqual => "<=",
    };
    format!("{prefix}{val}")
}

fn build_autofilter_com_args(col_id: u16, rule_json: Option<&str>) -> String {
    let field_1 = col_id + 1;
    let Some(rj) = rule_json else {
        return format!("Field={field_1}");
    };
    let Ok(rule) = serde_json::from_str::<FilterColumnRule>(rj) else {
        return format!("Field={field_1}");
    };
    match rule {
        FilterColumnRule::Values {
            mut values,
            include_blank,
            ..
        } => {
            if include_blank {
                values.push(String::new());
            }
            let list_lit = format!(
                "[{}]",
                values
                    .iter()
                    .map(|v| py_str(v))
                    .collect::<Vec<_>>()
                    .join(", ")
            );
            format!("Field={field_1}, Criteria1={list_lit}, Operator=7")
        }
        FilterColumnRule::Custom { criteria, and_mode } => {
            if criteria.len() >= 2 {
                let c1 = format_custom_crit(criteria[0].op, &criteria[0].val);
                let c2 = format_custom_crit(criteria[1].op, &criteria[1].val);
                let op = if and_mode { 1 } else { 2 };
                format!(
                    "Field={field_1}, Criteria1={}, Operator={op}, Criteria2={}",
                    py_str(&c1),
                    py_str(&c2)
                )
            } else if let Some(first) = criteria.first() {
                let c1 = format_custom_crit(first.op, &first.val);
                format!("Field={field_1}, Criteria1={}", py_str(&c1))
            } else {
                format!("Field={field_1}")
            }
        }
        FilterColumnRule::Top10 {
            top, percent, val, ..
        } => {
            let op = match (top, percent) {
                (true, false) => 3,
                (false, false) => 4,
                (true, true) => 5,
                (false, true) => 6,
            };
            format!("Field={field_1}, Criteria1={val:?}, Operator={op}")
        }
        FilterColumnRule::Dynamic { criteria, .. } => {
            format!(
                "Field={field_1}, Criteria1={}, Operator=11",
                criteria.to_typelib_i32()
            )
        }
        FilterColumnRule::Color {
            target_rgb,
            is_font,
        } => match (target_rgb, is_font) {
            (Some(rgb), false) => format!(
                "Field={field_1}, Criteria1={}, Operator=8",
                rgb_to_bgr_hex(rgb)
            ),
            (Some(rgb), true) => format!(
                "Field={field_1}, Criteria1={}, Operator=9",
                rgb_to_bgr_hex(rgb)
            ),
            (None, false) => format!("Field={field_1}, Operator=12"),
            (None, true) => format!("Field={field_1}, Operator=13"),
        },
    }
}

fn emit_cf_rule_lines(
    lines: &mut Vec<String>,
    a1: &str,
    cf_type: i32,
    operator: Option<i32>,
    formula1: Option<&str>,
    formula2: Option<&str>,
    extra_json: Option<&str>,
) {
    let extra: Option<serde_json::Value> =
        extra_json.and_then(|s| serde_json::from_str::<serde_json::Value>(s).ok());
    let range_expr = format!("ws.Range({}).FormatConditions", py_str(a1));
    match cf_type {
        3 => {
            let count = extra
                .as_ref()
                .and_then(|v| v.as_array())
                .map_or(2, |a| a.len().clamp(2, 3));
            lines.push(format!(
                "fc = {range_expr}.AddColorScale(ColorScaleType={count})"
            ));
            if let Some(arr) = extra.as_ref().and_then(|v| v.as_array()) {
                for (i, item) in arr.iter().take(3).enumerate() {
                    if let Some(rgb) = item.get(1).and_then(|x| x.as_u64()) {
                        lines.push(format!(
                            "fc.ColorScaleCriteria({}).FormatColor.Color = {}",
                            i + 1,
                            rgb_to_bgr_hex(rgb as u32)
                        ));
                    }
                }
            }
        }
        4 => {
            lines.push(format!("fc = {range_expr}.AddDatabar()"));
            if let Some(obj) = extra.as_ref() {
                if let Some(rgb) = obj.get("color_rgb").and_then(|x| x.as_u64()) {
                    lines.push(format!(
                        "fc.BarColor.Color = {}",
                        rgb_to_bgr_hex(rgb as u32)
                    ));
                }
                if let Some(sv) = obj.get("show_value").and_then(|x| x.as_bool()) {
                    lines.push(format!("fc.ShowValue = {}", py_bool(sv)));
                }
            }
        }
        6 => {
            lines.push(format!("fc = {range_expr}.AddIconSetCondition()"));
            if let Some(obj) = extra.as_ref() {
                if let Some(is_code) = obj.get("icon_set").and_then(|x| x.as_i64()) {
                    lines.push(format!("fc.IconSet = {is_code}"));
                }
                if let Some(rev) = obj.get("reverse").and_then(|x| x.as_bool()) {
                    lines.push(format!("fc.ReverseOrder = {}", py_bool(rev)));
                }
                if let Some(sv) = obj.get("show_value").and_then(|x| x.as_bool()) {
                    lines.push(format!("fc.ShowIconOnly = {}", py_bool(!sv)));
                }
            }
        }
        5 => {
            let mut args = vec!["Type=5".to_string()];
            if let Some(f1) = formula1 {
                args.push(format!("Formula1={}", py_str(f1)));
            }
            lines.push(format!("fc = {range_expr}.Add({})", args.join(", ")));
            if let Some(obj) = extra.as_ref() {
                if let Some(bot) = obj.get("bottom").and_then(|x| x.as_bool()) {
                    lines.push(format!("fc.TopBottom = {}", if bot { 1 } else { 0 }));
                }
                if let Some(pct) = obj.get("percent").and_then(|x| x.as_bool()) {
                    lines.push(format!("fc.Percent = {}", py_bool(pct)));
                }
            }
        }
        12 => {
            lines.push(format!("fc = {range_expr}.Add(Type=12)"));
            if let Some(obj) = extra.as_ref() {
                let above = obj.get("above").and_then(|x| x.as_bool()).unwrap_or(true);
                let eq = obj
                    .get("equal_average")
                    .and_then(|x| x.as_bool())
                    .unwrap_or(false);
                let code = match (above, eq) {
                    (true, false) => 0,
                    (false, false) => 1,
                    (true, true) => 2,
                    (false, true) => 3,
                };
                lines.push(format!("fc.AboveBelow = {code}"));
                if let Some(sd) = obj.get("std_dev").and_then(|x| x.as_u64()) {
                    lines.push(format!("fc.NumStdDev = {sd}"));
                }
            }
        }
        _ => {
            let mut args = vec![format!("Type={cf_type}")];
            if let Some(op) = operator {
                args.push(format!("Operator={op}"));
            }
            if let Some(f1) = formula1 {
                args.push(format!("Formula1={}", py_str(f1)));
            }
            if let Some(f2) = formula2 {
                args.push(format!("Formula2={}", py_str(f2)));
            }
            lines.push(format!("{range_expr}.Add({})", args.join(", ")));
        }
    }
}

#[allow(clippy::too_many_arguments)]
fn emit_update_cf_rule_lines(
    lines: &mut Vec<String>,
    rule_id: u32,
    rule_index_1: usize,
    a1: &str,
    prev_rule_json: Option<&str>,
    next_rule_json: Option<&str>,
    prev_dxf_json: Option<&str>,
    next_dxf_json: Option<&str>,
) {
    let Some(next_rule) =
        next_rule_json.and_then(|s| serde_json::from_str::<ConditionalFormatRule>(s).ok())
    else {
        lines.push(format!("# Update conditional format rule id={rule_id}"));
        return;
    };
    let prev_rule =
        prev_rule_json.and_then(|s| serde_json::from_str::<ConditionalFormatRule>(s).ok());
    let idx1 = if rule_index_1 > 0 { rule_index_1 } else { 1 };
    let target = if a1.is_empty() {
        format!("ws.UsedRange.FormatConditions({idx1})")
    } else {
        format!("ws.Range({}).FormatConditions({idx1})", py_str(a1))
    };
    let mut muts: Vec<String> = Vec::new();

    match (&prev_rule.as_ref().map(|r| &r.kind), &next_rule.kind) {
        (
            Some(CfRuleKind::CellIs {
                operator: po,
                formula1: pf1,
                formula2: pf2,
                ..
            }),
            CfRuleKind::CellIs {
                operator: no,
                formula1: nf1,
                formula2: nf2,
                ..
            },
        ) => {
            if no != po {
                muts.push(format!("fc.Operator = {}", no.to_typelib_i32()));
            }
            if nf1 != pf1 {
                muts.push(format!("fc.Formula1 = {}", py_str(nf1)));
            }
            if nf2 != pf2 {
                let val = nf2.as_deref().map_or_else(|| "None".to_string(), py_str);
                muts.push(format!("fc.Formula2 = {val}"));
            }
        }
        (
            Some(CfRuleKind::Expression { formula: pf, .. }),
            CfRuleKind::Expression { formula: nf, .. },
        ) => {
            if nf != pf {
                muts.push(format!("fc.Formula1 = {}", py_str(nf)));
            }
        }
        (
            Some(CfRuleKind::TextRule {
                op: po, text: pt, ..
            }),
            CfRuleKind::TextRule {
                op: no, text: nt, ..
            },
        ) => {
            if no != po {
                muts.push(format!("fc.Operator = {}", no.to_typelib_i32()));
            }
            if nt != pt {
                muts.push(format!("fc.Formula1 = {}", py_str(nt)));
            }
        }
        (
            Some(CfRuleKind::TimePeriod { period: pp, .. }),
            CfRuleKind::TimePeriod { period: np, .. },
        ) => {
            if np != pp {
                muts.push(format!("fc.Formula1 = {}", np.to_typelib_i32()));
            }
        }
        (
            Some(CfRuleKind::UniqueDuplicate { unique: pu, .. }),
            CfRuleKind::UniqueDuplicate { unique: nu, .. },
        ) => {
            if nu != pu {
                muts.push(format!("fc.Formula1 = {}", py_bool(*nu)));
            }
        }
        (
            Some(CfRuleKind::TopBottom {
                bottom: pb,
                percent: pp,
                rank: pr,
                ..
            }),
            CfRuleKind::TopBottom {
                bottom: nb,
                percent: np,
                rank: nr,
                ..
            },
        ) => {
            if nb != pb {
                muts.push(format!("fc.TopBottom = {}", if *nb { 1 } else { 0 }));
            }
            if np != pp {
                muts.push(format!("fc.Percent = {}", py_bool(*np)));
            }
            if nr != pr {
                muts.push(format!("fc.Rank = {nr}"));
            }
        }
        (
            Some(CfRuleKind::AboveAverage {
                above: pa,
                equal_average: pe,
                std_dev: ps,
                ..
            }),
            CfRuleKind::AboveAverage {
                above: na,
                equal_average: ne,
                std_dev: ns,
                ..
            },
        ) => {
            if na != pa || ne != pe {
                let code = match (*na, *ne) {
                    (true, false) => 0,
                    (false, false) => 1,
                    (true, true) => 2,
                    (false, true) => 3,
                };
                muts.push(format!("fc.AboveBelow = {code}"));
            }
            if ns != ps {
                muts.push(format!("fc.NumStdDev = {}", ns.unwrap_or(0)));
            }
        }
        (
            Some(CfRuleKind::DataBar {
                color_rgb: pc,
                show_value: psv,
                ..
            }),
            CfRuleKind::DataBar {
                color_rgb: nc,
                show_value: nsv,
                ..
            },
        ) => {
            if nc != pc {
                muts.push(format!("fc.BarColor.Color = {}", rgb_to_bgr_hex(*nc)));
            }
            if nsv != psv {
                muts.push(format!("fc.ShowValue = {}", py_bool(*nsv)));
            }
        }
        (
            Some(CfRuleKind::ColorScale { points: ppts }),
            CfRuleKind::ColorScale { points: npts },
        ) => {
            for (i, (ncfvo, nrgb)) in npts.iter().enumerate() {
                let p_opt = ppts.get(i);
                if p_opt.map(|(c, _)| c.cfvo_type) != Some(ncfvo.cfvo_type) {
                    muts.push(format!(
                        "fc.ColorScaleCriteria({}).Type = {}",
                        i + 1,
                        py_str(ncfvo.cfvo_type.as_str())
                    ));
                }
                if p_opt.and_then(|(c, _)| c.val.as_ref()) != ncfvo.val.as_ref() {
                    let val = ncfvo
                        .val
                        .as_deref()
                        .map_or_else(|| "None".to_string(), py_str);
                    muts.push(format!("fc.ColorScaleCriteria({}).Value = {val}", i + 1));
                }
                if p_opt.map(|(_, rgb)| *rgb) != Some(*nrgb) {
                    muts.push(format!(
                        "fc.ColorScaleCriteria({}).FormatColor.Color = {}",
                        i + 1,
                        rgb_to_bgr_hex(*nrgb)
                    ));
                }
            }
        }
        (
            Some(CfRuleKind::IconSet {
                icon_set: pis,
                reverse: pr,
                show_value: psv,
                ..
            }),
            CfRuleKind::IconSet {
                icon_set: nis,
                reverse: nr,
                show_value: nsv,
                ..
            },
        ) => {
            if nis != pis {
                muts.push(format!("fc.IconSet = {}", nis.to_typelib_i32()));
            }
            if nr != pr {
                muts.push(format!("fc.ReverseOrder = {}", py_bool(*nr)));
            }
            if nsv != psv {
                muts.push(format!("fc.ShowIconOnly = {}", py_bool(!*nsv)));
            }
        }
        _ => {}
    }

    if prev_rule.as_ref().map(|r| r.priority) != Some(next_rule.priority) {
        muts.push(format!("fc.Priority = {}", next_rule.priority));
    }
    if prev_rule.as_ref().map(|r| r.stop_if_true) != Some(next_rule.stop_if_true) {
        muts.push(format!(
            "fc.StopIfTrue = {}",
            py_bool(next_rule.stop_if_true)
        ));
    }

    let prev_dxf = prev_dxf_json.and_then(|s| serde_json::from_str::<DxfStyle>(s).ok());
    let next_dxf = next_dxf_json.and_then(|s| serde_json::from_str::<DxfStyle>(s).ok());
    if prev_dxf != next_dxf {
        if let Some(nd) = next_dxf {
            let pf = prev_dxf.as_ref().and_then(|d| d.font.as_ref());
            if let Some(nf) = &nd.font {
                if pf.and_then(|f| f.name.as_ref()) != nf.name.as_ref() {
                    if let Some(ref name) = nf.name {
                        muts.push(format!("fc.Font.Name = {}", py_str(name)));
                    }
                }
                if pf.and_then(|f| f.bold) != nf.bold {
                    if let Some(b) = nf.bold {
                        muts.push(format!("fc.Font.Bold = {}", py_bool(b)));
                    }
                }
                if pf.and_then(|f| f.italic) != nf.italic {
                    if let Some(i) = nf.italic {
                        muts.push(format!("fc.Font.Italic = {}", py_bool(i)));
                    }
                }
                if pf.and_then(|f| f.strikethrough) != nf.strikethrough {
                    if let Some(s) = nf.strikethrough {
                        muts.push(format!("fc.Font.Strikethrough = {}", py_bool(s)));
                    }
                }
                if pf.and_then(|f| f.underline) != nf.underline {
                    if let Some(u) = nf.underline {
                        muts.push(format!("fc.Font.Underline = {}", u.to_typelib_i32()));
                    }
                }
                if pf.and_then(|f| f.color_rgb) != nf.color_rgb {
                    if let Some(rgb) = nf.color_rgb {
                        muts.push(format!("fc.Font.Color = {}", rgb_to_bgr_hex(rgb)));
                    }
                }
            }
            let pfl = prev_dxf.as_ref().and_then(|d| d.fill.as_ref());
            if let Some(nfl) = &nd.fill {
                if pfl.and_then(|fl| fl.fg_rgb) != nfl.fg_rgb {
                    match nfl.fg_rgb {
                        Some(rgb) => {
                            muts.push(format!("fc.Interior.Color = {}", rgb_to_bgr_hex(rgb)))
                        }
                        None => muts.push("fc.Interior.Color = None".to_string()),
                    }
                }
            }
        }
    }

    if muts.is_empty() {
        lines.push(format!("# Update conditional format rule id={rule_id}"));
        return;
    }
    lines.push(format!("fc = {target}"));
    lines.extend(muts);
}
