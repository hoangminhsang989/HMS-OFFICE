use std::collections::HashMap;
use std::fmt;
use std::path::{Component, Path, PathBuf};
use std::sync::Arc;

use crate::grid::{CellCoord, CellValue, ExcelError, GridError, Workbook};

use super::debugger::{lower_proc_body, ArgMeta, IrOp, VbaFrame, VbaVm, VbaVmState};
use super::ovba::join_vba_line_continuations_with_lines;
use super::{
    VbaModuleKind, VbaParamInfo, VbaProcedureKind, VbaProjectInfo, VbaUserFormControlKind,
};

pub const MAX_VBA_CALL_DEPTH: usize = 64;
pub const MAX_VBA_LOOP_ITERS: usize = 1_000_000;
const MAX_VBA_ARRAY_ELEMS: usize = 262_144;
const MAX_VBA_RANGE_WRITE: usize = 100_000;
const MAX_FSO_FILE_BYTES: usize = 16 * 1024 * 1024;

/// Request dispatched to an opt-in trusted external COM handler.
#[derive(Debug, Clone)]
pub enum VbaExternalComRequest {
    Create {
        prog_id: String,
    },
    Get {
        handle: usize,
        member: String,
        args: Vec<crate::formula::EvalValue>,
    },
    Set {
        handle: usize,
        member: String,
        args: Vec<crate::formula::EvalValue>,
        val: crate::formula::EvalValue,
    },
    Call {
        handle: usize,
        member: String,
        args: Vec<crate::formula::EvalValue>,
    },
}

/// Response returned by an opt-in trusted external COM handler.
#[derive(Debug, Clone)]
pub enum VbaExternalComResult {
    Value(crate::formula::EvalValue),
    ObjectHandle(usize),
}

/// Thread-safe callback invoked when `trusted_external_com` is explicitly enabled.
pub type VbaExternalComCallback =
    Arc<dyn Fn(VbaExternalComRequest) -> Result<VbaExternalComResult, GridError> + Send + Sync>;

#[derive(Clone)]
pub struct VbaExternalComFn(pub VbaExternalComCallback);

impl VbaExternalComFn {
    pub fn call(&self, req: VbaExternalComRequest) -> Result<VbaExternalComResult, GridError> {
        (self.0)(req)
    }
}

impl fmt::Debug for VbaExternalComFn {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.write_str("VbaExternalComFn(<fn>)")
    }
}

/// Thread-safe callback invoked when VBA executes `InputBox(prompt, title, default)`.
pub type VbaInputBoxCallback =
    Arc<dyn Fn(&str, &str, &str) -> Result<Option<String>, GridError> + Send + Sync>;

#[derive(Clone)]
pub struct VbaInputBoxFn(pub VbaInputBoxCallback);

impl VbaInputBoxFn {
    pub fn call(
        &self,
        prompt: &str,
        title: &str,
        default: &str,
    ) -> Result<Option<String>, GridError> {
        (self.0)(prompt, title, default)
    }
}

impl fmt::Debug for VbaInputBoxFn {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.write_str("VbaInputBoxFn(<fn>)")
    }
}

/// Host workbook callback surface used during live VBA `Sub`/`Function` macro execution.
pub trait VbaWorkbookHost {
    fn active_sheet(&self) -> String;
    fn sheet_exists(&self, name: &str) -> bool;
    fn resolve_range(
        &self,
        sheet_override: Option<&str>,
        reference: &str,
    ) -> Result<(String, u32, u16, u32, u16), GridError>;
    fn get_cell_value(&self, sheet: &str, r: u32, c: u16) -> CellValue;
    fn get_cell_formula(&self, sheet: &str, r: u32, c: u16) -> Option<String>;
    fn set_cell_input(&mut self, sheet: &str, r: u32, c: u16, input: &str)
        -> Result<(), GridError>;
    fn emit_log(&mut self, line: String);
    fn sheet_names(&self) -> Vec<String> {
        vec![self.active_sheet()]
    }
    fn on_userform_show(
        &mut self,
        _form_name: &str,
        _controls: &mut HashMap<String, String>,
    ) -> Result<(), GridError> {
        Ok(())
    }
    fn on_userform_unload(&mut self, _form_name: &str) {}
    fn on_input_box(
        &mut self,
        _prompt: &str,
        _title: &str,
        default_val: &str,
    ) -> Result<Option<String>, GridError> {
        Ok(Some(default_val.to_string()))
    }
    fn on_do_events(&mut self) -> Result<(), GridError> {
        Ok(())
    }
    fn captured_logs(&self) -> Vec<String> {
        Vec::new()
    }
    fn trusted_external_com(&self) -> bool {
        false
    }
    fn fso_allowed_roots(&self) -> Vec<PathBuf> {
        Vec::new()
    }
    fn external_com_handler(&self) -> Option<VbaExternalComFn> {
        None
    }
}

/// Runtime control metadata synchronized between Rust VBA `UserForm` execution and Qt widgets.
#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub struct VbaFormCtrlMeta {
    pub name: String,
    pub kind: String,
    pub caption: String,
    pub items: Vec<String>,
    pub min_val: Option<i32>,
    pub max_val: Option<i32>,
    pub small_change: Option<i32>,
    pub large_change: Option<i32>,
    pub enabled: bool,
    pub visible: bool,
    pub left: i32,
    pub top: i32,
    pub width: i32,
    pub height: i32,
    pub parent: Option<String>,
    pub page_index: Option<i32>,
    pub order: usize,
    pub removed: bool,
}

pub(crate) fn parse_buffered_scalar_preview(raw: &str) -> CellValue {
    let trimmed = raw.trim();
    if raw.is_empty() || raw.starts_with('=') {
        return CellValue::Empty;
    }
    if trimmed.eq_ignore_ascii_case("TRUE") {
        return CellValue::Bool(true);
    }
    if trimmed.eq_ignore_ascii_case("FALSE") {
        return CellValue::Bool(false);
    }
    if let Some(err) = ExcelError::parse(trimmed) {
        return CellValue::Error(err);
    }
    if let Ok(num) = trimmed.parse::<f64>() {
        if num.is_finite() {
            return CellValue::Number(if num == 0.0 { 0.0 } else { num });
        }
    }
    CellValue::Text(raw.to_string())
}

pub(crate) fn resolve_a1_ref_against_wb(
    wb: &Workbook,
    default_sheet: &str,
    sheet_override: Option<&str>,
    raw_ref: &str,
) -> Result<(String, u32, u16, u32, u16), GridError> {
    let trimmed = raw_ref.trim();
    let (sheet_part, cell_part) = if let Some(bang) = trimmed.rfind('!') {
        let s = trimmed[..bang].trim().trim_matches('\'').replace("''", "'");
        (Some(s), trimmed[bang + 1..].trim())
    } else {
        (None, trimmed)
    };
    let target_sheet = sheet_part
        .as_deref()
        .or(sheet_override)
        .unwrap_or(default_sheet);
    let canonical = wb.sheet(target_sheet)?.name().to_string();
    if let Some((a, b)) = cell_part.split_once(':') {
        let ca = CellCoord::from_a1(&a.trim().replace('$', ""))?;
        let cb = CellCoord::from_a1(&b.trim().replace('$', ""))?;
        Ok((
            canonical,
            ca.row.min(cb.row),
            ca.col.min(cb.col),
            ca.row.max(cb.row),
            ca.col.max(cb.col),
        ))
    } else {
        let c = CellCoord::from_a1(&cell_part.trim().replace('$', ""))?;
        Ok((canonical, c.row, c.col, c.row, c.col))
    }
}

#[derive(Debug, Clone, PartialEq)]
pub struct VbaMacroRunResult {
    pub value: crate::formula::EvalValue,
    pub logs: Vec<String>,
}

const BLOCKED_EXTERNAL_NAMES: &[&str] = &[
    "shell",
    "getobject",
    "callbyname",
    "wscript",
    "environ",
    "environ$",
    "sendkeys",
    "kill",
    "mkdir",
    "rmdir",
    "chdir",
    "chdrive",
    "filecopy",
    "setattr",
    "savesetting",
    "deletesetting",
    "getsetting",
    "appactivate",
];

pub(super) fn is_blocked_external_name(name_low: &str) -> bool {
    BLOCKED_EXTERNAL_NAMES.contains(&name_low) || name_low.contains("wscript")
}

#[derive(Debug, Clone, PartialEq)]
pub struct VbaArray {
    /// `(lower_bound, upper_bound)` per dimension (1-based `(1, rows), (1, cols)` for Excel ranges).
    pub dims: Vec<(i64, i64)>,
    pub data: Vec<VbaVal>,
}

impl VbaArray {
    pub fn from_1d(lower: i64, items: Vec<VbaVal>) -> Result<Self, GridError> {
        if items.len() > MAX_VBA_ARRAY_ELEMS {
            return Err(GridError::VbaError("VBA array exceeds size limit".into()));
        }
        let upper = lower + (items.len() as i64) - 1;
        Ok(Self {
            dims: vec![(lower, upper)],
            data: items,
        })
    }

    pub fn from_2d_excel(rows: Vec<Vec<CellValue>>) -> Result<Self, GridError> {
        let r_cnt = rows.len();
        let c_cnt = rows.first().map_or(0, Vec::len);
        if r_cnt == 0 || c_cnt == 0 {
            return Err(GridError::VbaError("empty range array".into()));
        }
        for (idx, row) in rows.iter().enumerate() {
            if row.len() != c_cnt {
                return Err(GridError::VbaError(format!(
                    "jagged 2D VBA array at row {idx}: expected {c_cnt} columns, got {}",
                    row.len()
                )));
            }
        }
        if r_cnt.saturating_mul(c_cnt) > MAX_VBA_ARRAY_ELEMS {
            return Err(GridError::VbaError(
                "VBA range array exceeds size limit".into(),
            ));
        }
        let mut data = Vec::with_capacity(r_cnt * c_cnt);
        for row in rows {
            for cell in row {
                data.push(VbaVal::from_cell_value(cell));
            }
        }
        Ok(Self {
            dims: vec![(1, r_cnt as i64), (1, c_cnt as i64)],
            data,
        })
    }

    fn flat_index(&self, indices: &[i64]) -> Result<usize, GridError> {
        if indices.len() != self.dims.len() {
            return Err(GridError::VbaError(format!(
                "subscript dimension mismatch: expected {}, got {}",
                self.dims.len(),
                indices.len()
            )));
        }
        let mut flat = 0usize;
        let mut stride = 1usize;
        for d in (0..self.dims.len()).rev() {
            let (lo, hi) = self.dims[d];
            let idx = indices[d];
            if idx < lo || idx > hi {
                return Err(GridError::VbaError(format!(
                    "subscript {idx} out of range {lo}..={hi}"
                )));
            }
            let offset = (idx - lo) as usize;
            let len = (hi - lo + 1) as usize;
            flat += offset * stride;
            stride *= len;
        }
        Ok(flat)
    }

    pub fn get(&self, indices: &[i64]) -> Result<VbaVal, GridError> {
        let idx = self.flat_index(indices)?;
        Ok(self.data[idx].clone())
    }

    pub fn get_mut(&mut self, indices: &[i64]) -> Result<&mut VbaVal, GridError> {
        let idx = self.flat_index(indices)?;
        Ok(&mut self.data[idx])
    }

    pub fn set(&mut self, indices: &[i64], val: VbaVal) -> Result<(), GridError> {
        let idx = self.flat_index(indices)?;
        self.data[idx] = val;
        Ok(())
    }

    pub fn lbound(&self, dim_1based: i64) -> Result<i64, GridError> {
        let idx = (dim_1based - 1) as usize;
        if dim_1based < 1 || idx >= self.dims.len() {
            return Err(GridError::VbaError(format!(
                "LBound dimension {dim_1based} out of range"
            )));
        }
        Ok(self.dims[idx].0)
    }

    pub fn ubound(&self, dim_1based: i64) -> Result<i64, GridError> {
        let idx = (dim_1based - 1) as usize;
        if dim_1based < 1 || idx >= self.dims.len() {
            return Err(GridError::VbaError(format!(
                "UBound dimension {dim_1based} out of range"
            )));
        }
        Ok(self.dims[idx].1)
    }
}

#[derive(Debug, Clone, PartialEq)]
pub enum VbaVal {
    Empty,
    Null,
    Missing,
    Bool(bool),
    Int(i64),
    Float(f64),
    Text(String),
    Error(ExcelError),
    Array(VbaArray),
    RangeRef {
        sheet: String,
        r0: u32,
        c0: u16,
        r1: u32,
        c1: u16,
    },
    SheetRef(String),
    WorksheetsRef,
    ApplicationRef,
    ErrObjRef,
    DebugObjRef,
    ModuleRef(String),
    ObjectRef(usize),
    FormControlRef {
        obj_id: usize,
        ctrl_key: String,
    },
    FormControlsRef(usize),
    Udt {
        type_name: String,
        fields: HashMap<String, VbaVal>,
    },
}

impl VbaVal {
    pub fn from_cell_value(cv: CellValue) -> Self {
        match cv {
            CellValue::Empty => VbaVal::Empty,
            CellValue::Number(n) => VbaVal::Float(n),
            CellValue::Text(s) => VbaVal::Text(s),
            CellValue::Bool(b) => VbaVal::Bool(b),
            CellValue::Error(e) => VbaVal::Error(e),
        }
    }

    pub fn from_eval_value(ev: crate::formula::EvalValue) -> Result<Self, GridError> {
        match ev {
            crate::formula::EvalValue::Missing => Ok(Self::from_cell_value(CellValue::Empty)),
            crate::formula::EvalValue::Scalar(cv) => Ok(Self::from_cell_value(cv)),
            crate::formula::EvalValue::Array(rows) => {
                Ok(VbaVal::Array(VbaArray::from_2d_excel(rows)?))
            }
            crate::formula::EvalValue::Ref(_)
            | crate::formula::EvalValue::RefArray { .. }
            | crate::formula::EvalValue::Lambda(_) => Err(GridError::VbaError(
                "unsupported non-materialized ref argument".into(),
            )),
        }
    }

    pub fn to_eval_value(&self) -> Result<crate::formula::EvalValue, GridError> {
        match self {
            VbaVal::Empty => Ok(crate::formula::EvalValue::Scalar(CellValue::Number(0.0))),
            VbaVal::Null | VbaVal::Missing => Ok(crate::formula::EvalValue::Scalar(
                CellValue::Error(ExcelError::Value),
            )),
            VbaVal::Bool(b) => Ok(crate::formula::EvalValue::Scalar(CellValue::Bool(*b))),
            VbaVal::Int(i) => Ok(crate::formula::EvalValue::Scalar(CellValue::Number(
                *i as f64,
            ))),
            VbaVal::Float(f) => {
                if f.is_finite() {
                    Ok(crate::formula::EvalValue::Scalar(CellValue::Number(
                        if *f == 0.0 { 0.0 } else { *f },
                    )))
                } else {
                    Ok(crate::formula::EvalValue::Scalar(CellValue::Error(
                        ExcelError::Num,
                    )))
                }
            }
            VbaVal::Text(s) => Ok(crate::formula::EvalValue::Scalar(CellValue::Text(
                s.clone(),
            ))),
            VbaVal::Error(e) => Ok(crate::formula::EvalValue::Scalar(CellValue::Error(*e))),
            VbaVal::RangeRef { sheet, r0, c0, .. } => Err(GridError::VbaError(format!(
                "unmaterialized RangeRef {sheet}!({r0},{c0}) cannot convert directly to EvalValue"
            ))),
            VbaVal::SheetRef(s) => Err(GridError::VbaError(format!(
                "Sheet object '{s}' cannot convert directly to EvalValue"
            ))),
            VbaVal::WorksheetsRef
            | VbaVal::ApplicationRef
            | VbaVal::ErrObjRef
            | VbaVal::DebugObjRef
            | VbaVal::ModuleRef(_)
            | VbaVal::ObjectRef(_) => Err(GridError::VbaError(
                "VBA Object cannot convert directly to EvalValue".into(),
            )),
            VbaVal::FormControlRef { .. } | VbaVal::FormControlsRef(_) => Err(GridError::VbaError(
                "unmaterialized UserForm control cannot convert directly to EvalValue".into(),
            )),
            VbaVal::Udt { type_name, .. } => Err(GridError::VbaError(format!(
                "User-defined type '{type_name}' cannot convert directly to EvalValue"
            ))),
            VbaVal::Array(arr) => {
                if arr.dims.len() == 1 {
                    let row = arr
                        .data
                        .iter()
                        .map(VbaVal::to_scalar_cell_value)
                        .collect::<Result<Vec<_>, _>>()?;
                    Ok(crate::formula::EvalValue::Array(vec![row]))
                } else if arr.dims.len() == 2 {
                    let rows = (arr.dims[0].1 - arr.dims[0].0 + 1).max(0) as usize;
                    let cols = (arr.dims[1].1 - arr.dims[1].0 + 1).max(0) as usize;
                    let mut grid = Vec::with_capacity(rows);
                    for r in 0..rows {
                        let mut row = Vec::with_capacity(cols);
                        for c in 0..cols {
                            row.push(arr.data[r * cols + c].to_scalar_cell_value()?);
                        }
                        grid.push(row);
                    }
                    Ok(crate::formula::EvalValue::Array(grid))
                } else {
                    Err(GridError::VbaError(
                        "cannot return >2D VBA array to Excel cell".into(),
                    ))
                }
            }
        }
    }

    fn to_scalar_cell_value(&self) -> Result<CellValue, GridError> {
        match self {
            VbaVal::Empty => Ok(CellValue::Empty),
            VbaVal::Null | VbaVal::Missing => Ok(CellValue::Error(ExcelError::Value)),
            VbaVal::Bool(b) => Ok(CellValue::Bool(*b)),
            VbaVal::Int(i) => Ok(CellValue::Number(*i as f64)),
            VbaVal::Float(f) => {
                if f.is_finite() {
                    Ok(CellValue::Number(if *f == 0.0 { 0.0 } else { *f }))
                } else {
                    Ok(CellValue::Error(ExcelError::Num))
                }
            }
            VbaVal::Text(s) => Ok(CellValue::Text(s.clone())),
            VbaVal::Error(e) => Ok(CellValue::Error(*e)),
            VbaVal::Array(_)
            | VbaVal::RangeRef { .. }
            | VbaVal::SheetRef(_)
            | VbaVal::WorksheetsRef
            | VbaVal::ApplicationRef
            | VbaVal::ErrObjRef
            | VbaVal::DebugObjRef
            | VbaVal::ModuleRef(_)
            | VbaVal::ObjectRef(_)
            | VbaVal::FormControlRef { .. }
            | VbaVal::FormControlsRef(_)
            | VbaVal::Udt { .. } => Err(GridError::VbaError(
                "non-scalar VBA value cannot flatten to cell scalar".into(),
            )),
        }
    }

    pub(super) fn default_for_type(type_name: Option<&str>) -> Self {
        let Some(t) = type_name else {
            return VbaVal::Empty;
        };
        match t.trim().to_ascii_lowercase().as_str() {
            "integer" | "long" | "byte" | "longlong" => VbaVal::Int(0),
            "double" | "single" | "currency" | "decimal" => VbaVal::Float(0.0),
            "string" => VbaVal::Text(String::new()),
            "boolean" => VbaVal::Bool(false),
            _ => VbaVal::Empty,
        }
    }

    pub(super) fn default_for_type_in_project(
        type_name: Option<&str>,
        proj: &CompiledProject,
        mod_key: Option<&str>,
    ) -> Result<Self, GridError> {
        let mut budget_elems = 0usize;
        default_for_type_in_project_depth(type_name, proj, mod_key, 0, &mut budget_elems)
    }

    pub(super) fn coerce_to_declared_type(
        self,
        type_name: Option<&str>,
    ) -> Result<Self, GridError> {
        let Some(t) = type_name else {
            return Ok(self);
        };
        match t.trim().to_ascii_lowercase().as_str() {
            "integer" | "long" | "byte" | "longlong" => Ok(VbaVal::Int(self.as_i64()?)),
            "double" | "single" | "currency" | "decimal" => Ok(VbaVal::Float(self.as_f64()?)),
            "string" => Ok(VbaVal::Text(self.as_str())),
            "boolean" => Ok(VbaVal::Bool(self.as_bool()?)),
            _ => Ok(self),
        }
    }

    pub(super) fn coerce_to_declared_type_in_project(
        self,
        type_name: Option<&str>,
        proj: &CompiledProject,
        mod_key: Option<&str>,
    ) -> Result<Self, GridError> {
        let Some(t) = type_name else {
            return Ok(self);
        };
        let tkey = t.trim().to_ascii_lowercase();
        let is_udt_decl = mod_key
            .and_then(|mk| proj.module_udts.get(&(mk.to_string(), tkey.clone())))
            .or_else(|| proj.udts.get(&tkey))
            .is_some();
        if let VbaVal::Udt {
            type_name: ref actual,
            ..
        } = self
        {
            if !actual.eq_ignore_ascii_case(t.trim()) {
                return Err(GridError::VbaError(format!(
                    "type mismatch: expected Type '{t}', got '{actual}'"
                )));
            }
            return Ok(self);
        }
        if is_udt_decl {
            if matches!(self, VbaVal::Empty) {
                return Self::default_for_type_in_project(Some(t), proj, mod_key);
            }
            return Err(GridError::VbaError(format!(
                "type mismatch: expected Type '{t}'"
            )));
        }
        self.coerce_to_declared_type(Some(t))
    }

    pub(super) fn as_f64(&self) -> Result<f64, GridError> {
        match self {
            VbaVal::Empty => Ok(0.0),
            VbaVal::Bool(b) => Ok(if *b { -1.0 } else { 0.0 }),
            VbaVal::Int(i) => Ok(*i as f64),
            VbaVal::Float(f) => Ok(*f),
            VbaVal::Text(s) => s
                .trim()
                .parse::<f64>()
                .map_err(|_| GridError::VbaError(format!("type mismatch: '{s}' is not numeric"))),
            VbaVal::Error(e) => Err(GridError::VbaError(format!("error value {}", e.as_str()))),
            VbaVal::Null
            | VbaVal::Missing
            | VbaVal::Array(_)
            | VbaVal::RangeRef { .. }
            | VbaVal::SheetRef(_)
            | VbaVal::WorksheetsRef
            | VbaVal::ApplicationRef
            | VbaVal::ErrObjRef
            | VbaVal::DebugObjRef
            | VbaVal::ModuleRef(_)
            | VbaVal::ObjectRef(_)
            | VbaVal::FormControlRef { .. }
            | VbaVal::FormControlsRef(_)
            | VbaVal::Udt { .. } => Err(GridError::VbaError(
                "type mismatch converting to number".into(),
            )),
        }
    }

    pub(super) fn as_i64(&self) -> Result<i64, GridError> {
        match self {
            VbaVal::Int(i) => Ok(*i),
            VbaVal::Bool(b) => Ok(if *b { -1 } else { 0 }),
            VbaVal::Empty => Ok(0),
            _ => {
                let f = self.as_f64()?;
                if !f.is_finite() {
                    return Err(GridError::VbaError("numeric overflow".into()));
                }
                Ok(vba_round_even(f) as i64)
            }
        }
    }

    pub(super) fn as_bool(&self) -> Result<bool, GridError> {
        match self {
            VbaVal::Bool(b) => Ok(*b),
            VbaVal::Int(i) => Ok(*i != 0),
            VbaVal::Float(f) => Ok(*f != 0.0),
            VbaVal::Empty => Ok(false),
            VbaVal::Text(s) => {
                if s.eq_ignore_ascii_case("true") {
                    Ok(true)
                } else if s.eq_ignore_ascii_case("false") {
                    Ok(false)
                } else if let Ok(n) = s.trim().parse::<f64>() {
                    Ok(n != 0.0)
                } else {
                    Err(GridError::VbaError(format!(
                        "type mismatch: '{s}' is not Boolean"
                    )))
                }
            }
            _ => Err(GridError::VbaError(
                "type mismatch converting to Boolean".into(),
            )),
        }
    }

    pub(super) fn as_str(&self) -> String {
        match self {
            VbaVal::Empty => String::new(),
            VbaVal::Null => "Null".to_string(),
            VbaVal::Missing => String::new(),
            VbaVal::Bool(b) => if *b { "True" } else { "False" }.to_string(),
            VbaVal::Int(i) => i.to_string(),
            VbaVal::Float(f) => {
                if f.fract() == 0.0 && f.abs() < 1e15 {
                    format!("{}", *f as i64)
                } else {
                    f.to_string()
                }
            }
            VbaVal::Text(s) => s.clone(),
            VbaVal::Error(e) => e.as_str().to_string(),
            VbaVal::Array(_) => "<Array>".to_string(),
            VbaVal::RangeRef {
                sheet,
                r0,
                c0,
                r1,
                c1,
            } => {
                format!("<Range {sheet}!({r0},{c0}):({r1},{c1})>")
            }
            VbaVal::SheetRef(s) => format!("<Worksheet {s}>"),
            VbaVal::WorksheetsRef => "<Worksheets>".to_string(),
            VbaVal::ApplicationRef => "<Application>".to_string(),
            VbaVal::ErrObjRef => "<Err>".to_string(),
            VbaVal::DebugObjRef => "<Debug>".to_string(),
            VbaVal::ModuleRef(m) => format!("<Module {m}>"),
            VbaVal::ObjectRef(id) => format!("<Object #{id}>"),
            VbaVal::FormControlRef { ctrl_key, .. } => format!("<Control {ctrl_key}>"),
            VbaVal::FormControlsRef(_) => "<Controls>".to_string(),
            VbaVal::Udt { type_name, .. } => format!("<Type {type_name}>"),
        }
    }

    pub(super) fn is_numeric_value(&self) -> bool {
        match self {
            VbaVal::Int(_) | VbaVal::Float(_) => true,
            VbaVal::Empty => false,
            VbaVal::Text(s) => !s.trim().is_empty() && s.trim().parse::<f64>().is_ok(),
            _ => false,
        }
    }
}

fn vba_round_even(x: f64) -> f64 {
    let f = x.floor();
    let frac = x - f;
    if (frac - 0.5).abs() < 1e-12 {
        if (f as i64) % 2 == 0 {
            f
        } else {
            f + 1.0
        }
    } else {
        x.round()
    }
}

#[derive(Debug, Clone, PartialEq)]
enum Tok {
    Ident(String),
    Number(f64, bool), // (val, is_int)
    Str(String),
    Op(String),
    LParen,
    RParen,
    Comma,
    Dot,
    Hash,
    Newline,
    Colon,
    Eof,
}

fn tokenize_vba_lines(lines: &[(u32, String)]) -> Result<(Vec<Tok>, Vec<u32>), GridError> {
    let mut toks = Vec::new();
    let mut tok_lines = Vec::new();
    let mut last_line = 1u32;
    for &(phys_line, ref line) in lines {
        let phys = phys_line.max(1);
        last_line = phys;
        let before = toks.len();
        tokenize_line(line, &mut toks)?;
        tok_lines.resize(toks.len(), phys);
        if toks.last() != Some(&Tok::Newline) && toks.len() > before {
            toks.push(Tok::Newline);
            tok_lines.push(phys);
        }
    }
    toks.push(Tok::Eof);
    tok_lines.push(last_line);
    Ok((toks, tok_lines))
}

fn tokenize_vba_with_lines(
    source: &str,
    line_offset: u32,
) -> Result<(Vec<Tok>, Vec<u32>), GridError> {
    let lines: Vec<(u32, String)> = join_vba_line_continuations_with_lines(source)
        .into_iter()
        .map(|(rel, s)| (line_offset.saturating_sub(1).saturating_add(rel).max(1), s))
        .collect();
    tokenize_vba_lines(&lines)
}

fn tokenize_line(line: &str, out: &mut Vec<Tok>) -> Result<(), GridError> {
    let bytes = line.as_bytes();
    let mut i = 0usize;
    let mut at_stmt_start = true;

    while i < bytes.len() {
        let b = bytes[i];
        if b == b' ' || b == b'\t' {
            i += 1;
            continue;
        }
        if b == b'\'' {
            break;
        }
        if b == b':' {
            out.push(Tok::Colon);
            at_stmt_start = true;
            i += 1;
            continue;
        }
        if b == b'"' {
            i += 1;
            let mut s = String::new();
            while i < bytes.len() {
                if bytes[i] == b'"' {
                    if i + 1 < bytes.len() && bytes[i + 1] == b'"' {
                        s.push('"');
                        i += 2;
                        continue;
                    }
                    i += 1;
                    break;
                }
                let ch_start = i;
                while i < bytes.len() && bytes[i] != b'"' {
                    i += 1;
                }
                s.push_str(&line[ch_start..i]);
            }
            out.push(Tok::Str(s));
            at_stmt_start = false;
            continue;
        }
        if b == b'#' {
            if let Some(rel_end) = line[i + 1..].find('#') {
                let raw = line[i + 1..i + 1 + rel_end].trim();
                if let Some(serial) = parse_vba_date_literal(raw) {
                    out.push(Tok::Number(serial, false));
                    i = i + 1 + rel_end + 1;
                    at_stmt_start = false;
                    continue;
                }
            }
        }
        // Check &H hex / &O octal literals
        if b == b'&' && i + 1 < bytes.len() && matches!(bytes[i + 1], b'H' | b'h' | b'O' | b'o') {
            let radix = if matches!(bytes[i + 1], b'H' | b'h') {
                16
            } else {
                8
            };
            i += 2;
            let start = i;
            while i < bytes.len()
                && ((radix == 16 && bytes[i].is_ascii_hexdigit())
                    || (radix == 8 && (b'0'..=b'7').contains(&bytes[i])))
            {
                i += 1;
            }
            let digits = &line[start..i];
            let val = i64::from_str_radix(digits, radix)
                .map_err(|_| GridError::VbaError(format!("invalid integer literal &{digits}")))?;
            if i < bytes.len() && matches!(bytes[i], b'%' | b'&') {
                i += 1;
            }
            out.push(Tok::Number(val as f64, true));
            at_stmt_start = false;
            continue;
        }
        if b.is_ascii_digit() || (b == b'.' && i + 1 < bytes.len() && bytes[i + 1].is_ascii_digit())
        {
            let start = i;
            let mut has_dot = b == b'.';
            i += 1;
            while i < bytes.len() {
                if bytes[i].is_ascii_digit() {
                    i += 1;
                } else if bytes[i] == b'.' && !has_dot {
                    has_dot = true;
                    i += 1;
                } else if matches!(bytes[i], b'e' | b'E') {
                    has_dot = true;
                    i += 1;
                    if i < bytes.len() && matches!(bytes[i], b'+' | b'-') {
                        i += 1;
                    }
                } else {
                    break;
                }
            }
            let num_str = &line[start..i];
            let mut is_int = !has_dot;
            if i < bytes.len() && matches!(bytes[i], b'%' | b'&' | b'!' | b'#' | b'@') {
                if matches!(bytes[i], b'!' | b'#' | b'@') {
                    is_int = false;
                }
                i += 1;
            }
            let val = num_str
                .parse::<f64>()
                .map_err(|_| GridError::VbaError(format!("invalid numeric literal '{num_str}'")))?;
            out.push(Tok::Number(val, is_int));
            at_stmt_start = false;
            continue;
        }
        if b.is_ascii_alphabetic() || b == b'_' || b >= 0x80 {
            let start = i;
            if b < 0x80 {
                i += 1;
            } else if let Some(ch) = line[i..].chars().next() {
                if ch.is_whitespace() {
                    i += ch.len_utf8();
                    continue;
                }
                if !ch.is_alphabetic() && ch != '_' {
                    return Err(GridError::VbaError(format!(
                        "unexpected character '{ch}' in VBA source"
                    )));
                }
                i += ch.len_utf8();
            }
            while i < bytes.len() {
                let nb = bytes[i];
                if nb.is_ascii_alphanumeric() || nb == b'_' {
                    i += 1;
                } else if nb >= 0x80 {
                    if let Some(ch) = line[i..].chars().next() {
                        if ch.is_alphanumeric() || ch == '_' {
                            i += ch.len_utf8();
                            continue;
                        }
                    }
                    break;
                } else {
                    break;
                }
            }
            if i < bytes.len() && matches!(bytes[i], b'$' | b'%' | b'&' | b'!' | b'#' | b'@') {
                i += 1;
            }
            let word = &line[start..i];
            if at_stmt_start && word.eq_ignore_ascii_case("Rem") {
                break;
            }
            out.push(Tok::Ident(word.to_string()));
            at_stmt_start = false;
            continue;
        }
        // Punctuation & multi-char operators
        match b {
            b'(' => {
                out.push(Tok::LParen);
                i += 1;
            }
            b')' => {
                out.push(Tok::RParen);
                i += 1;
            }
            b',' => {
                out.push(Tok::Comma);
                i += 1;
            }
            b'.' => {
                out.push(Tok::Dot);
                i += 1;
            }
            b'#' => {
                out.push(Tok::Hash);
                i += 1;
            }
            b'<' => {
                if i + 1 < bytes.len() && bytes[i + 1] == b'>' {
                    out.push(Tok::Op("<>".into()));
                    i += 2;
                } else if i + 1 < bytes.len() && bytes[i + 1] == b'=' {
                    out.push(Tok::Op("<=".into()));
                    i += 2;
                } else {
                    out.push(Tok::Op("<".into()));
                    i += 1;
                }
            }
            b'>' => {
                if i + 1 < bytes.len() && bytes[i + 1] == b'=' {
                    out.push(Tok::Op(">=".into()));
                    i += 2;
                } else {
                    out.push(Tok::Op(">".into()));
                    i += 1;
                }
            }
            b'=' | b'+' | b'-' | b'*' | b'/' | b'\\' | b'^' | b'&' => {
                out.push(Tok::Op((b as char).to_string()));
                i += 1;
            }
            _ => {
                return Err(GridError::VbaError(format!(
                    "unexpected character '{}' in VBA source",
                    b as char
                )));
            }
        }
        at_stmt_start = false;
    }
    Ok(())
}

#[derive(Debug, Clone)]
pub(super) enum VbaExpr {
    Lit(VbaVal),
    Var(String),
    Grouped(Box<VbaExpr>),
    Unary {
        op: String,
        rhs: Box<VbaExpr>,
    },
    Binary {
        op: String,
        lhs: Box<VbaExpr>,
        rhs: Box<VbaExpr>,
    },
    CallOrIndex {
        name: String,
        args: Vec<Option<VbaExpr>>,
    },
    Member {
        obj: Box<VbaExpr>,
        member: String,
        args: Option<Vec<Option<VbaExpr>>>,
    },
    WithMember {
        member: String,
        args: Option<Vec<Option<VbaExpr>>>,
    },
    NewObj(String),
    NamedArg {
        name: String,
        val: Box<VbaExpr>,
    },
    SecurityViolation(String),
}

#[derive(Debug, Clone)]
pub(super) struct DimSpec {
    pub name: String,
    pub bounds: Option<Vec<(Option<VbaExpr>, VbaExpr)>>,
    pub type_name: Option<String>,
    pub is_new: bool,
}

#[derive(Debug, Clone)]
pub(super) enum CaseCond {
    Value(VbaExpr),
    Range(VbaExpr, VbaExpr),
    Is(String, VbaExpr),
}

#[derive(Debug, Clone)]
pub(super) enum OnErrorMode {
    None,
    ResumeNext,
    GoToLabel(String),
}

#[derive(Debug, Clone)]
pub(super) enum ResumeKind {
    Retry,
    Next,
    Label(String),
}

#[derive(Debug, Clone)]
pub(super) struct SpannedStmt {
    pub line: u32,
    pub stmt: VbaStmt,
}

#[derive(Debug, Clone)]
pub(super) enum VbaStmt {
    NoOp,
    Stop,
    Label(String),
    GoTo(String),
    GoSub(String),
    GoSubReturn,
    OnError(OnErrorMode),
    Resume(ResumeKind),
    Dim(Vec<DimSpec>),
    ReDim {
        preserve: bool,
        dims: Vec<DimSpec>,
    },
    Const(Vec<(String, Option<String>, VbaExpr)>),
    AssignVar {
        name: String,
        val: VbaExpr,
    },
    SetVar {
        name: String,
        val: VbaExpr,
    },
    AssignIndex {
        name: String,
        indices: Vec<VbaExpr>,
        val: VbaExpr,
    },
    AssignMember {
        obj: VbaExpr,
        member: String,
        args: Option<Vec<Option<VbaExpr>>>,
        val: VbaExpr,
        is_set: bool,
    },
    CallMember {
        obj: VbaExpr,
        member: String,
        args: Vec<Option<VbaExpr>>,
    },
    CallStmt {
        name: String,
        args: Vec<Option<VbaExpr>>,
    },
    RaiseEvent {
        name: String,
        args: Vec<Option<VbaExpr>>,
    },
    With {
        target: VbaExpr,
        body: Vec<SpannedStmt>,
    },
    If {
        branches: Vec<(VbaExpr, Vec<SpannedStmt>)>,
        else_body: Vec<SpannedStmt>,
    },
    SelectCase {
        scrutinee: VbaExpr,
        cases: Vec<(Vec<CaseCond>, Vec<SpannedStmt>)>,
        else_body: Vec<SpannedStmt>,
    },
    For {
        var: String,
        start: VbaExpr,
        end: VbaExpr,
        step: Option<VbaExpr>,
        body: Vec<SpannedStmt>,
    },
    ForEach {
        var: String,
        iterable: VbaExpr,
        body: Vec<SpannedStmt>,
    },
    DoLoop {
        pre_cond: Option<(bool, VbaExpr)>,  // (is_until, cond)
        post_cond: Option<(bool, VbaExpr)>, // (is_until, cond)
        body: Vec<SpannedStmt>,
    },
    WhileLoop {
        cond: VbaExpr,
        body: Vec<SpannedStmt>,
    },
    Unload(VbaExpr),
    ExitProc,
    ExitFor,
    ExitDo,
    SecurityViolation(String),
}

#[allow(dead_code)]
#[derive(Debug, Clone)]
pub(super) struct CompiledModuleField {
    pub name: String,
    pub type_name: Option<String>,
    pub is_new: bool,
    pub is_withevents: bool,
    pub is_public: bool,
    pub has_bounds: bool,
}

#[allow(dead_code)]
#[derive(Debug, Clone)]
pub(super) struct CompiledEventDecl {
    pub name: String,
}

#[allow(dead_code)]
#[derive(Debug, Clone)]
pub(super) struct CompiledClassDef {
    pub name: String,
    pub fields: Vec<CompiledModuleField>,
    pub methods: HashMap<(String, VbaProcedureKind), CompiledProc>,
    pub implements: Vec<String>,
    pub events: Vec<CompiledEventDecl>,
}

#[derive(Debug, Clone)]
pub(super) struct CompiledProc {
    pub name: String,
    pub module_name: String,
    pub kind: VbaProcedureKind,
    pub is_function: bool,
    pub params: Vec<VbaParamInfo>,
    pub param_defaults: Vec<Option<VbaExpr>>,
    pub return_type: Option<String>,
    pub ir: Arc<Vec<IrOp>>,
    pub security_block: Option<String>,
    pub compile_error: Option<String>,
}

#[derive(Debug, Clone)]
pub(super) struct CompiledUdtField {
    pub name: String,
    pub type_name: Option<String>,
    pub fixed_bounds: Option<Vec<(i64, i64)>>,
    pub bound_error: Option<String>,
}

#[derive(Debug, Clone)]
pub(super) struct CompiledUdtDef {
    pub name: String,
    pub fields: Vec<CompiledUdtField>,
}

#[derive(Debug, Clone)]
pub struct CompiledVbaProject {
    pub(super) procs: HashMap<String, CompiledProc>,
    pub(super) module_procs: HashMap<(String, String), CompiledProc>,
    pub(super) module_props: HashMap<(String, String, VbaProcedureKind), CompiledProc>,
    pub(super) classes: HashMap<String, CompiledClassDef>,
    pub(super) module_fields: HashMap<String, Vec<CompiledModuleField>>,
    pub(super) udts: HashMap<String, CompiledUdtDef>,
    pub(super) module_udts: HashMap<(String, String), CompiledUdtDef>,
    pub(super) userforms: HashMap<String, super::VbaUserFormSpec>,
    pub(super) consts: HashMap<String, VbaVal>,
    pub(super) module_consts: HashMap<(String, String), VbaVal>,
}

impl CompiledVbaProject {
    pub(super) fn resolve_module_or_class_proc(
        &self,
        mod_key: &str,
        proc_key: &str,
    ) -> Option<CompiledProc> {
        if let Some(p) = self
            .module_procs
            .get(&(mod_key.to_string(), proc_key.to_string()))
        {
            return Some(p.clone());
        }
        if let Some(cdef) = self.classes.get(mod_key) {
            for k in [
                VbaProcedureKind::Sub,
                VbaProcedureKind::Function,
                VbaProcedureKind::PropertyGet,
                VbaProcedureKind::PropertyLet,
                VbaProcedureKind::PropertySet,
            ] {
                if let Some(p) = cdef.methods.get(&(proc_key.to_string(), k)) {
                    return Some(p.clone());
                }
            }
        }
        None
    }

    pub(super) fn has_standard_module(&self, mod_key: &str) -> bool {
        if self.classes.contains_key(mod_key) || self.userforms.contains_key(mod_key) {
            return false;
        }
        self.module_fields.contains_key(mod_key)
            || self.module_procs.keys().any(|(mk, _)| mk == mod_key)
            || self.module_props.keys().any(|(mk, _, _)| mk == mod_key)
    }
}

pub(super) type CompiledProject = CompiledVbaProject;

type ProcSigParts = (Vec<VbaParamInfo>, Vec<Option<VbaExpr>>, Option<String>);

struct Parser {
    toks: Vec<Tok>,
    tok_lines: Vec<u32>,
    pos: usize,
}

impl Parser {
    fn new(toks: Vec<Tok>, tok_lines: Vec<u32>) -> Self {
        Self {
            toks,
            tok_lines,
            pos: 0,
        }
    }

    fn cur_line(&self) -> u32 {
        self.tok_lines
            .get(self.pos)
            .copied()
            .or_else(|| self.tok_lines.last().copied())
            .unwrap_or(1)
    }

    fn peek(&self) -> &Tok {
        self.toks.get(self.pos).unwrap_or(&Tok::Eof)
    }

    fn peek_n(&self, offset: usize) -> &Tok {
        self.toks.get(self.pos + offset).unwrap_or(&Tok::Eof)
    }

    fn next(&mut self) -> Tok {
        let t = self.peek().clone();
        if self.pos < self.toks.len() {
            self.pos += 1;
        }
        t
    }

    fn is_ident_ci(&self, kw: &str) -> bool {
        matches!(self.peek(), Tok::Ident(s) if s.eq_ignore_ascii_case(kw))
    }

    fn eat_ident_ci(&mut self, kw: &str) -> bool {
        if self.is_ident_ci(kw) {
            self.pos += 1;
            true
        } else {
            false
        }
    }

    fn eat_op(&mut self, op: &str) -> bool {
        if matches!(self.peek(), Tok::Op(s) if s == op) {
            self.pos += 1;
            true
        } else {
            false
        }
    }

    fn skip_seps(&mut self) {
        while matches!(self.peek(), Tok::Newline | Tok::Colon) {
            self.pos += 1;
        }
    }

    fn skip_to_eol(&mut self) {
        while !matches!(self.peek(), Tok::Newline | Tok::Eof) {
            self.pos += 1;
        }
    }

    fn skip_to_stmt_end(&mut self) {
        while !matches!(self.peek(), Tok::Newline | Tok::Colon | Tok::Eof) {
            self.pos += 1;
        }
    }

    fn parse_const_list(&mut self) -> Result<Vec<(String, Option<String>, VbaExpr)>, GridError> {
        let mut items = Vec::new();
        loop {
            let name = match self.next() {
                Tok::Ident(n) => n,
                _ => return Err(GridError::VbaError("expected Const identifier".into())),
            };
            let type_name = if self.eat_ident_ci("As") {
                self.parse_type_name()
            } else {
                None
            };
            if !self.eat_op("=") {
                return Err(GridError::VbaError("expected '=' in Const".into()));
            }
            let val = self.parse_expr()?;
            items.push((name, type_name, val));
            if matches!(self.peek(), Tok::Comma) {
                self.pos += 1;
            } else {
                break;
            }
        }
        Ok(items)
    }

    #[allow(clippy::too_many_arguments)]
    fn parse_header_line(
        &mut self,
        procs: &mut HashMap<String, CompiledProc>,
        pub_consts: &mut HashMap<String, VbaVal>,
        priv_consts: &mut HashMap<String, VbaVal>,
        fields: &mut Vec<CompiledModuleField>,
        implements: &mut Vec<String>,
        events: &mut Vec<CompiledEventDecl>,
        pub_udts: &mut HashMap<String, CompiledUdtDef>,
        priv_udts: &mut HashMap<String, CompiledUdtDef>,
    ) -> Result<(), GridError> {
        loop {
            self.skip_seps();
            if matches!(self.peek(), Tok::Eof) {
                break;
            }
            if self.is_ident_ci("Option") || self.is_ident_ci("Attribute") {
                self.skip_to_eol();
                continue;
            }
            if self.eat_ident_ci("Implements") {
                if let Tok::Ident(iface) = self.next() {
                    implements.push(iface);
                }
                self.skip_to_stmt_end();
                continue;
            }

            let mut saw_declare = false;
            let mut saw_dim = false;
            let mut is_public = true;
            let mut saw_vis = false;
            loop {
                if self.eat_ident_ci("Public") || self.eat_ident_ci("Global") {
                    is_public = true;
                    saw_vis = true;
                    continue;
                }
                if self.eat_ident_ci("Private") {
                    is_public = false;
                    saw_vis = true;
                    continue;
                }
                if self.eat_ident_ci("Friend")
                    || self.eat_ident_ci("Static")
                    || self.eat_ident_ci("PtrSafe")
                {
                    saw_vis = true;
                    continue;
                }
                if self.eat_ident_ci("Dim") {
                    saw_dim = true;
                    is_public = false;
                    continue;
                }
                if self.eat_ident_ci("Declare") {
                    saw_declare = true;
                    let _ = self.eat_ident_ci("PtrSafe");
                    continue;
                }
                break;
            }

            if saw_declare {
                let is_fn = self.eat_ident_ci("Function");
                if !is_fn {
                    let _ = self.eat_ident_ci("Sub");
                }
                if let Tok::Ident(name) = self.next() {
                    let low = name.to_ascii_lowercase();
                    procs.insert(
                        low,
                        CompiledProc {
                            name,
                            module_name: String::new(),
                            kind: if is_fn {
                                VbaProcedureKind::Function
                            } else {
                                VbaProcedureKind::Sub
                            },
                            is_function: is_fn,
                            params: Vec::new(),
                            param_defaults: Vec::new(),
                            return_type: None,
                            ir: Arc::new(Vec::new()),
                            security_block: Some(
                                "External DLL 'Declare' statements are blocked in VBA sandbox"
                                    .into(),
                            ),
                            compile_error: None,
                        },
                    );
                }
                self.skip_to_eol();
                continue;
            }

            if self.eat_ident_ci("Event") {
                if let Tok::Ident(ev_name) = self.next() {
                    events.push(CompiledEventDecl { name: ev_name });
                }
                self.skip_to_stmt_end();
                continue;
            }

            if self.eat_ident_ci("Enum") {
                let enum_public = !saw_vis || is_public;
                let _enum_name = self.next();
                let mut next_val = 0i64;
                loop {
                    self.skip_seps();
                    if matches!(self.peek(), Tok::Eof) {
                        break;
                    }
                    if self.eat_ident_ci("End") {
                        let _ = self.eat_ident_ci("Enum");
                        break;
                    }
                    if let Tok::Ident(member) = self.next() {
                        if self.eat_op("=") {
                            if let Ok(e) = self.parse_expr() {
                                if let Ok(v) = eval_const_expr(&e, priv_consts) {
                                    if let Ok(n) = v.as_i64() {
                                        next_val = n;
                                    }
                                }
                            }
                        }
                        let val = VbaVal::Int(next_val);
                        let key = member.to_ascii_lowercase();
                        priv_consts.insert(key.clone(), val.clone());
                        if enum_public {
                            pub_consts.insert(key, val);
                        }
                        next_val += 1;
                    } else {
                        self.skip_to_eol();
                    }
                }
                continue;
            }

            if self.eat_ident_ci("Const") {
                let const_public = saw_vis && is_public;
                for (name, type_name, expr) in self.parse_const_list()? {
                    let val = eval_const_expr(&expr, priv_consts)?
                        .coerce_to_declared_type(type_name.as_deref())?;
                    let key = name.to_ascii_lowercase();
                    priv_consts.insert(key.clone(), val.clone());
                    if const_public {
                        pub_consts.insert(key, val);
                    }
                }
                continue;
            }

            if self.eat_ident_ci("Type") {
                let udt_public = !saw_vis || is_public;
                if let Tok::Ident(tname) = self.next() {
                    let mut udt_fields = Vec::new();
                    self.skip_to_eol();
                    loop {
                        self.skip_seps();
                        if matches!(self.peek(), Tok::Eof) {
                            break;
                        }
                        if self.eat_ident_ci("End") {
                            let _ = self.eat_ident_ci("Type");
                            self.skip_to_eol();
                            break;
                        }
                        if let Tok::Ident(fname) = self.next() {
                            let mut bound_error: Option<String> = None;
                            let fixed_bounds = if matches!(self.peek(), Tok::LParen) {
                                self.pos += 1;
                                let mut dims = Vec::new();
                                if !matches!(self.peek(), Tok::RParen) {
                                    loop {
                                        let first_opt = self
                                            .parse_expr()
                                            .ok()
                                            .and_then(|e| eval_const_expr(&e, priv_consts).ok())
                                            .and_then(|v| v.as_i64().ok());
                                        let Some(first) = first_opt else {
                                            bound_error = Some(format!(
                                                "invalid array bound in Type '{tname}' field '{fname}'"
                                            ));
                                            self.skip_to_eol();
                                            break;
                                        };
                                        let (lo, hi) = if self.eat_ident_ci("To") {
                                            let upper_opt = self
                                                .parse_expr()
                                                .ok()
                                                .and_then(|e| eval_const_expr(&e, priv_consts).ok())
                                                .and_then(|v| v.as_i64().ok());
                                            let Some(upper) = upper_opt else {
                                                bound_error = Some(format!(
                                                    "invalid upper array bound in Type '{tname}' field '{fname}'"
                                                ));
                                                self.skip_to_eol();
                                                break;
                                            };
                                            (first, upper)
                                        } else {
                                            (0i64, first)
                                        };
                                        if hi < lo {
                                            bound_error = Some(format!(
                                                "invalid array bounds {lo} To {hi} in Type '{tname}' field '{fname}'"
                                            ));
                                        }
                                        dims.push((lo, hi));
                                        if matches!(self.peek(), Tok::Comma) {
                                            self.pos += 1;
                                        } else {
                                            break;
                                        }
                                    }
                                }
                                if matches!(self.peek(), Tok::RParen) {
                                    self.pos += 1;
                                } else if bound_error.is_none() {
                                    bound_error = Some(format!(
                                        "missing ')' in array field '{fname}' of Type '{tname}'"
                                    ));
                                }
                                (!dims.is_empty()).then_some(dims)
                            } else {
                                None
                            };
                            let ftype = if bound_error.is_none() && self.eat_ident_ci("As") {
                                self.parse_type_name()
                            } else {
                                None
                            };
                            udt_fields.push(CompiledUdtField {
                                name: fname,
                                type_name: ftype,
                                fixed_bounds,
                                bound_error,
                            });
                        }
                        self.skip_to_eol();
                    }
                    let ukey = tname.to_ascii_lowercase();
                    let udef = CompiledUdtDef {
                        name: tname,
                        fields: udt_fields,
                    };
                    priv_udts.insert(ukey.clone(), udef.clone());
                    if udt_public {
                        pub_udts.insert(ukey, udef);
                    }
                } else {
                    self.skip_to_eol();
                }
                continue;
            }

            let is_withevents = self.eat_ident_ci("WithEvents");
            if (saw_dim || saw_vis || is_withevents)
                && !self.is_ident_ci("Type")
                && !self.is_ident_ci("Sub")
                && !self.is_ident_ci("Function")
                && !self.is_ident_ci("Property")
                && matches!(self.peek(), Tok::Ident(_))
            {
                if let Ok(specs) = self.parse_dim_list() {
                    for sp in specs {
                        fields.push(CompiledModuleField {
                            name: sp.name,
                            type_name: sp.type_name,
                            is_new: sp.is_new,
                            is_withevents,
                            is_public,
                            has_bounds: sp.bounds.is_some(),
                        });
                    }
                    continue;
                }
            }

            self.skip_to_stmt_end();
        }
        Ok(())
    }

    fn parse_single_proc(&mut self) -> Result<CompiledProc, GridError> {
        self.skip_seps();
        while self.eat_ident_ci("Public")
            || self.eat_ident_ci("Private")
            || self.eat_ident_ci("Friend")
            || self.eat_ident_ci("Global")
            || self.eat_ident_ci("Static")
        {}

        let (kind, is_func) = if self.eat_ident_ci("Function") {
            (VbaProcedureKind::Function, true)
        } else if self.eat_ident_ci("Sub") {
            (VbaProcedureKind::Sub, false)
        } else if self.eat_ident_ci("Property") {
            if self.eat_ident_ci("Get") {
                (VbaProcedureKind::PropertyGet, true)
            } else if self.eat_ident_ci("Set") {
                (VbaProcedureKind::PropertySet, false)
            } else {
                let _ = self.eat_ident_ci("Let");
                (VbaProcedureKind::PropertyLet, false)
            }
        } else {
            return Err(GridError::VbaError(
                "expected Function, Sub, or Property".into(),
            ));
        };

        let proc_name = match self.next() {
            Tok::Ident(n) => n,
            other => {
                return Err(GridError::VbaError(format!(
                    "expected procedure name, got {other:?}"
                )))
            }
        };
        let (params, param_defaults, return_type) = self.parse_proc_sig()?;
        self.skip_seps();

        let body = self.parse_block_until(&["End"])?;
        if self.eat_ident_ci("End") {
            let _ = self.eat_ident_ci("Function")
                || self.eat_ident_ci("Sub")
                || self.eat_ident_ci("Property");
        }
        self.skip_to_eol();

        let (ir, compile_error) = match lower_proc_body(&body) {
            Ok(ops) => (Arc::new(ops), None),
            Err(e) => (Arc::new(Vec::new()), Some(e.to_string())),
        };

        Ok(CompiledProc {
            name: proc_name,
            module_name: String::new(),
            kind,
            is_function: is_func,
            params,
            param_defaults,
            return_type,
            ir,
            security_block: None,
            compile_error,
        })
    }

    fn parse_type_name(&mut self) -> Option<String> {
        self.parse_type_name_with_new().1
    }

    fn parse_type_name_with_new(&mut self) -> (bool, Option<String>) {
        let is_new = self.eat_ident_ci("New");
        if let Tok::Ident(first) = self.next() {
            let mut full = first;
            while matches!(self.peek(), Tok::Dot) {
                self.pos += 1;
                if let Tok::Ident(sub) = self.next() {
                    full.push('.');
                    full.push_str(&sub);
                }
            }
            (is_new, Some(full))
        } else {
            (is_new, None)
        }
    }

    fn parse_proc_sig(&mut self) -> Result<ProcSigParts, GridError> {
        let mut params = Vec::new();
        let mut defaults = Vec::new();
        if matches!(self.peek(), Tok::LParen) {
            self.pos += 1;
            if !matches!(self.peek(), Tok::RParen) {
                loop {
                    let mut optional = false;
                    let mut by_val = false;
                    let mut by_ref = false;
                    let mut param_array = false;
                    loop {
                        if self.eat_ident_ci("Optional") {
                            optional = true;
                        } else if self.eat_ident_ci("ByVal") {
                            by_val = true;
                        } else if self.eat_ident_ci("ByRef") {
                            by_ref = true;
                        } else if self.eat_ident_ci("ParamArray") {
                            param_array = true;
                        } else {
                            break;
                        }
                    }
                    if !by_val && !by_ref {
                        by_ref = true;
                    }
                    let pname = match self.next() {
                        Tok::Ident(n) => n,
                        other => {
                            return Err(GridError::VbaError(format!(
                                "expected parameter name, got {other:?}"
                            )))
                        }
                    };
                    if matches!(self.peek(), Tok::LParen) && matches!(self.peek_n(1), Tok::RParen) {
                        self.pos += 2;
                    }
                    let type_name = if self.eat_ident_ci("As") {
                        self.parse_type_name()
                    } else {
                        None
                    };
                    let def_expr = if self.eat_op("=") {
                        Some(self.parse_expr()?)
                    } else {
                        None
                    };
                    params.push(VbaParamInfo {
                        name: pname,
                        by_val,
                        by_ref,
                        optional,
                        param_array,
                        type_name,
                        default_value: None,
                    });
                    defaults.push(def_expr);
                    if matches!(self.peek(), Tok::Comma) {
                        self.pos += 1;
                    } else {
                        break;
                    }
                }
            }
            if matches!(self.peek(), Tok::RParen) {
                self.pos += 1;
            }
        }
        let return_type = if self.eat_ident_ci("As") {
            let rt = self.parse_type_name();
            if matches!(self.peek(), Tok::LParen) && matches!(self.peek_n(1), Tok::RParen) {
                self.pos += 2;
            }
            rt
        } else {
            None
        };
        Ok((params, defaults, return_type))
    }

    fn is_end_marker(&self, stop_words: &[&str]) -> bool {
        if matches!(self.peek(), Tok::Eof) {
            return true;
        }
        for sw in stop_words {
            if self.is_ident_ci(sw) {
                if *sw == "End" {
                    // Distinguish `End If` / `End Select` / `End Function` / `End Sub`
                    return true;
                }
                return true;
            }
        }
        false
    }

    fn parse_block_until(&mut self, stop_words: &[&str]) -> Result<Vec<SpannedStmt>, GridError> {
        let mut stmts = Vec::new();
        loop {
            self.skip_seps();
            if self.is_end_marker(stop_words) {
                break;
            }
            let stmt_line = self.cur_line();
            if let Some(st) = self.parse_stmt()? {
                stmts.push(SpannedStmt {
                    line: stmt_line,
                    stmt: st,
                });
            }
        }
        Ok(stmts)
    }

    fn parse_single_line_stmts(
        &mut self,
        stop_on_else: bool,
    ) -> Result<Vec<SpannedStmt>, GridError> {
        let mut stmts = Vec::new();
        loop {
            while matches!(self.peek(), Tok::Colon) {
                self.pos += 1;
            }
            if matches!(self.peek(), Tok::Newline | Tok::Eof) {
                break;
            }
            if stop_on_else && self.is_ident_ci("Else") {
                break;
            }
            let stmt_line = self.cur_line();
            if let Some(st) = self.parse_stmt()? {
                stmts.push(SpannedStmt {
                    line: stmt_line,
                    stmt: st,
                });
            }
        }
        Ok(stmts)
    }

    fn parse_stmt(&mut self) -> Result<Option<VbaStmt>, GridError> {
        if self.eat_ident_ci("Dim") || self.eat_ident_ci("Static") {
            let specs = self.parse_dim_list()?;
            return Ok(Some(VbaStmt::Dim(specs)));
        }
        if self.eat_ident_ci("ReDim") {
            let preserve = self.eat_ident_ci("Preserve");
            let specs = self.parse_dim_list()?;
            return Ok(Some(VbaStmt::ReDim {
                preserve,
                dims: specs,
            }));
        }
        if self.eat_ident_ci("Const") {
            return Ok(Some(VbaStmt::Const(self.parse_const_list()?)));
        }
        if self.eat_ident_ci("Open") {
            self.skip_to_stmt_end();
            return Ok(Some(VbaStmt::SecurityViolation(
                "File I/O 'Open' statement is blocked in VBA sandbox".into(),
            )));
        }
        if self.eat_ident_ci("Kill")
            || self.eat_ident_ci("MkDir")
            || self.eat_ident_ci("RmDir")
            || self.eat_ident_ci("ChDir")
            || self.eat_ident_ci("ChDrive")
            || self.eat_ident_ci("FileCopy")
            || self.eat_ident_ci("SendKeys")
            || self.eat_ident_ci("SetAttr")
            || self.eat_ident_ci("SaveSetting")
            || self.eat_ident_ci("DeleteSetting")
            || self.eat_ident_ci("AppActivate")
        {
            let kw = match self.toks.get(self.pos.saturating_sub(1)) {
                Some(Tok::Ident(k)) => k.clone(),
                _ => "OS".to_string(),
            };
            self.skip_to_stmt_end();
            return Ok(Some(VbaStmt::SecurityViolation(format!(
                "OS/file statement '{kw}' is blocked in VBA sandbox"
            ))));
        }
        let is_file_kw_hash =
            (self.is_ident_ci("Close") || self.is_ident_ci("Print") || self.is_ident_ci("Write"))
                && matches!(self.peek_n(1), Tok::Hash);
        let is_line_input = self.is_ident_ci("Line")
            && matches!(self.peek_n(1), Tok::Ident(k) if k.eq_ignore_ascii_case("Input"));
        if is_file_kw_hash || is_line_input {
            self.skip_to_stmt_end();
            return Ok(Some(VbaStmt::SecurityViolation(
                "File I/O statement is blocked in VBA sandbox".into(),
            )));
        }
        if self.is_ident_ci("Application")
            && matches!(self.peek_n(1), Tok::Dot)
            && matches!(self.peek_n(2), Tok::Ident(m) if m.eq_ignore_ascii_case("Volatile"))
        {
            self.pos += 3;
            if matches!(self.peek(), Tok::LParen) {
                let _ = self.parse_arg_list()?;
            } else if !matches!(self.peek(), Tok::Newline | Tok::Colon | Tok::Eof)
                && !self.is_ident_ci("Else")
            {
                let _ = self.parse_expr()?;
            }
            return Ok(Some(VbaStmt::NoOp));
        }
        if self.eat_ident_ci("Stop") {
            return Ok(Some(VbaStmt::Stop));
        }
        if self.eat_ident_ci("On") {
            let _ = self.eat_ident_ci("Local");
            if self.eat_ident_ci("Error") {
                if self.eat_ident_ci("Resume") {
                    let _ = self.eat_ident_ci("Next");
                    return Ok(Some(VbaStmt::OnError(OnErrorMode::ResumeNext)));
                }
                if self.eat_ident_ci("GoTo") {
                    if self.eat_op("-") {
                        let _ = self.next();
                        return Ok(Some(VbaStmt::OnError(OnErrorMode::None)));
                    }
                    if let Tok::Number(n, _) = self.peek() {
                        if (*n as i64) == 0 {
                            self.pos += 1;
                            return Ok(Some(VbaStmt::OnError(OnErrorMode::None)));
                        }
                    }
                    if let Tok::Ident(lbl) = self.next() {
                        return Ok(Some(VbaStmt::OnError(OnErrorMode::GoToLabel(lbl))));
                    }
                }
            }
            self.skip_to_stmt_end();
            return Ok(Some(VbaStmt::NoOp));
        }
        if self.eat_ident_ci("Resume") {
            if self.eat_ident_ci("Next") {
                return Ok(Some(VbaStmt::Resume(ResumeKind::Next)));
            }
            if matches!(self.peek(), Tok::Newline | Tok::Colon | Tok::Eof)
                || self.is_ident_ci("Else")
            {
                return Ok(Some(VbaStmt::Resume(ResumeKind::Retry)));
            }
            if let Tok::Ident(lbl) = self.next() {
                return Ok(Some(VbaStmt::Resume(ResumeKind::Label(lbl))));
            }
            return Ok(Some(VbaStmt::Resume(ResumeKind::Retry)));
        }
        if self.eat_ident_ci("GoTo") {
            if let Tok::Ident(lbl) = self.next() {
                return Ok(Some(VbaStmt::GoTo(lbl)));
            }
            return Err(GridError::VbaError("expected label after GoTo".into()));
        }
        if self.eat_ident_ci("GoSub") {
            if let Tok::Ident(lbl) = self.next() {
                return Ok(Some(VbaStmt::GoSub(lbl)));
            }
            return Err(GridError::VbaError("expected label after GoSub".into()));
        }
        if self.eat_ident_ci("Return") {
            return Ok(Some(VbaStmt::GoSubReturn));
        }
        if self.eat_ident_ci("With") {
            let target = self.parse_expr()?;
            let body = self.parse_block_until(&["End"])?;
            if self.eat_ident_ci("End") {
                let _ = self.eat_ident_ci("With");
            }
            return Ok(Some(VbaStmt::With { target, body }));
        }
        if self.eat_ident_ci("RaiseEvent") {
            let ev_name = match self.next() {
                Tok::Ident(n) => n,
                _ => {
                    return Err(GridError::VbaError(
                        "expected event name after RaiseEvent".into(),
                    ))
                }
            };
            let args = if matches!(self.peek(), Tok::LParen) {
                self.parse_arg_list()?
            } else {
                self.parse_stmt_args_no_parens()?
            };
            return Ok(Some(VbaStmt::RaiseEvent {
                name: ev_name,
                args,
            }));
        }
        if self.eat_ident_ci("Exit") {
            if self.eat_ident_ci("Function")
                || self.eat_ident_ci("Sub")
                || self.eat_ident_ci("Property")
            {
                return Ok(Some(VbaStmt::ExitProc));
            }
            if self.eat_ident_ci("For") {
                return Ok(Some(VbaStmt::ExitFor));
            }
            if self.eat_ident_ci("Do") {
                return Ok(Some(VbaStmt::ExitDo));
            }
            return Ok(Some(VbaStmt::ExitProc));
        }
        if self.eat_ident_ci("If") {
            return Ok(Some(self.parse_if_stmt()?));
        }
        if self.eat_ident_ci("Select") {
            let _ = self.eat_ident_ci("Case");
            return Ok(Some(self.parse_select_stmt()?));
        }
        if self.eat_ident_ci("For") {
            if self.eat_ident_ci("Each") {
                return Ok(Some(self.parse_for_each_stmt()?));
            }
            return Ok(Some(self.parse_for_stmt()?));
        }
        if self.eat_ident_ci("Do") {
            return Ok(Some(self.parse_do_stmt()?));
        }
        if self.eat_ident_ci("While") {
            let cond = self.parse_expr()?;
            let body = self.parse_block_until(&["Wend"])?;
            let _ = self.eat_ident_ci("Wend");
            return Ok(Some(VbaStmt::WhileLoop { cond, body }));
        }
        if self.eat_ident_ci("Set") {
            let target_expr = self.parse_postfix()?;
            if !self.eat_op("=") {
                return Err(GridError::VbaError("expected '=' in Set assignment".into()));
            }
            let val = self.parse_expr()?;
            return match target_expr {
                VbaExpr::Var(target) => Ok(Some(VbaStmt::SetVar { name: target, val })),
                VbaExpr::Member { obj, member, args } => Ok(Some(VbaStmt::AssignMember {
                    obj: *obj,
                    member,
                    args,
                    val,
                    is_set: true,
                })),
                VbaExpr::WithMember { member, args } => Ok(Some(VbaStmt::AssignMember {
                    obj: VbaExpr::WithMember { member, args },
                    member: String::new(),
                    args: None,
                    val,
                    is_set: true,
                })),
                _ => Err(GridError::VbaError("invalid Set target".into())),
            };
        }
        if self.eat_ident_ci("Unload") {
            let target = self.parse_expr()?;
            return Ok(Some(VbaStmt::Unload(target)));
        }
        if self.eat_ident_ci("Call") {
            let name = match self.next() {
                Tok::Ident(n) => n,
                _ => {
                    return Err(GridError::VbaError(
                        "expected procedure name after Call".into(),
                    ))
                }
            };
            if is_blocked_external_name(&name.to_ascii_lowercase()) {
                self.skip_to_stmt_end();
                return Ok(Some(VbaStmt::SecurityViolation(format!(
                    "External function '{name}' is blocked in VBA sandbox"
                ))));
            }
            let has_parens = matches!(self.peek(), Tok::LParen);
            let args = if has_parens {
                self.parse_arg_list()?
            } else {
                Vec::new()
            };
            if matches!(self.peek(), Tok::Dot) {
                let first = if has_parens {
                    VbaExpr::CallOrIndex {
                        name: name.clone(),
                        args: args.clone(),
                    }
                } else {
                    VbaExpr::Var(name.clone())
                };
                let expr = self.parse_postfix_from(first)?;
                if let VbaExpr::Member {
                    obj,
                    member,
                    args: margs,
                } = expr
                {
                    return Ok(Some(VbaStmt::CallMember {
                        obj: *obj,
                        member,
                        args: margs.unwrap_or_default(),
                    }));
                }
            }
            return Ok(Some(VbaStmt::CallStmt { name, args }));
        }

        // Unqualified `.Member` inside `With ... End With`
        if matches!(self.peek(), Tok::Dot) {
            let target_expr = self.parse_postfix()?;
            if let VbaExpr::SecurityViolation(msg) = target_expr {
                self.skip_to_stmt_end();
                return Ok(Some(VbaStmt::SecurityViolation(msg)));
            }
            if self.eat_op("=") {
                let val = self.parse_expr()?;
                return match target_expr {
                    VbaExpr::Member { obj, member, args } => Ok(Some(VbaStmt::AssignMember {
                        obj: *obj,
                        member,
                        args,
                        val,
                        is_set: false,
                    })),
                    VbaExpr::WithMember { member, args } => Ok(Some(VbaStmt::AssignMember {
                        obj: VbaExpr::WithMember { member, args },
                        member: String::new(),
                        args: None,
                        val,
                        is_set: false,
                    })),
                    _ => Err(GridError::VbaError("invalid With assignment target".into())),
                };
            }
            return match target_expr {
                VbaExpr::Member { obj, member, args } => {
                    let final_args = if let Some(a) = args {
                        a
                    } else {
                        self.parse_stmt_args_no_parens()?
                    };
                    Ok(Some(VbaStmt::CallMember {
                        obj: *obj,
                        member,
                        args: final_args,
                    }))
                }
                VbaExpr::WithMember { member, args } => {
                    let final_args = if let Some(a) = args {
                        a
                    } else {
                        self.parse_stmt_args_no_parens()?
                    };
                    Ok(Some(VbaStmt::CallMember {
                        obj: VbaExpr::WithMember { member, args: None },
                        member: String::new(),
                        args: final_args,
                    }))
                }
                _ => Err(GridError::VbaError("invalid With statement".into())),
            };
        }

        // Label (`MyLabel:`) vs assignment / call
        if matches!(self.peek(), Tok::Ident(_)) && matches!(self.peek_n(1), Tok::Colon) {
            let Tok::Ident(lbl) = self.next() else {
                unreachable!();
            };
            self.pos += 1; // consume ':'
            return Ok(Some(VbaStmt::Label(lbl)));
        }

        // Assignment (`x = ...`, `arr(i, j) = ...`, `Range("A1").Value = ...`),
        // member call (`Debug.Print x`, `Range("A1").ClearContents`), or sub call (`SubName arg1, arg2`)
        let ident = match self.next() {
            Tok::Ident(n) => n,
            other => {
                return Err(GridError::VbaError(format!(
                    "unexpected token {other:?} in VBA statement"
                )))
            }
        };
        if is_blocked_external_name(&ident.to_ascii_lowercase()) {
            self.skip_to_stmt_end();
            return Ok(Some(VbaStmt::SecurityViolation(format!(
                "External call '{ident}' is blocked in VBA sandbox"
            ))));
        }
        if self.eat_op("=") {
            let val = self.parse_expr()?;
            return Ok(Some(VbaStmt::AssignVar { name: ident, val }));
        }
        if matches!(self.peek(), Tok::LParen | Tok::Dot) {
            let first = if matches!(self.peek(), Tok::LParen) {
                let mut args = self.parse_arg_list()?;
                if !matches!(self.peek(), Tok::Dot) && !self.eat_op("=") {
                    if args.len() == 1 {
                        if let Some(inner) = args[0].take() {
                            args[0] = Some(VbaExpr::Grouped(Box::new(inner)));
                        }
                    }
                    return Ok(Some(VbaStmt::CallStmt { name: ident, args }));
                }
                if !matches!(self.peek(), Tok::Dot) {
                    let rhs = self.parse_expr()?;
                    if ident.eq_ignore_ascii_case("range") || ident.eq_ignore_ascii_case("cells") {
                        return Ok(Some(VbaStmt::AssignMember {
                            obj: VbaExpr::CallOrIndex { name: ident, args },
                            member: "Value".into(),
                            args: None,
                            val: rhs,
                            is_set: false,
                        }));
                    }
                    let mut idx_exprs = Vec::with_capacity(args.len());
                    for a in args {
                        idx_exprs.push(a.ok_or_else(|| {
                            GridError::VbaError("omitted array index in assignment".into())
                        })?);
                    }
                    return Ok(Some(VbaStmt::AssignIndex {
                        name: ident,
                        indices: idx_exprs,
                        val: rhs,
                    }));
                }
                VbaExpr::CallOrIndex { name: ident, args }
            } else {
                VbaExpr::Var(ident)
            };

            let target_expr = self.parse_postfix_from(first)?;
            if let VbaExpr::SecurityViolation(msg) = target_expr {
                self.skip_to_stmt_end();
                return Ok(Some(VbaStmt::SecurityViolation(msg)));
            }
            if self.eat_op("=") {
                let val = self.parse_expr()?;
                return match target_expr {
                    VbaExpr::Member { obj, member, args } => Ok(Some(VbaStmt::AssignMember {
                        obj: *obj,
                        member,
                        args,
                        val,
                        is_set: false,
                    })),
                    _ => Err(GridError::VbaError("invalid assignment target".into())),
                };
            }
            if let VbaExpr::Member { obj, member, args } = target_expr {
                let final_args = if let Some(a) = args {
                    a
                } else {
                    self.parse_stmt_args_no_parens()?
                };
                return Ok(Some(VbaStmt::CallMember {
                    obj: *obj,
                    member,
                    args: final_args,
                }));
            }
            return Err(GridError::VbaError(
                "invalid VBA statement expression".into(),
            ));
        }

        // Statement-form sub call without parens: `Foo 1, 2` / `MsgBox "Hello"`
        let args = self.parse_stmt_args_no_parens()?;
        Ok(Some(VbaStmt::CallStmt { name: ident, args }))
    }

    fn parse_call_arg_expr(&mut self) -> Result<VbaExpr, GridError> {
        if matches!(self.peek(), Tok::Ident(_))
            && matches!(self.peek_n(1), Tok::Colon)
            && matches!(self.peek_n(2), Tok::Op(s) if s == "=")
        {
            let Tok::Ident(arg_name) = self.next() else {
                unreachable!();
            };
            self.pos += 2; // ':' and '='
            let val = self.parse_expr()?;
            return Ok(VbaExpr::NamedArg {
                name: arg_name,
                val: Box::new(val),
            });
        }
        self.parse_expr()
    }

    fn parse_stmt_args_no_parens(&mut self) -> Result<Vec<Option<VbaExpr>>, GridError> {
        let mut args = Vec::new();
        while !matches!(self.peek(), Tok::Newline | Tok::Colon | Tok::Eof)
            && !self.is_ident_ci("Else")
        {
            if matches!(self.peek(), Tok::Comma) {
                args.push(None);
                self.pos += 1;
                continue;
            }
            args.push(Some(self.parse_call_arg_expr()?));
            if matches!(self.peek(), Tok::Comma) {
                self.pos += 1;
            } else {
                break;
            }
        }
        Ok(args)
    }

    fn parse_dim_list(&mut self) -> Result<Vec<DimSpec>, GridError> {
        let mut specs = Vec::new();
        loop {
            let name = match self.next() {
                Tok::Ident(n) => n,
                _ => return Err(GridError::VbaError("expected variable name in Dim".into())),
            };
            let bounds = if matches!(self.peek(), Tok::LParen) {
                self.pos += 1;
                let mut dims = Vec::new();
                if !matches!(self.peek(), Tok::RParen) {
                    loop {
                        let first = self.parse_expr()?;
                        if self.eat_ident_ci("To") {
                            let upper = self.parse_expr()?;
                            dims.push((Some(first), upper));
                        } else {
                            dims.push((None, first));
                        }
                        if matches!(self.peek(), Tok::Comma) {
                            self.pos += 1;
                        } else {
                            break;
                        }
                    }
                }
                if matches!(self.peek(), Tok::RParen) {
                    self.pos += 1;
                }
                Some(dims)
            } else {
                None
            };
            let (is_new, type_name) = if self.eat_ident_ci("As") {
                self.parse_type_name_with_new()
            } else {
                (false, None)
            };
            specs.push(DimSpec {
                name,
                bounds,
                type_name,
                is_new,
            });
            if matches!(self.peek(), Tok::Comma) {
                self.pos += 1;
            } else {
                break;
            }
        }
        Ok(specs)
    }

    fn parse_if_stmt(&mut self) -> Result<VbaStmt, GridError> {
        let first_cond = self.parse_expr()?;
        if !self.eat_ident_ci("Then") {
            return Err(GridError::VbaError(
                "expected 'Then' after If condition".into(),
            ));
        }
        if !matches!(self.peek(), Tok::Newline | Tok::Eof) {
            // Single-line If
            let then_stmts = self.parse_single_line_stmts(true)?;
            let else_stmts = if self.eat_ident_ci("Else") {
                self.parse_single_line_stmts(false)?
            } else {
                Vec::new()
            };
            return Ok(VbaStmt::If {
                branches: vec![(first_cond, then_stmts)],
                else_body: else_stmts,
            });
        }

        // Multi-line If
        let mut branches = Vec::new();
        let first_body = self.parse_block_until(&["ElseIf", "Else", "End"])?;
        branches.push((first_cond, first_body));

        while self.eat_ident_ci("ElseIf") {
            let cond = self.parse_expr()?;
            if !self.eat_ident_ci("Then") {
                return Err(GridError::VbaError("expected 'Then' after ElseIf".into()));
            }
            let body = self.parse_block_until(&["ElseIf", "Else", "End"])?;
            branches.push((cond, body));
        }

        let else_body = if self.eat_ident_ci("Else") {
            self.parse_block_until(&["End"])?
        } else {
            Vec::new()
        };

        if self.eat_ident_ci("End") {
            let _ = self.eat_ident_ci("If");
        }
        Ok(VbaStmt::If {
            branches,
            else_body,
        })
    }

    fn parse_select_stmt(&mut self) -> Result<VbaStmt, GridError> {
        let scrutinee = self.parse_expr()?;
        self.skip_seps();
        let mut cases = Vec::new();
        let mut else_body = Vec::new();

        while !matches!(self.peek(), Tok::Eof) {
            self.skip_seps();
            if self.eat_ident_ci("End") {
                let _ = self.eat_ident_ci("Select");
                break;
            }
            if !self.eat_ident_ci("Case") {
                return Err(GridError::VbaError(
                    "expected 'Case' inside Select Case".into(),
                ));
            }
            if self.eat_ident_ci("Else") {
                else_body = self.parse_block_until(&["Case", "End"])?;
                continue;
            }
            let mut conds = Vec::new();
            loop {
                if self.eat_ident_ci("Is") {
                    let op = match self.next() {
                        Tok::Op(s) => s,
                        other => {
                            return Err(GridError::VbaError(format!(
                                "expected comparison operator after Case Is, got {other:?}"
                            )))
                        }
                    };
                    let rhs = self.parse_expr()?;
                    conds.push(CaseCond::Is(op, rhs));
                } else {
                    let e1 = self.parse_expr()?;
                    if self.eat_ident_ci("To") {
                        let e2 = self.parse_expr()?;
                        conds.push(CaseCond::Range(e1, e2));
                    } else {
                        conds.push(CaseCond::Value(e1));
                    }
                }
                if matches!(self.peek(), Tok::Comma) {
                    self.pos += 1;
                } else {
                    break;
                }
            }
            let body = self.parse_block_until(&["Case", "End"])?;
            cases.push((conds, body));
        }

        Ok(VbaStmt::SelectCase {
            scrutinee,
            cases,
            else_body,
        })
    }

    fn parse_for_stmt(&mut self) -> Result<VbaStmt, GridError> {
        let var = match self.next() {
            Tok::Ident(n) => n,
            _ => return Err(GridError::VbaError("expected loop variable in For".into())),
        };
        if !self.eat_op("=") {
            return Err(GridError::VbaError("expected '=' in For loop".into()));
        }
        let start = self.parse_expr()?;
        if !self.eat_ident_ci("To") {
            return Err(GridError::VbaError("expected 'To' in For loop".into()));
        }
        let end = self.parse_expr()?;
        let step = if self.eat_ident_ci("Step") {
            Some(self.parse_expr()?)
        } else {
            None
        };
        let body = self.parse_block_until(&["Next"])?;
        if self.eat_ident_ci("Next") && matches!(self.peek(), Tok::Ident(_)) {
            self.pos += 1;
        }
        Ok(VbaStmt::For {
            var,
            start,
            end,
            step,
            body,
        })
    }

    fn parse_for_each_stmt(&mut self) -> Result<VbaStmt, GridError> {
        let var = match self.next() {
            Tok::Ident(n) => n,
            _ => {
                return Err(GridError::VbaError(
                    "expected loop variable in For Each".into(),
                ))
            }
        };
        if !self.eat_ident_ci("In") {
            return Err(GridError::VbaError("expected 'In' in For Each".into()));
        }
        let iterable = self.parse_expr()?;
        let body = self.parse_block_until(&["Next"])?;
        if self.eat_ident_ci("Next") && matches!(self.peek(), Tok::Ident(_)) {
            self.pos += 1;
        }
        Ok(VbaStmt::ForEach {
            var,
            iterable,
            body,
        })
    }

    fn parse_do_stmt(&mut self) -> Result<VbaStmt, GridError> {
        let pre_cond = if self.eat_ident_ci("While") {
            Some((false, self.parse_expr()?))
        } else if self.eat_ident_ci("Until") {
            Some((true, self.parse_expr()?))
        } else {
            None
        };
        let body = self.parse_block_until(&["Loop"])?;
        let _ = self.eat_ident_ci("Loop");
        let post_cond = if pre_cond.is_none() {
            if self.eat_ident_ci("While") {
                Some((false, self.parse_expr()?))
            } else if self.eat_ident_ci("Until") {
                Some((true, self.parse_expr()?))
            } else {
                None
            }
        } else {
            None
        };
        Ok(VbaStmt::DoLoop {
            pre_cond,
            post_cond,
            body,
        })
    }

    fn parse_arg_list(&mut self) -> Result<Vec<Option<VbaExpr>>, GridError> {
        self.pos += 1; // eat '('
        let mut args = Vec::new();
        if matches!(self.peek(), Tok::RParen) {
            self.pos += 1;
            return Ok(args);
        }
        loop {
            if matches!(self.peek(), Tok::Comma) {
                args.push(None);
                self.pos += 1;
            } else if matches!(self.peek(), Tok::RParen) {
                args.push(None);
                self.pos += 1;
                break;
            } else {
                args.push(Some(self.parse_call_arg_expr()?));
                if matches!(self.peek(), Tok::Comma) {
                    self.pos += 1;
                } else if matches!(self.peek(), Tok::RParen) {
                    self.pos += 1;
                    break;
                } else {
                    return Err(GridError::VbaError(
                        "expected ',' or ')' in argument list".into(),
                    ));
                }
            }
        }
        Ok(args)
    }

    fn parse_expr(&mut self) -> Result<VbaExpr, GridError> {
        self.parse_xor()
    }

    fn parse_xor(&mut self) -> Result<VbaExpr, GridError> {
        let mut lhs = self.parse_or()?;
        while self.eat_ident_ci("Xor") {
            let rhs = self.parse_or()?;
            lhs = VbaExpr::Binary {
                op: "xor".into(),
                lhs: Box::new(lhs),
                rhs: Box::new(rhs),
            };
        }
        Ok(lhs)
    }

    fn parse_or(&mut self) -> Result<VbaExpr, GridError> {
        let mut lhs = self.parse_and()?;
        while self.eat_ident_ci("Or") {
            let rhs = self.parse_and()?;
            lhs = VbaExpr::Binary {
                op: "or".into(),
                lhs: Box::new(lhs),
                rhs: Box::new(rhs),
            };
        }
        Ok(lhs)
    }

    fn parse_and(&mut self) -> Result<VbaExpr, GridError> {
        let mut lhs = self.parse_not()?;
        while self.eat_ident_ci("And") {
            let rhs = self.parse_not()?;
            lhs = VbaExpr::Binary {
                op: "and".into(),
                lhs: Box::new(lhs),
                rhs: Box::new(rhs),
            };
        }
        Ok(lhs)
    }

    fn parse_not(&mut self) -> Result<VbaExpr, GridError> {
        if self.eat_ident_ci("Not") {
            let rhs = self.parse_not()?;
            return Ok(VbaExpr::Unary {
                op: "not".into(),
                rhs: Box::new(rhs),
            });
        }
        self.parse_cmp()
    }

    fn parse_cmp(&mut self) -> Result<VbaExpr, GridError> {
        let mut lhs = self.parse_concat()?;
        loop {
            let op_opt = match self.peek() {
                Tok::Op(s) if matches!(s.as_str(), "=" | "<>" | "<" | "<=" | ">" | ">=") => {
                    Some(s.clone())
                }
                Tok::Ident(s) if s.eq_ignore_ascii_case("Like") => Some("like".to_string()),
                Tok::Ident(s) if s.eq_ignore_ascii_case("Is") => Some("is".to_string()),
                _ => None,
            };
            let Some(op) = op_opt else {
                break;
            };
            self.pos += 1;
            let rhs = self.parse_concat()?;
            lhs = VbaExpr::Binary {
                op,
                lhs: Box::new(lhs),
                rhs: Box::new(rhs),
            };
        }
        Ok(lhs)
    }

    fn parse_concat(&mut self) -> Result<VbaExpr, GridError> {
        let mut lhs = self.parse_add()?;
        while self.eat_op("&") {
            let rhs = self.parse_add()?;
            lhs = VbaExpr::Binary {
                op: "&".into(),
                lhs: Box::new(lhs),
                rhs: Box::new(rhs),
            };
        }
        Ok(lhs)
    }

    fn parse_add(&mut self) -> Result<VbaExpr, GridError> {
        let mut lhs = self.parse_mod()?;
        loop {
            if self.eat_op("+") {
                let rhs = self.parse_mod()?;
                lhs = VbaExpr::Binary {
                    op: "+".into(),
                    lhs: Box::new(lhs),
                    rhs: Box::new(rhs),
                };
            } else if self.eat_op("-") {
                let rhs = self.parse_mod()?;
                lhs = VbaExpr::Binary {
                    op: "-".into(),
                    lhs: Box::new(lhs),
                    rhs: Box::new(rhs),
                };
            } else {
                break;
            }
        }
        Ok(lhs)
    }

    fn parse_mod(&mut self) -> Result<VbaExpr, GridError> {
        let mut lhs = self.parse_idiv()?;
        while self.eat_ident_ci("Mod") {
            let rhs = self.parse_idiv()?;
            lhs = VbaExpr::Binary {
                op: "mod".into(),
                lhs: Box::new(lhs),
                rhs: Box::new(rhs),
            };
        }
        Ok(lhs)
    }

    fn parse_idiv(&mut self) -> Result<VbaExpr, GridError> {
        let mut lhs = self.parse_mul()?;
        while self.eat_op("\\") {
            let rhs = self.parse_mul()?;
            lhs = VbaExpr::Binary {
                op: "\\".into(),
                lhs: Box::new(lhs),
                rhs: Box::new(rhs),
            };
        }
        Ok(lhs)
    }

    fn parse_mul(&mut self) -> Result<VbaExpr, GridError> {
        let mut lhs = self.parse_unary()?;
        loop {
            if self.eat_op("*") {
                let rhs = self.parse_unary()?;
                lhs = VbaExpr::Binary {
                    op: "*".into(),
                    lhs: Box::new(lhs),
                    rhs: Box::new(rhs),
                };
            } else if self.eat_op("/") {
                let rhs = self.parse_unary()?;
                lhs = VbaExpr::Binary {
                    op: "/".into(),
                    lhs: Box::new(lhs),
                    rhs: Box::new(rhs),
                };
            } else {
                break;
            }
        }
        Ok(lhs)
    }

    fn parse_unary(&mut self) -> Result<VbaExpr, GridError> {
        if self.eat_op("-") {
            return Ok(VbaExpr::Unary {
                op: "-".into(),
                rhs: Box::new(self.parse_unary()?),
            });
        }
        if self.eat_op("+") {
            return self.parse_unary();
        }
        self.parse_pow()
    }

    fn parse_pow(&mut self) -> Result<VbaExpr, GridError> {
        let base = self.parse_postfix()?;
        if self.eat_op("^") {
            let exp = self.parse_unary()?;
            Ok(VbaExpr::Binary {
                op: "^".into(),
                lhs: Box::new(base),
                rhs: Box::new(exp),
            })
        } else {
            Ok(base)
        }
    }

    fn parse_postfix(&mut self) -> Result<VbaExpr, GridError> {
        let expr = self.parse_primary()?;
        self.parse_postfix_from(expr)
    }

    fn parse_postfix_from(&mut self, mut expr: VbaExpr) -> Result<VbaExpr, GridError> {
        loop {
            if matches!(self.peek(), Tok::Dot) {
                self.pos += 1;
                let member = match self.next() {
                    Tok::Ident(m) => m,
                    _ => {
                        return Err(GridError::VbaError(
                            "expected member identifier after '.'".into(),
                        ))
                    }
                };
                if is_blocked_external_name(&member.to_ascii_lowercase()) {
                    return Ok(VbaExpr::SecurityViolation(format!(
                        "External member '{member}' is blocked in VBA sandbox"
                    )));
                }
                let args = if matches!(self.peek(), Tok::LParen) {
                    Some(self.parse_arg_list()?)
                } else {
                    None
                };
                expr = VbaExpr::Member {
                    obj: Box::new(expr),
                    member,
                    args,
                };
            } else if matches!(self.peek(), Tok::LParen)
                && matches!(
                    expr,
                    VbaExpr::CallOrIndex { .. }
                        | VbaExpr::Member { args: Some(_), .. }
                        | VbaExpr::Grouped(_)
                )
            {
                let args = self.parse_arg_list()?;
                expr = VbaExpr::Member {
                    obj: Box::new(expr),
                    member: String::new(),
                    args: Some(args),
                };
            } else {
                break;
            }
        }
        Ok(expr)
    }

    fn parse_primary(&mut self) -> Result<VbaExpr, GridError> {
        if matches!(self.peek(), Tok::Dot) {
            self.pos += 1;
            let member = match self.next() {
                Tok::Ident(m) => m,
                _ => {
                    return Err(GridError::VbaError(
                        "expected member identifier after '.' inside With".into(),
                    ))
                }
            };
            if is_blocked_external_name(&member.to_ascii_lowercase()) {
                return Ok(VbaExpr::SecurityViolation(format!(
                    "External member '{member}' is blocked in VBA sandbox"
                )));
            }
            let args = if matches!(self.peek(), Tok::LParen) {
                Some(self.parse_arg_list()?)
            } else {
                None
            };
            return Ok(VbaExpr::WithMember { member, args });
        }
        match self.next() {
            Tok::Number(n, true) => {
                if n >= (i64::MIN as f64) && n <= (i64::MAX as f64) {
                    Ok(VbaExpr::Lit(VbaVal::Int(n as i64)))
                } else {
                    Ok(VbaExpr::Lit(VbaVal::Float(n)))
                }
            }
            Tok::Number(n, false) => Ok(VbaExpr::Lit(VbaVal::Float(n))),
            Tok::Str(s) => Ok(VbaExpr::Lit(VbaVal::Text(s))),
            Tok::LParen => {
                let inner = self.parse_expr()?;
                if !matches!(self.peek(), Tok::RParen) {
                    return Err(GridError::VbaError("missing closing ')'".into()));
                }
                self.pos += 1;
                Ok(VbaExpr::Grouped(Box::new(inner)))
            }
            Tok::Ident(name) => {
                let low = name.to_ascii_lowercase();
                if is_blocked_external_name(&low) {
                    if matches!(self.peek(), Tok::LParen) {
                        let _ = self.parse_arg_list();
                    }
                    return Ok(VbaExpr::SecurityViolation(format!(
                        "External capability '{name}' is blocked in VBA sandbox"
                    )));
                }
                if low == "true" {
                    return Ok(VbaExpr::Lit(VbaVal::Bool(true)));
                }
                if low == "false" {
                    return Ok(VbaExpr::Lit(VbaVal::Bool(false)));
                }
                if low == "empty" {
                    return Ok(VbaExpr::Lit(VbaVal::Empty));
                }
                if low == "null" {
                    return Ok(VbaExpr::Lit(VbaVal::Null));
                }
                if low == "nothing" {
                    return Ok(VbaExpr::Lit(VbaVal::Empty));
                }
                if low == "new" {
                    let (_, tname) = self.parse_type_name_with_new();
                    let type_str = tname.ok_or_else(|| {
                        GridError::VbaError("expected class name after 'New'".into())
                    })?;
                    let norm = type_str.to_ascii_lowercase();
                    if is_blocked_external_name(&norm) {
                        return Ok(VbaExpr::SecurityViolation(format!(
                            "External class 'New {type_str}' is blocked in VBA sandbox"
                        )));
                    }
                    return Ok(VbaExpr::NewObj(type_str));
                }
                if matches!(self.peek(), Tok::LParen) {
                    let args = self.parse_arg_list()?;
                    Ok(VbaExpr::CallOrIndex { name, args })
                } else {
                    Ok(VbaExpr::Var(name))
                }
            }
            other => Err(GridError::VbaError(format!(
                "unexpected token {other:?} in VBA expression"
            ))),
        }
    }
}

fn eval_const_expr(expr: &VbaExpr, consts: &HashMap<String, VbaVal>) -> Result<VbaVal, GridError> {
    let mut no_host: Option<&mut dyn VbaWorkbookHost> = None;
    let dummy_budget = ExecBudget::default();
    match expr {
        VbaExpr::Lit(v) => Ok(v.clone()),
        VbaExpr::Grouped(inner) => eval_const_expr(inner, consts),
        VbaExpr::SecurityViolation(msg) => Err(GridError::VbaSecurityError(msg.clone())),
        VbaExpr::Var(n) => {
            let low = n.to_ascii_lowercase();
            if let Some(v) = consts.get(&low) {
                Ok(v.clone())
            } else if let Some(c) = vba_builtin_const(&low) {
                Ok(c)
            } else if let Some(b) = eval_vba_builtin(&low, &[])? {
                Ok(b)
            } else {
                Ok(VbaVal::Empty)
            }
        }
        VbaExpr::Unary { op, rhs } => {
            let v = eval_const_expr(rhs, consts)?;
            eval_unary_op_val(op, v, &mut no_host)
        }
        VbaExpr::Binary { op, lhs, rhs } => {
            let lv = eval_const_expr(lhs, consts)?;
            let rv = eval_const_expr(rhs, consts)?;
            eval_binary_op_val(op, lv, rv, &dummy_budget, &mut no_host)
        }
        VbaExpr::CallOrIndex { name, args } => {
            let low = name.to_ascii_lowercase();
            if is_blocked_external_name(&low) {
                return Err(GridError::VbaSecurityError(format!(
                    "External function '{name}' is blocked in VBA sandbox"
                )));
            }
            let mut eval_args = Vec::with_capacity(args.len());
            for ae in args {
                match ae {
                    None => eval_args.push(VbaVal::Missing),
                    Some(VbaExpr::NamedArg { val, .. }) => {
                        eval_args.push(eval_const_expr(val, consts)?);
                    }
                    Some(e) => eval_args.push(eval_const_expr(e, consts)?),
                }
            }
            eval_vba_builtin(&low, &eval_args)?.ok_or_else(|| {
                GridError::VbaError(format!("unsupported constant expression call '{name}'"))
            })
        }
        _ => Err(GridError::VbaError(
            "constant expression must evaluate cleanly at compile time".into(),
        )),
    }
}

#[derive(Debug, Clone)]
pub(super) struct UserFormCtrlRuntime {
    pub name: String,
    pub kind: VbaUserFormControlKind,
    pub caption: String,
    pub value: VbaVal,
    pub items: Vec<String>,
    pub min_val: Option<i32>,
    pub max_val: Option<i32>,
    pub small_change: Option<i32>,
    pub large_change: Option<i32>,
    pub enabled: bool,
    pub visible: bool,
    pub left: i32,
    pub top: i32,
    pub width: i32,
    pub height: i32,
    pub parent: Option<String>,
    pub page_index: Option<i32>,
    pub order: usize,
}

impl UserFormCtrlRuntime {
    fn new_default(name: String, value: VbaVal) -> Self {
        Self {
            name: name.clone(),
            kind: VbaUserFormControlKind::Label,
            caption: name,
            value,
            items: Vec::new(),
            min_val: None,
            max_val: None,
            small_change: None,
            large_change: None,
            enabled: true,
            visible: true,
            left: 12,
            top: 12,
            width: 120,
            height: 22,
            parent: None,
            page_index: None,
            order: usize::MAX,
        }
    }

    fn to_meta(&self, order: usize) -> VbaFormCtrlMeta {
        VbaFormCtrlMeta {
            name: self.name.clone(),
            kind: self.kind.as_str().to_string(),
            caption: self.caption.clone(),
            items: self.items.clone(),
            min_val: self.min_val,
            max_val: self.max_val,
            small_change: self.small_change,
            large_change: self.large_change,
            enabled: self.enabled,
            visible: self.visible,
            left: self.left,
            top: self.top,
            width: self.width,
            height: self.height,
            parent: self.parent.clone(),
            page_index: self.page_index,
            order,
            removed: false,
        }
    }
}

#[derive(Debug, Clone, Default)]
pub(super) struct ErrState {
    pub number: i64,
    pub description: String,
    pub source: String,
}

impl ErrState {
    pub(super) fn clear(&mut self) {
        self.number = 0;
        self.description.clear();
        self.source.clear();
    }
}

#[derive(Debug, Clone)]
pub(super) struct EventSink {
    pub pub_id: usize,
    pub sub_mod_key: String,
    pub sub_obj_opt: Option<usize>,
    pub field_key: String,
}

#[derive(Debug, Clone)]
pub(super) enum VbaObject {
    Dictionary {
        entries: Vec<(String, VbaVal)>,
        compare_text: bool,
    },
    Collection {
        items: Vec<(Option<String>, VbaVal)>,
    },
    RegExp {
        pattern: String,
        global: bool,
        ignore_case: bool,
        multi_line: bool,
    },
    RegExpMatchCollection {
        match_ids: Vec<usize>,
    },
    RegExpMatch {
        value: String,
        first_index: i64,
        length: i64,
        submatches_id: usize,
    },
    RegExpSubMatches {
        items: Vec<Option<String>>,
    },
    FileSystem {
        allowed_roots: Vec<PathBuf>,
    },
    TextStream {
        path: Option<PathBuf>,
        allowed_roots: Vec<PathBuf>,
        mode: FsoIoMode,
        content: String,
        pos: usize,
        line_no: usize,
        written_bytes: usize,
        closed: bool,
    },
    ExternalCom {
        handle_id: usize,
        prog_id: String,
    },
    UserForm {
        name: String,
        caption: String,
        controls: HashMap<String, UserFormCtrlRuntime>,
        control_order: Vec<String>,
        removed_controls: Vec<String>,
        initialized: bool,
        closed: bool,
    },
    ClassInstance {
        class_name: String,
        fields: HashMap<String, VbaVal>,
        terminated: bool,
    },
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum FsoIoMode {
    Read,
    Write,
    Append,
}

#[derive(Debug, Clone, Default)]
pub(super) struct VbaHeap {
    pub objs: Vec<VbaObject>,
    pub form_singletons: HashMap<String, usize>,
    pub module_vars: HashMap<String, HashMap<String, VbaVal>>,
    pub class_alloc_order: Vec<usize>,
    pub event_sinks: Vec<EventSink>,
}

impl VbaHeap {
    fn alloc_dictionary(&mut self) -> usize {
        let id = self.objs.len();
        self.objs.push(VbaObject::Dictionary {
            entries: Vec::new(),
            compare_text: false,
        });
        id
    }

    fn alloc_collection(&mut self) -> usize {
        let id = self.objs.len();
        self.objs.push(VbaObject::Collection { items: Vec::new() });
        id
    }

    fn alloc_regexp(&mut self) -> usize {
        let id = self.objs.len();
        self.objs.push(VbaObject::RegExp {
            pattern: String::new(),
            global: false,
            ignore_case: false,
            multi_line: false,
        });
        id
    }

    fn alloc_filesystem(&mut self, allowed_roots: Vec<PathBuf>) -> usize {
        let id = self.objs.len();
        self.objs.push(VbaObject::FileSystem { allowed_roots });
        id
    }

    fn alloc_external_com(&mut self, handle_id: usize, prog_id: String) -> usize {
        let id = self.objs.len();
        self.objs
            .push(VbaObject::ExternalCom { handle_id, prog_id });
        id
    }

    pub(super) fn ensure_userform(
        &mut self,
        form_key: &str,
        spec: Option<&super::VbaUserFormSpec>,
    ) -> usize {
        if let Some(&id) = self.form_singletons.get(form_key) {
            return id;
        }
        let (name, caption, controls, control_order) = if let Some(sp) = spec {
            let mut ctrls = HashMap::new();
            let mut order = Vec::with_capacity(sp.controls.len());
            for c in &sp.controls {
                let init_val = if matches!(
                    c.kind,
                    VbaUserFormControlKind::CheckBox
                        | VbaUserFormControlKind::OptionButton
                        | VbaUserFormControlKind::ToggleButton
                ) {
                    VbaVal::Bool(c.value.eq_ignore_ascii_case("true") || c.value.trim() == "1")
                } else if matches!(
                    c.kind,
                    VbaUserFormControlKind::SpinButton | VbaUserFormControlKind::ScrollBar
                ) {
                    if let Ok(n) = c.value.trim().parse::<i64>() {
                        VbaVal::Int(n)
                    } else {
                        VbaVal::Int(i64::from(c.min_val.unwrap_or(0)))
                    }
                } else {
                    VbaVal::Text(c.value.clone())
                };
                let k_low = c.name.to_ascii_lowercase();
                let ord = if !ctrls.contains_key(&k_low) {
                    let o = order.len();
                    order.push(k_low.clone());
                    o
                } else {
                    ctrls
                        .get(&k_low)
                        .map_or(order.len(), |s: &UserFormCtrlRuntime| s.order)
                };
                ctrls.insert(
                    k_low,
                    UserFormCtrlRuntime {
                        name: c.name.clone(),
                        kind: c.kind,
                        caption: c.caption.clone(),
                        value: init_val,
                        items: c.items.clone(),
                        min_val: c.min_val,
                        max_val: c.max_val,
                        small_change: c.small_change,
                        large_change: c.large_change,
                        enabled: c.enabled,
                        visible: c.visible,
                        left: c.left,
                        top: c.top,
                        width: c.width,
                        height: c.height,
                        parent: c.parent.clone(),
                        page_index: c.page_index,
                        order: ord,
                    },
                );
            }
            (sp.name.clone(), sp.caption.clone(), ctrls, order)
        } else {
            (
                form_key.to_string(),
                form_key.to_string(),
                HashMap::new(),
                Vec::new(),
            )
        };
        let id = self.objs.len();
        self.objs.push(VbaObject::UserForm {
            name,
            caption,
            controls,
            control_order,
            removed_controls: Vec::new(),
            initialized: false,
            closed: false,
        });
        self.form_singletons.insert(form_key.to_string(), id);
        id
    }

    pub(super) fn finish_userform_show(
        &mut self,
        obj_id: usize,
        host: &mut Option<&mut dyn VbaWorkbookHost>,
    ) -> Result<(), GridError> {
        let form_name = match self.objs.get(obj_id) {
            Some(VbaObject::UserForm { name, .. }) => name.clone(),
            _ => {
                return Err(GridError::VbaError(
                    "Show requires a UserForm object".into(),
                ))
            }
        };
        let mut snapshot = HashMap::new();
        if let Some(VbaObject::UserForm { controls, .. }) = self.objs.get(obj_id) {
            for (ck, st) in controls {
                snapshot.insert(ck.clone(), st.value.as_str());
            }
        }
        if let Some(h) = host.as_deref_mut() {
            h.on_userform_show(&form_name, &mut snapshot)?;
        }
        if let Some(VbaObject::UserForm { controls, .. }) = self.objs.get_mut(obj_id) {
            for (k, v) in snapshot {
                let k_low = k.to_ascii_lowercase();
                let parsed = if v.eq_ignore_ascii_case("true") {
                    VbaVal::Bool(true)
                } else if v.eq_ignore_ascii_case("false") {
                    VbaVal::Bool(false)
                } else {
                    VbaVal::Text(v)
                };
                controls
                    .entry(k_low)
                    .and_modify(|st| st.value = parsed.clone())
                    .or_insert_with(|| UserFormCtrlRuntime::new_default(k, parsed));
            }
        }
        Ok(())
    }

    pub(super) fn update_event_sink(
        &mut self,
        sub_mod_key: &str,
        sub_obj_opt: Option<usize>,
        field_key: &str,
        val: &VbaVal,
    ) {
        self.event_sinks.retain(|s| {
            !(s.sub_mod_key == sub_mod_key
                && s.sub_obj_opt == sub_obj_opt
                && s.field_key == field_key)
        });
        if let VbaVal::ObjectRef(pub_id) = val {
            self.event_sinks.push(EventSink {
                pub_id: *pub_id,
                sub_mod_key: sub_mod_key.to_string(),
                sub_obj_opt,
                field_key: field_key.to_string(),
            });
        }
    }

    pub(super) fn find_event_sinks(
        &self,
        pub_id: usize,
        ev_name: &str,
        proj: &CompiledProject,
    ) -> Vec<(CompiledProc, String, Option<usize>)> {
        let ev_low = ev_name.trim().to_ascii_lowercase();
        let mut out = Vec::new();
        for sink in &self.event_sinks {
            if sink.pub_id != pub_id {
                continue;
            }
            if let Some(sid) = sink.sub_obj_opt {
                if matches!(
                    self.objs.get(sid),
                    Some(VbaObject::ClassInstance {
                        terminated: true,
                        ..
                    })
                ) {
                    continue;
                }
            }
            let handler_key = format!("{}_{}", sink.field_key, ev_low);
            if let Some(proc) = proj.resolve_module_or_class_proc(&sink.sub_mod_key, &handler_key) {
                out.push((proc, sink.sub_mod_key.clone(), sink.sub_obj_opt));
            }
        }
        out
    }

    pub(super) fn is_object_referenced(&self, candidate_id: usize, frames: &[VbaFrame]) -> bool {
        fn val_refs(v: &VbaVal, target: usize) -> bool {
            let mut stack = vec![v];
            while let Some(cur) = stack.pop() {
                match cur {
                    VbaVal::ObjectRef(id) if *id == target => return true,
                    VbaVal::Array(arr) => {
                        for el in &arr.data {
                            stack.push(el);
                        }
                    }
                    VbaVal::Udt { fields, .. } => {
                        for fv in fields.values() {
                            stack.push(fv);
                        }
                    }
                    _ => {}
                }
            }
            false
        }
        for f in frames {
            if f.me_obj == Some(candidate_id) {
                return true;
            }
            if f.locals.values().any(|v| val_refs(v, candidate_id))
                || f.stmt_vals.iter().any(|v| val_refs(v, candidate_id))
                || f.with_stack.iter().any(|v| val_refs(v, candidate_id))
            {
                return true;
            }
        }
        for m in self.module_vars.values() {
            if m.values().any(|v| val_refs(v, candidate_id)) {
                return true;
            }
        }
        for (idx, obj) in self.objs.iter().enumerate() {
            if idx == candidate_id {
                continue;
            }
            match obj {
                VbaObject::ClassInstance {
                    fields,
                    terminated: false,
                    ..
                } if fields.values().any(|v| val_refs(v, candidate_id)) => return true,
                VbaObject::Dictionary { entries, .. }
                    if entries.iter().any(|(_, v)| val_refs(v, candidate_id)) =>
                {
                    return true;
                }
                VbaObject::Collection { items }
                    if items.iter().any(|(_, v)| val_refs(v, candidate_id)) =>
                {
                    return true;
                }
                _ => {}
            }
        }
        false
    }
}

#[derive(Debug, Clone)]
pub(super) struct ExecBudget {
    pub iters: usize,
    pub heap: VbaHeap,
    pub active_form: Option<usize>,
    pub enable_events: bool,
    pub err_state: ErrState,
    pub rng_state: u32,
}

impl Default for ExecBudget {
    fn default() -> Self {
        Self {
            iters: 0,
            heap: VbaHeap::default(),
            active_form: None,
            enable_events: true,
            err_state: ErrState::default(),
            rng_state: 327_680,
        }
    }
}

impl ExecBudget {
    pub(super) fn tick(&mut self) -> Result<(), GridError> {
        self.iters += 1;
        if self.iters > MAX_VBA_LOOP_ITERS {
            return Err(GridError::VbaError(format!(
                "VBA loop iteration limit ({MAX_VBA_LOOP_ITERS}) exceeded"
            )));
        }
        Ok(())
    }

    pub(super) fn ensure_module_vars(
        &mut self,
        mod_key: &str,
        proj: &CompiledProject,
    ) -> Result<(), GridError> {
        if self.heap.module_vars.contains_key(mod_key) {
            return Ok(());
        }
        let mut init = HashMap::new();
        if let Some(fields) = proj.module_fields.get(mod_key) {
            for fd in fields {
                let v = if fd.has_bounds {
                    VbaVal::Empty
                } else {
                    VbaVal::default_for_type_in_project(
                        fd.type_name.as_deref(),
                        proj,
                        Some(mod_key),
                    )?
                };
                init.insert(fd.name.to_ascii_lowercase(), v);
            }
        }
        self.heap.module_vars.insert(mod_key.to_string(), init);
        Ok(())
    }
}

#[derive(Debug, Clone)]
pub(super) enum MemberOutcome {
    Done(VbaVal),
    PushProc {
        proc: Box<CompiledProc>,
        mod_key: String,
        me_obj: Option<usize>,
        args: Vec<VbaVal>,
        discard_ret: bool,
        post_init_show_form: Option<usize>,
    },
}

/// Evaluates a VBA `Function` in the strictly isolated in-memory sandbox.
pub fn eval_vba_udf(
    project: &VbaProjectInfo,
    func_name: &str,
    args: &[crate::formula::EvalValue],
) -> Result<crate::formula::EvalValue, GridError> {
    let opts: Vec<Option<crate::formula::EvalValue>> = args.iter().cloned().map(Some).collect();
    eval_vba_udf_opts(project, func_name, &opts)
}

/// Pre-compiles all VBA modules in `project` once for reuse across parallel formula recalc and debug stepping.
pub fn compile_vba_project(project: &VbaProjectInfo) -> Result<CompiledVbaProject, GridError> {
    compile_project(project)
}

/// Executes a VBA `Sub` or `Function` macro with host workbook access (`Range`, `Cells`, `Worksheets`, `MsgBox`, `Debug.Print`, `InputBox`).
pub fn run_vba_macro(
    project: &VbaProjectInfo,
    proc_name: &str,
    args: &[Option<crate::formula::EvalValue>],
    host: &mut dyn VbaWorkbookHost,
) -> Result<crate::formula::EvalValue, GridError> {
    let compiled = compile_project(project)?;
    let proc_key = proc_name.trim().to_ascii_lowercase();
    let Some(proc) = compiled.procs.get(&proc_key).cloned() else {
        return Err(GridError::VbaError(format!(
            "VBA procedure '{proc_name}' not found"
        )));
    };
    let mut vba_args = Vec::with_capacity(args.len());
    for a in args {
        match a {
            Some(ev) => vba_args.push(VbaVal::from_eval_value(ev.clone())?),
            None => vba_args.push(VbaVal::Missing),
        }
    }
    let mod_ov = (!proc.module_name.is_empty()).then(|| proc.module_name.to_ascii_lowercase());
    let budget = ExecBudget::default();
    let mut host_opt: Option<&mut dyn VbaWorkbookHost> = Some(host);
    let (raw, _out_args, _budget) = run_vm_proc(
        &compiled,
        &proc,
        mod_ov,
        None,
        &mut vba_args,
        budget,
        &mut host_opt,
    )?;
    let res = materialize_vba_val(raw, &mut host_opt)?;
    match res {
        VbaVal::Empty => Ok(crate::formula::EvalValue::Scalar(CellValue::Empty)),
        other => other.to_eval_value(),
    }
}

/// Result from executing a module-scoped VBA procedure (Document events or UserForm callbacks).
#[derive(Debug, Clone)]
pub struct VbaModuleProcOutcome {
    pub value: crate::formula::EvalValue,
    pub form_controls: HashMap<String, String>,
    pub form_control_meta: HashMap<String, VbaFormCtrlMeta>,
    pub unloaded: bool,
    pub out_args: Vec<Option<crate::formula::EvalValue>>,
    pub enable_events_final: bool,
}

/// Executes a module-scoped VBA procedure (`ThisWorkbook`, `Sheet1`, `UserForm1`) with optional Range `Target`
/// and optional pre-populated UserForm control values.
pub fn run_vba_module_proc(
    project: &VbaProjectInfo,
    module_name: &str,
    proc_name: &str,
    args: &[Option<crate::formula::EvalValue>],
    range_target: Option<(&str, u32, u16, u32, u16)>,
    initial_form_controls: Option<&HashMap<String, String>>,
    host: &mut dyn VbaWorkbookHost,
) -> Result<VbaModuleProcOutcome, GridError> {
    run_vba_module_proc_ex(
        project,
        module_name,
        proc_name,
        args,
        None,
        range_target,
        initial_form_controls,
        host,
    )
}

/// Extended module-scoped VBA procedure runner supporting leading `Worksheet` (`Sh`) arguments and returning `ByRef` out args & control metadata.
#[allow(clippy::too_many_arguments)]
pub fn run_vba_module_proc_ex(
    project: &VbaProjectInfo,
    module_name: &str,
    proc_name: &str,
    args: &[Option<crate::formula::EvalValue>],
    sheet_arg: Option<&str>,
    range_target: Option<(&str, u32, u16, u32, u16)>,
    initial_form_controls: Option<&HashMap<String, String>>,
    host: &mut dyn VbaWorkbookHost,
) -> Result<VbaModuleProcOutcome, GridError> {
    run_vba_module_proc_with_meta(
        project,
        module_name,
        proc_name,
        args,
        sheet_arg,
        range_target,
        initial_form_controls,
        None,
        host,
    )
}

#[allow(clippy::too_many_arguments)]
pub fn run_vba_module_proc_with_meta(
    project: &VbaProjectInfo,
    module_name: &str,
    proc_name: &str,
    args: &[Option<crate::formula::EvalValue>],
    sheet_arg: Option<&str>,
    range_target: Option<(&str, u32, u16, u32, u16)>,
    initial_form_controls: Option<&HashMap<String, String>>,
    initial_form_meta: Option<&HashMap<String, VbaFormCtrlMeta>>,
    host: &mut dyn VbaWorkbookHost,
) -> Result<VbaModuleProcOutcome, GridError> {
    let compiled = compile_project(project)?;
    let mod_key = module_name.trim().to_ascii_lowercase();
    let proc_key = proc_name.trim().to_ascii_lowercase();
    let Some(proc) = compiled.resolve_module_or_class_proc(&mod_key, &proc_key) else {
        return Err(GridError::VbaError(format!(
            "VBA procedure '{module_name}.{proc_name}' not found"
        )));
    };
    let mut vba_args = Vec::new();
    if let Some(sh) = sheet_arg {
        vba_args.push(VbaVal::SheetRef(sh.to_string()));
    }
    if let Some((sh, r0, c0, r1, c1)) = range_target {
        vba_args.push(VbaVal::RangeRef {
            sheet: sh.to_string(),
            r0,
            c0,
            r1,
            c1,
        });
    }
    for a in args {
        match a {
            Some(ev) => vba_args.push(VbaVal::from_eval_value(ev.clone())?),
            None => vba_args.push(VbaVal::Missing),
        }
    }

    let mut budget = ExecBudget::default();
    if let Some(spec) = compiled.userforms.get(&mod_key) {
        let fid = budget.heap.ensure_userform(&mod_key, Some(spec));
        if let Some(VbaObject::UserForm {
            controls,
            control_order,
            removed_controls,
            ..
        }) = budget.heap.objs.get_mut(fid)
        {
            if let Some(meta_seed) = initial_form_meta {
                let mut ordered_seed: Vec<(&String, &VbaFormCtrlMeta)> = meta_seed.iter().collect();
                ordered_seed.sort_by(|(ka, ma), (kb, mb)| {
                    (ma.order, ka.to_ascii_lowercase()).cmp(&(mb.order, kb.to_ascii_lowercase()))
                });
                for (ck, m) in ordered_seed {
                    let k_low = ck.to_ascii_lowercase();
                    if m.removed {
                        controls.remove(&k_low);
                        control_order.retain(|x| x != &k_low);
                        if !removed_controls.contains(&k_low) {
                            removed_controls.push(k_low);
                        }
                        continue;
                    }
                    let is_new = !controls.contains_key(&k_low);
                    if is_new {
                        control_order.push(k_low.clone());
                    }
                    let entry = controls.entry(k_low).or_insert_with(|| {
                        UserFormCtrlRuntime::new_default(
                            if m.name.is_empty() {
                                ck.clone()
                            } else {
                                m.name.clone()
                            },
                            VbaVal::Empty,
                        )
                    });
                    entry.caption = m.caption.clone();
                    entry.items = m.items.clone();
                    entry.min_val = m.min_val;
                    entry.max_val = m.max_val;
                    entry.small_change = m.small_change;
                    entry.large_change = m.large_change;
                    entry.enabled = m.enabled;
                    entry.visible = m.visible;
                    if !m.name.is_empty() {
                        entry.name = m.name.clone();
                    }
                    if !m.kind.is_empty() {
                        entry.kind = VbaUserFormControlKind::parse_flexible(&m.kind);
                    }
                    if is_new || m.width > 0 || m.height > 0 {
                        entry.left = m.left;
                        entry.top = m.top;
                        if m.width > 0 {
                            entry.width = m.width;
                        }
                        if m.height > 0 {
                            entry.height = m.height;
                        }
                    }
                    if m.parent.is_some() {
                        entry.parent = m.parent.clone();
                    }
                    if m.page_index.is_some() {
                        entry.page_index = m.page_index;
                    }
                    entry.order = m.order;
                }
            }
            if let Some(seed) = initial_form_controls {
                let mut ordered_vals: Vec<(&String, &String)> = seed.iter().collect();
                ordered_vals.sort_by_key(|(a, _)| a.to_ascii_lowercase());
                for (ck, cv) in ordered_vals {
                    let k_low = ck.to_ascii_lowercase();
                    if removed_controls.contains(&k_low) {
                        continue;
                    }
                    let parsed = if cv.eq_ignore_ascii_case("true") {
                        VbaVal::Bool(true)
                    } else if cv.eq_ignore_ascii_case("false") {
                        VbaVal::Bool(false)
                    } else {
                        VbaVal::Text(cv.clone())
                    };
                    if !controls.contains_key(&k_low) {
                        control_order.push(k_low.clone());
                    }
                    controls
                        .entry(k_low)
                        .and_modify(|st| st.value = parsed.clone())
                        .or_insert_with(|| UserFormCtrlRuntime::new_default(ck.clone(), parsed));
                }
            }
        }
        budget.active_form = Some(fid);
    }

    let mut host_opt: Option<&mut dyn VbaWorkbookHost> = Some(host);
    let (raw, raw_out_args, final_budget) = run_vm_proc(
        &compiled,
        &proc,
        Some(mod_key),
        budget.active_form,
        &mut vba_args,
        budget,
        &mut host_opt,
    )?;
    let res = materialize_vba_val(raw, &mut host_opt)?;
    let ev = match res {
        VbaVal::Empty => crate::formula::EvalValue::Scalar(CellValue::Empty),
        other => other.to_eval_value()?,
    };
    let mut form_controls = HashMap::new();
    let mut form_control_meta = HashMap::new();
    let mut unloaded = false;
    if let Some(fid) = final_budget.active_form {
        if let Some(VbaObject::UserForm {
            controls,
            control_order,
            removed_controls,
            closed,
            ..
        }) = final_budget.heap.objs.get(fid)
        {
            unloaded = *closed;
            for (ck, st) in controls {
                let ord = control_order
                    .iter()
                    .position(|x| x == ck)
                    .unwrap_or(st.order);
                form_controls.insert(ck.clone(), st.value.as_str());
                form_control_meta.insert(ck.clone(), st.to_meta(ord));
            }
            for rk in removed_controls {
                if !controls.contains_key(rk) {
                    form_control_meta.insert(
                        rk.clone(),
                        VbaFormCtrlMeta {
                            name: rk.clone(),
                            removed: true,
                            ..Default::default()
                        },
                    );
                }
            }
        }
    }
    let out_args = raw_out_args
        .into_iter()
        .map(|v| v.to_eval_value().ok())
        .collect();
    Ok(VbaModuleProcOutcome {
        value: ev,
        form_controls,
        form_control_meta,
        unloaded,
        out_args,
        enable_events_final: final_budget.enable_events,
    })
}

/// Evaluates a VBA `Function` in the strictly isolated in-memory sandbox using a pre-compiled project.
pub fn eval_compiled_vba_udf_opts(
    compiled: &CompiledVbaProject,
    func_name: &str,
    args: &[Option<crate::formula::EvalValue>],
) -> Result<crate::formula::EvalValue, GridError> {
    let proc_key = func_name.to_ascii_lowercase();
    let Some(proc) = compiled.procs.get(&proc_key).cloned() else {
        return Err(GridError::VbaError(format!(
            "VBA function '{func_name}' not found"
        )));
    };
    let mut vba_args = Vec::with_capacity(args.len());
    for a in args {
        match a {
            Some(ev) => vba_args.push(VbaVal::from_eval_value(ev.clone())?),
            None => vba_args.push(VbaVal::Missing),
        }
    }
    let mod_ov = (!proc.module_name.is_empty()).then(|| proc.module_name.to_ascii_lowercase());
    let budget = ExecBudget::default();
    let mut no_host: Option<&mut dyn VbaWorkbookHost> = None;
    let (res, _out, _b) = run_vm_proc(
        compiled,
        &proc,
        mod_ov,
        None,
        &mut vba_args,
        budget,
        &mut no_host,
    )?;
    res.to_eval_value()
}

/// Evaluates a VBA `Function` in the strictly isolated in-memory sandbox, preserving omitted (`None`) optional args.
pub fn eval_vba_udf_opts(
    project: &VbaProjectInfo,
    func_name: &str,
    args: &[Option<crate::formula::EvalValue>],
) -> Result<crate::formula::EvalValue, GridError> {
    let compiled = compile_project(project)?;
    eval_compiled_vba_udf_opts(&compiled, func_name, args)
}

fn run_vm_proc(
    compiled: &CompiledProject,
    proc: &CompiledProc,
    mod_ov: Option<String>,
    me_obj: Option<usize>,
    vba_args: &mut [VbaVal],
    budget: ExecBudget,
    host: &mut Option<&mut dyn VbaWorkbookHost>,
) -> Result<(VbaVal, Vec<VbaVal>, ExecBudget), GridError> {
    let mut state = VbaVmState::new(false);
    state.budget = budget;
    let uid = {
        let mut vm = VbaVm::new(compiled, &mut state);
        vm.push_proc_frame(
            proc,
            mod_ov,
            me_obj,
            vba_args,
            Vec::new(),
            false,
            None,
            host,
        )?
    };
    state.capture_top_frame_uid = Some(uid);
    let val = {
        let mut vm = VbaVm::new(compiled, &mut state);
        vm.run_to_completion(host)?
    };
    Ok((val, state.top_out_args, state.budget))
}

pub(super) fn parse_vba_snippet_expr(snippet: &str) -> Result<VbaExpr, GridError> {
    let (toks, tok_lines) = tokenize_vba_with_lines(snippet, 1)?;
    let mut p = Parser::new(toks, tok_lines);
    p.skip_seps();
    if matches!(p.peek(), Tok::Eof) {
        return Err(GridError::VbaError("empty watch expression".into()));
    }
    p.parse_expr()
}

pub(super) fn parse_vba_snippet_stmt(snippet: &str) -> Result<Option<SpannedStmt>, GridError> {
    let (toks, tok_lines) = tokenize_vba_with_lines(snippet, 1)?;
    let mut p = Parser::new(toks, tok_lines);
    p.skip_seps();
    if matches!(p.peek(), Tok::Eof) {
        return Ok(None);
    }
    let line = p.cur_line();
    Ok(p.parse_stmt()?.map(|stmt| SpannedStmt { line, stmt }))
}

fn strip_vba_comment(line: &str) -> &str {
    let bytes = line.as_bytes();
    let mut i = 0usize;
    let mut in_str = false;
    let mut at_stmt_start = true;
    while i < bytes.len() {
        let b = bytes[i];
        if b == b'"' {
            if in_str && i + 1 < bytes.len() && bytes[i + 1] == b'"' {
                i += 2;
                at_stmt_start = false;
                continue;
            }
            in_str = !in_str;
            at_stmt_start = false;
            i += 1;
            continue;
        }
        if !in_str {
            if b == b'\'' {
                return &line[..i];
            }
            if at_stmt_start
                && i + 3 <= bytes.len()
                && bytes[i..i + 3].eq_ignore_ascii_case(b"Rem")
                && (i + 3 == bytes.len() || bytes[i + 3].is_ascii_whitespace())
            {
                return &line[..i];
            }
            at_stmt_start = b == b':' || (at_stmt_start && b.is_ascii_whitespace());
        }
        i += 1;
    }
    line
}

fn extract_proc_header(code: &str) -> Option<(String, bool, &'static str)> {
    let mut parts = code
        .split(|c: char| !c.is_ascii_alphanumeric() && c != '_')
        .filter(|w| !w.is_empty());
    let mut cur = parts.next()?;
    while cur.eq_ignore_ascii_case("Public")
        || cur.eq_ignore_ascii_case("Private")
        || cur.eq_ignore_ascii_case("Friend")
        || cur.eq_ignore_ascii_case("Global")
        || cur.eq_ignore_ascii_case("Static")
    {
        cur = parts.next()?;
    }
    if cur.eq_ignore_ascii_case("Declare") {
        return None;
    }
    let (is_fn, kind_kw) = if cur.eq_ignore_ascii_case("Function") {
        (true, "Function")
    } else if cur.eq_ignore_ascii_case("Sub") {
        (false, "Sub")
    } else if cur.eq_ignore_ascii_case("Property") {
        let acc = parts.next()?;
        if acc.eq_ignore_ascii_case("Get") {
            (true, "Property")
        } else if acc.eq_ignore_ascii_case("Let") || acc.eq_ignore_ascii_case("Set") {
            (false, "Property")
        } else {
            return None;
        }
    } else {
        return None;
    };
    let name = parts.next()?.to_string();
    Some((name, is_fn, kind_kw))
}

fn extract_type_or_enum_header(code: &str) -> Option<&'static str> {
    let mut parts = code
        .split(|c: char| !c.is_ascii_alphanumeric() && c != '_')
        .filter(|w| !w.is_empty());
    let mut cur = parts.next()?;
    while cur.eq_ignore_ascii_case("Public") || cur.eq_ignore_ascii_case("Private") {
        cur = parts.next()?;
    }
    if cur.eq_ignore_ascii_case("Type") {
        Some("Type")
    } else if cur.eq_ignore_ascii_case("Enum") {
        Some("Enum")
    } else {
        None
    }
}

fn line_has_end_keyword(code: &str, kind_kw: &str) -> bool {
    let bytes = code.as_bytes();
    let mut in_str = false;
    let mut seg_start = 0usize;
    let mut i = 0usize;
    while i <= bytes.len() {
        let at_sep = if i == bytes.len() {
            true
        } else if bytes[i] == b'"' {
            if in_str && i + 1 < bytes.len() && bytes[i + 1] == b'"' {
                i += 2;
                continue;
            }
            in_str = !in_str;
            false
        } else {
            !in_str && bytes[i] == b':'
        };
        if at_sep {
            let seg = code[seg_start..i].trim();
            let mut words = seg.split_whitespace();
            if let (Some(w1), Some(w2), None) = (words.next(), words.next(), words.next()) {
                if w1.eq_ignore_ascii_case("End") && w2.eq_ignore_ascii_case(kind_kw) {
                    return true;
                }
            }
            seg_start = i + 1;
        }
        i += 1;
    }
    false
}

type SplitHeaderBlock = Vec<(u32, String)>;
type SplitProcBlock = (String, bool, Vec<(u32, String)>);
type PendingProcState = (String, bool, &'static str, Vec<(u32, String)>);

fn split_vba_module(source: &str) -> (Vec<SplitHeaderBlock>, Vec<SplitProcBlock>) {
    let lines = join_vba_line_continuations_with_lines(source);
    let mut header_blocks: Vec<SplitHeaderBlock> = Vec::new();
    let mut proc_blocks: Vec<SplitProcBlock> = Vec::new();
    let mut current_proc: Option<PendingProcState> = None;
    let mut current_decl: Option<(&'static str, Vec<(u32, String)>)> = None;

    for (line_no, line) in lines {
        if let Some((name, is_fn, kw, mut acc)) = current_proc.take() {
            let ended = line_has_end_keyword(strip_vba_comment(&line), kw);
            acc.push((line_no, line));
            if ended {
                proc_blocks.push((name, is_fn, acc));
            } else {
                current_proc = Some((name, is_fn, kw, acc));
            }
            continue;
        }
        if let Some((decl_kw, mut acc)) = current_decl.take() {
            let ended = line_has_end_keyword(strip_vba_comment(&line), decl_kw);
            acc.push((line_no, line));
            if ended {
                header_blocks.push(acc);
            } else {
                current_decl = Some((decl_kw, acc));
            }
            continue;
        }
        let code = strip_vba_comment(&line);
        if let Some(decl_kw) = extract_type_or_enum_header(code) {
            let ended = line_has_end_keyword(code, decl_kw);
            if ended {
                header_blocks.push(vec![(line_no, line)]);
            } else {
                current_decl = Some((decl_kw, vec![(line_no, line)]));
            }
            continue;
        }
        if let Some((name, is_fn, kw)) = extract_proc_header(code) {
            if line_has_end_keyword(code, kw) {
                proc_blocks.push((name, is_fn, vec![(line_no, line)]));
            } else {
                current_proc = Some((name, is_fn, kw, vec![(line_no, line)]));
            }
        } else {
            header_blocks.push(vec![(line_no, line)]);
        }
    }
    if let Some((_, acc)) = current_decl {
        header_blocks.push(acc);
    }
    if let Some((name, is_fn, _kw, acc)) = current_proc {
        proc_blocks.push((name, is_fn, acc));
    }
    (header_blocks, proc_blocks)
}

#[allow(clippy::too_many_arguments)]
fn compile_module_into(
    module_name: &str,
    kind: VbaModuleKind,
    source: &str,
    std_procs: &mut HashMap<String, CompiledProc>,
    module_procs: &mut HashMap<(String, String), CompiledProc>,
    module_props: &mut HashMap<(String, String, VbaProcedureKind), CompiledProc>,
    classes: &mut HashMap<String, CompiledClassDef>,
    module_fields: &mut HashMap<String, Vec<CompiledModuleField>>,
    consts: &mut HashMap<String, VbaVal>,
    module_consts: &mut HashMap<(String, String), VbaVal>,
    udts: &mut HashMap<String, CompiledUdtDef>,
    module_udts: &mut HashMap<(String, String), CompiledUdtDef>,
) {
    let mut header_procs = HashMap::new();
    let mut mod_priv_consts: HashMap<String, VbaVal> = consts.clone();
    let mut fields = Vec::new();
    let mut implements = Vec::new();
    let mut events = Vec::new();
    let mut mod_priv_udts: HashMap<String, CompiledUdtDef> = HashMap::new();
    let (header_blocks, proc_blocks) = split_vba_module(source);
    for blk in header_blocks {
        if let Ok((toks, tok_lines)) = tokenize_vba_lines(&blk) {
            let mut p = Parser::new(toks, tok_lines);
            let _ = p.parse_header_line(
                &mut header_procs,
                consts,
                &mut mod_priv_consts,
                &mut fields,
                &mut implements,
                &mut events,
                udts,
                &mut mod_priv_udts,
            );
        }
    }
    let mod_low = module_name.trim().to_ascii_lowercase();
    for (uk, udef) in mod_priv_udts {
        module_udts.insert((mod_low.clone(), uk), udef);
    }
    for (ck, cv) in &mod_priv_consts {
        module_consts.insert((mod_low.clone(), ck.clone()), cv.clone());
    }
    for (pk, mut dp) in header_procs {
        if dp.security_block.is_some() {
            dp.module_name = module_name.to_string();
            if kind == VbaModuleKind::Standard {
                std_procs.insert(pk.clone(), dp.clone());
            }
            module_procs.insert((mod_low.clone(), pk), dp);
        }
    }
    let mut class_methods: HashMap<(String, VbaProcedureKind), CompiledProc> = HashMap::new();
    for (hint_name, is_fn, proc_lines) in proc_blocks {
        let parsed = tokenize_vba_lines(&proc_lines)
            .and_then(|(toks, tok_lines)| Parser::new(toks, tok_lines).parse_single_proc());
        match parsed {
            Ok(mut cp) => {
                cp.module_name = module_name.to_string();
                let pk = cp.name.to_ascii_lowercase();
                module_props.insert((mod_low.clone(), pk.clone(), cp.kind), cp.clone());
                let callable_slot = matches!(
                    cp.kind,
                    VbaProcedureKind::Sub
                        | VbaProcedureKind::Function
                        | VbaProcedureKind::PropertyGet
                );
                if kind == VbaModuleKind::Class {
                    class_methods.insert((pk, cp.kind), cp);
                } else if callable_slot {
                    if kind == VbaModuleKind::Standard {
                        std_procs.insert(pk.clone(), cp.clone());
                    }
                    module_procs.insert((mod_low.clone(), pk), cp);
                }
            }
            Err(err) => {
                let key = hint_name.to_ascii_lowercase();
                let proc_kind = if is_fn {
                    VbaProcedureKind::Function
                } else {
                    VbaProcedureKind::Sub
                };
                let cp = CompiledProc {
                    name: hint_name,
                    module_name: module_name.to_string(),
                    kind: proc_kind,
                    is_function: is_fn,
                    params: Vec::new(),
                    param_defaults: Vec::new(),
                    return_type: None,
                    ir: Arc::new(Vec::new()),
                    security_block: None,
                    compile_error: Some(err.to_string()),
                };
                module_props
                    .entry((mod_low.clone(), key.clone(), proc_kind))
                    .or_insert_with(|| cp.clone());
                if kind == VbaModuleKind::Class {
                    class_methods.entry((key, proc_kind)).or_insert(cp);
                } else {
                    if kind == VbaModuleKind::Standard {
                        std_procs.entry(key.clone()).or_insert_with(|| cp.clone());
                    }
                    module_procs.entry((mod_low.clone(), key)).or_insert(cp);
                }
            }
        }
    }
    if !fields.is_empty() {
        module_fields.insert(mod_low.clone(), fields.clone());
    }
    if kind == VbaModuleKind::Class {
        classes.insert(
            mod_low,
            CompiledClassDef {
                name: module_name.to_string(),
                fields,
                methods: class_methods,
                implements,
                events,
            },
        );
    }
}

fn compile_project(project: &VbaProjectInfo) -> Result<CompiledProject, GridError> {
    let mut procs = HashMap::new();
    let mut module_procs = HashMap::new();
    let mut module_props = HashMap::new();
    let mut classes = HashMap::new();
    let mut module_fields = HashMap::new();
    let mut udts = HashMap::new();
    let mut module_udts = HashMap::new();
    let mut userforms = HashMap::new();
    let mut consts = HashMap::new();
    let mut module_consts = HashMap::new();
    for m in &project.modules {
        compile_module_into(
            &m.name,
            m.kind,
            &m.source,
            &mut procs,
            &mut module_procs,
            &mut module_props,
            &mut classes,
            &mut module_fields,
            &mut consts,
            &mut module_consts,
            &mut udts,
            &mut module_udts,
        );
        if m.kind == VbaModuleKind::UserForm {
            let spec = m
                .userform_spec
                .clone()
                .unwrap_or_else(|| super::VbaUserFormSpec {
                    name: m.name.clone(),
                    caption: m.name.clone(),
                    width: 340,
                    height: 220,
                    controls: Vec::new(),
                });
            userforms.insert(m.name.to_ascii_lowercase(), spec);
        }
    }
    Ok(CompiledProject {
        procs,
        module_procs,
        module_props,
        classes,
        module_fields,
        udts,
        module_udts,
        userforms,
        consts,
        module_consts,
    })
}

fn default_for_type_in_project_depth(
    type_name: Option<&str>,
    proj: &CompiledProject,
    mod_key: Option<&str>,
    depth: usize,
    total_elems: &mut usize,
) -> Result<VbaVal, GridError> {
    let Some(t) = type_name else {
        return Ok(VbaVal::Empty);
    };
    let scalar = VbaVal::default_for_type(Some(t));
    if !matches!(scalar, VbaVal::Empty) {
        return Ok(scalar);
    }
    if depth >= 16 {
        return Err(GridError::VbaError(format!(
            "UDT nesting depth limit exceeded while instantiating '{t}'"
        )));
    }
    let key = t.trim().to_ascii_lowercase();
    let udt_opt = mod_key
        .and_then(|mk| proj.module_udts.get(&(mk.to_string(), key.clone())))
        .or_else(|| proj.udts.get(&key));
    let Some(udef) = udt_opt else {
        return Ok(VbaVal::Empty);
    };
    let mut fields = HashMap::new();
    for fd in &udef.fields {
        if let Some(ref err_msg) = fd.bound_error {
            return Err(GridError::VbaError(err_msg.clone()));
        }
        let fv = if let Some(ref bounds) = fd.fixed_bounds {
            let mut total = 1usize;
            for &(lo, hi) in bounds {
                if hi < lo {
                    return Err(GridError::VbaError(format!(
                        "invalid UDT array bounds {lo} To {hi} in '{}.{}'",
                        udef.name, fd.name
                    )));
                }
                let dim_len = usize::try_from((hi as i128 - lo as i128) + 1)
                    .map_err(|_| GridError::VbaError("UDT array size overflow".into()))?;
                total = total
                    .checked_mul(dim_len)
                    .filter(|&n| n <= MAX_VBA_ARRAY_ELEMS)
                    .ok_or_else(|| {
                        GridError::VbaError("UDT fixed array exceeds size limit".into())
                    })?;
            }
            let next_cum = total_elems
                .checked_add(total)
                .filter(|&n| n <= MAX_VBA_ARRAY_ELEMS)
                .ok_or_else(|| {
                    GridError::VbaError("nested UDT aggregate array element limit exceeded".into())
                })?;
            *total_elems = next_cum;
            let mut data = Vec::with_capacity(total);
            for _ in 0..total {
                data.push(default_for_type_in_project_depth(
                    fd.type_name.as_deref(),
                    proj,
                    mod_key,
                    depth + 1,
                    total_elems,
                )?);
            }
            VbaVal::Array(VbaArray {
                dims: bounds.clone(),
                data,
            })
        } else {
            default_for_type_in_project_depth(
                fd.type_name.as_deref(),
                proj,
                mod_key,
                depth + 1,
                total_elems,
            )?
        };
        fields.insert(fd.name.to_ascii_lowercase(), fv);
    }
    Ok(VbaVal::Udt {
        type_name: udef.name.clone(),
        fields,
    })
}

pub(super) fn alloc_dim_array_vals_in_project(
    dims: &[(bool, usize)],
    mat_args: &[VbaVal],
    type_name: Option<&str>,
    proj: &CompiledProject,
    mod_key: &str,
) -> Result<VbaArray, GridError> {
    let def = VbaVal::default_for_type_in_project(type_name, proj, Some(mod_key))?;
    alloc_dim_array_vals_with_default(dims, mat_args, def)
}

fn alloc_dim_array_vals_with_default(
    dims: &[(bool, usize)],
    mat_args: &[VbaVal],
    elem_default: VbaVal,
) -> Result<VbaArray, GridError> {
    let mut norm_dims = Vec::with_capacity(dims.len());
    let mut total = 1usize;
    let mut pos = 0usize;
    for &(has_lower, count) in dims {
        let (lo, hi) = if has_lower && count >= 2 {
            let v = mat_args[pos].as_i64()?;
            let u = mat_args[pos + 1].as_i64()?;
            pos += count;
            (v, u)
        } else {
            let u = mat_args[pos].as_i64()?;
            pos += count;
            (0i64, u)
        };
        if hi < lo {
            return Err(GridError::VbaError(format!(
                "invalid array bounds {lo} To {hi}"
            )));
        }
        let len = (hi - lo + 1) as usize;
        total = total
            .checked_mul(len)
            .filter(|&n| n <= MAX_VBA_ARRAY_ELEMS)
            .ok_or_else(|| GridError::VbaError("VBA Dim array size exceeds limit".into()))?;
        norm_dims.push((lo, hi));
    }
    Ok(VbaArray {
        dims: norm_dims,
        data: vec![elem_default; total],
    })
}

pub(super) type ClassInitProc = (CompiledProc, String, usize);

pub(super) fn instantiate_class_skeleton(
    type_name: &str,
    proj: &CompiledProject,
    budget: &mut ExecBudget,
    host: Option<&dyn VbaWorkbookHost>,
) -> Result<(VbaVal, Option<ClassInitProc>), GridError> {
    let norm = type_name.trim().to_ascii_lowercase();
    let trusted_com = host.is_some_and(VbaWorkbookHost::trusted_external_com);
    if is_blocked_external_name(&norm) {
        return Err(GridError::VbaSecurityError(format!(
            "External class '{type_name}' is blocked in VBA sandbox"
        )));
    }
    match norm.as_str() {
        "scripting.dictionary" | "dictionary" => {
            Ok((VbaVal::ObjectRef(budget.heap.alloc_dictionary()), None))
        }
        "collection" | "vba.collection" => {
            Ok((VbaVal::ObjectRef(budget.heap.alloc_collection()), None))
        }
        "vbscript.regexp" | "regexp" => Ok((VbaVal::ObjectRef(budget.heap.alloc_regexp()), None)),
        "scripting.filesystemobject" | "filesystemobject" => {
            if !trusted_com {
                return Err(GridError::VbaSecurityError(format!(
                    "External class '{type_name}' is blocked in VBA sandbox"
                )));
            }
            let roots = host.map_or_else(Vec::new, VbaWorkbookHost::fso_allowed_roots);
            Ok((VbaVal::ObjectRef(budget.heap.alloc_filesystem(roots)), None))
        }
        _ if proj.userforms.contains_key(&norm) => {
            let spec = proj.userforms.get(&norm);
            Ok((
                VbaVal::ObjectRef(budget.heap.ensure_userform(&norm, spec)),
                None,
            ))
        }
        _ if proj.classes.contains_key(&norm) => {
            let cdef = &proj.classes[&norm];
            let mut fields = HashMap::new();
            for fd in &cdef.fields {
                let v = if fd.has_bounds {
                    VbaVal::Empty
                } else {
                    VbaVal::default_for_type_in_project(fd.type_name.as_deref(), proj, Some(&norm))?
                };
                fields.insert(fd.name.to_ascii_lowercase(), v);
            }
            let id = budget.heap.objs.len();
            budget.heap.objs.push(VbaObject::ClassInstance {
                class_name: cdef.name.clone(),
                fields,
                terminated: false,
            });
            budget.heap.class_alloc_order.push(id);
            let init_proc = cdef
                .methods
                .get(&("class_initialize".to_string(), VbaProcedureKind::Sub))
                .cloned()
                .map(|p| (p, norm, id));
            Ok((VbaVal::ObjectRef(id), init_proc))
        }
        _ if norm.contains('.') => {
            if !trusted_com {
                return Err(GridError::VbaSecurityError(format!(
                    "External class '{type_name}' is blocked in VBA sandbox"
                )));
            }
            let val = create_trusted_external_com(type_name.trim(), budget, host)?;
            Ok((val, None))
        }
        _ => Err(GridError::VbaError(format!(
            "unsupported class '{type_name}' in New expression"
        ))),
    }
}

pub(super) fn resolve_class_member_proc(
    proj: &CompiledProject,
    cls_key: &str,
    name_low: &str,
    kind: VbaProcedureKind,
) -> Option<CompiledProc> {
    let cdef = proj.classes.get(cls_key)?;
    if let Some(p) = cdef.methods.get(&(name_low.to_string(), kind)) {
        return Some(p.clone());
    }
    for iface in &cdef.implements {
        let qualified = format!("{}_{}", iface.to_ascii_lowercase(), name_low);
        if let Some(p) = cdef.methods.get(&(qualified, kind)) {
            return Some(p.clone());
        }
    }
    None
}

pub(super) fn resolve_vba_proc(
    proj: &CompiledProject,
    active_mod: &str,
    me_obj: Option<usize>,
    heap: &VbaHeap,
    low: &str,
) -> Option<(CompiledProc, String, Option<usize>)> {
    if let Some(id) = me_obj {
        if let Some(VbaObject::ClassInstance { class_name, .. }) = heap.objs.get(id) {
            let ck = class_name.to_ascii_lowercase();
            for kind in [
                VbaProcedureKind::Sub,
                VbaProcedureKind::Function,
                VbaProcedureKind::PropertyGet,
            ] {
                if let Some(p) = resolve_class_member_proc(proj, &ck, low, kind) {
                    return Some((p, ck, Some(id)));
                }
            }
        }
    }
    if !active_mod.is_empty() {
        if let Some(p) = proj
            .module_procs
            .get(&(active_mod.to_string(), low.to_string()))
        {
            let target_me = if proj.userforms.contains_key(active_mod) {
                me_obj.or_else(|| heap.form_singletons.get(active_mod).copied())
            } else {
                None
            };
            return Some((p.clone(), active_mod.to_string(), target_me));
        }
        for kind in [
            VbaProcedureKind::Sub,
            VbaProcedureKind::Function,
            VbaProcedureKind::PropertyGet,
        ] {
            if let Some(p) = proj
                .module_props
                .get(&(active_mod.to_string(), low.to_string(), kind))
            {
                return Some((p.clone(), active_mod.to_string(), me_obj));
            }
        }
    }
    if let Some(p) = proj.procs.get(low) {
        let mk = p.module_name.to_ascii_lowercase();
        return Some((p.clone(), mk, None));
    }
    None
}

pub(super) fn find_var_auto_new_type(
    f: &VbaFrame,
    proj: &CompiledProject,
    low: &str,
) -> Option<String> {
    if let Some(cdef) = proj.classes.get(&f.module_key) {
        if let Some(fd) = cdef
            .fields
            .iter()
            .find(|fd| fd.name.eq_ignore_ascii_case(low))
        {
            if fd.is_new {
                return fd.type_name.clone();
            }
        }
    }
    if let Some(fields) = proj.module_fields.get(&f.module_key) {
        if let Some(fd) = fields.iter().find(|fd| fd.name.eq_ignore_ascii_case(low)) {
            if fd.is_new {
                return fd.type_name.clone();
            }
        }
    }
    None
}

pub(super) fn read_frame_var_slot(f: &VbaFrame, low: &str, heap: &VbaHeap) -> Option<VbaVal> {
    if let Some(v) = f.locals.get(low) {
        return Some(v.clone());
    }
    if let Some(id) = f.me_obj {
        if let Some(VbaObject::ClassInstance { fields, .. }) = heap.objs.get(id) {
            if let Some(v) = fields.get(low) {
                return Some(v.clone());
            }
        }
    }
    if let Some(m) = heap.module_vars.get(&f.module_key) {
        if let Some(v) = m.get(low) {
            return Some(v.clone());
        }
    }
    None
}

pub(super) fn write_frame_var(
    f: &mut VbaFrame,
    proj: &CompiledProject,
    key: &str,
    val: VbaVal,
    is_set: bool,
    budget: &mut ExecBudget,
) -> Result<(), GridError> {
    let mod_key = f.module_key.clone();
    let _ = write_frame_var_returning_prev(f, proj, &mod_key, key, val, is_set, budget)?;
    Ok(())
}

pub(super) fn write_frame_var_returning_prev(
    f: &mut VbaFrame,
    proj: &CompiledProject,
    mod_key: &str,
    key: &str,
    val: VbaVal,
    _is_set: bool,
    budget: &mut ExecBudget,
) -> Result<Option<VbaVal>, GridError> {
    if let Some(existing) = f.locals.get(key) {
        let final_val = if let VbaVal::Udt { ref type_name, .. } = existing {
            val.coerce_to_declared_type_in_project(Some(type_name), proj, Some(&f.module_key))?
        } else {
            val
        };
        return Ok(f.locals.insert(key.to_string(), final_val));
    }
    if let Some(id) = f.me_obj {
        let mut class_hit: Option<(String, bool, Option<VbaVal>)> = None;
        let expected_udt = match budget.heap.objs.get(id) {
            Some(VbaObject::ClassInstance { fields, .. }) => match fields.get(key) {
                Some(VbaVal::Udt { type_name, .. }) => Some(type_name.clone()),
                _ => None,
            },
            _ => None,
        };
        let coerced_val = if let Some(ref tn) = expected_udt {
            val.coerce_to_declared_type_in_project(Some(tn), proj, Some(&f.module_key))?
        } else {
            val
        };
        if let Some(VbaObject::ClassInstance {
            class_name, fields, ..
        }) = budget.heap.objs.get_mut(id)
        {
            let cls_key = class_name.to_ascii_lowercase();
            let declared = proj.classes.get(&cls_key).and_then(|c| {
                c.fields
                    .iter()
                    .find(|fd| fd.name.eq_ignore_ascii_case(key))
                    .map(|fd| fd.is_withevents)
            });
            if fields.contains_key(key) || declared.is_some() {
                let prev = fields.insert(key.to_string(), coerced_val.clone());
                class_hit = Some((cls_key, declared.unwrap_or(false), prev));
            }
        }
        if let Some((cls_key, is_we, prev)) = class_hit {
            if is_we {
                budget
                    .heap
                    .update_event_sink(&cls_key, Some(id), key, &coerced_val);
            }
            return Ok(prev);
        }
        let mod_field = proj.module_fields.get(mod_key).and_then(|fds| {
            fds.iter()
                .find(|fd| fd.name.eq_ignore_ascii_case(key))
                .map(|fd| fd.is_withevents)
        });
        if let Some(is_we) = mod_field {
            budget.ensure_module_vars(mod_key, proj)?;
            let mod_expected = budget
                .heap
                .module_vars
                .get(mod_key)
                .and_then(|m| m.get(key))
                .and_then(|existing| match existing {
                    VbaVal::Udt { type_name, .. } => Some(type_name.clone()),
                    _ => None,
                });
            let mod_val = if let Some(ref tn) = mod_expected {
                coerced_val.coerce_to_declared_type_in_project(Some(tn), proj, Some(mod_key))?
            } else {
                coerced_val
            };
            let prev = budget
                .heap
                .module_vars
                .get_mut(mod_key)
                .and_then(|m| m.insert(key.to_string(), mod_val.clone()));
            if is_we {
                budget.heap.update_event_sink(mod_key, None, key, &mod_val);
            }
            return Ok(prev);
        }
        return Ok(f.locals.insert(key.to_string(), coerced_val));
    }
    let mod_field = proj.module_fields.get(mod_key).and_then(|fds| {
        fds.iter()
            .find(|fd| fd.name.eq_ignore_ascii_case(key))
            .map(|fd| fd.is_withevents)
    });
    if let Some(is_we) = mod_field {
        budget.ensure_module_vars(mod_key, proj)?;
        let mod_expected = budget
            .heap
            .module_vars
            .get(mod_key)
            .and_then(|m| m.get(key))
            .and_then(|existing| match existing {
                VbaVal::Udt { type_name, .. } => Some(type_name.clone()),
                _ => None,
            });
        let mod_val = if let Some(ref tn) = mod_expected {
            val.coerce_to_declared_type_in_project(Some(tn), proj, Some(mod_key))?
        } else {
            val
        };
        let prev = budget
            .heap
            .module_vars
            .get_mut(mod_key)
            .and_then(|m| m.insert(key.to_string(), mod_val.clone()));
        if is_we {
            budget.heap.update_event_sink(mod_key, None, key, &mod_val);
        }
        return Ok(prev);
    }
    Ok(f.locals.insert(key.to_string(), val))
}

pub(super) fn assign_indexed_var(
    f: &mut VbaFrame,
    key: &str,
    name: &str,
    idx_vals: &[VbaVal],
    rhs: VbaVal,
    budget: &mut ExecBudget,
) -> Result<(), GridError> {
    if let Some(VbaVal::Array(arr)) = f.locals.get_mut(key) {
        let mut idxs = Vec::with_capacity(idx_vals.len());
        for iv in idx_vals {
            idxs.push(iv.as_i64()?);
        }
        return arr.set(&idxs, rhs);
    }
    if let Some(VbaVal::ObjectRef(id)) = f.locals.get(key).cloned() {
        return assign_default_object_index(id, name, idx_vals, rhs, &mut budget.heap);
    }
    if let Some(obj_id) = f.me_obj {
        if let Some(VbaObject::ClassInstance { fields, .. }) = budget.heap.objs.get_mut(obj_id) {
            if let Some(VbaVal::Array(arr)) = fields.get_mut(key) {
                let mut idxs = Vec::with_capacity(idx_vals.len());
                for iv in idx_vals {
                    idxs.push(iv.as_i64()?);
                }
                return arr.set(&idxs, rhs);
            }
            if let Some(VbaVal::ObjectRef(inner_id)) = fields.get(key).cloned() {
                return assign_default_object_index(
                    inner_id,
                    name,
                    idx_vals,
                    rhs,
                    &mut budget.heap,
                );
            }
        }
    }
    if let Some(mod_map) = budget.heap.module_vars.get_mut(&f.module_key) {
        if let Some(VbaVal::Array(arr)) = mod_map.get_mut(key) {
            let mut idxs = Vec::with_capacity(idx_vals.len());
            for iv in idx_vals {
                idxs.push(iv.as_i64()?);
            }
            return arr.set(&idxs, rhs);
        }
        if let Some(VbaVal::ObjectRef(inner_id)) = mod_map.get(key).cloned() {
            return assign_default_object_index(inner_id, name, idx_vals, rhs, &mut budget.heap);
        }
    }
    Err(GridError::VbaError(format!(
        "'{name}' is not an indexable array"
    )))
}

#[derive(Debug, Clone)]
pub(super) enum UdtPathStep {
    Index(usize),
    Field {
        name: String,
        idx_count: Option<usize>,
    },
}

#[derive(Debug, Clone)]
pub(super) struct UdtLvalueTarget {
    pub root_var: String,
    pub steps: Vec<UdtPathStep>,
}

fn find_udt_field_type<'a>(
    proj: &'a CompiledProject,
    mod_key: &str,
    udt_type_name: &str,
    field_key: &str,
) -> Option<&'a str> {
    let tkey = udt_type_name.to_ascii_lowercase();
    let udef = proj
        .module_udts
        .get(&(mod_key.to_string(), tkey.clone()))
        .or_else(|| proj.udts.get(&tkey))?;
    udef.fields
        .iter()
        .find(|fd| fd.name.eq_ignore_ascii_case(field_key))
        .and_then(|fd| fd.type_name.as_deref())
}

pub(super) fn assign_udt_lvalue_in_val(
    root: &mut VbaVal,
    steps: &[UdtPathStep],
    prefix_vals: &[VbaVal],
    leaf_args: &[VbaVal],
    rhs: VbaVal,
    proj: &CompiledProject,
    mod_key: &str,
) -> Result<(), GridError> {
    let mut cur = root;
    let mut pcursor = 0usize;
    let last_idx = steps
        .len()
        .checked_sub(1)
        .ok_or_else(|| GridError::VbaError("empty UDT lvalue path".into()))?;
    for (step_idx, step) in steps.iter().enumerate() {
        let is_last = step_idx == last_idx;
        match step {
            UdtPathStep::Index(n) => {
                let mut idxs = Vec::with_capacity(*n);
                for iv in &prefix_vals[pcursor..pcursor + *n] {
                    idxs.push(iv.as_i64()?);
                }
                pcursor += *n;
                let VbaVal::Array(arr) = cur else {
                    return Err(GridError::VbaError("expected array along UDT path".into()));
                };
                cur = arr.get_mut(&idxs)?;
            }
            UdtPathStep::Field { name, idx_count } => {
                let VbaVal::Udt { type_name, fields } = cur else {
                    return Err(GridError::VbaError(format!(
                        "expected User-defined Type before '.{name}'"
                    )));
                };
                let ftype = find_udt_field_type(proj, mod_key, type_name, name);
                let slot = fields.get_mut(name).ok_or_else(|| {
                    GridError::VbaError(format!("unknown field '.{name}' on Type '{type_name}'"))
                })?;
                if is_last {
                    let coerced =
                        rhs.coerce_to_declared_type_in_project(ftype, proj, Some(mod_key))?;
                    if idx_count.is_some() {
                        let mut idxs = Vec::with_capacity(leaf_args.len());
                        for iv in leaf_args {
                            idxs.push(iv.as_i64()?);
                        }
                        let VbaVal::Array(arr) = slot else {
                            return Err(GridError::VbaError(format!(
                                "field '.{name}' on Type '{type_name}' is not an array"
                            )));
                        };
                        return arr.set(&idxs, coerced);
                    }
                    *slot = coerced;
                    return Ok(());
                }
                if let Some(n) = idx_count {
                    let mut idxs = Vec::with_capacity(*n);
                    for iv in &prefix_vals[pcursor..pcursor + *n] {
                        idxs.push(iv.as_i64()?);
                    }
                    pcursor += *n;
                    let VbaVal::Array(arr) = slot else {
                        return Err(GridError::VbaError(format!(
                            "field '.{name}' on Type '{type_name}' is not an array"
                        )));
                    };
                    cur = arr.get_mut(&idxs)?;
                } else {
                    cur = slot;
                }
            }
        }
    }
    Ok(())
}

pub(super) fn assign_udt_path_in_frame(
    f: &mut VbaFrame,
    target: &UdtLvalueTarget,
    prefix_vals: &[VbaVal],
    leaf_args: &[VbaVal],
    rhs: VbaVal,
    proj: &CompiledProject,
    budget: &mut ExecBudget,
) -> Result<bool, GridError> {
    let mod_key = f.module_key.clone();
    let root_key = target.root_var.as_str();
    if root_key == "me" {
        let Some(me_id) = f.me_obj else {
            return Ok(false);
        };
        let Some(VbaObject::ClassInstance { fields, .. }) = budget.heap.objs.get_mut(me_id) else {
            return Ok(false);
        };
        if let Some((UdtPathStep::Field { name, idx_count }, rest)) = target.steps.split_first() {
            if let Some(slot) = fields.get_mut(name) {
                if rest.is_empty() {
                    if let Some(n) = idx_count {
                        let mut idxs = Vec::with_capacity(*n);
                        for iv in leaf_args {
                            idxs.push(iv.as_i64()?);
                        }
                        if let VbaVal::Array(arr) = slot {
                            arr.set(&idxs, rhs)?;
                            return Ok(true);
                        }
                    }
                    return Ok(false);
                }
                assign_udt_lvalue_in_val(slot, rest, prefix_vals, leaf_args, rhs, proj, &mod_key)?;
                return Ok(true);
            }
        }
        return Ok(false);
    }
    if let Some(slot) = f.locals.get_mut(root_key) {
        if let VbaVal::ObjectRef(cid) = slot {
            let obj_id = *cid;
            if let Some(VbaObject::ClassInstance { fields, .. }) = budget.heap.objs.get_mut(obj_id)
            {
                if let Some((UdtPathStep::Field { name, .. }, rest)) = target.steps.split_first() {
                    if !rest.is_empty() {
                        if let Some(fld) = fields.get_mut(name) {
                            if matches!(fld, VbaVal::Udt { .. } | VbaVal::Array(_)) {
                                assign_udt_lvalue_in_val(
                                    fld,
                                    rest,
                                    prefix_vals,
                                    leaf_args,
                                    rhs,
                                    proj,
                                    &mod_key,
                                )?;
                                return Ok(true);
                            }
                        }
                    }
                }
            }
            return Ok(false);
        }
        assign_udt_lvalue_in_val(
            slot,
            &target.steps,
            prefix_vals,
            leaf_args,
            rhs,
            proj,
            &mod_key,
        )?;
        return Ok(true);
    }
    if let Some(me_id) = f.me_obj {
        if let Some(VbaObject::ClassInstance { fields, .. }) = budget.heap.objs.get_mut(me_id) {
            if let Some(slot) = fields.get_mut(root_key) {
                if matches!(slot, VbaVal::Udt { .. } | VbaVal::Array(_)) {
                    assign_udt_lvalue_in_val(
                        slot,
                        &target.steps,
                        prefix_vals,
                        leaf_args,
                        rhs,
                        proj,
                        &mod_key,
                    )?;
                    return Ok(true);
                }
            }
        }
    }
    if let Some(mod_map) = budget.heap.module_vars.get_mut(&mod_key) {
        if let Some(slot) = mod_map.get_mut(root_key) {
            if matches!(slot, VbaVal::Udt { .. } | VbaVal::Array(_)) {
                assign_udt_lvalue_in_val(
                    slot,
                    &target.steps,
                    prefix_vals,
                    leaf_args,
                    rhs,
                    proj,
                    &mod_key,
                )?;
                return Ok(true);
            }
        }
    }
    Ok(false)
}

fn assign_default_object_index(
    id: usize,
    name: &str,
    idx_vals: &[VbaVal],
    rhs: VbaVal,
    heap: &mut VbaHeap,
) -> Result<(), GridError> {
    if let Some(VbaObject::Dictionary {
        entries,
        compare_text,
    }) = heap.objs.get_mut(id)
    {
        if idx_vals.len() != 1 {
            return Err(GridError::VbaError(
                "Dictionary default assignment requires 1 key".into(),
            ));
        }
        let dk = idx_vals[0].as_str();
        if let Some((_, existing)) = entries
            .iter_mut()
            .find(|(k, _)| dict_key_matches(k, &dk, *compare_text))
        {
            *existing = rhs;
        } else {
            entries.push((dk, rhs));
        }
        return Ok(());
    }
    Err(GridError::VbaError(format!(
        "'{name}' is not an indexable array"
    )))
}

fn dict_key_matches(existing: &str, query: &str, compare_text: bool) -> bool {
    if compare_text {
        existing.eq_ignore_ascii_case(query)
    } else {
        existing == query
    }
}

fn collection_resolve_idx(
    items: &[(Option<String>, VbaVal)],
    key_or_idx: &VbaVal,
) -> Result<usize, GridError> {
    match key_or_idx {
        VbaVal::Int(i) => {
            if *i < 1 || (*i as usize) > items.len() {
                Err(GridError::VbaError(format!(
                    "Collection index {i} out of bounds"
                )))
            } else {
                Ok((*i - 1) as usize)
            }
        }
        VbaVal::Float(f) if f.fract() == 0.0 => {
            let i = *f as i64;
            if i < 1 || (i as usize) > items.len() {
                Err(GridError::VbaError(format!(
                    "Collection index {i} out of bounds"
                )))
            } else {
                Ok((i - 1) as usize)
            }
        }
        other => {
            let target = other.as_str();
            items
                .iter()
                .position(|(k_opt, _)| {
                    k_opt
                        .as_deref()
                        .is_some_and(|k| k.eq_ignore_ascii_case(&target))
                })
                .ok_or_else(|| GridError::VbaError(format!("Collection key '{target}' not found")))
        }
    }
}

pub(super) fn collect_for_each_items(
    iterable: VbaVal,
    heap: &VbaHeap,
    host: &mut Option<&mut dyn VbaWorkbookHost>,
) -> Result<Vec<VbaVal>, GridError> {
    match iterable {
        VbaVal::Array(arr) => Ok(arr.data),
        VbaVal::RangeRef {
            sheet,
            r0,
            c0,
            r1,
            c1,
        } => {
            let r_cnt = (r1 - r0 + 1) as usize;
            let c_cnt = (c1 - c0 + 1) as usize;
            if r_cnt.saturating_mul(c_cnt) > MAX_VBA_ARRAY_ELEMS {
                return Err(GridError::VbaError(
                    "For Each Range exceeds size limit".into(),
                ));
            }
            let mut items = Vec::with_capacity(r_cnt * c_cnt);
            for r in r0..=r1 {
                for c in c0..=c1 {
                    items.push(VbaVal::RangeRef {
                        sheet: sheet.clone(),
                        r0: r,
                        c0: c,
                        r1: r,
                        c1: c,
                    });
                }
            }
            Ok(items)
        }
        VbaVal::WorksheetsRef => {
            let names = host
                .as_deref()
                .map_or_else(Vec::new, VbaWorkbookHost::sheet_names);
            Ok(names.into_iter().map(VbaVal::SheetRef).collect())
        }
        VbaVal::FormControlsRef(id) => match heap.objs.get(id) {
            Some(VbaObject::UserForm {
                controls,
                control_order,
                ..
            }) => Ok(control_order
                .iter()
                .filter(|ctrl_key| controls.contains_key(*ctrl_key))
                .map(|ctrl_key| VbaVal::FormControlRef {
                    obj_id: id,
                    ctrl_key: ctrl_key.clone(),
                })
                .collect()),
            _ => Err(GridError::VbaError(
                "invalid UserForm.Controls reference".into(),
            )),
        },
        VbaVal::ObjectRef(id) => match heap.objs.get(id) {
            Some(VbaObject::Dictionary { entries, .. }) => Ok(entries
                .iter()
                .map(|(k, _)| VbaVal::Text(k.clone()))
                .collect()),
            Some(VbaObject::Collection { items }) => {
                Ok(items.iter().map(|(_, v)| v.clone()).collect())
            }
            Some(VbaObject::RegExpMatchCollection { match_ids }) => {
                Ok(match_ids.iter().copied().map(VbaVal::ObjectRef).collect())
            }
            Some(VbaObject::RegExpSubMatches { items }) => Ok(items
                .iter()
                .map(|opt| {
                    opt.as_ref()
                        .map_or(VbaVal::Empty, |s| VbaVal::Text(s.clone()))
                })
                .collect()),
            Some(VbaObject::UserForm {
                controls,
                control_order,
                ..
            }) => Ok(control_order
                .iter()
                .filter(|ctrl_key| controls.contains_key(*ctrl_key))
                .map(|ctrl_key| VbaVal::FormControlRef {
                    obj_id: id,
                    ctrl_key: ctrl_key.clone(),
                })
                .collect()),
            _ => Err(GridError::VbaError(
                "object does not support For Each".into(),
            )),
        },
        _ => Err(GridError::VbaError(
            "For Each requires an Array, Range, Collection, Dictionary, or Worksheets".into(),
        )),
    }
}

pub(super) fn exec_unload_val(
    target: VbaVal,
    heap: &mut VbaHeap,
    host: &mut Option<&mut dyn VbaWorkbookHost>,
) {
    if let VbaVal::ObjectRef(id) = target {
        if let Some(VbaObject::UserForm { name, closed, .. }) = heap.objs.get_mut(id) {
            *closed = true;
            let form_name = name.clone();
            if let Some(h) = host.as_deref_mut() {
                h.on_userform_unload(&form_name);
            }
        }
    } else if let Some(h) = host.as_deref_mut() {
        h.on_userform_unload("");
    }
}

fn resolve_controls_key_in(
    controls: &HashMap<String, UserFormCtrlRuntime>,
    control_order: &[String],
    arg: &VbaVal,
) -> Result<String, GridError> {
    let active_order: Vec<&String> = control_order
        .iter()
        .filter(|k| controls.contains_key(*k))
        .collect();
    if matches!(arg, VbaVal::Int(_) | VbaVal::Float(_)) {
        let idx = arg.as_i64()?;
        if idx < 0 || (idx as usize) >= active_order.len() {
            return Err(GridError::VbaError(format!(
                "Controls index {idx} out of bounds"
            )));
        }
        return Ok(active_order[idx as usize].clone());
    }
    let key = arg.as_str().trim().to_ascii_lowercase();
    if controls.contains_key(&key) {
        return Ok(key);
    }
    if let Ok(idx) = key.parse::<i64>() {
        if idx >= 0 && (idx as usize) < active_order.len() {
            return Ok(active_order[idx as usize].clone());
        }
    }
    Err(GridError::VbaError(format!(
        "UserForm control '{}' not found",
        arg.as_str()
    )))
}

fn eval_form_controls_member(
    obj_id: usize,
    m_low: &str,
    member: &str,
    mat: &[VbaVal],
    heap: &mut VbaHeap,
) -> Result<VbaVal, GridError> {
    let Some(VbaObject::UserForm {
        controls,
        control_order,
        removed_controls,
        ..
    }) = heap.objs.get_mut(obj_id)
    else {
        return Err(GridError::VbaError("invalid UserForm reference".into()));
    };
    match m_low {
        "count" => {
            let cnt = control_order
                .iter()
                .filter(|k| controls.contains_key(*k))
                .count() as i64;
            Ok(VbaVal::Int(cnt))
        }
        "item" | "" => {
            let key_arg = mat.first().ok_or_else(|| {
                GridError::VbaError("Controls.Item requires index or control name".into())
            })?;
            let ck = resolve_controls_key_in(controls, control_order, key_arg)?;
            Ok(VbaVal::FormControlRef {
                obj_id,
                ctrl_key: ck,
            })
        }
        "add" => {
            let prog_id = mat
                .first()
                .ok_or_else(|| GridError::VbaError("Controls.Add requires ProgID".into()))?
                .as_str();
            let prog_low = prog_id.trim().to_ascii_lowercase();
            if is_blocked_external_name(&prog_low)
                || prog_low.contains("scripting.")
                || prog_low.contains("wscript.")
                || prog_low.contains("adodb.")
                || prog_low.contains("msxml")
            {
                return Err(GridError::VbaSecurityError(format!(
                    "External ProgID '{prog_id}' is blocked in Controls.Add"
                )));
            }
            let kind = VbaUserFormControlKind::parse_flexible(&prog_id);
            let active_cnt = control_order
                .iter()
                .filter(|k| controls.contains_key(*k))
                .count();
            let name = match mat.get(1).filter(|v| !matches!(v, VbaVal::Missing)) {
                Some(v) if !v.as_str().trim().is_empty() => v.as_str().trim().to_string(),
                _ => {
                    let prefix = kind.as_str();
                    let mut n = 1usize;
                    while controls.contains_key(&format!("{prefix}{n}").to_ascii_lowercase()) {
                        n += 1;
                    }
                    format!("{prefix}{n}")
                }
            };
            let visible = mat
                .get(2)
                .filter(|v| !matches!(v, VbaVal::Missing))
                .map_or(Ok(true), VbaVal::as_bool)?;
            let k_low = name.to_ascii_lowercase();
            let (def_w, def_h) = kind.default_dimensions();
            let caption = if matches!(
                kind,
                VbaUserFormControlKind::Label
                    | VbaUserFormControlKind::CommandButton
                    | VbaUserFormControlKind::CheckBox
                    | VbaUserFormControlKind::OptionButton
                    | VbaUserFormControlKind::ToggleButton
                    | VbaUserFormControlKind::Frame
            ) {
                name.clone()
            } else {
                String::new()
            };
            let init_val = if matches!(
                kind,
                VbaUserFormControlKind::CheckBox
                    | VbaUserFormControlKind::OptionButton
                    | VbaUserFormControlKind::ToggleButton
            ) {
                VbaVal::Bool(false)
            } else if matches!(
                kind,
                VbaUserFormControlKind::SpinButton | VbaUserFormControlKind::ScrollBar
            ) {
                VbaVal::Int(0)
            } else {
                VbaVal::Text(String::new())
            };
            removed_controls.retain(|rk| rk != &k_low);
            let ord = if !control_order.contains(&k_low) {
                let o = control_order.len();
                control_order.push(k_low.clone());
                o
            } else {
                control_order.iter().position(|x| x == &k_low).unwrap_or(0)
            };
            controls.insert(
                k_low.clone(),
                UserFormCtrlRuntime {
                    name,
                    kind,
                    caption,
                    value: init_val,
                    items: Vec::new(),
                    min_val: None,
                    max_val: None,
                    small_change: None,
                    large_change: None,
                    enabled: true,
                    visible,
                    left: 12,
                    top: 12 + (active_cnt as i32) * 28,
                    width: def_w,
                    height: def_h,
                    parent: None,
                    page_index: None,
                    order: ord,
                },
            );
            Ok(VbaVal::FormControlRef {
                obj_id,
                ctrl_key: k_low,
            })
        }
        "remove" => {
            let key_arg = mat.first().ok_or_else(|| {
                GridError::VbaError("Controls.Remove requires index or control name".into())
            })?;
            let k_low = resolve_controls_key_in(controls, control_order, key_arg)?;
            controls.remove(&k_low);
            control_order.retain(|x| x != &k_low);
            if !removed_controls.contains(&k_low) {
                removed_controls.push(k_low);
            }
            Ok(VbaVal::Empty)
        }
        _ => Err(GridError::VbaError(format!(
            "unsupported Controls member '.{member}'"
        ))),
    }
}

fn eval_userform_ctrl_prop_get(
    ctrl: Option<&UserFormCtrlRuntime>,
    m_low: &str,
    member: &str,
    arg_vals: &[VbaVal],
    host: &mut Option<&mut dyn VbaWorkbookHost>,
) -> Result<VbaVal, GridError> {
    let mat0 = arg_vals
        .first()
        .map(|v| materialize_vba_val(v.clone(), host))
        .transpose()?;
    match m_low {
        "name" => Ok(VbaVal::Text(
            ctrl.map_or_else(String::new, |s| s.name.clone()),
        )),
        "progid" => Ok(VbaVal::Text(ctrl.map_or_else(
            || "Forms.Label.1".to_string(),
            |s| s.kind.as_prog_id().to_string(),
        ))),
        "left" => Ok(VbaVal::Int(i64::from(ctrl.map_or(0, |s| s.left)))),
        "top" => Ok(VbaVal::Int(i64::from(ctrl.map_or(0, |s| s.top)))),
        "width" => Ok(VbaVal::Int(i64::from(ctrl.map_or(0, |s| s.width)))),
        "height" => Ok(VbaVal::Int(i64::from(ctrl.map_or(0, |s| s.height)))),
        "value" => Ok(ctrl.map_or(VbaVal::Empty, |s| s.value.clone())),
        "text" => Ok(VbaVal::Text(
            ctrl.map_or_else(String::new, |s| s.value.as_str()),
        )),
        "caption" => Ok(VbaVal::Text(
            ctrl.map_or_else(String::new, |s| s.caption.clone()),
        )),
        "min" => Ok(VbaVal::Int(i64::from(
            ctrl.and_then(|s| s.min_val).unwrap_or(0),
        ))),
        "max" => Ok(VbaVal::Int(i64::from(
            ctrl.and_then(|s| s.max_val).unwrap_or(100),
        ))),
        "smallchange" => Ok(VbaVal::Int(i64::from(
            ctrl.and_then(|s| s.small_change).unwrap_or(1),
        ))),
        "largechange" => Ok(VbaVal::Int(i64::from(
            ctrl.and_then(|s| s.large_change).unwrap_or(10),
        ))),
        "enabled" => Ok(VbaVal::Bool(ctrl.is_none_or(|s| s.enabled))),
        "visible" => Ok(VbaVal::Bool(ctrl.is_none_or(|s| s.visible))),
        "listcount" => Ok(VbaVal::Int(ctrl.map_or(0, |s| s.items.len() as i64))),
        "listindex" => {
            let Some(st) = ctrl else {
                return Ok(VbaVal::Int(-1));
            };
            let cur = st.value.as_str();
            let idx = st
                .items
                .iter()
                .position(|it| it == &cur)
                .map_or(-1, |i| i as i64);
            Ok(VbaVal::Int(idx))
        }
        "list" => {
            let items = ctrl.map_or(&[][..], |s| s.items.as_slice());
            if let Some(iv) = mat0 {
                let idx = iv.as_i64()?;
                if idx < 0 || (idx as usize) >= items.len() {
                    return Err(GridError::VbaError(format!(
                        "Control.List index {idx} out of bounds"
                    )));
                }
                Ok(VbaVal::Text(items[idx as usize].clone()))
            } else {
                Ok(VbaVal::Array(VbaArray::from_1d(
                    0,
                    items.iter().cloned().map(VbaVal::Text).collect(),
                )?))
            }
        }
        _ => Err(GridError::VbaError(format!(
            "unsupported UserForm control member '.{member}'"
        ))),
    }
}

fn assign_userform_ctrl_prop(
    entry: &mut UserFormCtrlRuntime,
    m_low: &str,
    member: &str,
    arg_vals: &[VbaVal],
    rhs: VbaVal,
    host: &mut Option<&mut dyn VbaWorkbookHost>,
) -> Result<(), GridError> {
    match m_low {
        "value" | "text" => {
            entry.value = rhs;
            Ok(())
        }
        "caption" => {
            entry.caption = rhs.as_str();
            Ok(())
        }
        "left" => {
            entry.left = rhs.as_f64()?.round() as i32;
            Ok(())
        }
        "top" => {
            entry.top = rhs.as_f64()?.round() as i32;
            Ok(())
        }
        "width" => {
            entry.width = (rhs.as_f64()?.round() as i32).max(1);
            Ok(())
        }
        "height" => {
            entry.height = (rhs.as_f64()?.round() as i32).max(1);
            Ok(())
        }
        "min" => {
            entry.min_val = Some(rhs.as_i64()? as i32);
            Ok(())
        }
        "max" => {
            entry.max_val = Some(rhs.as_i64()? as i32);
            Ok(())
        }
        "smallchange" => {
            entry.small_change = Some(rhs.as_i64()? as i32);
            Ok(())
        }
        "largechange" => {
            entry.large_change = Some(rhs.as_i64()? as i32);
            Ok(())
        }
        "enabled" => {
            entry.enabled = rhs.as_bool()?;
            Ok(())
        }
        "visible" => {
            entry.visible = rhs.as_bool()?;
            Ok(())
        }
        "listindex" => {
            let idx = rhs.as_i64()?;
            if idx < 0 {
                entry.value = VbaVal::Text(String::new());
            } else if let Some(it) = entry.items.get(idx as usize) {
                entry.value = VbaVal::Text(it.clone());
            } else {
                return Err(GridError::VbaError(format!(
                    "ListIndex {idx} out of bounds"
                )));
            }
            Ok(())
        }
        "list" => {
            if let Some(iv) = arg_vals.first() {
                let idx = materialize_vba_val(iv.clone(), host)?.as_i64()?;
                if idx < 0 || (idx as usize) >= entry.items.len() {
                    return Err(GridError::VbaError(format!(
                        "Control.List index {idx} out of bounds"
                    )));
                }
                entry.items[idx as usize] = rhs.as_str();
            } else if let VbaVal::Array(arr) = rhs {
                entry.items = arr.data.into_iter().map(|v| v.as_str()).collect();
            } else {
                return Err(GridError::VbaError("Control.List expects an array".into()));
            }
            Ok(())
        }
        _ => Err(GridError::VbaError(format!(
            "unsupported UserForm control property '.{member} ='"
        ))),
    }
}

pub(super) fn eval_sync_member_get(
    base: VbaVal,
    member: &str,
    has_args: bool,
    arg_vals: &mut Vec<VbaVal>,
    proj: &CompiledProject,
    budget: &mut ExecBudget,
    host: &mut Option<&mut dyn VbaWorkbookHost>,
) -> Result<MemberOutcome, GridError> {
    let m_low = member.to_ascii_lowercase();
    if is_blocked_external_name(&m_low) {
        return Err(GridError::VbaSecurityError(format!(
            "External member '{member}' is blocked in VBA sandbox"
        )));
    }
    match base {
        VbaVal::FormControlsRef(id) => {
            let mut mat = Vec::with_capacity(arg_vals.len());
            for a in arg_vals.iter() {
                mat.push(materialize_vba_val(
                    resolve_form_control_if_needed(a.clone(), &budget.heap),
                    host,
                )?);
            }
            let val = eval_form_controls_member(id, &m_low, member, &mat, &mut budget.heap)?;
            Ok(MemberOutcome::Done(val))
        }
        VbaVal::WorksheetsRef => match m_low.as_str() {
            "count" => Ok(MemberOutcome::Done(VbaVal::Int(
                host.as_deref().map_or(0, |h| h.sheet_names().len() as i64),
            ))),
            "item" => {
                let v = eval_host_global_call("worksheets", arg_vals, host)?
                    .ok_or_else(|| GridError::VbaError("Worksheets.Item failed".into()))?;
                Ok(MemberOutcome::Done(v))
            }
            _ => Err(GridError::VbaError(format!(
                "unsupported Worksheets member '.{member}'"
            ))),
        },
        VbaVal::ApplicationRef => match m_low.as_str() {
            "enableevents" => Ok(MemberOutcome::Done(VbaVal::Bool(budget.enable_events))),
            "activesheet" => {
                let Some(h) = host.as_deref() else {
                    return Err(GridError::VbaError(
                        "Application.ActiveSheet requires workbook macro host".into(),
                    ));
                };
                Ok(MemberOutcome::Done(VbaVal::SheetRef(h.active_sheet())))
            }
            "worksheets" | "sheets" => {
                if arg_vals.is_empty() {
                    Ok(MemberOutcome::Done(VbaVal::WorksheetsRef))
                } else {
                    let v =
                        eval_host_global_call("worksheets", arg_vals, host)?.ok_or_else(|| {
                            GridError::VbaError("Application.Worksheets failed".into())
                        })?;
                    Ok(MemberOutcome::Done(v))
                }
            }
            "range" | "cells" => {
                let v = eval_host_global_call(&m_low, arg_vals, host)?
                    .ok_or_else(|| GridError::VbaError(format!("Application.{member} failed")))?;
                Ok(MemberOutcome::Done(v))
            }
            "inputbox" => {
                let v = eval_host_global_call("inputbox", arg_vals, host)?
                    .ok_or_else(|| GridError::VbaError("Application.InputBox failed".into()))?;
                Ok(MemberOutcome::Done(v))
            }
            _ => Err(GridError::VbaError(format!(
                "unsupported Application member '.{member}'"
            ))),
        },
        VbaVal::ModuleRef(mod_key) => {
            for pk in [
                VbaProcedureKind::PropertyGet,
                VbaProcedureKind::Function,
                VbaProcedureKind::Sub,
            ] {
                if let Some(proc) = proj.module_props.get(&(mod_key.clone(), m_low.clone(), pk)) {
                    return Ok(MemberOutcome::PushProc {
                        proc: Box::new(proc.clone()),
                        mod_key,
                        me_obj: None,
                        args: std::mem::take(arg_vals),
                        discard_ret: false,
                        post_init_show_form: None,
                    });
                }
            }
            if let Some(proc) = proj.module_procs.get(&(mod_key.clone(), m_low.clone())) {
                return Ok(MemberOutcome::PushProc {
                    proc: Box::new(proc.clone()),
                    mod_key,
                    me_obj: None,
                    args: std::mem::take(arg_vals),
                    discard_ret: false,
                    post_init_show_form: None,
                });
            }
            if let Some(v) = budget
                .heap
                .module_vars
                .get(&mod_key)
                .and_then(|m| m.get(&m_low))
            {
                if has_args && !arg_vals.is_empty() {
                    if let Some(indexed) =
                        eval_indexed_local_val(Some(v), member, arg_vals, &budget.heap, host)?
                    {
                        return Ok(MemberOutcome::Done(indexed));
                    }
                }
                return Ok(MemberOutcome::Done(v.clone()));
            }
            Err(GridError::VbaError(format!(
                "unsupported module member '{mod_key}.{member}'"
            )))
        }
        VbaVal::ErrObjRef => match m_low.as_str() {
            "number" => Ok(MemberOutcome::Done(VbaVal::Int(budget.err_state.number))),
            "description" => Ok(MemberOutcome::Done(VbaVal::Text(
                budget.err_state.description.clone(),
            ))),
            "source" => Ok(MemberOutcome::Done(VbaVal::Text(
                budget.err_state.source.clone(),
            ))),
            "clear" => {
                budget.err_state.clear();
                Ok(MemberOutcome::Done(VbaVal::Empty))
            }
            _ => Err(GridError::VbaError(format!(
                "unsupported Err member '.{member}'"
            ))),
        },
        VbaVal::FormControlRef { obj_id, ctrl_key } => {
            let st_clone = match budget.heap.objs.get(obj_id) {
                Some(VbaObject::UserForm { controls, .. }) => controls.get(&ctrl_key).cloned(),
                _ => return Err(GridError::VbaError("invalid UserForm reference".into())),
            };
            let v = eval_userform_ctrl_prop_get(st_clone.as_ref(), &m_low, member, arg_vals, host)?;
            Ok(MemberOutcome::Done(v))
        }
        VbaVal::ObjectRef(id) => {
            enum ObjDispatch {
                Class(String),
                Form(String),
                Other,
            }
            let kind = match budget.heap.objs.get(id) {
                Some(VbaObject::ClassInstance { class_name, .. }) => {
                    ObjDispatch::Class(class_name.to_ascii_lowercase())
                }
                Some(VbaObject::UserForm { name, .. }) => {
                    ObjDispatch::Form(name.to_ascii_lowercase())
                }
                Some(_) => ObjDispatch::Other,
                None => return Err(GridError::VbaError("invalid VBA object handle".into())),
            };

            if let ObjDispatch::Class(cls_key) = kind {
                for pk in [
                    VbaProcedureKind::PropertyGet,
                    VbaProcedureKind::Function,
                    VbaProcedureKind::Sub,
                ] {
                    if let Some(proc) = resolve_class_member_proc(proj, &cls_key, &m_low, pk) {
                        return Ok(MemberOutcome::PushProc {
                            proc: Box::new(proc),
                            mod_key: cls_key,
                            me_obj: Some(id),
                            args: std::mem::take(arg_vals),
                            discard_ret: false,
                            post_init_show_form: None,
                        });
                    }
                }
                let field_val_opt = match budget.heap.objs.get(id) {
                    Some(VbaObject::ClassInstance { fields, .. }) => fields.get(&m_low).cloned(),
                    _ => None,
                };
                if let Some(fv) = field_val_opt {
                    if matches!(fv, VbaVal::Empty) {
                        if let Some(cdef) = proj.classes.get(&cls_key) {
                            if let Some(fd) = cdef
                                .fields
                                .iter()
                                .find(|fd| fd.name.eq_ignore_ascii_case(&m_low) && fd.is_new)
                            {
                                if let Some(ref tname) = fd.type_name {
                                    let (new_v, _init) = instantiate_class_skeleton(
                                        tname,
                                        proj,
                                        budget,
                                        host.as_deref(),
                                    )?;
                                    if let Some(VbaObject::ClassInstance { fields, .. }) =
                                        budget.heap.objs.get_mut(id)
                                    {
                                        fields.insert(m_low.clone(), new_v.clone());
                                    }
                                    return Ok(MemberOutcome::Done(new_v));
                                }
                            }
                        }
                    }
                    if has_args && !arg_vals.is_empty() {
                        if let Some(indexed) =
                            eval_indexed_local_val(Some(&fv), member, arg_vals, &budget.heap, host)?
                        {
                            return Ok(MemberOutcome::Done(indexed));
                        }
                    }
                    return Ok(MemberOutcome::Done(fv));
                }
                return Err(GridError::VbaError(format!(
                    "unsupported member '.{member}' on class '{cls_key}'"
                )));
            }

            if let ObjDispatch::Form(mod_key) = &kind {
                for pk in [
                    VbaProcedureKind::PropertyGet,
                    VbaProcedureKind::Function,
                    VbaProcedureKind::Sub,
                ] {
                    if let Some(proc) = proj.module_props.get(&(mod_key.clone(), m_low.clone(), pk))
                    {
                        return Ok(MemberOutcome::PushProc {
                            proc: Box::new(proc.clone()),
                            mod_key: mod_key.clone(),
                            me_obj: Some(id),
                            args: std::mem::take(arg_vals),
                            discard_ret: false,
                            post_init_show_form: None,
                        });
                    }
                }
            }

            let mut mat = Vec::with_capacity(arg_vals.len());
            for a in arg_vals.iter() {
                mat.push(materialize_vba_val(
                    resolve_form_control_if_needed(a.clone(), &budget.heap),
                    host,
                )?);
            }
            if let Some(reg_val) =
                eval_regexp_member_get(id, &m_low, member, &mat, &mut budget.heap)?
            {
                return Ok(MemberOutcome::Done(reg_val));
            }
            if let Some(fso_or_com) = eval_fso_or_com_member_get(
                id,
                &m_low,
                member,
                has_args,
                &mat,
                &mut budget.heap,
                host.as_deref(),
            )? {
                return Ok(MemberOutcome::Done(fso_or_com));
            }
            let v = match budget.heap.objs.get(id) {
                Some(VbaObject::Dictionary {
                    entries,
                    compare_text,
                }) => match m_low.as_str() {
                    "count" => VbaVal::Int(entries.len() as i64),
                    "comparemode" => VbaVal::Int(i64::from(*compare_text)),
                    "exists" => {
                        let key = mat.first().map_or_else(String::new, VbaVal::as_str);
                        VbaVal::Bool(
                            entries
                                .iter()
                                .any(|(k, _)| dict_key_matches(k, &key, *compare_text)),
                        )
                    }
                    "item" | "" => {
                        let key = mat
                            .first()
                            .ok_or_else(|| {
                                GridError::VbaError("Dictionary.Item requires key".into())
                            })?
                            .as_str();
                        entries
                            .iter()
                            .find(|(k, _)| dict_key_matches(k, &key, *compare_text))
                            .map_or(VbaVal::Empty, |(_, val)| val.clone())
                    }
                    "keys" => {
                        let items: Vec<VbaVal> = entries
                            .iter()
                            .map(|(k, _)| VbaVal::Text(k.clone()))
                            .collect();
                        VbaVal::Array(VbaArray::from_1d(0, items)?)
                    }
                    "items" => {
                        let items: Vec<VbaVal> =
                            entries.iter().map(|(_, val)| val.clone()).collect();
                        VbaVal::Array(VbaArray::from_1d(0, items)?)
                    }
                    _ => {
                        return Err(GridError::VbaError(format!(
                            "unsupported Dictionary member '.{member}'"
                        )))
                    }
                },
                Some(VbaObject::Collection { items }) => match m_low.as_str() {
                    "count" => VbaVal::Int(items.len() as i64),
                    "item" | "" => {
                        let key_or_idx = mat.first().ok_or_else(|| {
                            GridError::VbaError("Collection.Item requires index or key".into())
                        })?;
                        let idx = collection_resolve_idx(items, key_or_idx)?;
                        items[idx].1.clone()
                    }
                    _ => {
                        return Err(GridError::VbaError(format!(
                            "unsupported Collection member '.{member}'"
                        )))
                    }
                },
                Some(VbaObject::UserForm {
                    name,
                    caption,
                    controls,
                    control_order,
                    ..
                }) => {
                    if m_low == "name" {
                        VbaVal::Text(name.clone())
                    } else if m_low == "caption" {
                        VbaVal::Text(caption.clone())
                    } else if m_low == "controls" {
                        if has_args && !mat.is_empty() {
                            let ck = resolve_controls_key_in(controls, control_order, &mat[0])?;
                            VbaVal::FormControlRef {
                                obj_id: id,
                                ctrl_key: ck,
                            }
                        } else {
                            VbaVal::FormControlsRef(id)
                        }
                    } else {
                        VbaVal::FormControlRef {
                            obj_id: id,
                            ctrl_key: m_low,
                        }
                    }
                }
                _ => return Err(GridError::VbaError("invalid VBA object handle".into())),
            };
            Ok(MemberOutcome::Done(v))
        }
        VbaVal::SheetRef(sh) => {
            let v = eval_sheet_member_val(&sh, &m_low, arg_vals, host)?;
            Ok(MemberOutcome::Done(v))
        }
        VbaVal::RangeRef {
            sheet,
            r0,
            c0,
            r1,
            c1,
        } => {
            let v = eval_range_member_val(
                VbaRangeTarget {
                    sheet: &sheet,
                    r0,
                    c0,
                    r1,
                    c1,
                },
                &m_low,
                arg_vals,
                host,
            )?;
            Ok(MemberOutcome::Done(v))
        }
        VbaVal::Udt { type_name, fields } => {
            let fv = fields.get(&m_low).cloned().ok_or_else(|| {
                GridError::VbaError(format!("unknown field '.{member}' on Type '{type_name}'"))
            })?;
            if has_args && !arg_vals.is_empty() {
                if let Some(indexed) =
                    eval_indexed_local_val(Some(&fv), member, arg_vals, &budget.heap, host)?
                {
                    return Ok(MemberOutcome::Done(indexed));
                }
            }
            Ok(MemberOutcome::Done(fv))
        }
        v if m_low == "value" => Ok(MemberOutcome::Done(v)),
        VbaVal::Array(arr) => {
            let v = match m_low.as_str() {
                "count" => VbaVal::Int(arr.data.len() as i64),
                "rows" => VbaVal::Array(VbaArray::from_1d(
                    1,
                    vec![VbaVal::Int(
                        arr.dims.first().map_or(1, |(lo, hi)| hi - lo + 1),
                    )],
                )?),
                "columns" => VbaVal::Array(VbaArray::from_1d(
                    1,
                    vec![VbaVal::Int(
                        arr.dims.get(1).map_or(1, |(lo, hi)| hi - lo + 1),
                    )],
                )?),
                "cells" => {
                    if has_args && !arg_vals.is_empty() {
                        let mut idxs = Vec::with_capacity(arg_vals.len());
                        for av in arg_vals.iter() {
                            idxs.push(materialize_vba_val(av.clone(), host)?.as_i64()?);
                        }
                        if idxs.len() == 1 && arr.dims.len() == 2 {
                            let r_len = arr.dims[0].1 - arr.dims[0].0 + 1;
                            let c_len = arr.dims[1].1 - arr.dims[1].0 + 1;
                            let zero = idxs[0] - 1;
                            let r = (zero / c_len) + arr.dims[0].0;
                            let c = (zero % c_len) + arr.dims[1].0;
                            if r > arr.dims[0].0 + r_len - 1 {
                                return Err(GridError::VbaError(
                                    "Cells index out of bounds".into(),
                                ));
                            }
                            arr.get(&[r, c])?
                        } else {
                            arr.get(&idxs)?
                        }
                    } else {
                        VbaVal::Array(arr)
                    }
                }
                "" if has_args && !arg_vals.is_empty() => {
                    let mut idxs = Vec::with_capacity(arg_vals.len());
                    for av in arg_vals.iter() {
                        idxs.push(materialize_vba_val(av.clone(), host)?.as_i64()?);
                    }
                    arr.get(&idxs)?
                }
                _ => {
                    return Err(GridError::VbaError(format!(
                        "unsupported member access '.{member}' in VBA sandbox"
                    )))
                }
            };
            Ok(MemberOutcome::Done(v))
        }
        other if m_low == "count" => Ok(MemberOutcome::Done(VbaVal::Int(match other {
            VbaVal::Empty => 0,
            _ => 1,
        }))),
        _ => Err(GridError::VbaError(format!(
            "unsupported member access '.{member}' in VBA sandbox"
        ))),
    }
}

#[allow(clippy::too_many_arguments)]
pub(super) fn assign_sync_member(
    base: VbaVal,
    member: &str,
    _has_args: bool,
    arg_vals: &mut Vec<VbaVal>,
    rhs: VbaVal,
    is_set: bool,
    proj: &CompiledProject,
    budget: &mut ExecBudget,
    host: &mut Option<&mut dyn VbaWorkbookHost>,
) -> Result<MemberOutcome, GridError> {
    let m_low = member.to_ascii_lowercase();
    if is_blocked_external_name(&m_low) {
        return Err(GridError::VbaSecurityError(format!(
            "External member '{member}' is blocked in VBA sandbox"
        )));
    }
    match base {
        VbaVal::ApplicationRef => {
            if m_low == "enableevents" {
                budget.enable_events = rhs.as_bool()?;
                return Ok(MemberOutcome::Done(VbaVal::Empty));
            }
            Err(GridError::VbaError(format!(
                "unsupported Application property '{member}'"
            )))
        }
        VbaVal::ErrObjRef => match m_low.as_str() {
            "number" => {
                budget.err_state.number = rhs.as_i64()?;
                Ok(MemberOutcome::Done(VbaVal::Empty))
            }
            "description" => {
                budget.err_state.description = rhs.as_str();
                Ok(MemberOutcome::Done(VbaVal::Empty))
            }
            "source" => {
                budget.err_state.source = rhs.as_str();
                Ok(MemberOutcome::Done(VbaVal::Empty))
            }
            _ => Err(GridError::VbaError(format!(
                "unsupported Err property assignment '.{member} ='"
            ))),
        },
        VbaVal::ModuleRef(mod_key) => {
            if let Some(proc) = proj.module_props.get(&(
                mod_key.clone(),
                m_low.clone(),
                if is_set {
                    VbaProcedureKind::PropertySet
                } else {
                    VbaProcedureKind::PropertyLet
                },
            )) {
                let mut args = std::mem::take(arg_vals);
                args.push(rhs);
                return Ok(MemberOutcome::PushProc {
                    proc: Box::new(proc.clone()),
                    mod_key,
                    me_obj: None,
                    args,
                    discard_ret: true,
                    post_init_show_form: None,
                });
            }
            let vars = budget.heap.module_vars.entry(mod_key.clone()).or_default();
            vars.insert(m_low, rhs);
            Ok(MemberOutcome::Done(VbaVal::Empty))
        }
        VbaVal::FormControlRef { obj_id, ctrl_key } => {
            let Some(VbaObject::UserForm { controls, .. }) = budget.heap.objs.get_mut(obj_id)
            else {
                return Err(GridError::VbaError("invalid UserForm reference".into()));
            };
            let entry = controls
                .entry(ctrl_key.clone())
                .or_insert_with(|| UserFormCtrlRuntime::new_default(ctrl_key, VbaVal::Empty));
            assign_userform_ctrl_prop(entry, &m_low, member, arg_vals, rhs, host)?;
            Ok(MemberOutcome::Done(VbaVal::Empty))
        }
        VbaVal::ObjectRef(id) => {
            enum AssignKind {
                Class(String),
                Form(String),
                Other,
            }
            let kind = match budget.heap.objs.get(id) {
                Some(VbaObject::ClassInstance { class_name, .. }) => {
                    AssignKind::Class(class_name.to_ascii_lowercase())
                }
                Some(VbaObject::UserForm { name, .. }) => {
                    AssignKind::Form(name.to_ascii_lowercase())
                }
                Some(_) => AssignKind::Other,
                None => return Err(GridError::VbaError("invalid VBA object handle".into())),
            };

            let target_prop_kind = if is_set {
                VbaProcedureKind::PropertySet
            } else {
                VbaProcedureKind::PropertyLet
            };

            if let AssignKind::Class(cls_key) = kind {
                if let Some(proc) =
                    resolve_class_member_proc(proj, &cls_key, &m_low, target_prop_kind)
                {
                    let mut args = std::mem::take(arg_vals);
                    args.push(rhs);
                    return Ok(MemberOutcome::PushProc {
                        proc: Box::new(proc),
                        mod_key: cls_key,
                        me_obj: Some(id),
                        args,
                        discard_ret: true,
                        post_init_show_form: None,
                    });
                }
                let mut is_we = false;
                if let Some(VbaObject::ClassInstance { fields, .. }) = budget.heap.objs.get_mut(id)
                {
                    is_we = proj.classes.get(&cls_key).is_some_and(|c| {
                        c.fields
                            .iter()
                            .any(|fd| fd.name.eq_ignore_ascii_case(&m_low) && fd.is_withevents)
                    });
                    if fields.contains_key(&m_low)
                        || proj.classes.get(&cls_key).is_some_and(|c| {
                            c.fields
                                .iter()
                                .any(|fd| fd.name.eq_ignore_ascii_case(&m_low))
                        })
                    {
                        fields.insert(m_low.clone(), rhs.clone());
                    } else {
                        return Err(GridError::VbaError(format!(
                            "unsupported property assignment '.{member}' on class '{cls_key}'"
                        )));
                    }
                }
                if is_we {
                    budget
                        .heap
                        .update_event_sink(&cls_key, Some(id), &m_low, &rhs);
                }
                return Ok(MemberOutcome::Done(VbaVal::Empty));
            }

            if let AssignKind::Form(mod_key) = &kind {
                if let Some(proc) =
                    proj.module_props
                        .get(&(mod_key.clone(), m_low.clone(), target_prop_kind))
                {
                    let mut args = std::mem::take(arg_vals);
                    args.push(rhs);
                    return Ok(MemberOutcome::PushProc {
                        proc: Box::new(proc.clone()),
                        mod_key: mod_key.clone(),
                        me_obj: Some(id),
                        args,
                        discard_ret: true,
                        post_init_show_form: None,
                    });
                }
            }

            let mut mat = Vec::with_capacity(arg_vals.len());
            for a in arg_vals.iter() {
                mat.push(materialize_vba_val(
                    resolve_form_control_if_needed(a.clone(), &budget.heap),
                    host,
                )?);
            }
            match budget.heap.objs.get_mut(id) {
                Some(VbaObject::Dictionary {
                    entries,
                    compare_text,
                }) => match m_low.as_str() {
                    "item" => {
                        let key = mat
                            .first()
                            .ok_or_else(|| {
                                GridError::VbaError("Dictionary.Item requires key".into())
                            })?
                            .as_str();
                        if let Some((_, existing_val)) = entries
                            .iter_mut()
                            .find(|(k, _)| dict_key_matches(k, &key, *compare_text))
                        {
                            *existing_val = rhs;
                        } else {
                            entries.push((key, rhs));
                        }
                        Ok(MemberOutcome::Done(VbaVal::Empty))
                    }
                    "comparemode" => {
                        *compare_text = rhs.as_i64()? != 0;
                        Ok(MemberOutcome::Done(VbaVal::Empty))
                    }
                    _ => Err(GridError::VbaError(format!(
                        "unsupported Dictionary property '.{member} ='"
                    ))),
                },
                Some(VbaObject::RegExp {
                    pattern,
                    global,
                    ignore_case,
                    multi_line,
                }) => match m_low.as_str() {
                    "pattern" => {
                        *pattern = rhs.as_str();
                        Ok(MemberOutcome::Done(VbaVal::Empty))
                    }
                    "global" => {
                        *global = rhs.as_bool()?;
                        Ok(MemberOutcome::Done(VbaVal::Empty))
                    }
                    "ignorecase" => {
                        *ignore_case = rhs.as_bool()?;
                        Ok(MemberOutcome::Done(VbaVal::Empty))
                    }
                    "multiline" => {
                        *multi_line = rhs.as_bool()?;
                        Ok(MemberOutcome::Done(VbaVal::Empty))
                    }
                    _ => Err(GridError::VbaError(format!(
                        "unsupported RegExp property '.{member} ='"
                    ))),
                },
                Some(VbaObject::ExternalCom { handle_id, .. }) => {
                    let hid = *handle_id;
                    let handler = host
                        .as_deref()
                        .filter(|h| h.trusted_external_com())
                        .and_then(VbaWorkbookHost::external_com_handler)
                        .ok_or_else(|| {
                            GridError::VbaSecurityError(
                                "Trusted external COM handler is not active".into(),
                            )
                        })?;
                    let ev_args: Vec<crate::formula::EvalValue> =
                        mat.iter().map(vba_arg_to_external_eval).collect();
                    let ev_rhs = vba_arg_to_external_eval(&rhs);
                    handler.call(VbaExternalComRequest::Set {
                        handle: hid,
                        member: member.to_string(),
                        args: ev_args,
                        val: ev_rhs,
                    })?;
                    Ok(MemberOutcome::Done(VbaVal::Empty))
                }
                Some(VbaObject::UserForm {
                    caption,
                    controls,
                    control_order,
                    ..
                }) => {
                    if m_low == "caption" {
                        *caption = rhs.as_str();
                    } else {
                        if !controls.contains_key(&m_low) && !control_order.contains(&m_low) {
                            control_order.push(m_low.clone());
                        }
                        controls
                            .entry(m_low)
                            .and_modify(|st| st.value = rhs.clone())
                            .or_insert_with(|| {
                                UserFormCtrlRuntime::new_default(member.to_string(), rhs)
                            });
                    }
                    Ok(MemberOutcome::Done(VbaVal::Empty))
                }
                _ => Err(GridError::VbaError(format!(
                    "unsupported object property assignment '.{member} ='"
                ))),
            }
        }
        other => {
            assign_range_member_val(other, member, rhs, budget, host)?;
            Ok(MemberOutcome::Done(VbaVal::Empty))
        }
    }
}

pub(super) fn exec_sync_member_call(
    base: VbaVal,
    member: &str,
    arg_vals: &mut Vec<VbaVal>,
    metas: &[ArgMeta],
    proj: &CompiledProject,
    budget: &mut ExecBudget,
    host: &mut Option<&mut dyn VbaWorkbookHost>,
) -> Result<MemberOutcome, GridError> {
    let m_low = member.to_ascii_lowercase();
    if is_blocked_external_name(&m_low) {
        return Err(GridError::VbaSecurityError(format!(
            "External method '{member}' is blocked in VBA sandbox"
        )));
    }
    match (base, m_low.as_str()) {
        (VbaVal::DebugObjRef, "print") => {
            let mut parts = Vec::with_capacity(arg_vals.len());
            for v in arg_vals.iter() {
                let mat = materialize_vba_val(
                    resolve_form_control_if_needed(v.clone(), &budget.heap),
                    host,
                )?;
                parts.push(mat.as_str());
            }
            if let Some(h) = host.as_deref_mut() {
                h.emit_log(parts.join(" "));
            }
            Ok(MemberOutcome::Done(VbaVal::Empty))
        }
        (VbaVal::ErrObjRef, "clear") => {
            budget.err_state.clear();
            Ok(MemberOutcome::Done(VbaVal::Empty))
        }
        (VbaVal::ModuleRef(mod_key), method) => {
            if let Some(proc) = proj
                .module_procs
                .get(&(mod_key.clone(), method.to_string()))
            {
                return Ok(MemberOutcome::PushProc {
                    proc: Box::new(proc.clone()),
                    mod_key,
                    me_obj: None,
                    args: std::mem::take(arg_vals),
                    discard_ret: true,
                    post_init_show_form: None,
                });
            }
            Err(GridError::VbaError(format!(
                "unsupported module procedure '{mod_key}.{member}'"
            )))
        }
        (VbaVal::ErrObjRef, "raise") => {
            let mut num_opt: Option<i64> = None;
            let mut src_opt: Option<String> = None;
            let mut desc_opt: Option<String> = None;
            let mut pos_idx = 0usize;
            for (idx, v) in arg_vals.iter().enumerate() {
                let named = metas.get(idx).and_then(|m| m.named.as_deref());
                match named {
                    Some("number") => {
                        if !matches!(v, VbaVal::Missing) {
                            num_opt = Some(v.as_i64()?);
                        }
                    }
                    Some("source") => {
                        if !matches!(v, VbaVal::Missing) {
                            src_opt = Some(v.as_str());
                        }
                    }
                    Some("description") => {
                        if !matches!(v, VbaVal::Missing) {
                            desc_opt = Some(v.as_str());
                        }
                    }
                    _ => {
                        match pos_idx {
                            0 if !matches!(v, VbaVal::Missing) => num_opt = Some(v.as_i64()?),
                            1 if !matches!(v, VbaVal::Missing) => src_opt = Some(v.as_str()),
                            2 if !matches!(v, VbaVal::Missing) => desc_opt = Some(v.as_str()),
                            _ => {}
                        }
                        pos_idx += 1;
                    }
                }
            }
            let num =
                num_opt.ok_or_else(|| GridError::VbaError("Err.Raise requires Number".into()))?;
            let desc = desc_opt.unwrap_or_else(|| format!("Run-time error '{num}'"));
            budget.err_state.number = num;
            budget.err_state.description = desc.clone();
            if let Some(src) = src_opt {
                budget.err_state.source = src;
            }
            Err(GridError::VbaError(desc))
        }
        (
            VbaVal::RangeRef {
                sheet,
                r0,
                c0,
                r1,
                c1,
            },
            "clearcontents",
        ) => {
            let Some(h) = host.as_deref_mut() else {
                return Err(GridError::VbaError(
                    "ClearContents requires workbook macro host".into(),
                ));
            };
            let cells = ((r1 - r0 + 1) as usize).saturating_mul((c1 - c0 + 1) as usize);
            if cells > MAX_VBA_RANGE_WRITE {
                return Err(GridError::VbaError("range write exceeds size limit".into()));
            }
            for r in r0..=r1 {
                for c in c0..=c1 {
                    h.set_cell_input(&sheet, r, c, "")?;
                }
            }
            Ok(MemberOutcome::Done(VbaVal::Empty))
        }
        (VbaVal::FormControlsRef(id), method) => {
            let mut mat = Vec::with_capacity(arg_vals.len());
            for a in arg_vals.iter() {
                mat.push(materialize_vba_val(
                    resolve_form_control_if_needed(a.clone(), &budget.heap),
                    host,
                )?);
            }
            let res = eval_form_controls_member(id, method, member, &mat, &mut budget.heap)?;
            Ok(MemberOutcome::Done(res))
        }
        (VbaVal::FormControlRef { obj_id, ctrl_key }, method) => {
            let Some(VbaObject::UserForm { controls, .. }) = budget.heap.objs.get_mut(obj_id)
            else {
                return Err(GridError::VbaError("invalid UserForm reference".into()));
            };
            let entry = controls
                .entry(ctrl_key.clone())
                .or_insert_with(|| UserFormCtrlRuntime::new_default(ctrl_key, VbaVal::Empty));
            match method {
                "additem" => {
                    let text = arg_vals.first().map_or_else(String::new, VbaVal::as_str);
                    if let Some(idx_v) = arg_vals.get(1) {
                        if !matches!(idx_v, VbaVal::Missing) {
                            let idx = idx_v.as_i64()?.clamp(0, entry.items.len() as i64) as usize;
                            entry.items.insert(idx, text);
                            return Ok(MemberOutcome::Done(VbaVal::Empty));
                        }
                    }
                    entry.items.push(text);
                    Ok(MemberOutcome::Done(VbaVal::Empty))
                }
                "clear" => {
                    entry.items.clear();
                    Ok(MemberOutcome::Done(VbaVal::Empty))
                }
                "removeitem" => {
                    let idx = arg_vals
                        .first()
                        .ok_or_else(|| GridError::VbaError("RemoveItem requires index".into()))?
                        .as_i64()?;
                    if idx < 0 || (idx as usize) >= entry.items.len() {
                        return Err(GridError::VbaError(format!(
                            "RemoveItem index {idx} out of bounds"
                        )));
                    }
                    entry.items.remove(idx as usize);
                    Ok(MemberOutcome::Done(VbaVal::Empty))
                }
                "setfocus" => Ok(MemberOutcome::Done(VbaVal::Empty)),
                _ => Err(GridError::VbaError(format!(
                    "unsupported UserForm control method '.{member}'"
                ))),
            }
        }
        (VbaVal::ObjectRef(id), method) => {
            if let Some(VbaObject::ClassInstance { class_name, .. }) = budget.heap.objs.get(id) {
                let cls_key = class_name.to_ascii_lowercase();
                for pk in [VbaProcedureKind::Sub, VbaProcedureKind::Function] {
                    if let Some(proc) = resolve_class_member_proc(proj, &cls_key, method, pk) {
                        return Ok(MemberOutcome::PushProc {
                            proc: Box::new(proc),
                            mod_key: cls_key,
                            me_obj: Some(id),
                            args: std::mem::take(arg_vals),
                            discard_ret: true,
                            post_init_show_form: None,
                        });
                    }
                }
                return Err(GridError::VbaError(format!(
                    "unsupported method '.{member}' on class '{cls_key}'"
                )));
            }

            if method == "show" {
                let (mod_key, already_init) = match budget.heap.objs.get(id) {
                    Some(VbaObject::UserForm {
                        name, initialized, ..
                    }) => (name.to_ascii_lowercase(), *initialized),
                    _ => {
                        return Err(GridError::VbaError(
                            "Show requires a UserForm object".into(),
                        ))
                    }
                };
                if let Some(VbaObject::UserForm {
                    initialized,
                    closed,
                    ..
                }) = budget.heap.objs.get_mut(id)
                {
                    *initialized = true;
                    *closed = false;
                }
                if !already_init {
                    if let Some(init_proc) = proj
                        .module_procs
                        .get(&(mod_key.clone(), "userform_initialize".to_string()))
                        .cloned()
                    {
                        return Ok(MemberOutcome::PushProc {
                            proc: Box::new(init_proc),
                            mod_key,
                            me_obj: Some(id),
                            args: Vec::new(),
                            discard_ret: true,
                            post_init_show_form: Some(id),
                        });
                    }
                }
                budget.heap.finish_userform_show(id, host)?;
                return Ok(MemberOutcome::Done(VbaVal::Empty));
            }
            if method == "hide" {
                if let Some(VbaObject::UserForm { closed, .. }) = budget.heap.objs.get_mut(id) {
                    *closed = true;
                }
                return Ok(MemberOutcome::Done(VbaVal::Empty));
            }

            if let Some(VbaObject::UserForm { name, .. }) = budget.heap.objs.get(id) {
                let mod_key = name.to_ascii_lowercase();
                if let Some(proc) = proj
                    .module_procs
                    .get(&(mod_key.clone(), method.to_string()))
                {
                    return Ok(MemberOutcome::PushProc {
                        proc: Box::new(proc.clone()),
                        mod_key,
                        me_obj: Some(id),
                        args: std::mem::take(arg_vals),
                        discard_ret: true,
                        post_init_show_form: None,
                    });
                }
            }

            let mut mat = Vec::with_capacity(arg_vals.len());
            for a in arg_vals.iter() {
                mat.push(materialize_vba_val(
                    resolve_form_control_if_needed(a.clone(), &budget.heap),
                    host,
                )?);
            }
            if let Some(reg_val) =
                eval_regexp_member_get(id, method, member, &mat, &mut budget.heap)?
            {
                return Ok(MemberOutcome::Done(reg_val));
            }
            if let Some(fso_or_com) = eval_fso_or_com_member_call(
                id,
                method,
                member,
                &mat,
                &mut budget.heap,
                host.as_deref(),
            )? {
                return Ok(MemberOutcome::Done(fso_or_com));
            }
            match budget.heap.objs.get_mut(id) {
                Some(VbaObject::Dictionary {
                    entries,
                    compare_text,
                }) => match method {
                    "add" => {
                        let key = mat.first().map(VbaVal::as_str).ok_or_else(|| {
                            GridError::VbaError("Dictionary.Add requires Key and Item".into())
                        })?;
                        let val = mat.get(1).cloned().unwrap_or(VbaVal::Empty);
                        if entries
                            .iter()
                            .any(|(k, _)| dict_key_matches(k, &key, *compare_text))
                        {
                            return Err(GridError::VbaError(format!(
                                "This key is already associated with an element of this dictionary: '{key}'"
                            )));
                        }
                        entries.push((key, val));
                        Ok(MemberOutcome::Done(VbaVal::Empty))
                    }
                    "remove" => {
                        let key = mat.first().map(VbaVal::as_str).ok_or_else(|| {
                            GridError::VbaError("Dictionary.Remove requires key".into())
                        })?;
                        let Some(pos) = entries
                            .iter()
                            .position(|(k, _)| dict_key_matches(k, &key, *compare_text))
                        else {
                            return Err(GridError::VbaError(format!(
                                "Dictionary key '{key}' not found"
                            )));
                        };
                        entries.remove(pos);
                        Ok(MemberOutcome::Done(VbaVal::Empty))
                    }
                    "removeall" => {
                        entries.clear();
                        Ok(MemberOutcome::Done(VbaVal::Empty))
                    }
                    _ => Err(GridError::VbaError(format!(
                        "unsupported Dictionary method '.{member}'"
                    ))),
                },
                Some(VbaObject::Collection { items }) => match method {
                    "add" => {
                        let mut item_val: Option<VbaVal> = None;
                        let mut key_opt: Option<String> = None;
                        let mut before_opt: Option<VbaVal> = None;
                        let mut after_opt: Option<VbaVal> = None;
                        let mut pos_idx = 0usize;
                        for (idx, v) in mat.into_iter().enumerate() {
                            let nm = metas.get(idx).and_then(|m| m.named.as_deref());
                            match nm {
                                Some("item") => item_val = Some(v),
                                Some("key") if !matches!(v, VbaVal::Missing) => {
                                    key_opt = Some(v.as_str());
                                }
                                Some("before") if !matches!(v, VbaVal::Missing) => {
                                    before_opt = Some(v);
                                }
                                Some("after") if !matches!(v, VbaVal::Missing) => {
                                    after_opt = Some(v);
                                }
                                Some(_) => {}
                                None => {
                                    match pos_idx {
                                        0 => item_val = Some(v),
                                        1 if !matches!(v, VbaVal::Missing) => {
                                            key_opt = Some(v.as_str());
                                        }
                                        2 if !matches!(v, VbaVal::Missing) => {
                                            before_opt = Some(v);
                                        }
                                        3 if !matches!(v, VbaVal::Missing) => {
                                            after_opt = Some(v);
                                        }
                                        _ => {}
                                    }
                                    pos_idx += 1;
                                }
                            }
                        }
                        let val = item_val.ok_or_else(|| {
                            GridError::VbaError("Collection.Add requires Item".into())
                        })?;
                        if let Some(ref k) = key_opt {
                            if items.iter().any(|(ek, _)| {
                                ek.as_deref().is_some_and(|e| e.eq_ignore_ascii_case(k))
                            }) {
                                return Err(GridError::VbaError(format!(
                                    "Duplicate Collection key '{k}'"
                                )));
                            }
                        }
                        let insert_at = if let Some(b) = before_opt {
                            collection_resolve_idx(items, &b)?
                        } else if let Some(a) = after_opt {
                            collection_resolve_idx(items, &a)? + 1
                        } else {
                            items.len()
                        };
                        items.insert(insert_at, (key_opt, val));
                        Ok(MemberOutcome::Done(VbaVal::Empty))
                    }
                    "remove" => {
                        let target = mat.first().ok_or_else(|| {
                            GridError::VbaError("Collection.Remove requires Index".into())
                        })?;
                        let idx = collection_resolve_idx(items, target)?;
                        items.remove(idx);
                        Ok(MemberOutcome::Done(VbaVal::Empty))
                    }
                    _ => Err(GridError::VbaError(format!(
                        "unsupported Collection method '.{member}'"
                    ))),
                },
                _ => Err(GridError::VbaError(format!(
                    "unsupported VBA method '.{member}'"
                ))),
            }
        }
        _ => Err(GridError::VbaError(format!(
            "unsupported VBA method '.{member}'"
        ))),
    }
}

pub(super) fn eval_indexed_local_val(
    slot_val: Option<&VbaVal>,
    name: &str,
    eval_args: &[VbaVal],
    heap: &VbaHeap,
    host: &mut Option<&mut dyn VbaWorkbookHost>,
) -> Result<Option<VbaVal>, GridError> {
    if let Some(VbaVal::Array(arr)) = slot_val {
        let mut idxs = Vec::with_capacity(eval_args.len());
        for av in eval_args {
            idxs.push(
                materialize_vba_val(resolve_form_control_if_needed(av.clone(), heap), host)?
                    .as_i64()?,
            );
        }
        return Ok(Some(arr.get(&idxs)?));
    }
    if let Some(VbaVal::FormControlsRef(id)) = slot_val {
        if eval_args.len() == 1 {
            let key_val = materialize_vba_val(
                resolve_form_control_if_needed(eval_args[0].clone(), heap),
                host,
            )?;
            if let Some(VbaObject::UserForm {
                controls,
                control_order,
                ..
            }) = heap.objs.get(*id)
            {
                let ck = resolve_controls_key_in(controls, control_order, &key_val)?;
                return Ok(Some(VbaVal::FormControlRef {
                    obj_id: *id,
                    ctrl_key: ck,
                }));
            }
        }
    }
    if let Some(VbaVal::ObjectRef(id)) = slot_val {
        if eval_args.len() == 1 {
            let key_val = materialize_vba_val(
                resolve_form_control_if_needed(eval_args[0].clone(), heap),
                host,
            )?;
            return match heap.objs.get(*id) {
                Some(VbaObject::Dictionary {
                    entries,
                    compare_text,
                }) => {
                    let key = key_val.as_str();
                    Ok(Some(
                        entries
                            .iter()
                            .find(|(k, _)| dict_key_matches(k, &key, *compare_text))
                            .map_or(VbaVal::Empty, |(_, v)| v.clone()),
                    ))
                }
                Some(VbaObject::Collection { items }) => {
                    let idx = collection_resolve_idx(items, &key_val)?;
                    Ok(Some(items[idx].1.clone()))
                }
                Some(VbaObject::RegExpMatchCollection { match_ids }) => {
                    let idx =
                        regexp_resolve_zero_idx(&key_val, match_ids.len(), "MatchCollection")?;
                    Ok(Some(VbaVal::ObjectRef(match_ids[idx])))
                }
                Some(VbaObject::RegExpSubMatches { items }) => {
                    let idx = regexp_resolve_zero_idx(&key_val, items.len(), "SubMatches")?;
                    Ok(Some(
                        items[idx]
                            .as_ref()
                            .map_or(VbaVal::Empty, |s| VbaVal::Text(s.clone())),
                    ))
                }
                _ => Err(GridError::VbaError(format!(
                    "object '{name}' does not support default indexing"
                ))),
            };
        }
    }
    Ok(None)
}

fn regexp_resolve_zero_idx(key_val: &VbaVal, len: usize, kind: &str) -> Result<usize, GridError> {
    let idx = key_val.as_i64()?;
    if idx < 0 || (idx as usize) >= len {
        return Err(GridError::VbaError(format!(
            "RegExp.{kind} index {idx} out of bounds (count={len})"
        )));
    }
    Ok(idx as usize)
}

fn compile_vba_regexp(
    pattern: &str,
    ignore_case: bool,
    multi_line: bool,
) -> Result<crate::formula::regex_engine::CompiledRegex, GridError> {
    crate::formula::regex_engine::compile_regex_with_flags(pattern, ignore_case, multi_line)
        .map_err(|e| GridError::VbaError(format!("VBScript.RegExp error: {e:?}")))
}

fn regexp_get_config(heap: &VbaHeap, id: usize) -> Option<(String, bool, bool, bool)> {
    match heap.objs.get(id) {
        Some(VbaObject::RegExp {
            pattern,
            global,
            ignore_case,
            multi_line,
        }) => Some((pattern.clone(), *global, *ignore_case, *multi_line)),
        _ => None,
    }
}

fn eval_regexp_member_get(
    id: usize,
    m_low: &str,
    member: &str,
    mat: &[VbaVal],
    heap: &mut VbaHeap,
) -> Result<Option<VbaVal>, GridError> {
    if let Some((pattern, global, ignore_case, multi_line)) = regexp_get_config(heap, id) {
        let val = match m_low {
            "pattern" => VbaVal::Text(pattern),
            "global" => VbaVal::Bool(global),
            "ignorecase" => VbaVal::Bool(ignore_case),
            "multiline" => VbaVal::Bool(multi_line),
            "test" => {
                let text = mat
                    .first()
                    .ok_or_else(|| GridError::VbaError("RegExp.Test requires sourceString".into()))?
                    .as_str();
                let re = compile_vba_regexp(&pattern, ignore_case, multi_line)?;
                let matched = re
                    .is_match(&text)
                    .map_err(|e| GridError::VbaError(format!("RegExp.Test failed: {e:?}")))?;
                VbaVal::Bool(matched)
            }
            "execute" => {
                let text = mat
                    .first()
                    .ok_or_else(|| {
                        GridError::VbaError("RegExp.Execute requires sourceString".into())
                    })?
                    .as_str();
                let re = compile_vba_regexp(&pattern, ignore_case, multi_line)?;
                let matches = if global {
                    re.find_all(&text)
                } else {
                    re.find_first(&text).map(|m| m.into_iter().collect())
                }
                .map_err(|e| GridError::VbaError(format!("RegExp.Execute failed: {e:?}")))?;
                let mut match_ids = Vec::with_capacity(matches.len());
                for m in matches {
                    let value = text[m.start_byte..m.end_byte].to_string();
                    let first_index = text[..m.start_byte].encode_utf16().count() as i64;
                    let length = value.encode_utf16().count() as i64;
                    let sub_items = m
                        .groups
                        .into_iter()
                        .map(|opt| opt.map(|(s, e)| text[s..e].to_string()))
                        .collect();
                    let submatches_id = heap.objs.len();
                    heap.objs
                        .push(VbaObject::RegExpSubMatches { items: sub_items });
                    let match_id = heap.objs.len();
                    heap.objs.push(VbaObject::RegExpMatch {
                        value,
                        first_index,
                        length,
                        submatches_id,
                    });
                    match_ids.push(match_id);
                }
                let mc_id = heap.objs.len();
                heap.objs
                    .push(VbaObject::RegExpMatchCollection { match_ids });
                VbaVal::ObjectRef(mc_id)
            }
            "replace" => {
                if mat.len() < 2 {
                    return Err(GridError::VbaError(
                        "RegExp.Replace requires sourceString and replaceString".into(),
                    ));
                }
                let text = mat[0].as_str();
                let repl = mat[1].as_str();
                let re = compile_vba_regexp(&pattern, ignore_case, multi_line)?;
                let matches = if global {
                    re.find_all(&text)
                } else {
                    re.find_first(&text).map(|m| m.into_iter().collect())
                }
                .map_err(|e| GridError::VbaError(format!("RegExp.Replace failed: {e:?}")))?;
                let mut out = String::with_capacity(text.len());
                let mut cursor = 0usize;
                for m in &matches {
                    out.push_str(&text[cursor..m.start_byte]);
                    out.push_str(&crate::formula::regex_engine::expand_replacement(
                        &text, m, &repl,
                    ));
                    cursor = m.end_byte;
                }
                out.push_str(&text[cursor..]);
                VbaVal::Text(out)
            }
            _ => {
                return Err(GridError::VbaError(format!(
                    "unsupported RegExp member '.{member}'"
                )))
            }
        };
        return Ok(Some(val));
    }
    match heap.objs.get(id) {
        Some(VbaObject::RegExpMatchCollection { match_ids }) => match m_low {
            "count" => Ok(Some(VbaVal::Int(match_ids.len() as i64))),
            "item" | "" => {
                let key = mat.first().ok_or_else(|| {
                    GridError::VbaError("MatchCollection.Item requires index".into())
                })?;
                let idx = regexp_resolve_zero_idx(key, match_ids.len(), "MatchCollection")?;
                Ok(Some(VbaVal::ObjectRef(match_ids[idx])))
            }
            _ => Err(GridError::VbaError(format!(
                "unsupported MatchCollection member '.{member}'"
            ))),
        },
        Some(VbaObject::RegExpMatch {
            value,
            first_index,
            length,
            submatches_id,
        }) => match m_low {
            "value" | "" => Ok(Some(VbaVal::Text(value.clone()))),
            "firstindex" => Ok(Some(VbaVal::Int(*first_index))),
            "length" => Ok(Some(VbaVal::Int(*length))),
            "submatches" => {
                if mat.is_empty() {
                    Ok(Some(VbaVal::ObjectRef(*submatches_id)))
                } else if let Some(VbaObject::RegExpSubMatches { items }) =
                    heap.objs.get(*submatches_id)
                {
                    let idx = regexp_resolve_zero_idx(&mat[0], items.len(), "SubMatches")?;
                    Ok(Some(
                        items[idx]
                            .as_ref()
                            .map_or(VbaVal::Empty, |s| VbaVal::Text(s.clone())),
                    ))
                } else {
                    Err(GridError::VbaError("invalid SubMatches handle".into()))
                }
            }
            _ => Err(GridError::VbaError(format!(
                "unsupported Match member '.{member}'"
            ))),
        },
        Some(VbaObject::RegExpSubMatches { items }) => match m_low {
            "count" => Ok(Some(VbaVal::Int(items.len() as i64))),
            "item" | "" => {
                let key = mat
                    .first()
                    .ok_or_else(|| GridError::VbaError("SubMatches.Item requires index".into()))?;
                let idx = regexp_resolve_zero_idx(key, items.len(), "SubMatches")?;
                Ok(Some(
                    items[idx]
                        .as_ref()
                        .map_or(VbaVal::Empty, |s| VbaVal::Text(s.clone())),
                ))
            }
            _ => Err(GridError::VbaError(format!(
                "unsupported SubMatches member '.{member}'"
            ))),
        },
        _ => Ok(None),
    }
}

fn eval_create_object_call(
    eval_args: &[VbaVal],
    budget: &mut ExecBudget,
    host: Option<&dyn VbaWorkbookHost>,
) -> Result<VbaVal, GridError> {
    let prog_id = eval_args
        .first()
        .map(VbaVal::as_str)
        .unwrap_or_default()
        .trim()
        .to_string();
    let prog_low = prog_id.to_ascii_lowercase();
    if is_blocked_external_name(&prog_low) {
        return Err(GridError::VbaSecurityError(format!(
            "External CreateObject('{prog_id}') is blocked in VBA sandbox"
        )));
    }
    if prog_low == "scripting.dictionary" {
        return Ok(VbaVal::ObjectRef(budget.heap.alloc_dictionary()));
    }
    if prog_low == "vbscript.regexp" {
        return Ok(VbaVal::ObjectRef(budget.heap.alloc_regexp()));
    }
    if !host.is_some_and(VbaWorkbookHost::trusted_external_com) {
        return Err(GridError::VbaSecurityError(format!(
            "External CreateObject('{prog_id}') is blocked in VBA sandbox"
        )));
    }
    if prog_low == "scripting.filesystemobject" {
        let roots = host.map_or_else(Vec::new, VbaWorkbookHost::fso_allowed_roots);
        return Ok(VbaVal::ObjectRef(budget.heap.alloc_filesystem(roots)));
    }
    create_trusted_external_com(&prog_id, budget, host)
}

fn create_trusted_external_com(
    prog_id: &str,
    budget: &mut ExecBudget,
    host: Option<&dyn VbaWorkbookHost>,
) -> Result<VbaVal, GridError> {
    let handler = host
        .and_then(VbaWorkbookHost::external_com_handler)
        .ok_or_else(|| {
            GridError::VbaSecurityError(format!(
                "External CreateObject('{prog_id}') denied: no external COM handler registered"
            ))
        })?;
    let res = handler.call(VbaExternalComRequest::Create {
        prog_id: prog_id.to_string(),
    })?;
    external_com_result_to_vba_val(res, &mut budget.heap, prog_id)
}

fn vba_arg_to_external_eval(v: &VbaVal) -> crate::formula::EvalValue {
    match v {
        VbaVal::Empty | VbaVal::Missing | VbaVal::Null => {
            crate::formula::EvalValue::Scalar(CellValue::Empty)
        }
        _ => v
            .to_eval_value()
            .unwrap_or_else(|_| crate::formula::EvalValue::Scalar(CellValue::Text(v.as_str()))),
    }
}

fn external_com_result_to_vba_val(
    res: VbaExternalComResult,
    heap: &mut VbaHeap,
    prog_id: &str,
) -> Result<VbaVal, GridError> {
    match res {
        VbaExternalComResult::ObjectHandle(hid) => Ok(VbaVal::ObjectRef(
            heap.alloc_external_com(hid, prog_id.to_string()),
        )),
        VbaExternalComResult::Value(crate::formula::EvalValue::Scalar(CellValue::Empty)) => {
            Ok(VbaVal::Empty)
        }
        VbaExternalComResult::Value(ev) => VbaVal::from_eval_value(ev),
    }
}

fn strip_verbatim_prefix(p: &Path) -> PathBuf {
    let mut s = p.to_string_lossy().into_owned();
    if let Some(rest) = s.strip_prefix(r"\\?\UNC\") {
        s = format!(r"\\{rest}");
    } else if let Some(rest) = s.strip_prefix(r"\\?\") {
        s = rest.to_string();
    }
    PathBuf::from(s)
}

fn lexical_normalize_abs(p: &Path) -> Result<PathBuf, GridError> {
    let mut out = PathBuf::new();
    let mut normal_depth = 0usize;
    for comp in p.components() {
        match comp {
            Component::Prefix(pref) => out.push(pref.as_os_str()),
            Component::RootDir => out.push(Component::RootDir.as_os_str()),
            Component::CurDir => {}
            Component::ParentDir => {
                if normal_depth == 0 {
                    return Err(GridError::VbaSecurityError(
                        "FSO path traversal above root is blocked".into(),
                    ));
                }
                out.pop();
                normal_depth -= 1;
            }
            Component::Normal(seg) => {
                out.push(seg);
                normal_depth += 1;
            }
        }
    }
    Ok(out)
}

fn path_is_within(candidate: &Path, root: &Path) -> bool {
    let mut ci = candidate.components();
    for rc in root.components() {
        let Some(cc) = ci.next() else {
            return false;
        };
        if cfg!(windows) {
            if !cc
                .as_os_str()
                .to_string_lossy()
                .eq_ignore_ascii_case(&rc.as_os_str().to_string_lossy())
            {
                return false;
            }
        } else if cc != rc {
            return false;
        }
    }
    true
}

fn resolve_fso_path(raw: &str, allowed_roots: &[PathBuf]) -> Result<PathBuf, GridError> {
    let trimmed = raw.trim();
    if trimmed.is_empty() || trimmed.contains('\0') {
        return Err(GridError::VbaError(
            "FSO path cannot be empty or contain NUL".into(),
        ));
    }
    if allowed_roots.is_empty() {
        return Err(GridError::VbaSecurityError(
            "FileSystemObject denied: no fso_allowed_roots configured".into(),
        ));
    }
    let mut canon_roots = Vec::new();
    for r in allowed_roots {
        if let Ok(canon) = std::fs::canonicalize(r) {
            canon_roots.push(strip_verbatim_prefix(&canon));
        }
    }
    if canon_roots.is_empty() {
        return Err(GridError::VbaSecurityError(
            "FileSystemObject denied: no valid fso_allowed_roots on disk".into(),
        ));
    }
    let candidate = Path::new(trimmed);
    if !candidate.is_absolute()
        && candidate
            .components()
            .any(|c| matches!(c, Component::Prefix(_) | Component::RootDir))
    {
        return Err(GridError::VbaSecurityError(format!(
            "FSO drive-relative or rooted path '{raw}' is blocked"
        )));
    }
    let abs = if candidate.is_absolute() {
        candidate.to_path_buf()
    } else {
        canon_roots[0].join(candidate)
    };
    let lexical = lexical_normalize_abs(&abs)?;
    let mut suffix = Vec::new();
    let mut probe = lexical.clone();
    loop {
        match std::fs::symlink_metadata(&probe) {
            Ok(_) => break,
            Err(e) if e.kind() == std::io::ErrorKind::NotFound => {
                let Some(name) = probe.file_name() else {
                    return Err(GridError::VbaSecurityError(format!(
                        "FSO path '{raw}' could not resolve an existing ancestor within allowed roots"
                    )));
                };
                suffix.push(name.to_os_string());
                if !probe.pop() {
                    break;
                }
            }
            Err(_) => {
                return Err(GridError::VbaSecurityError(format!(
                    "FSO path '{raw}' failed metadata check inside allowed roots"
                )));
            }
        }
    }
    let mut resolved = std::fs::canonicalize(&probe)
        .map(|p| strip_verbatim_prefix(&p))
        .map_err(|_| {
            GridError::VbaSecurityError(format!(
                "FSO path '{raw}' outside allowed roots or dangling symlink"
            ))
        })?;
    for seg in suffix.into_iter().rev() {
        resolved.push(seg);
    }
    if !canon_roots.iter().any(|r| path_is_within(&resolved, r)) {
        return Err(GridError::VbaSecurityError(format!(
            "FSO path '{raw}' is outside allowed roots"
        )));
    }
    Ok(resolved)
}

fn fso_get_filename(path: &str) -> String {
    let trimmed = path.trim_end_matches(['\\', '/']);
    if trimmed.is_empty() {
        return String::new();
    }
    if trimmed.len() == 2 && trimmed.as_bytes()[1] == b':' {
        return String::new();
    }
    match trimmed.rfind(['\\', '/']) {
        Some(idx) => trimmed[idx + 1..].to_string(),
        None => trimmed.to_string(),
    }
}

fn fso_get_basename(path: &str) -> String {
    let fname = fso_get_filename(path);
    match fname.rfind('.') {
        Some(idx) => fname[..idx].to_string(),
        None => fname,
    }
}

fn fso_get_extension(path: &str) -> String {
    let fname = fso_get_filename(path);
    match fname.rfind('.') {
        Some(idx) => fname[idx + 1..].to_string(),
        None => String::new(),
    }
}

fn fso_get_parent(path: &str) -> String {
    let trimmed = path.trim_end_matches(['\\', '/']);
    if trimmed.is_empty() || (trimmed.len() == 2 && trimmed.as_bytes()[1] == b':') {
        return String::new();
    }
    let Some(idx) = trimmed.rfind(['\\', '/']) else {
        return String::new();
    };
    if idx == 0 {
        return path[..1].to_string();
    }
    if idx == 2 && trimmed.as_bytes().get(1) == Some(&b':') {
        return trimmed[..3].to_string();
    }
    trimmed[..idx].to_string()
}

fn fso_build_path(base: &str, name: &str) -> String {
    if base.is_empty() {
        return name.to_string();
    }
    if name.is_empty() {
        return base.to_string();
    }
    let clean_name = name.trim_start_matches(['\\', '/']);
    if base.ends_with('\\') || base.ends_with('/') {
        format!("{base}{clean_name}")
    } else {
        format!("{base}\\{clean_name}")
    }
}

fn fso_open_text_stream(
    heap: &mut VbaHeap,
    allowed_roots: &[PathBuf],
    resolved: PathBuf,
    iomode: i64,
    create: bool,
    truncate_existing: Option<bool>,
) -> Result<VbaVal, GridError> {
    if let Some(overwrite) = truncate_existing {
        if !overwrite && resolved.exists() {
            return Err(GridError::VbaError("File already exists".into()));
        }
        std::fs::write(&resolved, b"")
            .map_err(|e| GridError::VbaError(format!("CreateTextFile failed: {e}")))?;
        let tid = heap.objs.len();
        heap.objs.push(VbaObject::TextStream {
            path: Some(resolved),
            allowed_roots: allowed_roots.to_vec(),
            mode: FsoIoMode::Write,
            content: String::new(),
            pos: 0,
            line_no: 1,
            written_bytes: 0,
            closed: false,
        });
        return Ok(VbaVal::ObjectRef(tid));
    }
    match iomode {
        1 => {
            if !resolved.exists() {
                if create {
                    std::fs::write(&resolved, b"")
                        .map_err(|e| GridError::VbaError(format!("OpenTextFile failed: {e}")))?;
                } else {
                    return Err(GridError::VbaError("File not found".into()));
                }
            }
            let meta = std::fs::metadata(&resolved)
                .map_err(|e| GridError::VbaError(format!("OpenTextFile metadata failed: {e}")))?;
            if meta.len() > MAX_FSO_FILE_BYTES as u64 {
                return Err(GridError::VbaError("FSO file exceeds size limit".into()));
            }
            let raw = std::fs::read(&resolved)
                .map_err(|e| GridError::VbaError(format!("OpenTextFile read failed: {e}")))?;
            let content = String::from_utf8_lossy(&raw).into_owned();
            let tid = heap.objs.len();
            heap.objs.push(VbaObject::TextStream {
                path: Some(resolved),
                allowed_roots: allowed_roots.to_vec(),
                mode: FsoIoMode::Read,
                content,
                pos: 0,
                line_no: 1,
                written_bytes: 0,
                closed: false,
            });
            Ok(VbaVal::ObjectRef(tid))
        }
        2 => {
            if !create && !resolved.exists() {
                return Err(GridError::VbaError("File not found".into()));
            }
            std::fs::write(&resolved, b"")
                .map_err(|e| GridError::VbaError(format!("OpenTextFile write failed: {e}")))?;
            let tid = heap.objs.len();
            heap.objs.push(VbaObject::TextStream {
                path: Some(resolved),
                allowed_roots: allowed_roots.to_vec(),
                mode: FsoIoMode::Write,
                content: String::new(),
                pos: 0,
                line_no: 1,
                written_bytes: 0,
                closed: false,
            });
            Ok(VbaVal::ObjectRef(tid))
        }
        8 => {
            if !resolved.exists() {
                if create {
                    std::fs::write(&resolved, b"").map_err(|e| {
                        GridError::VbaError(format!("OpenTextFile append failed: {e}"))
                    })?;
                } else {
                    return Err(GridError::VbaError("File not found".into()));
                }
            }
            let existing_u64 = std::fs::metadata(&resolved)
                .map_err(|e| GridError::VbaError(format!("OpenTextFile metadata failed: {e}")))?
                .len();
            if existing_u64 > MAX_FSO_FILE_BYTES as u64 {
                return Err(GridError::VbaError("FSO file exceeds size limit".into()));
            }
            let existing = existing_u64 as usize;
            let tid = heap.objs.len();
            heap.objs.push(VbaObject::TextStream {
                path: Some(resolved),
                allowed_roots: allowed_roots.to_vec(),
                mode: FsoIoMode::Append,
                content: String::new(),
                pos: 0,
                line_no: 1,
                written_bytes: existing,
                closed: false,
            });
            Ok(VbaVal::ObjectRef(tid))
        }
        _ => Err(GridError::VbaError(format!(
            "unsupported OpenTextFile IOMode {iomode}"
        ))),
    }
}

fn fso_append_text(
    path_opt: &Option<PathBuf>,
    allowed_roots: &[PathBuf],
    mode: FsoIoMode,
    closed: bool,
    written_bytes: &mut usize,
    line_no: &mut usize,
    chunk: &str,
) -> Result<(), GridError> {
    if closed {
        return Err(GridError::VbaError("TextStream is closed".into()));
    }
    if mode == FsoIoMode::Read {
        return Err(GridError::VbaError(
            "Bad file mode: TextStream opened for reading".into(),
        ));
    }
    let Some(path) = path_opt.as_ref() else {
        return Err(GridError::VbaError("invalid TextStream file handle".into()));
    };
    let checked = resolve_fso_path(&path.to_string_lossy(), allowed_roots)?;
    let new_total = written_bytes.saturating_add(chunk.len());
    if new_total > MAX_FSO_FILE_BYTES {
        return Err(GridError::VbaError(
            "FSO TextStream write exceeds size limit".into(),
        ));
    }
    use std::io::Write;
    let mut file = std::fs::OpenOptions::new()
        .append(true)
        .open(&checked)
        .map_err(|e| GridError::VbaError(format!("TextStream write failed: {e}")))?;
    file.write_all(chunk.as_bytes())
        .map_err(|e| GridError::VbaError(format!("TextStream write failed: {e}")))?;
    *written_bytes = new_total;
    *line_no += chunk.bytes().filter(|&b| b == b'\n').count();
    Ok(())
}

fn eval_fso_or_com_member_get(
    id: usize,
    m_low: &str,
    member: &str,
    has_args: bool,
    mat: &[VbaVal],
    heap: &mut VbaHeap,
    host: Option<&dyn VbaWorkbookHost>,
) -> Result<Option<VbaVal>, GridError> {
    if let Some(VbaObject::FileSystem { allowed_roots }) = heap.objs.get(id).cloned() {
        let val = match m_low {
            "getfilename" => VbaVal::Text(fso_get_filename(
                &mat.first()
                    .ok_or_else(|| GridError::VbaError("GetFileName requires path".into()))?
                    .as_str(),
            )),
            "getbasename" => VbaVal::Text(fso_get_basename(
                &mat.first()
                    .ok_or_else(|| GridError::VbaError("GetBaseName requires path".into()))?
                    .as_str(),
            )),
            "getextensionname" => VbaVal::Text(fso_get_extension(
                &mat.first()
                    .ok_or_else(|| GridError::VbaError("GetExtensionName requires path".into()))?
                    .as_str(),
            )),
            "getparentfoldername" => VbaVal::Text(fso_get_parent(
                &mat.first()
                    .ok_or_else(|| GridError::VbaError("GetParentFolderName requires path".into()))?
                    .as_str(),
            )),
            "buildpath" => {
                let base = mat.first().map_or_else(String::new, VbaVal::as_str);
                let name = mat.get(1).map_or_else(String::new, VbaVal::as_str);
                VbaVal::Text(fso_build_path(&base, &name))
            }
            "fileexists" => {
                let p = mat
                    .first()
                    .ok_or_else(|| GridError::VbaError("FileExists requires path".into()))?
                    .as_str();
                let resolved = resolve_fso_path(&p, &allowed_roots)?;
                VbaVal::Bool(resolved.is_file())
            }
            "folderexists" => {
                let p = mat
                    .first()
                    .ok_or_else(|| GridError::VbaError("FolderExists requires path".into()))?
                    .as_str();
                let resolved = resolve_fso_path(&p, &allowed_roots)?;
                VbaVal::Bool(resolved.is_dir())
            }
            "createfolder" => {
                let p = mat
                    .first()
                    .ok_or_else(|| GridError::VbaError("CreateFolder requires path".into()))?
                    .as_str();
                let resolved = resolve_fso_path(&p, &allowed_roots)?;
                std::fs::create_dir(&resolved)
                    .map_err(|e| GridError::VbaError(format!("CreateFolder failed: {e}")))?;
                VbaVal::Text(resolved.to_string_lossy().into_owned())
            }
            "deletefile" => {
                let p = mat
                    .first()
                    .ok_or_else(|| GridError::VbaError("DeleteFile requires path".into()))?
                    .as_str();
                let resolved = resolve_fso_path(&p, &allowed_roots)?;
                if !resolved.is_file() {
                    return Err(GridError::VbaError("File not found".into()));
                }
                std::fs::remove_file(&resolved)
                    .map_err(|e| GridError::VbaError(format!("DeleteFile failed: {e}")))?;
                VbaVal::Empty
            }
            "opentextfile" => {
                let p = mat
                    .first()
                    .ok_or_else(|| GridError::VbaError("OpenTextFile requires filename".into()))?
                    .as_str();
                let iomode = mat
                    .get(1)
                    .filter(|v| !matches!(v, VbaVal::Missing))
                    .map_or(Ok(1), VbaVal::as_i64)?;
                let create = mat
                    .get(2)
                    .filter(|v| !matches!(v, VbaVal::Missing))
                    .map_or(Ok(false), VbaVal::as_bool)?;
                let resolved = resolve_fso_path(&p, &allowed_roots)?;
                fso_open_text_stream(heap, &allowed_roots, resolved, iomode, create, None)?
            }
            "createtextfile" => {
                let p = mat
                    .first()
                    .ok_or_else(|| GridError::VbaError("CreateTextFile requires filename".into()))?
                    .as_str();
                let overwrite = mat
                    .get(1)
                    .filter(|v| !matches!(v, VbaVal::Missing))
                    .map_or(Ok(true), VbaVal::as_bool)?;
                let resolved = resolve_fso_path(&p, &allowed_roots)?;
                fso_open_text_stream(heap, &allowed_roots, resolved, 2, true, Some(overwrite))?
            }
            _ => {
                return Err(GridError::VbaError(format!(
                    "unsupported FileSystemObject member '.{member}'"
                )))
            }
        };
        return Ok(Some(val));
    }

    if let Some(VbaObject::TextStream {
        path,
        allowed_roots,
        mode,
        content,
        pos,
        line_no,
        written_bytes,
        closed,
    }) = heap.objs.get_mut(id)
    {
        let val = match m_low {
            "atendofstream" => {
                if *closed || *mode != FsoIoMode::Read {
                    return Err(GridError::VbaError(
                        "AtEndOfStream invalid for closed/write TextStream".into(),
                    ));
                }
                VbaVal::Bool(*pos >= content.len())
            }
            "line" => VbaVal::Int(*line_no as i64),
            "readall" => {
                if *closed || *mode != FsoIoMode::Read {
                    return Err(GridError::VbaError("Bad file mode for ReadAll".into()));
                }
                let rest = content[*pos..].to_string();
                *line_no += rest.bytes().filter(|&b| b == b'\n').count();
                *pos = content.len();
                VbaVal::Text(rest)
            }
            "readline" => {
                if *closed || *mode != FsoIoMode::Read {
                    return Err(GridError::VbaError("Bad file mode for ReadLine".into()));
                }
                if *pos >= content.len() {
                    return Err(GridError::VbaError("Input past end of file".into()));
                }
                let rem = &content[*pos..];
                let line = if let Some(nl) = rem.find('\n') {
                    let s = rem[..nl]
                        .strip_suffix('\r')
                        .unwrap_or(&rem[..nl])
                        .to_string();
                    *pos += nl + 1;
                    s
                } else {
                    let s = rem.strip_suffix('\r').unwrap_or(rem).to_string();
                    *pos = content.len();
                    s
                };
                *line_no += 1;
                VbaVal::Text(line)
            }
            "read" => {
                if *closed || *mode != FsoIoMode::Read {
                    return Err(GridError::VbaError("Bad file mode for Read".into()));
                }
                let count = mat
                    .first()
                    .ok_or_else(|| {
                        GridError::VbaError("TextStream.Read requires chars count".into())
                    })?
                    .as_i64()?
                    .max(0) as usize;
                let rem = &content[*pos..];
                let mut end = rem.len();
                for (n, (bidx, _)) in rem.char_indices().enumerate() {
                    if n == count {
                        end = bidx;
                        break;
                    }
                }
                let chunk = rem[..end].to_string();
                *line_no += chunk.bytes().filter(|&b| b == b'\n').count();
                *pos += end;
                VbaVal::Text(chunk)
            }
            "skipline" => {
                if *closed || *mode != FsoIoMode::Read {
                    return Err(GridError::VbaError("Bad file mode for SkipLine".into()));
                }
                if *pos >= content.len() {
                    return Err(GridError::VbaError("Input past end of file".into()));
                }
                let rem = &content[*pos..];
                if let Some(nl) = rem.find('\n') {
                    *pos += nl + 1;
                } else {
                    *pos = content.len();
                }
                *line_no += 1;
                VbaVal::Empty
            }
            "write" => {
                let s = mat.first().map_or_else(String::new, VbaVal::as_str);
                fso_append_text(
                    path,
                    allowed_roots,
                    *mode,
                    *closed,
                    written_bytes,
                    line_no,
                    &s,
                )?;
                VbaVal::Empty
            }
            "writeline" => {
                let s = mat.first().map_or_else(String::new, VbaVal::as_str);
                let line = format!("{s}\r\n");
                fso_append_text(
                    path,
                    allowed_roots,
                    *mode,
                    *closed,
                    written_bytes,
                    line_no,
                    &line,
                )?;
                VbaVal::Empty
            }
            "writeblanklines" => {
                let cnt = mat.first().map_or(Ok(1), VbaVal::as_i64)?.clamp(0, 100_000) as usize;
                let chunk = "\r\n".repeat(cnt);
                fso_append_text(
                    path,
                    allowed_roots,
                    *mode,
                    *closed,
                    written_bytes,
                    line_no,
                    &chunk,
                )?;
                VbaVal::Empty
            }
            "close" => {
                *closed = true;
                VbaVal::Empty
            }
            _ => {
                return Err(GridError::VbaError(format!(
                    "unsupported TextStream member '.{member}'"
                )))
            }
        };
        return Ok(Some(val));
    }

    if let Some(VbaObject::ExternalCom { handle_id, prog_id }) = heap.objs.get(id).cloned() {
        let handler = host
            .filter(|h| h.trusted_external_com())
            .and_then(VbaWorkbookHost::external_com_handler)
            .ok_or_else(|| {
                GridError::VbaSecurityError("Trusted external COM handler is not active".into())
            })?;
        let ev_args: Vec<crate::formula::EvalValue> =
            mat.iter().map(vba_arg_to_external_eval).collect();
        let req = if has_args {
            VbaExternalComRequest::Call {
                handle: handle_id,
                member: member.to_string(),
                args: ev_args,
            }
        } else {
            VbaExternalComRequest::Get {
                handle: handle_id,
                member: member.to_string(),
                args: ev_args,
            }
        };
        let res = handler.call(req)?;
        return Ok(Some(external_com_result_to_vba_val(res, heap, &prog_id)?));
    }
    Ok(None)
}

fn eval_fso_or_com_member_call(
    id: usize,
    m_low: &str,
    member: &str,
    mat: &[VbaVal],
    heap: &mut VbaHeap,
    host: Option<&dyn VbaWorkbookHost>,
) -> Result<Option<VbaVal>, GridError> {
    if let Some(VbaObject::ExternalCom { .. }) = heap.objs.get(id) {
        return eval_fso_or_com_member_get(id, m_low, member, true, mat, heap, host);
    }
    eval_fso_or_com_member_get(id, m_low, member, !mat.is_empty(), mat, heap, host)
}

pub(super) fn eval_host_or_create_or_builtin(
    _name: &str,
    low: &str,
    eval_args: &[VbaVal],
    budget: &mut ExecBudget,
    host: &mut Option<&mut dyn VbaWorkbookHost>,
) -> Result<Option<VbaVal>, GridError> {
    if low == "createobject" {
        return Ok(Some(eval_create_object_call(
            eval_args,
            budget,
            host.as_deref(),
        )?));
    }
    if low == "randomize" {
        if let Some(arg) = eval_args.first() {
            if !matches!(arg, VbaVal::Missing) {
                let mat = materialize_vba_val(
                    resolve_form_control_if_needed(arg.clone(), &budget.heap),
                    host,
                )?;
                let bits = (mat.as_f64()? as f32).to_bits() as u64;
                let mixed = ((bits >> 8) ^ bits) & 0x00FF_FFFF;
                budget.rng_state = (mixed as u32) ^ (budget.rng_state & 0x00FF);
                return Ok(Some(VbaVal::Empty));
            }
        }
        let nanos = std::time::SystemTime::now()
            .duration_since(std::time::UNIX_EPOCH)
            .map_or(0, |d| d.subsec_nanos());
        budget.rng_state = (nanos ^ budget.rng_state) & 0x00FF_FFFF;
        return Ok(Some(VbaVal::Empty));
    }
    if low == "rnd" {
        let mut arg_val: Option<f64> = None;
        if let Some(arg) = eval_args.first() {
            if !matches!(arg, VbaVal::Missing) {
                let mat = materialize_vba_val(
                    resolve_form_control_if_needed(arg.clone(), &budget.heap),
                    host,
                )?;
                arg_val = Some(mat.as_f64()?);
            }
        }
        match arg_val {
            Some(0.0) => {}
            Some(n) if n < 0.0 => {
                let bits = (n as f32).to_bits();
                let seed = ((bits >> 8) ^ bits) & 0x00FF_FFFF;
                budget.rng_state =
                    seed.wrapping_mul(1_140_671_485).wrapping_add(12_820_163) & 0x00FF_FFFF;
            }
            _ => {
                budget.rng_state = budget
                    .rng_state
                    .wrapping_mul(1_140_671_485)
                    .wrapping_add(12_820_163)
                    & 0x00FF_FFFF;
            }
        }
        return Ok(Some(VbaVal::Float(
            (budget.rng_state as f64) / 16_777_216.0,
        )));
    }
    if matches!(
        low,
        "msgbox"
            | "inputbox"
            | "activesheet"
            | "worksheets"
            | "sheets"
            | "range"
            | "cells"
            | "doevents"
    ) {
        let mut mat = Vec::with_capacity(eval_args.len());
        for av in eval_args {
            mat.push(materialize_vba_val(
                resolve_form_control_if_needed(av.clone(), &budget.heap),
                host,
            )?);
        }
        return eval_host_global_call(low, &mat, host);
    }
    if low == "intersect" {
        return eval_host_global_call(low, eval_args, host);
    }
    Ok(None)
}

pub(super) fn eval_vba_builtin_resolved(
    low: &str,
    eval_args: &[VbaVal],
    budget: &ExecBudget,
    host: &mut Option<&mut dyn VbaWorkbookHost>,
) -> Result<Option<VbaVal>, GridError> {
    if low == "typename" {
        let arg = req_arg(eval_args, 0, low)?;
        return Ok(Some(VbaVal::Text(super::debugger::vba_debug_type_name(
            arg,
            &budget.heap,
        ))));
    }
    if low == "vartype" {
        let arg = req_arg(eval_args, 0, low)?;
        if matches!(arg, VbaVal::ObjectRef(_)) {
            return Ok(Some(VbaVal::Int(9)));
        }
    }
    let mut mat_args = Vec::with_capacity(eval_args.len());
    for av in eval_args {
        let resolved = resolve_form_control_if_needed(av.clone(), &budget.heap);
        mat_args.push(materialize_vba_val(resolved, host)?);
    }
    eval_vba_builtin(low, &mat_args)
}

pub(super) fn resolve_form_control_if_needed(val: VbaVal, heap: &VbaHeap) -> VbaVal {
    if let VbaVal::FormControlRef {
        obj_id,
        ref ctrl_key,
    } = val
    {
        if let Some(VbaObject::UserForm { controls, .. }) = heap.objs.get(obj_id) {
            return controls
                .get(ctrl_key)
                .map_or(VbaVal::Empty, |st| st.value.clone());
        }
        return VbaVal::Empty;
    }
    if let VbaVal::ObjectRef(obj_id) = val {
        if let Some(VbaObject::RegExpMatch { value, .. }) = heap.objs.get(obj_id) {
            return VbaVal::Text(value.clone());
        }
    }
    val
}

pub(super) fn err_code_from_grid_error(err: &GridError) -> i64 {
    let low = err.to_string().to_ascii_lowercase();
    if low.contains("division by zero") || low.contains("modulo by zero") {
        11
    } else if low.contains("subscript")
        || low.contains("out of range")
        || low.contains("out of bounds")
    {
        9
    } else if low.contains("type mismatch") {
        13
    } else if low.contains("overflow") {
        6
    } else if low.contains("invalid vba object") || low.contains("object variable") {
        91
    } else if low.contains("range") || low.contains("worksheet") {
        1004
    } else {
        438
    }
}

pub(super) fn eval_unary_op_val(
    op: &str,
    rv: VbaVal,
    host: &mut Option<&mut dyn VbaWorkbookHost>,
) -> Result<VbaVal, GridError> {
    let v = materialize_vba_val(rv, host)?;
    match op {
        "-" => match v {
            VbaVal::Int(i) => Ok(VbaVal::Int(i.wrapping_neg())),
            _ => Ok(VbaVal::Float(-v.as_f64()?)),
        },
        "not" => match v {
            VbaVal::Bool(b) => Ok(VbaVal::Bool(!b)),
            _ => Ok(VbaVal::Int(!v.as_i64()?)),
        },
        _ => Err(GridError::VbaError(format!("unknown unary op '{op}'"))),
    }
}

pub(super) fn eval_binary_op_val(
    op: &str,
    lv_in: VbaVal,
    rv_in: VbaVal,
    budget: &ExecBudget,
    host: &mut Option<&mut dyn VbaWorkbookHost>,
) -> Result<VbaVal, GridError> {
    if op == "is" {
        return Ok(VbaVal::Bool(match (&lv_in, &rv_in) {
            (VbaVal::Empty, VbaVal::Empty) => true,
            (VbaVal::ObjectRef(a), VbaVal::ObjectRef(b)) => a == b,
            (
                VbaVal::RangeRef {
                    sheet: sa,
                    r0: r0a,
                    c0: c0a,
                    r1: r1a,
                    c1: c1a,
                },
                VbaVal::RangeRef {
                    sheet: sb,
                    r0: r0b,
                    c0: c0b,
                    r1: r1b,
                    c1: c1b,
                },
            ) => {
                sa.eq_ignore_ascii_case(sb) && r0a == r0b && c0a == c0b && r1a == r1b && c1a == c1b
            }
            (VbaVal::SheetRef(sa), VbaVal::SheetRef(sb)) => sa.eq_ignore_ascii_case(sb),
            (VbaVal::WorksheetsRef, VbaVal::WorksheetsRef)
            | (VbaVal::ApplicationRef, VbaVal::ApplicationRef)
            | (VbaVal::ErrObjRef, VbaVal::ErrObjRef)
            | (VbaVal::DebugObjRef, VbaVal::DebugObjRef) => true,
            (VbaVal::FormControlsRef(a), VbaVal::FormControlsRef(b)) => a == b,
            (
                VbaVal::FormControlRef {
                    obj_id: oa,
                    ctrl_key: ka,
                },
                VbaVal::FormControlRef {
                    obj_id: ob,
                    ctrl_key: kb,
                },
            ) => oa == ob && ka == kb,
            (VbaVal::ModuleRef(a), VbaVal::ModuleRef(b)) => a == b,
            _ => false,
        }));
    }
    let lv = resolve_form_control_if_needed(lv_in, &budget.heap);
    let rv = resolve_form_control_if_needed(rv_in, &budget.heap);
    let lhs = materialize_vba_val(lv, host)?;
    let rhs = materialize_vba_val(rv, host)?;
    match op {
        "&" => Ok(VbaVal::Text(format!("{}{}", lhs.as_str(), rhs.as_str()))),
        "+" => match (&lhs, &rhs) {
            (VbaVal::Text(a), VbaVal::Text(b)) => Ok(VbaVal::Text(format!("{a}{b}"))),
            (VbaVal::Int(a), VbaVal::Int(b)) => Ok(a
                .checked_add(*b)
                .map_or_else(|| VbaVal::Float((*a as f64) + (*b as f64)), VbaVal::Int)),
            _ => Ok(VbaVal::Float(lhs.as_f64()? + rhs.as_f64()?)),
        },
        "-" => match (&lhs, &rhs) {
            (VbaVal::Int(a), VbaVal::Int(b)) => Ok(a
                .checked_sub(*b)
                .map_or_else(|| VbaVal::Float((*a as f64) - (*b as f64)), VbaVal::Int)),
            _ => Ok(VbaVal::Float(lhs.as_f64()? - rhs.as_f64()?)),
        },
        "*" => match (&lhs, &rhs) {
            (VbaVal::Int(a), VbaVal::Int(b)) => Ok(a
                .checked_mul(*b)
                .map_or_else(|| VbaVal::Float((*a as f64) * (*b as f64)), VbaVal::Int)),
            _ => Ok(VbaVal::Float(lhs.as_f64()? * rhs.as_f64()?)),
        },
        "/" => {
            let d = rhs.as_f64()?;
            if d == 0.0 {
                return Err(GridError::VbaError("division by zero".into()));
            }
            Ok(VbaVal::Float(lhs.as_f64()? / d))
        }
        "\\" => {
            let a = lhs.as_i64()?;
            let b = rhs.as_i64()?;
            if b == 0 {
                return Err(GridError::VbaError("integer division by zero".into()));
            }
            let q = a
                .checked_div(b)
                .ok_or_else(|| GridError::VbaError("integer division overflow".into()))?;
            Ok(VbaVal::Int(q))
        }
        "mod" => {
            let a = lhs.as_i64()?;
            let b = rhs.as_i64()?;
            if b == 0 {
                return Err(GridError::VbaError("modulo by zero".into()));
            }
            let r = a
                .checked_rem(b)
                .ok_or_else(|| GridError::VbaError("modulo overflow".into()))?;
            Ok(VbaVal::Int(r))
        }
        "^" => Ok(VbaVal::Float(lhs.as_f64()?.powf(rhs.as_f64()?))),
        "=" | "<>" | "<" | "<=" | ">" | ">=" => Ok(VbaVal::Bool(eval_cmp_op(op, &lhs, &rhs)?)),
        "like" => Ok(VbaVal::Bool(vba_like(&lhs.as_str(), &rhs.as_str())?)),
        "and" => match (&lhs, &rhs) {
            (VbaVal::Bool(a), VbaVal::Bool(b)) => Ok(VbaVal::Bool(*a && *b)),
            _ => Ok(VbaVal::Int(lhs.as_i64()? & rhs.as_i64()?)),
        },
        "or" => match (&lhs, &rhs) {
            (VbaVal::Bool(a), VbaVal::Bool(b)) => Ok(VbaVal::Bool(*a || *b)),
            _ => Ok(VbaVal::Int(lhs.as_i64()? | rhs.as_i64()?)),
        },
        "xor" => match (&lhs, &rhs) {
            (VbaVal::Bool(a), VbaVal::Bool(b)) => Ok(VbaVal::Bool(*a ^ *b)),
            _ => Ok(VbaVal::Int(lhs.as_i64()? ^ rhs.as_i64()?)),
        },
        _ => Err(GridError::VbaError(format!("unknown operator '{op}'"))),
    }
}

pub(super) fn vba_compare(lhs: &VbaVal, rhs: &VbaVal) -> Result<std::cmp::Ordering, GridError> {
    match (lhs, rhs) {
        (VbaVal::Empty, VbaVal::Empty) => Ok(std::cmp::Ordering::Equal),
        (VbaVal::Empty, VbaVal::Int(b)) => Ok(0.cmp(b)),
        (VbaVal::Int(a), VbaVal::Empty) => Ok(a.cmp(&0)),
        (VbaVal::Empty, VbaVal::Float(b)) => Ok(0.0f64.total_cmp(b)),
        (VbaVal::Float(a), VbaVal::Empty) => Ok(a.total_cmp(&0.0)),
        (VbaVal::Empty, VbaVal::Text(s)) => Ok("".cmp(s.as_str())),
        (VbaVal::Text(s), VbaVal::Empty) => Ok(s.as_str().cmp("")),
        (VbaVal::Empty, VbaVal::Bool(b)) => Ok(false.cmp(b)),
        (VbaVal::Bool(a), VbaVal::Empty) => Ok(a.cmp(&false)),
        (VbaVal::Int(a), VbaVal::Int(b)) => Ok(a.cmp(b)),
        (VbaVal::Text(a), VbaVal::Text(b)) => Ok(a.cmp(b)),
        (VbaVal::Bool(a), VbaVal::Bool(b)) => Ok(a.cmp(b)),
        _ => {
            let a = lhs.as_f64()?;
            let b = rhs.as_f64()?;
            Ok(a.total_cmp(&b))
        }
    }
}

pub(super) fn eval_cmp_op(op: &str, lhs: &VbaVal, rhs: &VbaVal) -> Result<bool, GridError> {
    let ord = vba_compare(lhs, rhs)?;
    Ok(match op {
        "=" => ord == std::cmp::Ordering::Equal,
        "<>" => ord != std::cmp::Ordering::Equal,
        "<" => ord == std::cmp::Ordering::Less,
        "<=" => ord != std::cmp::Ordering::Greater,
        ">" => ord == std::cmp::Ordering::Greater,
        ">=" => ord != std::cmp::Ordering::Less,
        _ => return Err(GridError::VbaError(format!("unknown comparison '{op}'"))),
    })
}
fn vba_like(text: &str, pattern: &str) -> Result<bool, GridError> {
    #[derive(Clone)]
    enum LikeToken {
        Star,
        AnyChar,
        Digit,
        Literal(char),
        CharClass {
            negated: bool,
            ranges: Vec<(char, char)>,
            singles: Vec<char>,
        },
    }

    let t: Vec<char> = text.chars().collect();
    let p: Vec<char> = pattern.chars().collect();
    let mut tokens: Vec<LikeToken> = Vec::with_capacity(p.len());
    let mut idx = 0usize;
    while idx < p.len() {
        match p[idx] {
            '*' => {
                if !matches!(tokens.last(), Some(LikeToken::Star)) {
                    tokens.push(LikeToken::Star);
                }
                idx += 1;
            }
            '?' => {
                tokens.push(LikeToken::AnyChar);
                idx += 1;
            }
            '#' => {
                tokens.push(LikeToken::Digit);
                idx += 1;
            }
            '[' => {
                if let Some(close) = p[idx + 1..].iter().position(|&c| c == ']') {
                    let spec = &p[idx + 1..idx + 1 + close];
                    let (negated, chars) = if spec.first() == Some(&'!') {
                        (true, &spec[1..])
                    } else {
                        (false, spec)
                    };
                    let mut ranges = Vec::new();
                    let mut singles = Vec::new();
                    let mut k = 0usize;
                    while k < chars.len() {
                        if k + 2 < chars.len() && chars[k + 1] == '-' {
                            ranges.push((chars[k], chars[k + 2]));
                            k += 3;
                        } else {
                            singles.push(chars[k]);
                            k += 1;
                        }
                    }
                    tokens.push(LikeToken::CharClass {
                        negated,
                        ranges,
                        singles,
                    });
                    idx = idx + 2 + close;
                } else {
                    tokens.push(LikeToken::Literal('['));
                    idx += 1;
                }
            }
            c => {
                tokens.push(LikeToken::Literal(c));
                idx += 1;
            }
        }
    }

    const MAX_LIKE_WORK: usize = 2_000_000;
    if t.len()
        .saturating_add(1)
        .saturating_mul(tokens.len().saturating_add(1))
        > MAX_LIKE_WORK
    {
        return Err(GridError::VbaError(
            "VBA Like pattern exceeds complexity limit".into(),
        ));
    }

    let n = t.len();
    let mut prev = vec![false; n + 1];
    prev[0] = true;
    for tok in &tokens {
        let mut curr = vec![false; n + 1];
        match tok {
            LikeToken::Star => {
                let mut seen_true = false;
                for i in 0..=n {
                    if prev[i] {
                        seen_true = true;
                    }
                    curr[i] = seen_true;
                }
            }
            LikeToken::AnyChar => {
                curr[1..=n].copy_from_slice(&prev[..n]);
            }
            LikeToken::Digit => {
                for i in 1..=n {
                    if prev[i - 1] && t[i - 1].is_ascii_digit() {
                        curr[i] = true;
                    }
                }
            }
            LikeToken::Literal(c) => {
                for i in 1..=n {
                    if prev[i - 1] && t[i - 1] == *c {
                        curr[i] = true;
                    }
                }
            }
            LikeToken::CharClass {
                negated,
                ranges,
                singles,
            } => {
                for i in 1..=n {
                    if !prev[i - 1] {
                        continue;
                    }
                    let ch = t[i - 1];
                    let in_set = singles.contains(&ch)
                        || ranges.iter().any(|&(lo, hi)| ch >= lo && ch <= hi);
                    if in_set ^ *negated {
                        curr[i] = true;
                    }
                }
            }
        }
        prev = curr;
    }
    Ok(prev[n])
}

fn req_arg<'a>(args: &'a [VbaVal], idx: usize, name: &str) -> Result<&'a VbaVal, GridError> {
    args.get(idx)
        .ok_or_else(|| GridError::VbaError(format!("missing argument {} in '{name}'", idx + 1)))
}

fn eval_vba_builtin(low: &str, args: &[VbaVal]) -> Result<Option<VbaVal>, GridError> {
    let base = low.strip_suffix('$').unwrap_or(low);
    let val = match base {
        "abs" => {
            let a = req_arg(args, 0, base)?;
            match a {
                VbaVal::Int(i) => VbaVal::Int(i.wrapping_abs()),
                _ => VbaVal::Float(a.as_f64()?.abs()),
            }
        }
        "int" => VbaVal::Float(req_arg(args, 0, base)?.as_f64()?.floor()),
        "fix" => VbaVal::Float(req_arg(args, 0, base)?.as_f64()?.trunc()),
        "round" => {
            let x = req_arg(args, 0, base)?.as_f64()?;
            let digits = args.get(1).map_or(Ok(0), VbaVal::as_i64)?;
            let factor = 10f64.powi(digits as i32);
            VbaVal::Float(vba_round_even(x * factor) / factor)
        }
        "sgn" => {
            let x = req_arg(args, 0, base)?.as_f64()?;
            VbaVal::Int(if x > 0.0 {
                1
            } else if x < 0.0 {
                -1
            } else {
                0
            })
        }
        "sqr" => {
            let x = req_arg(args, 0, base)?.as_f64()?;
            if x < 0.0 {
                return Err(GridError::VbaError("Sqr of negative number".into()));
            }
            VbaVal::Float(x.sqrt())
        }
        "exp" => VbaVal::Float(req_arg(args, 0, base)?.as_f64()?.exp()),
        "log" => {
            let x = req_arg(args, 0, base)?.as_f64()?;
            if x <= 0.0 {
                return Err(GridError::VbaError("Log argument must be positive".into()));
            }
            VbaVal::Float(x.ln())
        }
        "sin" => VbaVal::Float(req_arg(args, 0, base)?.as_f64()?.sin()),
        "cos" => VbaVal::Float(req_arg(args, 0, base)?.as_f64()?.cos()),
        "tan" => VbaVal::Float(req_arg(args, 0, base)?.as_f64()?.tan()),
        "atn" => VbaVal::Float(req_arg(args, 0, base)?.as_f64()?.atan()),
        "len" => VbaVal::Int(req_arg(args, 0, base)?.as_str().chars().count() as i64),
        "left" => {
            let s = req_arg(args, 0, base)?.as_str();
            let n = req_arg(args, 1, base)?.as_i64()?.max(0) as usize;
            VbaVal::Text(s.chars().take(n).collect())
        }
        "right" => {
            let s = req_arg(args, 0, base)?.as_str();
            let n = req_arg(args, 1, base)?.as_i64()?.max(0) as usize;
            let chars: Vec<char> = s.chars().collect();
            let start = chars.len().saturating_sub(n);
            VbaVal::Text(chars[start..].iter().collect())
        }
        "mid" => {
            let s = req_arg(args, 0, base)?.as_str();
            let start_1 = req_arg(args, 1, base)?.as_i64()?;
            if start_1 < 1 {
                return Err(GridError::VbaError("Mid start must be >= 1".into()));
            }
            let start = (start_1 - 1) as usize;
            let chars: Vec<char> = s.chars().collect();
            if start >= chars.len() {
                VbaVal::Text(String::new())
            } else if let Some(len_arg) = args.get(2).filter(|v| !matches!(v, VbaVal::Missing)) {
                let n = len_arg.as_i64()?.max(0) as usize;
                VbaVal::Text(chars[start..].iter().take(n).collect())
            } else {
                VbaVal::Text(chars[start..].iter().collect())
            }
        }
        "trim" => VbaVal::Text(req_arg(args, 0, base)?.as_str().trim().to_string()),
        "ltrim" => VbaVal::Text(req_arg(args, 0, base)?.as_str().trim_start().to_string()),
        "rtrim" => VbaVal::Text(req_arg(args, 0, base)?.as_str().trim_end().to_string()),
        "ucase" => VbaVal::Text(req_arg(args, 0, base)?.as_str().to_uppercase()),
        "lcase" => VbaVal::Text(req_arg(args, 0, base)?.as_str().to_lowercase()),
        "strreverse" => VbaVal::Text(req_arg(args, 0, base)?.as_str().chars().rev().collect()),
        "instr" => eval_instr(args)?,
        "instrrev" => eval_instr_rev(args)?,
        "replace" => eval_replace(args)?,
        "split" => eval_split(args)?,
        "join" => eval_join(args)?,
        "space" => {
            let n = req_arg(args, 0, base)?.as_i64()?.clamp(0, 65536) as usize;
            VbaVal::Text(" ".repeat(n))
        }
        "string" => {
            let n = req_arg(args, 0, base)?.as_i64()?.clamp(0, 65536) as usize;
            let ch = match req_arg(args, 1, base)? {
                VbaVal::Int(code) => char::from_u32((*code as u32) & 0xFF).unwrap_or(' '),
                VbaVal::Float(code) => char::from_u32((*code as u32) & 0xFF).unwrap_or(' '),
                other => other.as_str().chars().next().unwrap_or(' '),
            };
            VbaVal::Text(std::iter::repeat_n(ch, n).collect())
        }
        "chr" | "chrw" => {
            let code = req_arg(args, 0, base)?.as_i64()? as u32;
            VbaVal::Text(char::from_u32(code).unwrap_or('\u{FFFD}').to_string())
        }
        "asc" | "ascw" => {
            let s = req_arg(args, 0, base)?.as_str();
            let ch = s
                .chars()
                .next()
                .ok_or_else(|| GridError::VbaError("Asc empty string".into()))?;
            VbaVal::Int(ch as i64)
        }
        "cstr" => VbaVal::Text(req_arg(args, 0, base)?.as_str()),
        "cdbl" | "csng" => VbaVal::Float(req_arg(args, 0, base)?.as_f64()?),
        "clng" | "cint" | "cbyte" => VbaVal::Int(req_arg(args, 0, base)?.as_i64()?),
        "cbool" => VbaVal::Bool(req_arg(args, 0, base)?.as_bool()?),
        "cvar" => req_arg(args, 0, base)?.clone(),
        "val" => {
            let s = req_arg(args, 0, base)?.as_str();
            let trimmed = s.trim();
            let mut end = 0usize;
            for (idx, ch) in trimmed.char_indices() {
                if ch.is_ascii_digit() || matches!(ch, '+' | '-' | '.') {
                    end = idx + ch.len_utf8();
                } else {
                    break;
                }
            }
            let num = if end == 0 {
                0.0
            } else {
                trimmed[..end].parse::<f64>().unwrap_or(0.0)
            };
            VbaVal::Float(num)
        }
        "isnumeric" => VbaVal::Bool(req_arg(args, 0, base)?.is_numeric_value()),
        "isempty" => VbaVal::Bool(matches!(req_arg(args, 0, base)?, VbaVal::Empty)),
        "isarray" => VbaVal::Bool(matches!(req_arg(args, 0, base)?, VbaVal::Array(_))),
        "iserror" => VbaVal::Bool(matches!(req_arg(args, 0, base)?, VbaVal::Error(_))),
        "isnull" => VbaVal::Bool(matches!(req_arg(args, 0, base)?, VbaVal::Null)),
        "ismissing" => VbaVal::Bool(matches!(req_arg(args, 0, base)?, VbaVal::Missing)),
        "vartype" => VbaVal::Int(match req_arg(args, 0, base)? {
            VbaVal::Empty => 0,
            VbaVal::Null => 1,
            VbaVal::Missing | VbaVal::Error(_) => 10,
            VbaVal::Int(i) => {
                if *i >= (i16::MIN as i64) && *i <= (i16::MAX as i64) {
                    2
                } else {
                    3
                }
            }
            VbaVal::Float(_) => 5,
            VbaVal::Text(_) => 8,
            VbaVal::Bool(_) => 11,
            VbaVal::Array(_) => 8204,
            VbaVal::RangeRef { .. }
            | VbaVal::SheetRef(_)
            | VbaVal::WorksheetsRef
            | VbaVal::ApplicationRef
            | VbaVal::ErrObjRef
            | VbaVal::DebugObjRef
            | VbaVal::ModuleRef(_)
            | VbaVal::ObjectRef(_)
            | VbaVal::FormControlRef { .. }
            | VbaVal::FormControlsRef(_) => 9,
            VbaVal::Udt { .. } => 36,
        }),
        "typename" => VbaVal::Text(
            match req_arg(args, 0, base)? {
                VbaVal::Empty => "Empty",
                VbaVal::Null => "Null",
                VbaVal::Missing => "Error",
                VbaVal::Bool(_) => "Boolean",
                VbaVal::Int(_) => "Long",
                VbaVal::Float(_) => "Double",
                VbaVal::Text(_) => "String",
                VbaVal::Error(_) => "Error",
                VbaVal::Array(_) => "Variant()",
                VbaVal::RangeRef { .. } => "Range",
                VbaVal::SheetRef(_) => "Worksheet",
                VbaVal::WorksheetsRef => "Sheets",
                VbaVal::ApplicationRef => "Application",
                VbaVal::ErrObjRef => "ErrObject",
                VbaVal::DebugObjRef => "Debug",
                VbaVal::ModuleRef(_) => "Module",
                VbaVal::ObjectRef(_) => "Object",
                VbaVal::FormControlRef { .. } => "Control",
                VbaVal::FormControlsRef(_) => "Controls",
                VbaVal::Udt { type_name, .. } => type_name.as_str(),
            }
            .to_string(),
        ),
        "lbound" => {
            let arr = match req_arg(args, 0, base)? {
                VbaVal::Array(a) => a,
                _ => return Err(GridError::VbaError("LBound expects an array".into())),
            };
            let dim = args.get(1).map_or(Ok(1), VbaVal::as_i64)?;
            VbaVal::Int(arr.lbound(dim)?)
        }
        "ubound" => {
            let arr = match req_arg(args, 0, base)? {
                VbaVal::Array(a) => a,
                _ => return Err(GridError::VbaError("UBound expects an array".into())),
            };
            let dim = args.get(1).map_or(Ok(1), VbaVal::as_i64)?;
            VbaVal::Int(arr.ubound(dim)?)
        }
        "array" => VbaVal::Array(VbaArray::from_1d(0, args.to_vec())?),
        "iif" => {
            let cond = req_arg(args, 0, base)?.as_bool()?;
            if cond {
                req_arg(args, 1, base)?.clone()
            } else {
                req_arg(args, 2, base)?.clone()
            }
        }
        "choose" => {
            let idx = req_arg(args, 0, base)?.as_i64()?;
            if idx < 1 || (idx as usize) >= args.len() {
                VbaVal::Null
            } else {
                args[idx as usize].clone()
            }
        }
        "now" => VbaVal::Float(crate::format::now_serial(false)),
        "date" => VbaVal::Float(crate::format::today_serial(false) as f64),
        "time" => {
            let n = crate::format::now_serial(false);
            VbaVal::Float(n - n.floor())
        }
        "timer" => {
            let n = crate::format::now_serial(false);
            VbaVal::Float((n - n.floor()) * 86_400.0)
        }
        "dateserial" => {
            let mut y = req_arg(args, 0, base)?.as_i64()?;
            let m = req_arg(args, 1, base)?.as_i64()?;
            let d = req_arg(args, 2, base)?.as_i64()?;
            if (0..=29).contains(&y) {
                y += 2000;
            } else if (30..=99).contains(&y) {
                y += 1900;
            }
            let total_months = (y - 1900) * 12 + (m - 1);
            let adj_y = 1900 + total_months.div_euclid(12);
            let adj_m = total_months.rem_euclid(12) + 1;
            let base_serial = vba_date_to_serial(adj_y, adj_m, 1)?;
            VbaVal::Float((base_serial + d - 1) as f64)
        }
        "timeserial" => {
            let h = req_arg(args, 0, base)?.as_i64()?;
            let m = req_arg(args, 1, base)?.as_i64()?;
            let s = req_arg(args, 2, base)?.as_i64()?;
            let total_secs = h * 3600 + m * 60 + s;
            VbaVal::Float(total_secs as f64 / 86_400.0)
        }
        "datevalue" => {
            let txt = req_arg(args, 0, base)?.as_str();
            let s = parse_vba_date_literal(txt.trim()).ok_or_else(|| {
                GridError::VbaError(format!("DateValue type mismatch for '{txt}'"))
            })?;
            VbaVal::Float(s.trunc())
        }
        "timevalue" => {
            let txt = req_arg(args, 0, base)?.as_str();
            let s = parse_vba_date_literal(txt.trim()).ok_or_else(|| {
                GridError::VbaError(format!("TimeValue type mismatch for '{txt}'"))
            })?;
            VbaVal::Float(s.fract().abs())
        }
        "year" => {
            let s = vba_val_to_serial(req_arg(args, 0, base)?)?;
            let (y, _, _, _, _, _) = vba_serial_to_ymdhms(s)?;
            VbaVal::Int(y as i64)
        }
        "month" => {
            let s = vba_val_to_serial(req_arg(args, 0, base)?)?;
            let (_, m, _, _, _, _) = vba_serial_to_ymdhms(s)?;
            VbaVal::Int(m as i64)
        }
        "day" => {
            let s = vba_val_to_serial(req_arg(args, 0, base)?)?;
            let (_, _, d, _, _, _) = vba_serial_to_ymdhms(s)?;
            VbaVal::Int(d as i64)
        }
        "hour" => {
            let s = vba_val_to_serial(req_arg(args, 0, base)?)?;
            let (_, _, _, hh, _, _) = vba_serial_to_ymdhms(s)?;
            VbaVal::Int(hh as i64)
        }
        "minute" => {
            let s = vba_val_to_serial(req_arg(args, 0, base)?)?;
            let (_, _, _, _, mm, _) = vba_serial_to_ymdhms(s)?;
            VbaVal::Int(mm as i64)
        }
        "second" => {
            let s = vba_val_to_serial(req_arg(args, 0, base)?)?;
            let (_, _, _, _, _, ss) = vba_serial_to_ymdhms(s)?;
            VbaVal::Int(ss as i64)
        }
        "weekday" => eval_vba_weekday(args)?,
        "weekdayname" => eval_vba_weekday_name(args)?,
        "monthname" => eval_vba_month_name(args)?,
        "dateadd" => eval_vba_date_add(args)?,
        "datediff" => eval_vba_date_diff(args)?,
        "datepart" => eval_vba_date_part(args)?,
        "filter" => eval_filter(args)?,
        "format" => eval_vba_format(args)?,
        "switch" => {
            let mut chosen = VbaVal::Null;
            let mut i = 0usize;
            while i + 1 < args.len() {
                if args[i].as_bool()? {
                    chosen = args[i + 1].clone();
                    break;
                }
                i += 2;
            }
            chosen
        }
        "hex" | "hex$" => {
            let arg = req_arg(args, 0, low)?;
            if matches!(arg, VbaVal::Null) && !low.ends_with('$') {
                VbaVal::Null
            } else {
                VbaVal::Text(eval_vba_hex_oct(arg, true)?)
            }
        }
        "oct" | "oct$" => {
            let arg = req_arg(args, 0, low)?;
            if matches!(arg, VbaVal::Null) && !low.ends_with('$') {
                VbaVal::Null
            } else {
                VbaVal::Text(eval_vba_hex_oct(arg, false)?)
            }
        }
        "strcomp" => {
            let a = req_arg(args, 0, base)?;
            let b = req_arg(args, 1, base)?;
            if matches!(a, VbaVal::Null) || matches!(b, VbaVal::Null) {
                VbaVal::Null
            } else {
                let cmp_mode = match args.get(2) {
                    None | Some(VbaVal::Missing) => 0i64,
                    Some(v) => v.as_i64()?,
                };
                if !(0..=2).contains(&cmp_mode) {
                    return Err(GridError::VbaError(format!(
                        "Invalid StrComp compare mode {cmp_mode}"
                    )));
                }
                let sa = a.as_str();
                let sb = b.as_str();
                let ord = if cmp_mode == 1 {
                    sa.to_lowercase().cmp(&sb.to_lowercase())
                } else {
                    sa.cmp(&sb)
                };
                VbaVal::Int(match ord {
                    std::cmp::Ordering::Less => -1,
                    std::cmp::Ordering::Equal => 0,
                    std::cmp::Ordering::Greater => 1,
                })
            }
        }
        "qbcolor" => {
            let idx = req_arg(args, 0, base)?.as_i64()?;
            const QBCOLORS: [i64; 16] = [
                0x000000, 0x800000, 0x008000, 0x808000, 0x000080, 0x800080, 0x008080, 0xC0C0C0,
                0x808080, 0xFF0000, 0x00FF00, 0xFFFF00, 0x0000FF, 0xFF00FF, 0x00FFFF, 0xFFFFFF,
            ];
            let Some(&rgb) = (0..16).contains(&idx).then(|| &QBCOLORS[idx as usize]) else {
                return Err(GridError::VbaError(format!(
                    "Invalid procedure call or argument: QBColor({idx})"
                )));
            };
            VbaVal::Int(rgb)
        }
        "partition" => {
            let num_val = req_arg(args, 0, base)?;
            if matches!(num_val, VbaVal::Null) {
                VbaVal::Null
            } else {
                let n = num_val.as_i64()?;
                let start = req_arg(args, 1, base)?.as_i64()?;
                let stop = req_arg(args, 2, base)?.as_i64()?;
                let interval = req_arg(args, 3, base)?.as_i64()?;
                if start < 0 || stop <= start || interval < 1 {
                    return Err(GridError::VbaError(
                        "Invalid procedure call or argument in Partition".into(),
                    ));
                }
                let stop_next = stop
                    .checked_add(1)
                    .ok_or_else(|| GridError::VbaError("Partition numeric overflow".into()))?;
                let start_prev = start
                    .checked_sub(1)
                    .ok_or_else(|| GridError::VbaError("Partition numeric overflow".into()))?;
                let w = stop_next
                    .to_string()
                    .len()
                    .max(start_prev.to_string().len());
                let out = if n < start {
                    format!("{:w$}:{:>w$}", "", start_prev)
                } else if n > stop {
                    format!("{:>w$}:{:w$}", stop_next, "")
                } else if interval == 1 {
                    format!("{n:>w$}:{n:>w$}")
                } else {
                    let offset = ((n - start) / interval)
                        .checked_mul(interval)
                        .ok_or_else(|| GridError::VbaError("Partition numeric overflow".into()))?;
                    let lo = start
                        .checked_add(offset)
                        .ok_or_else(|| GridError::VbaError("Partition numeric overflow".into()))?;
                    let hi = lo.checked_add(interval - 1).unwrap_or(stop).min(stop);
                    format!("{lo:>w$}:{hi:>w$}")
                };
                VbaVal::Text(out)
            }
        }
        _ => return Ok(None),
    };
    Ok(Some(val))
}

pub(super) fn vba_builtin_const(low: &str) -> Option<VbaVal> {
    match low {
        "vbbinarycompare"
        | "vbusesystem"
        | "vbusesystemdayofweek"
        | "vbgeneraldate"
        | "vbfalse"
        | "vbempty" => Some(VbaVal::Int(0)),
        "vbtextcompare" | "vbsunday" | "vbfirstjan1" | "vblongdate" | "vbnull" => {
            Some(VbaVal::Int(1))
        }
        "vbdatabasecompare" | "vbmonday" | "vbfirstfourdays" | "vbshortdate" | "vbinteger" => {
            Some(VbaVal::Int(2))
        }
        "vbtuesday" | "vbfirstfullweek" | "vblongtime" | "vblong" => Some(VbaVal::Int(3)),
        "vbwednesday" | "vbshorttime" | "vbsingle" => Some(VbaVal::Int(4)),
        "vbthursday" | "vbdouble" => Some(VbaVal::Int(5)),
        "vbfriday" | "vbcurrency" => Some(VbaVal::Int(6)),
        "vbsaturday" | "vbdate" => Some(VbaVal::Int(7)),
        "vbstring" => Some(VbaVal::Int(8)),
        "vbobject" => Some(VbaVal::Int(9)),
        "vberror" => Some(VbaVal::Int(10)),
        "vbboolean" => Some(VbaVal::Int(11)),
        "vbvariant" => Some(VbaVal::Int(12)),
        "vbarray" => Some(VbaVal::Int(8192)),
        "vbtrue" => Some(VbaVal::Int(-1)),
        "vbusedefault" => Some(VbaVal::Int(-2)),
        "vbobjecterror" => Some(VbaVal::Int(-2_147_221_504)),
        "vbcrlf" | "vbnewline" => Some(VbaVal::Text("\r\n".to_string())),
        "vbcr" => Some(VbaVal::Text("\r".to_string())),
        "vblf" => Some(VbaVal::Text("\n".to_string())),
        "vbtab" => Some(VbaVal::Text("\t".to_string())),
        "vbnullstring" => Some(VbaVal::Text(String::new())),
        "vbnullchar" => Some(VbaVal::Text("\0".to_string())),
        "vbformfeed" => Some(VbaVal::Text("\x0c".to_string())),
        "vbverticaltab" => Some(VbaVal::Text("\x0b".to_string())),
        _ => None,
    }
}

pub(super) fn is_parenless_builtin(low: &str) -> bool {
    matches!(low, "now" | "date" | "time" | "timer" | "rnd")
}

fn eval_vba_hex_oct(val: &VbaVal, is_hex: bool) -> Result<String, GridError> {
    let f = val.as_f64()?;
    let rounded = vba_round_even(f);
    if !rounded.is_finite() || rounded < (i64::MIN as f64) || rounded > (i64::MAX as f64) {
        return Err(GridError::VbaError(format!(
            "{} numeric overflow",
            if is_hex { "Hex" } else { "Oct" }
        )));
    }
    let v = rounded as i64;
    Ok(if is_hex {
        if v >= 0 {
            format!("{v:X}")
        } else if v >= i64::from(i32::MIN) {
            format!("{:X}", v as i32 as u32)
        } else {
            format!("{:X}", v as u64)
        }
    } else if v >= 0 {
        format!("{v:o}")
    } else if v >= i64::from(i32::MIN) {
        format!("{:o}", v as i32 as u32)
    } else {
        format!("{:o}", v as u64)
    })
}

fn month_name_to_num(s: &str) -> Option<i64> {
    match s.to_ascii_lowercase().as_str() {
        "jan" | "january" => Some(1),
        "feb" | "february" => Some(2),
        "mar" | "march" => Some(3),
        "apr" | "april" => Some(4),
        "may" => Some(5),
        "jun" | "june" => Some(6),
        "jul" | "july" => Some(7),
        "aug" | "august" => Some(8),
        "sep" | "sept" | "september" => Some(9),
        "oct" | "october" => Some(10),
        "nov" | "november" => Some(11),
        "dec" | "december" => Some(12),
        _ => None,
    }
}

fn days_from_civil_i64(y: i64, m: i64, d: i64) -> i64 {
    let y = y - if m <= 2 { 1 } else { 0 };
    let era = if y >= 0 { y } else { y - 399 } / 400;
    let yoe = y - era * 400;
    let doy = (153 * (m + if m > 2 { -3 } else { 9 }) + 2) / 5 + d - 1;
    let doe = yoe * 365 + yoe / 4 - yoe / 100 + doy;
    era * 146_097 + doe - 719_468
}

fn civil_from_days_i64(z: i64) -> (i32, u32, u32) {
    let z = z + 719_468;
    let era = if z >= 0 { z } else { z - 146_096 } / 146_097;
    let doe = z - era * 146_097;
    let yoe = (doe - doe / 1460 + doe / 36_524 - doe / 146_096) / 365;
    let y = yoe + era * 400;
    let doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
    let mp = (5 * doy + 2) / 153;
    let d = doy - (153 * mp + 2) / 5 + 1;
    let m = mp + if mp < 10 { 3 } else { -9 };
    ((y + if m <= 2 { 1 } else { 0 }) as i32, m as u32, d as u32)
}

fn vba_days_in_month(y: i32, m: u32) -> u32 {
    if m == 2 {
        let is_leap = (y % 4 == 0 && y % 100 != 0) || (y % 400 == 0);
        if is_leap {
            29
        } else {
            28
        }
    } else {
        crate::format::excel_days_in_month(y, m, false)
    }
}

fn vba_date_to_serial(y: i64, m: i64, d: i64) -> Result<i64, GridError> {
    if !(1..=9999).contains(&y)
        || !(1..=12).contains(&m)
        || d < 1
        || d > vba_days_in_month(y as i32, m as u32) as i64
    {
        return Err(GridError::VbaError(format!("invalid date {y}-{m}-{d}")));
    }
    if y > 1900 || (y == 1900 && m >= 3) {
        return crate::format::date_to_serial(y, m, d, false)
            .map_err(|_| GridError::VbaError(format!("invalid Excel date {y}-{m}-{d}")));
    }
    let mar1_civil = days_from_civil_i64(1900, 3, 1);
    let cur_civil = days_from_civil_i64(y, m, d);
    Ok(61 + (cur_civil - mar1_civil))
}

fn vba_serial_to_date(day_int: i64) -> Result<(i32, u32, u32), GridError> {
    if day_int >= 61 {
        return crate::format::serial_to_date(day_int, false)
            .map_err(|_| GridError::VbaError("date serial out of range".into()));
    }
    let mar1_civil = days_from_civil_i64(1900, 3, 1);
    Ok(civil_from_days_i64(mar1_civil + (day_int - 61)))
}

struct VbaDecodedDateTime {
    day_int: i64,
    year: i32,
    month: u32,
    day: u32,
    hour: u32,
    minute: u32,
    second: u32,
}

fn vba_serial_to_day_ymdhms(serial: f64) -> Result<VbaDecodedDateTime, GridError> {
    if !serial.is_finite() {
        return Err(GridError::VbaError("invalid date serial".into()));
    }
    let frac = serial.abs().fract();
    let raw_secs = (frac * 86_400.0).round() as u32;
    let carry = (raw_secs / 86_400) as i64;
    let secs = raw_secs % 86_400;
    let mut day_int = if serial >= 0.0 {
        serial.floor() as i64 + carry
    } else {
        serial.trunc() as i64 - carry
    };
    if serial >= 61.0 {
        if let Ok((year, month, day, hour, minute, second)) =
            crate::format::serial_to_date_hms(serial, false)
        {
            return Ok(VbaDecodedDateTime {
                day_int: serial.floor() as i64 + carry,
                year,
                month,
                day,
                hour,
                minute,
                second,
            });
        }
    }
    if day_int == 0 && serial < 0.0 {
        day_int = 0;
    }
    let (year, month, day) = vba_serial_to_date(day_int)?;
    Ok(VbaDecodedDateTime {
        day_int,
        year,
        month,
        day,
        hour: secs / 3600,
        minute: (secs % 3600) / 60,
        second: secs % 60,
    })
}

fn vba_serial_to_ymdhms(serial: f64) -> Result<(i32, u32, u32, u32, u32, u32), GridError> {
    let dt = vba_serial_to_day_ymdhms(serial)?;
    Ok((dt.year, dt.month, dt.day, dt.hour, dt.minute, dt.second))
}

fn ole_serial_to_linear_days(serial: f64) -> f64 {
    serial.trunc() + serial.abs().fract()
}

fn linear_days_to_ole_serial(linear: f64) -> f64 {
    let whole = linear.floor();
    let frac = linear - whole;
    if whole < 0.0 {
        whole - frac
    } else {
        whole + frac
    }
}

fn vba_weekday_sun0(day_int: i64) -> Result<i64, GridError> {
    if day_int >= 61 {
        if let Ok(w) = crate::format::weekday_sun0(day_int, false) {
            return Ok(w);
        }
    }
    Ok((day_int + 6).rem_euclid(7))
}

fn parse_hms_token(s: &str, pm_hint: Option<bool>) -> Option<f64> {
    let parts: Vec<&str> = s.trim().split(':').collect();
    if parts.len() < 2
        || parts.len() > 3
        || parts
            .iter()
            .any(|p| p.trim().is_empty() || !p.trim().bytes().all(|b| b.is_ascii_digit()))
    {
        return None;
    }
    let mut h: i64 = parts[0].trim().parse().ok()?;
    let m: i64 = parts[1].trim().parse().ok()?;
    let sec: i64 = if parts.len() == 3 {
        parts[2].trim().parse().ok()?
    } else {
        0
    };
    if !(0..=23).contains(&h) || !(0..=59).contains(&m) || !(0..=59).contains(&sec) {
        return None;
    }
    match pm_hint {
        Some(false) => {
            if h > 12 {
                return None;
            }
            if h == 12 {
                h = 0;
            }
        }
        Some(true) => {
            if h > 12 {
                return None;
            }
            if h < 12 {
                h += 12;
            }
        }
        None => {}
    }
    Some((h * 3600 + m * 60 + sec) as f64 / 86_400.0)
}

fn parse_vba_date_part(s: &str) -> Option<i64> {
    let t = s.trim();
    if t.is_empty() {
        return None;
    }
    // Check YYYY-MM-DD / YYYY/MM/DD or M/D/YYYY or D-Mmm-YYYY or Mmm D, YYYY
    if t.contains(',') {
        // Format like "Feb 5, 2025" or "February 5, 2025"
        let (left, yr_str) = t.split_once(',')?;
        let y: i64 = yr_str.trim().parse().ok()?;
        let mut ws = left.split_whitespace();
        let m_tok = ws.next()?;
        let d_tok = ws.next()?;
        if ws.next().is_some() {
            return None;
        }
        let m = month_name_to_num(m_tok)?;
        let d: i64 = d_tok.parse().ok()?;
        return vba_date_to_serial(y, m, d).ok();
    }
    let sep = if t.contains('/') {
        '/'
    } else if t.contains('-') {
        '-'
    } else {
        return None;
    };
    let parts: Vec<&str> = t.split(sep).map(str::trim).collect();
    if parts.len() != 3 || parts.iter().any(|p| p.is_empty()) {
        return None;
    }
    if parts[1].bytes().any(|b| b.is_ascii_alphabetic()) {
        // D-Mmm-YYYY or D-Mmm-YY
        let d: i64 = parts[0].parse().ok()?;
        let m = month_name_to_num(parts[1])?;
        let mut y: i64 = parts[2].parse().ok()?;
        if (0..=29).contains(&y) {
            y += 2000;
        } else if (30..=99).contains(&y) {
            y += 1900;
        }
        return vba_date_to_serial(y, m, d).ok();
    }
    let a: i64 = parts[0].parse().ok()?;
    let b: i64 = parts[1].parse().ok()?;
    let mut c: i64 = parts[2].parse().ok()?;
    if parts[0].len() == 4 || (a >= 100 && parts[2].len() <= 2) {
        // ISO YYYY-MM-DD / YYYY/MM/DD
        vba_date_to_serial(a, b, c).ok()
    } else {
        // US M/D/YYYY (VBA standard #...# literal order)
        if (0..=29).contains(&c) {
            c += 2000;
        } else if (30..=99).contains(&c) {
            c += 1900;
        }
        vba_date_to_serial(c, a, b).ok()
    }
}

fn parse_vba_date_literal(raw: &str) -> Option<f64> {
    let trimmed = raw.trim();
    if trimmed.is_empty() {
        return None;
    }
    let mut upper = trimmed.to_ascii_uppercase();
    let mut am_pm: Option<bool> = None;
    if upper.ends_with(" AM") || (upper.ends_with("AM") && !upper.ends_with("MAM")) {
        let idx = upper.len() - 2;
        if upper[..idx]
            .chars()
            .last()
            .is_some_and(|c| c.is_ascii_digit() || c == ' ')
        {
            am_pm = Some(false);
            upper.truncate(idx);
        }
    } else if upper.ends_with(" PM") || upper.ends_with("PM") {
        let idx = upper.len() - 2;
        if upper[..idx]
            .chars()
            .last()
            .is_some_and(|c| c.is_ascii_digit() || c == ' ')
        {
            am_pm = Some(true);
            upper.truncate(idx);
        }
    }
    let body = trimmed[..upper.len()].trim();
    if let Some(colon_pos) = body.find(':') {
        // Find where the time token starts (space after date before HH:)
        let prefix = &body[..colon_pos];
        if let Some(sp) = prefix.rfind(' ') {
            let date_part = body[..sp].trim();
            let time_part = body[sp + 1..].trim();
            let d_ser = parse_vba_date_part(date_part)?;
            let t_ser = parse_hms_token(time_part, am_pm)?;
            let sign = if d_ser < 0 { -1.0 } else { 1.0 };
            return Some(d_ser as f64 + sign * t_ser);
        }
        if am_pm.is_some() || (!body.contains('/') && !body.contains('-')) {
            return parse_hms_token(body, am_pm);
        }
    }
    if am_pm.is_some() {
        return None;
    }
    parse_vba_date_part(body).map(|d| d as f64)
}

fn vba_val_to_serial(val: &VbaVal) -> Result<f64, GridError> {
    match val {
        VbaVal::Text(s) => {
            if let Some(d) = parse_vba_date_literal(s) {
                return Ok(d);
            }
            val.as_f64()
        }
        _ => val.as_f64(),
    }
}

fn opt_i64_arg(args: &[VbaVal], idx: usize, default_val: i64) -> Result<i64, GridError> {
    match args.get(idx) {
        None | Some(VbaVal::Missing) => Ok(default_val),
        Some(v) => v.as_i64(),
    }
}

fn fdow_to_sun0(fdow: i64) -> Result<i64, GridError> {
    match fdow {
        0 | 1 => Ok(0),
        2..=7 => Ok(fdow - 1),
        _ => Err(GridError::VbaError(format!(
            "invalid firstdayofweek {fdow}"
        ))),
    }
}

fn eval_vba_weekday(args: &[VbaVal]) -> Result<VbaVal, GridError> {
    let s = vba_val_to_serial(req_arg(args, 0, "Weekday")?)?;
    let dt = vba_serial_to_day_ymdhms(s)?;
    let fdow = opt_i64_arg(args, 1, 1)?;
    let first_sun0 = fdow_to_sun0(fdow)?;
    let sun0 = vba_weekday_sun0(dt.day_int)?;
    Ok(VbaVal::Int((sun0 - first_sun0).rem_euclid(7) + 1))
}

fn eval_vba_weekday_name(args: &[VbaVal]) -> Result<VbaVal, GridError> {
    const NAMES: [&str; 7] = [
        "Sunday",
        "Monday",
        "Tuesday",
        "Wednesday",
        "Thursday",
        "Friday",
        "Saturday",
    ];
    let wd = req_arg(args, 0, "WeekdayName")?.as_i64()?;
    if !(1..=7).contains(&wd) {
        return Err(GridError::VbaError(format!(
            "WeekdayName invalid index {wd}"
        )));
    }
    let abbr = args
        .get(1)
        .filter(|v| !matches!(v, VbaVal::Missing))
        .map_or(Ok(false), VbaVal::as_bool)?;
    let fdow = opt_i64_arg(args, 2, 1)?;
    let first_sun0 = fdow_to_sun0(fdow)?;
    let idx = ((first_sun0 + wd - 1).rem_euclid(7)) as usize;
    let name = NAMES[idx];
    Ok(VbaVal::Text(if abbr {
        name[..3].to_string()
    } else {
        name.to_string()
    }))
}

fn eval_vba_month_name(args: &[VbaVal]) -> Result<VbaVal, GridError> {
    const NAMES: [&str; 12] = [
        "January",
        "February",
        "March",
        "April",
        "May",
        "June",
        "July",
        "August",
        "September",
        "October",
        "November",
        "December",
    ];
    let m = req_arg(args, 0, "MonthName")?.as_i64()?;
    if !(1..=12).contains(&m) {
        return Err(GridError::VbaError(format!("MonthName invalid index {m}")));
    }
    let abbr = args
        .get(1)
        .filter(|v| !matches!(v, VbaVal::Missing))
        .map_or(Ok(false), VbaVal::as_bool)?;
    let name = NAMES[(m - 1) as usize];
    Ok(VbaVal::Text(if abbr {
        name[..3].to_string()
    } else {
        name.to_string()
    }))
}

fn eval_vba_date_add(args: &[VbaVal]) -> Result<VbaVal, GridError> {
    let interval = req_arg(args, 0, "DateAdd")?
        .as_str()
        .trim()
        .to_ascii_lowercase();
    let num = req_arg(args, 1, "DateAdd")?.as_f64()?.trunc() as i64;
    let s = vba_val_to_serial(req_arg(args, 2, "DateAdd")?)?;
    let time_frac = s.abs().fract();
    let dt = vba_serial_to_day_ymdhms(s)?;
    let (y, m, d) = (dt.year, dt.month, dt.day);
    let apply_time = |day_ser: i64| -> f64 {
        if day_ser < 0 {
            day_ser as f64 - time_frac
        } else {
            day_ser as f64 + time_frac
        }
    };
    let out = match interval.as_str() {
        "yyyy" => {
            let ny = (y as i64 + num) as i32;
            let max_d = vba_days_in_month(ny, m);
            let nd = d.min(max_d) as i64;
            apply_time(vba_date_to_serial(ny as i64, m as i64, nd)?)
        }
        "q" | "m" => {
            let months_delta = if interval == "q" { num * 3 } else { num };
            let total_m = (y as i64 - 1900) * 12 + (m as i64 - 1) + months_delta;
            let ny = (1900 + total_m.div_euclid(12)) as i32;
            let nm = (total_m.rem_euclid(12) + 1) as u32;
            let nd = d.min(vba_days_in_month(ny, nm)) as i64;
            apply_time(vba_date_to_serial(ny as i64, nm as i64, nd)?)
        }
        "d" | "y" | "w" => linear_days_to_ole_serial(ole_serial_to_linear_days(s) + (num as f64)),
        "ww" => linear_days_to_ole_serial(ole_serial_to_linear_days(s) + ((num * 7) as f64)),
        "h" => linear_days_to_ole_serial(ole_serial_to_linear_days(s) + (num as f64) / 24.0),
        "n" => linear_days_to_ole_serial(ole_serial_to_linear_days(s) + (num as f64) / 1440.0),
        "s" => linear_days_to_ole_serial(ole_serial_to_linear_days(s) + (num as f64) / 86_400.0),
        _ => {
            return Err(GridError::VbaError(format!(
                "invalid DateAdd interval '{interval}'"
            )))
        }
    };
    Ok(VbaVal::Float(out))
}

fn week1_start_of_year(year: i32, fdow_sun0: i64, fwoy: i64) -> Result<i64, GridError> {
    let jan1 = vba_date_to_serial(year as i64, 1, 1)?;
    let jan1_sun0 = vba_weekday_sun0(jan1)?;
    let offset = (jan1_sun0 - fdow_sun0).rem_euclid(7);
    let w0 = jan1 - offset;
    let first_week_days = 7 - offset;
    let start = match fwoy {
        0 | 1 => w0,
        2 => {
            if first_week_days >= 4 {
                w0
            } else {
                w0 + 7
            }
        }
        3 => {
            if offset == 0 {
                w0
            } else {
                w0 + 7
            }
        }
        _ => {
            return Err(GridError::VbaError(format!(
                "invalid firstweekofyear {fwoy}"
            )))
        }
    };
    Ok(start)
}

fn eval_vba_date_diff(args: &[VbaVal]) -> Result<VbaVal, GridError> {
    let interval = req_arg(args, 0, "DateDiff")?
        .as_str()
        .trim()
        .to_ascii_lowercase();
    let s1 = vba_val_to_serial(req_arg(args, 1, "DateDiff")?)?;
    let s2 = vba_val_to_serial(req_arg(args, 2, "DateDiff")?)?;
    let fdow = opt_i64_arg(args, 3, 1)?;
    let _fwoy = opt_i64_arg(args, 4, 1)?;
    let dt1 = vba_serial_to_day_ymdhms(s1)?;
    let dt2 = vba_serial_to_day_ymdhms(s2)?;
    let (d1_int, y1, m1, hh1, mm1, ss1) = (
        dt1.day_int,
        dt1.year,
        dt1.month,
        dt1.hour,
        dt1.minute,
        dt1.second,
    );
    let (d2_int, y2, m2, hh2, mm2, ss2) = (
        dt2.day_int,
        dt2.year,
        dt2.month,
        dt2.hour,
        dt2.minute,
        dt2.second,
    );
    let res = match interval.as_str() {
        "yyyy" => (y2 - y1) as i64,
        "q" => {
            ((y2 as i64) * 4 + ((m2 as i64 - 1) / 3)) - ((y1 as i64) * 4 + ((m1 as i64 - 1) / 3))
        }
        "m" => ((y2 as i64) * 12 + (m2 as i64)) - ((y1 as i64) * 12 + (m1 as i64)),
        "d" | "y" => d2_int - d1_int,
        "w" => (d2_int - d1_int) / 7,
        "ww" => {
            let fdow_sun0 = fdow_to_sun0(fdow)?;
            let idx1 = ((d1_int + 6) - fdow_sun0).div_euclid(7);
            let idx2 = ((d2_int + 6) - fdow_sun0).div_euclid(7);
            idx2 - idx1
        }
        "h" => (d2_int * 24 + hh2 as i64) - (d1_int * 24 + hh1 as i64),
        "n" => {
            (d2_int * 1440 + hh2 as i64 * 60 + mm2 as i64)
                - (d1_int * 1440 + hh1 as i64 * 60 + mm1 as i64)
        }
        "s" => {
            (d2_int * 86_400 + hh2 as i64 * 3600 + mm2 as i64 * 60 + ss2 as i64)
                - (d1_int * 86_400 + hh1 as i64 * 3600 + mm1 as i64 * 60 + ss1 as i64)
        }
        _ => {
            return Err(GridError::VbaError(format!(
                "invalid DateDiff interval '{interval}'"
            )))
        }
    };
    Ok(VbaVal::Int(res))
}

fn eval_vba_date_part(args: &[VbaVal]) -> Result<VbaVal, GridError> {
    let interval = req_arg(args, 0, "DatePart")?
        .as_str()
        .trim()
        .to_ascii_lowercase();
    let s = vba_val_to_serial(req_arg(args, 1, "DatePart")?)?;
    let fdow = opt_i64_arg(args, 2, 1)?;
    let fwoy = opt_i64_arg(args, 3, 1)?;
    let fdow_sun0 = fdow_to_sun0(fdow)?;
    let dt = vba_serial_to_day_ymdhms(s)?;
    let (day_int, y, m, d, hh, mm, ss) = (
        dt.day_int, dt.year, dt.month, dt.day, dt.hour, dt.minute, dt.second,
    );
    let val = match interval.as_str() {
        "yyyy" => y as i64,
        "q" => ((m - 1) / 3 + 1) as i64,
        "m" => m as i64,
        "y" => day_int - vba_date_to_serial(y as i64, 1, 1)? + 1,
        "d" => d as i64,
        "w" => {
            let sun0 = vba_weekday_sun0(day_int)?;
            (sun0 - fdow_sun0).rem_euclid(7) + 1
        }
        "ww" => {
            let w1_cur = week1_start_of_year(y, fdow_sun0, fwoy)?;
            if y > 1 && day_int < w1_cur {
                let w1_prev = week1_start_of_year(y - 1, fdow_sun0, fwoy)?;
                (day_int - w1_prev) / 7 + 1
            } else if y < 9999 && fwoy == 2 {
                let w1_next = week1_start_of_year(y + 1, fdow_sun0, fwoy)?;
                if day_int >= w1_next {
                    (day_int - w1_next) / 7 + 1
                } else {
                    (day_int - w1_cur) / 7 + 1
                }
            } else {
                (day_int - w1_cur) / 7 + 1
            }
        }
        "h" => hh as i64,
        "n" => mm as i64,
        "s" => ss as i64,
        _ => {
            return Err(GridError::VbaError(format!(
                "invalid DatePart interval '{interval}'"
            )))
        }
    };
    Ok(VbaVal::Int(val))
}

fn eval_filter(args: &[VbaVal]) -> Result<VbaVal, GridError> {
    let arr = match req_arg(args, 0, "Filter")? {
        VbaVal::Array(a) => a,
        _ => return Err(GridError::VbaError("Filter expects a 1D array".into())),
    };
    let match_str = req_arg(args, 1, "Filter")?.as_str();
    let include = args
        .get(2)
        .filter(|v| !matches!(v, VbaVal::Missing))
        .map_or(Ok(true), VbaVal::as_bool)?;
    let compare = args
        .get(3)
        .filter(|v| !matches!(v, VbaVal::Missing))
        .map_or(Ok(0), VbaVal::as_i64)?;
    let text_cmp = compare != 0;
    let needle_low = if text_cmp {
        match_str.to_lowercase()
    } else {
        String::new()
    };
    let mut kept = Vec::new();
    for item in &arr.data {
        let s = item.as_str();
        let found = if text_cmp {
            s.to_lowercase().contains(&needle_low)
        } else {
            s.contains(&match_str)
        };
        if found == include {
            kept.push(VbaVal::Text(s));
        }
    }
    Ok(VbaVal::Array(VbaArray::from_1d(0, kept)?))
}

fn eval_vba_format(args: &[VbaVal]) -> Result<VbaVal, GridError> {
    let val = req_arg(args, 0, "Format")?;
    let Some(fmt_val) = args.get(1).filter(|v| !matches!(v, VbaVal::Missing)) else {
        return Ok(VbaVal::Text(val.as_str()));
    };
    let fmt = fmt_val.as_str();
    if fmt.is_empty() {
        return Ok(VbaVal::Text(val.as_str()));
    }
    let trimmed = fmt.trim();
    if trimmed == ">" {
        return Ok(VbaVal::Text(val.as_str().to_uppercase()));
    }
    if trimmed == "<" {
        return Ok(VbaVal::Text(val.as_str().to_lowercase()));
    }
    let fmt_low = trimmed.to_ascii_lowercase();
    match fmt_low.as_str() {
        "general number" => {
            let n = val.as_f64()?;
            return Ok(VbaVal::Text(VbaVal::Float(n).as_str()));
        }
        "fixed" => {
            let n = val.as_f64()?;
            return Ok(VbaVal::Text(format_num_with_ecma(n, "0.00")?));
        }
        "standard" => {
            let n = val.as_f64()?;
            return Ok(VbaVal::Text(format_num_with_ecma(n, "#,##0.00")?));
        }
        "currency" => {
            let n = val.as_f64()?;
            return Ok(VbaVal::Text(format_num_with_ecma(
                n,
                "$#,##0.00;($#,##0.00)",
            )?));
        }
        "percent" => {
            let n = val.as_f64()?;
            return Ok(VbaVal::Text(format_num_with_ecma(n, "0.00%")?));
        }
        "scientific" => {
            let n = val.as_f64()?;
            return Ok(VbaVal::Text(format_num_with_ecma(n, "0.00E+00")?));
        }
        "yes/no" => {
            return Ok(VbaVal::Text(
                if val.as_f64()? != 0.0 { "Yes" } else { "No" }.to_string(),
            ))
        }
        "true/false" => {
            return Ok(VbaVal::Text(
                if val.as_f64()? != 0.0 {
                    "True"
                } else {
                    "False"
                }
                .to_string(),
            ))
        }
        "on/off" => {
            return Ok(VbaVal::Text(
                if val.as_f64()? != 0.0 { "On" } else { "Off" }.to_string(),
            ))
        }
        "long date" => return format_vba_datetime(vba_val_to_serial(val)?, "dddd, mmmm d, yyyy"),
        "medium date" => return format_vba_datetime(vba_val_to_serial(val)?, "dd-mmm-yy"),
        "short date" => return format_vba_datetime(vba_val_to_serial(val)?, "m/d/yyyy"),
        "long time" => return format_vba_datetime(vba_val_to_serial(val)?, "h:nn:ss AM/PM"),
        "medium time" => return format_vba_datetime(vba_val_to_serial(val)?, "hh:nn AM/PM"),
        "short time" => return format_vba_datetime(vba_val_to_serial(val)?, "hh:nn"),
        "general date" => {
            let s = vba_val_to_serial(val)?;
            let frac = s.abs().fract();
            if frac < 1e-6 {
                return format_vba_datetime(s, "m/d/yyyy");
            } else if s.trunc() == 0.0 {
                return format_vba_datetime(s, "h:nn:ss AM/PM");
            }
            return format_vba_datetime(s, "m/d/yyyy h:nn:ss AM/PM");
        }
        _ => {}
    }

    if matches!(val, VbaVal::Text(s) if parse_vba_date_literal(s).is_none())
        && !val.is_numeric_value()
    {
        return Ok(VbaVal::Text(format_vba_string_pattern(&val.as_str(), &fmt)));
    }

    if is_vba_datetime_pattern(trimmed) {
        let s = vba_val_to_serial(val)?;
        return format_vba_datetime(s, &fmt);
    }

    let n = val.as_f64()?;
    Ok(VbaVal::Text(format_num_with_ecma(n, &fmt)?))
}

fn format_num_with_ecma(n: f64, pattern: &str) -> Result<String, GridError> {
    let disp = crate::format::format_cell_value(&CellValue::Number(n), pattern, 0, false)
        .map_err(|e| GridError::VbaError(format!("Format error: {e}")))?;
    Ok(disp.text)
}

fn is_vba_datetime_pattern(pattern: &str) -> bool {
    let chars: Vec<char> = pattern.chars().collect();
    let mut i = 0usize;
    let mut in_quote = false;
    let mut has_num_or_str = false;
    let mut has_dt = false;
    while i < chars.len() {
        let c = chars[i];
        if c == '"' {
            in_quote = !in_quote;
            i += 1;
            continue;
        }
        if !in_quote {
            if c == '\\' {
                i += 2;
                continue;
            }
            if matches!(c, '#' | '0' | '%' | '@' | '&') {
                has_num_or_str = true;
            } else if matches!(
                c.to_ascii_lowercase(),
                'y' | 'm' | 'd' | 'h' | 'n' | 's' | 'q' | 'w' | 'a'
            ) {
                has_dt = true;
            }
        }
        i += 1;
    }
    has_dt && !has_num_or_str
}

fn format_vba_datetime(serial: f64, pattern: &str) -> Result<VbaVal, GridError> {
    const MONTHS_FULL: [&str; 12] = [
        "January",
        "February",
        "March",
        "April",
        "May",
        "June",
        "July",
        "August",
        "September",
        "October",
        "November",
        "December",
    ];
    const DAYS_FULL: [&str; 7] = [
        "Sunday",
        "Monday",
        "Tuesday",
        "Wednesday",
        "Thursday",
        "Friday",
        "Saturday",
    ];
    let dt = vba_serial_to_day_ymdhms(serial)?;
    let (day_int, y, m, d, hh, mm, ss) = (
        dt.day_int, dt.year, dt.month, dt.day, dt.hour, dt.minute, dt.second,
    );
    let sun0 = vba_weekday_sun0(day_int)? as usize;

    #[derive(Clone, PartialEq, Eq)]
    enum DtTok {
        Lit(String),
        Run(char, usize),
        AmPm(bool, bool), // (long_ampm, uppercase)
    }

    let mut toks = Vec::new();
    let chars: Vec<char> = pattern.chars().collect();
    let mut i = 0usize;
    let mut has_ampm = false;
    while i < chars.len() {
        let c = chars[i];
        if c == '"' {
            i += 1;
            let mut s = String::new();
            while i < chars.len() && chars[i] != '"' {
                s.push(chars[i]);
                i += 1;
            }
            if i < chars.len() {
                i += 1;
            }
            toks.push(DtTok::Lit(s));
            continue;
        }
        if c == '\\' && i + 1 < chars.len() {
            toks.push(DtTok::Lit(chars[i + 1].to_string()));
            i += 2;
            continue;
        }
        let rest_low: String = chars[i..]
            .iter()
            .take(5)
            .collect::<String>()
            .to_ascii_lowercase();
        if rest_low.starts_with("am/pm") {
            let up = chars[i].is_ascii_uppercase();
            toks.push(DtTok::AmPm(true, up));
            has_ampm = true;
            i += 5;
            continue;
        }
        if rest_low.starts_with("a/p") {
            let up = chars[i].is_ascii_uppercase();
            toks.push(DtTok::AmPm(false, up));
            has_ampm = true;
            i += 3;
            continue;
        }
        let lc = c.to_ascii_lowercase();
        if matches!(lc, 'y' | 'm' | 'd' | 'h' | 'n' | 's' | 'q' | 'w') {
            let mut cnt = 1usize;
            while i + cnt < chars.len() && chars[i + cnt].to_ascii_lowercase() == lc {
                cnt += 1;
            }
            toks.push(DtTok::Run(lc, cnt));
            i += cnt;
            continue;
        }
        toks.push(DtTok::Lit(c.to_string()));
        i += 1;
    }

    let mut out = String::new();
    let mut last_was_hour = false;
    for idx in 0..toks.len() {
        match &toks[idx] {
            DtTok::Lit(s) => out.push_str(s),
            DtTok::AmPm(long_fmt, up) => {
                let is_pm = hh >= 12;
                let s = match (long_fmt, is_pm, up) {
                    (true, false, true) => "AM",
                    (true, true, true) => "PM",
                    (true, false, false) => "am",
                    (true, true, false) => "pm",
                    (false, false, true) => "A",
                    (false, true, true) => "P",
                    (false, false, false) => "a",
                    (false, true, false) => "p",
                };
                out.push_str(s);
                last_was_hour = false;
            }
            DtTok::Run(ch, cnt) => {
                let next_is_sec = toks[idx + 1..]
                    .iter()
                    .find(
                        |t| !matches!(t, DtTok::Lit(s) if s.chars().all(|c| !c.is_alphanumeric())),
                    )
                    .is_some_and(|t| matches!(t, DtTok::Run('s', _)));
                match ch {
                    'y' => match *cnt {
                        1 => {
                            let doy = day_int - vba_date_to_serial(y as i64, 1, 1)? + 1;
                            out.push_str(&doy.to_string());
                        }
                        2 => out.push_str(&format!("{:02}", y.rem_euclid(100))),
                        _ => out.push_str(&format!("{y:04}")),
                    },
                    'm' => {
                        if (*cnt <= 2) && (last_was_hour || next_is_sec) {
                            if *cnt >= 2 {
                                out.push_str(&format!("{mm:02}"));
                            } else {
                                out.push_str(&mm.to_string());
                            }
                        } else {
                            let mn = MONTHS_FULL[(m - 1) as usize];
                            match *cnt {
                                1 => out.push_str(&m.to_string()),
                                2 => out.push_str(&format!("{m:02}")),
                                3 => out.push_str(&mn[..3]),
                                _ => out.push_str(mn),
                            }
                        }
                        last_was_hour = false;
                    }
                    'd' => {
                        let dn = DAYS_FULL[sun0];
                        match *cnt {
                            1 => out.push_str(&d.to_string()),
                            2 => out.push_str(&format!("{d:02}")),
                            3 => out.push_str(&dn[..3]),
                            _ => out.push_str(dn),
                        }
                        last_was_hour = false;
                    }
                    'h' => {
                        let h_disp = if has_ampm {
                            match hh % 12 {
                                0 => 12,
                                v => v,
                            }
                        } else {
                            hh
                        };
                        if *cnt >= 2 {
                            out.push_str(&format!("{h_disp:02}"));
                        } else {
                            out.push_str(&h_disp.to_string());
                        }
                        last_was_hour = true;
                    }
                    'n' => {
                        if *cnt >= 2 {
                            out.push_str(&format!("{mm:02}"));
                        } else {
                            out.push_str(&mm.to_string());
                        }
                        last_was_hour = false;
                    }
                    's' => {
                        if *cnt >= 2 {
                            out.push_str(&format!("{ss:02}"));
                        } else {
                            out.push_str(&ss.to_string());
                        }
                        last_was_hour = false;
                    }
                    'q' => {
                        out.push_str(&((m - 1) / 3 + 1).to_string());
                        last_was_hour = false;
                    }
                    'w' => {
                        if *cnt == 1 {
                            out.push_str(&(sun0 + 1).to_string());
                        } else {
                            let w1 = week1_start_of_year(y, 0, 1)?;
                            out.push_str(&((day_int - w1) / 7 + 1).to_string());
                        }
                        last_was_hour = false;
                    }
                    _ => {}
                }
            }
        }
    }
    Ok(VbaVal::Text(out))
}

fn format_vba_string_pattern(text: &str, pattern: &str) -> String {
    let up = pattern.contains('>');
    let down = pattern.contains('<');
    let mut s = if up && !down {
        text.to_uppercase()
    } else if down && !up {
        text.to_lowercase()
    } else {
        text.to_string()
    };
    if !pattern.contains('@') && !pattern.contains('&') {
        return s;
    }
    let mut chars = s.drain(..).collect::<Vec<char>>().into_iter();
    let mut out = String::new();
    for pc in pattern.chars() {
        match pc {
            '>' | '<' | '!' => {}
            '@' => out.push(chars.next().unwrap_or(' ')),
            '&' => {
                if let Some(c) = chars.next() {
                    out.push(c);
                }
            }
            other => out.push(other),
        }
    }
    for rem in chars {
        out.push(rem);
    }
    out
}

#[inline]
fn vba_chars_match(a: char, b: char, text_cmp: bool) -> bool {
    if text_cmp {
        a.to_lowercase().eq(b.to_lowercase())
    } else {
        a == b
    }
}

fn eval_instr(args: &[VbaVal]) -> Result<VbaVal, GridError> {
    let (start_1, haystack, needle, text_cmp) = if args.len() >= 3 && args[0].is_numeric_value() {
        let st = args[0].as_i64()?;
        let s1 = args[1].as_str();
        let s2 = args[2].as_str();
        let cmp = args.get(3).map_or(Ok(0), VbaVal::as_i64)? == 1;
        (st, s1, s2, cmp)
    } else if args.len() >= 2 {
        let cmp = args.get(2).map_or(Ok(0), VbaVal::as_i64)? == 1;
        (1, args[0].as_str(), args[1].as_str(), cmp)
    } else {
        return Err(GridError::VbaError(
            "InStr requires at least 2 arguments".into(),
        ));
    };
    if start_1 < 1 {
        return Err(GridError::VbaError("InStr start must be >= 1".into()));
    }
    if needle.is_empty() {
        return Ok(VbaVal::Int(if haystack.is_empty() { 0 } else { start_1 }));
    }
    let h_chars: Vec<char> = haystack.chars().collect();
    let n_chars: Vec<char> = needle.chars().collect();
    let start = (start_1 - 1) as usize;
    if start >= h_chars.len() || h_chars.len() - start < n_chars.len() {
        return Ok(VbaVal::Int(0));
    }
    let pos = h_chars[start..].windows(n_chars.len()).position(|win| {
        win.iter()
            .zip(n_chars.iter())
            .all(|(&a, &b)| vba_chars_match(a, b, text_cmp))
    });
    Ok(VbaVal::Int(pos.map_or(0, |off| (start + off + 1) as i64)))
}

fn eval_instr_rev(args: &[VbaVal]) -> Result<VbaVal, GridError> {
    let s1 = req_arg(args, 0, "InStrRev")?.as_str();
    let s2 = req_arg(args, 1, "InStrRev")?.as_str();
    let start_1 = args
        .get(2)
        .filter(|v| !matches!(v, VbaVal::Missing))
        .map_or(Ok(-1), VbaVal::as_i64)?;
    let text_cmp = args
        .get(3)
        .filter(|v| !matches!(v, VbaVal::Missing))
        .map_or(Ok(0), VbaVal::as_i64)?
        == 1;
    let chars: Vec<char> = s1.chars().collect();
    if chars.is_empty() {
        return Ok(VbaVal::Int(0));
    }
    let limit = if start_1 < 0 {
        chars.len()
    } else {
        (start_1 as usize).min(chars.len())
    };
    if s2.is_empty() {
        return Ok(VbaVal::Int(limit as i64));
    }
    let n_chars: Vec<char> = s2.chars().collect();
    if limit < n_chars.len() {
        return Ok(VbaVal::Int(0));
    }
    let pos = chars[..limit].windows(n_chars.len()).rposition(|win| {
        win.iter()
            .zip(n_chars.iter())
            .all(|(&a, &b)| vba_chars_match(a, b, text_cmp))
    });
    Ok(VbaVal::Int(pos.map_or(0, |idx| (idx + 1) as i64)))
}

fn eval_replace(args: &[VbaVal]) -> Result<VbaVal, GridError> {
    let expr = req_arg(args, 0, "Replace")?.as_str();
    let find = req_arg(args, 1, "Replace")?.as_str();
    let repl = req_arg(args, 2, "Replace")?.as_str();
    let start_1 = args
        .get(3)
        .filter(|v| !matches!(v, VbaVal::Missing))
        .map_or(Ok(1), VbaVal::as_i64)?;
    if start_1 < 1 {
        return Err(GridError::VbaError("Replace start must be >= 1".into()));
    }
    let count = args
        .get(4)
        .filter(|v| !matches!(v, VbaVal::Missing))
        .map_or(Ok(-1), VbaVal::as_i64)?;
    let chars: Vec<char> = expr.chars().collect();
    let start = (start_1 - 1) as usize;
    if start >= chars.len() {
        return Ok(VbaVal::Text(String::new()));
    }
    let tail: String = chars[start..].iter().collect();
    if find.is_empty() {
        return Ok(VbaVal::Text(tail));
    }
    let replaced = if count < 0 {
        tail.replace(&find, &repl)
    } else {
        tail.replacen(&find, &repl, count as usize)
    };
    Ok(VbaVal::Text(replaced))
}

fn eval_split(args: &[VbaVal]) -> Result<VbaVal, GridError> {
    let expr = req_arg(args, 0, "Split")?.as_str();
    let delim = args
        .get(1)
        .filter(|v| !matches!(v, VbaVal::Missing))
        .map_or_else(|| " ".to_string(), VbaVal::as_str);
    let limit = args
        .get(2)
        .filter(|v| !matches!(v, VbaVal::Missing))
        .map_or(Ok(-1), VbaVal::as_i64)?;
    if expr.is_empty() {
        return Ok(VbaVal::Array(VbaArray::from_1d(0, Vec::new())?));
    }
    let parts: Vec<VbaVal> = if delim.is_empty() {
        vec![VbaVal::Text(expr)]
    } else if limit < 0 {
        expr.split(&delim)
            .map(|p| VbaVal::Text(p.to_string()))
            .collect()
    } else if limit == 0 {
        Vec::new()
    } else {
        expr.splitn(limit as usize, &delim)
            .map(|p| VbaVal::Text(p.to_string()))
            .collect()
    };
    Ok(VbaVal::Array(VbaArray::from_1d(0, parts)?))
}

fn eval_join(args: &[VbaVal]) -> Result<VbaVal, GridError> {
    let arr = match req_arg(args, 0, "Join")? {
        VbaVal::Array(a) => a,
        _ => return Err(GridError::VbaError("Join expects a 1D array".into())),
    };
    let delim = args
        .get(1)
        .filter(|v| !matches!(v, VbaVal::Missing))
        .map_or_else(|| " ".to_string(), VbaVal::as_str);
    let strs: Vec<String> = arr.data.iter().map(VbaVal::as_str).collect();
    Ok(VbaVal::Text(strs.join(&delim)))
}

pub(super) fn materialize_vba_val(
    val: VbaVal,
    host: &mut Option<&mut dyn VbaWorkbookHost>,
) -> Result<VbaVal, GridError> {
    let VbaVal::RangeRef {
        sheet,
        r0,
        c0,
        r1,
        c1,
    } = val
    else {
        return Ok(val);
    };
    let Some(h) = host.as_deref() else {
        return Err(GridError::VbaError(
            "Range access requires workbook macro host".into(),
        ));
    };
    if r0 == r1 && c0 == c1 {
        return Ok(VbaVal::from_cell_value(h.get_cell_value(&sheet, r0, c0)));
    }
    let rows_cnt = (r1 - r0 + 1) as usize;
    let cols_cnt = (c1 - c0 + 1) as usize;
    if rows_cnt.saturating_mul(cols_cnt) > MAX_VBA_ARRAY_ELEMS {
        return Err(GridError::VbaError(
            "VBA Range read exceeds size limit".into(),
        ));
    }
    let mut rows = Vec::with_capacity(rows_cnt);
    for r in r0..=r1 {
        let mut row = Vec::with_capacity(cols_cnt);
        for c in c0..=c1 {
            row.push(h.get_cell_value(&sheet, r, c));
        }
        rows.push(row);
    }
    Ok(VbaVal::Array(VbaArray::from_2d_excel(rows)?))
}

fn col_idx_to_letters(col: u16) -> String {
    let mut n = u32::from(col) + 1;
    let mut chars = Vec::new();
    while n > 0 {
        let rem = (n - 1) % 26;
        chars.push((b'A' + rem as u8) as char);
        n = (n - 1) / 26;
    }
    chars.into_iter().rev().collect()
}

fn col_name_to_idx(name: &str) -> Result<u16, GridError> {
    let s = name.trim();
    if s.is_empty() || !s.bytes().all(|b| b.is_ascii_alphabetic()) {
        return Err(GridError::VbaError(format!("invalid column name '{name}'")));
    }
    let mut acc: u32 = 0;
    for b in s.bytes() {
        acc = acc * 26 + (b.to_ascii_uppercase() - b'A' + 1) as u32;
        if acc > crate::MAX_COLS as u32 {
            return Err(GridError::VbaError(format!(
                "column '{name}' out of bounds"
            )));
        }
    }
    Ok((acc - 1) as u16)
}

fn resolve_range_call(
    sheet_opt: Option<&str>,
    args: &[VbaVal],
    host: &dyn VbaWorkbookHost,
) -> Result<VbaVal, GridError> {
    let resolve_one = |v: &VbaVal| -> Result<(String, u32, u16, u32, u16), GridError> {
        match v {
            VbaVal::RangeRef {
                sheet,
                r0,
                c0,
                r1,
                c1,
            } => {
                if let Some(sh) = sheet_opt {
                    if !sh.eq_ignore_ascii_case(sheet) {
                        return Err(GridError::VbaError(format!(
                            "Range sheet mismatch: expected '{sh}', got '{sheet}'"
                        )));
                    }
                }
                Ok((sheet.clone(), *r0, *c0, *r1, *c1))
            }
            other => host.resolve_range(sheet_opt, &other.as_str()),
        }
    };
    match args.len() {
        1 => {
            let (sheet, r0, c0, r1, c1) = resolve_one(&args[0])?;
            Ok(VbaVal::RangeRef {
                sheet,
                r0,
                c0,
                r1,
                c1,
            })
        }
        2 => {
            let (s1, r0a, c0a, r1a, c1a) = resolve_one(&args[0])?;
            let (s2, r0b, c0b, r1b, c1b) = resolve_one(&args[1])?;
            if !s1.eq_ignore_ascii_case(&s2) {
                return Err(GridError::VbaError(
                    "Range(cell1, cell2) endpoints must belong to the same sheet".into(),
                ));
            }
            Ok(VbaVal::RangeRef {
                sheet: s1,
                r0: r0a.min(r0b),
                c0: c0a.min(c0b),
                r1: r1a.max(r1b),
                c1: c1a.max(c1b),
            })
        }
        _ => Err(GridError::VbaError("Range expects 1 or 2 arguments".into())),
    }
}

fn resolve_cells_call(
    sheet_opt: Option<&str>,
    args: &[VbaVal],
    host: &dyn VbaWorkbookHost,
) -> Result<VbaVal, GridError> {
    if args.len() != 2 {
        return Err(GridError::VbaError(
            "Cells expects 2 arguments (row, column)".into(),
        ));
    }
    let row_1 = args[0].as_i64()?;
    if row_1 < 1 || row_1 > crate::MAX_ROWS as i64 {
        return Err(GridError::VbaError(format!(
            "Cells row {row_1} out of bounds"
        )));
    }
    let c0 = match &args[1] {
        VbaVal::Text(s) if s.trim().bytes().all(|b| b.is_ascii_alphabetic()) => col_name_to_idx(s)?,
        other => {
            let col_1 = other.as_i64()?;
            if col_1 < 1 || col_1 > crate::MAX_COLS as i64 {
                return Err(GridError::VbaError(format!(
                    "Cells col {col_1} out of bounds"
                )));
            }
            (col_1 - 1) as u16
        }
    };
    let r0 = (row_1 - 1) as u32;
    let sheet = sheet_opt.map_or_else(|| host.active_sheet(), str::to_string);
    if !host.sheet_exists(&sheet) {
        return Err(GridError::VbaError(format!(
            "Worksheet '{sheet}' not found"
        )));
    }
    Ok(VbaVal::RangeRef {
        sheet,
        r0,
        c0,
        r1: r0,
        c1: c0,
    })
}

fn eval_host_global_call(
    low: &str,
    eval_args: &[VbaVal],
    host: &mut Option<&mut dyn VbaWorkbookHost>,
) -> Result<Option<VbaVal>, GridError> {
    match low {
        "msgbox" => {
            let msg = eval_args.first().map_or_else(String::new, VbaVal::as_str);
            if let Some(h) = host.as_deref_mut() {
                h.emit_log(msg);
            }
            Ok(Some(VbaVal::Int(1)))
        }
        "inputbox" => {
            let prompt = eval_args.first().map_or_else(String::new, VbaVal::as_str);
            let title = eval_args
                .get(1)
                .filter(|v| !matches!(v, VbaVal::Missing))
                .map_or_else(String::new, VbaVal::as_str);
            let default_val = eval_args
                .get(2)
                .filter(|v| !matches!(v, VbaVal::Missing))
                .map_or_else(String::new, VbaVal::as_str);
            let ans = if let Some(h) = host.as_deref_mut() {
                h.on_input_box(&prompt, &title, &default_val)?
                    .unwrap_or_default()
            } else {
                default_val
            };
            Ok(Some(VbaVal::Text(ans)))
        }
        "doevents" => {
            if let Some(h) = host.as_deref_mut() {
                h.on_do_events()?;
            }
            Ok(Some(VbaVal::Int(0)))
        }
        "activesheet" => {
            let Some(h) = host.as_deref() else {
                return Err(GridError::VbaError(
                    "ActiveSheet requires workbook macro host".into(),
                ));
            };
            Ok(Some(VbaVal::SheetRef(h.active_sheet())))
        }
        "worksheets" | "sheets" => {
            let Some(h) = host.as_deref() else {
                return Err(GridError::VbaError(
                    "Worksheets requires workbook macro host".into(),
                ));
            };
            if eval_args.is_empty() {
                return Ok(Some(VbaVal::WorksheetsRef));
            }
            if eval_args.len() != 1 {
                return Err(GridError::VbaError(
                    "Worksheets expects 1 sheet name or index argument".into(),
                ));
            }
            let sname = match &eval_args[0] {
                VbaVal::Int(i) => {
                    let names = h.sheet_names();
                    let idx = (*i - 1) as usize;
                    if *i < 1 || idx >= names.len() {
                        return Err(GridError::VbaError(format!(
                            "Subscript out of range: sheet index {i}"
                        )));
                    }
                    names[idx].clone()
                }
                VbaVal::Float(f) if f.fract() == 0.0 => {
                    let i = *f as i64;
                    let names = h.sheet_names();
                    let idx = (i - 1) as usize;
                    if i < 1 || idx >= names.len() {
                        return Err(GridError::VbaError(format!(
                            "Subscript out of range: sheet index {i}"
                        )));
                    }
                    names[idx].clone()
                }
                other => other.as_str(),
            };
            if !h.sheet_exists(&sname) {
                return Err(GridError::VbaError(format!(
                    "Subscript out of range: sheet '{sname}' not found"
                )));
            }
            Ok(Some(VbaVal::SheetRef(sname)))
        }
        "range" => {
            let Some(h) = host.as_deref() else {
                return Err(GridError::VbaError(
                    "Range requires workbook macro host".into(),
                ));
            };
            Ok(Some(resolve_range_call(None, eval_args, h)?))
        }
        "cells" => {
            let Some(h) = host.as_deref() else {
                return Err(GridError::VbaError(
                    "Cells requires workbook macro host".into(),
                ));
            };
            Ok(Some(resolve_cells_call(None, eval_args, h)?))
        }
        "intersect" => {
            if eval_args.len() < 2 {
                return Err(GridError::VbaError(
                    "Intersect expects at least 2 Range arguments".into(),
                ));
            }
            let mut acc: Option<(String, u32, u16, u32, u16)> = None;
            for av in eval_args {
                let VbaVal::RangeRef {
                    sheet,
                    r0,
                    c0,
                    r1,
                    c1,
                } = av
                else {
                    return Ok(Some(VbaVal::Empty));
                };
                acc = Some(match acc {
                    None => (sheet.clone(), *r0, *c0, *r1, *c1),
                    Some((asheet, ar0, ac0, ar1, ac1)) => {
                        if !asheet.eq_ignore_ascii_case(sheet) {
                            return Ok(Some(VbaVal::Empty));
                        }
                        let nr0 = ar0.max(*r0);
                        let nc0 = ac0.max(*c0);
                        let nr1 = ar1.min(*r1);
                        let nc1 = ac1.min(*c1);
                        if nr0 > nr1 || nc0 > nc1 {
                            return Ok(Some(VbaVal::Empty));
                        }
                        (asheet, nr0, nc0, nr1, nc1)
                    }
                });
            }
            Ok(Some(match acc {
                Some((sheet, r0, c0, r1, c1)) => VbaVal::RangeRef {
                    sheet,
                    r0,
                    c0,
                    r1,
                    c1,
                },
                None => VbaVal::Empty,
            }))
        }
        _ => Ok(None),
    }
}

fn eval_sheet_member_val(
    sheet: &str,
    member_low: &str,
    arg_vals: &[VbaVal],
    host: &mut Option<&mut dyn VbaWorkbookHost>,
) -> Result<VbaVal, GridError> {
    let Some(h) = host.as_deref() else {
        return Err(GridError::VbaError(
            "Worksheet member requires workbook macro host".into(),
        ));
    };
    match member_low {
        "name" => Ok(VbaVal::Text(sheet.to_string())),
        "range" => resolve_range_call(Some(sheet), arg_vals, h),
        "cells" => resolve_cells_call(Some(sheet), arg_vals, h),
        _ => Err(GridError::VbaError(format!(
            "unsupported Worksheet member '.{member_low}' in VBA sandbox"
        ))),
    }
}

struct VbaRangeTarget<'a> {
    sheet: &'a str,
    r0: u32,
    c0: u16,
    r1: u32,
    c1: u16,
}

fn eval_range_member_val(
    VbaRangeTarget {
        sheet,
        r0,
        c0,
        r1,
        c1,
    }: VbaRangeTarget<'_>,
    member_low: &str,
    arg_vals: &[VbaVal],
    host: &mut Option<&mut dyn VbaWorkbookHost>,
) -> Result<VbaVal, GridError> {
    match member_low {
        "value" | "value2" | "text" => materialize_vba_val(
            VbaVal::RangeRef {
                sheet: sheet.to_string(),
                r0,
                c0,
                r1,
                c1,
            },
            host,
        ),
        "formula" => {
            let Some(h) = host.as_deref() else {
                return Err(GridError::VbaError(
                    "Range.Formula requires workbook macro host".into(),
                ));
            };
            if r0 == r1 && c0 == c1 {
                let f = h.get_cell_formula(sheet, r0, c0).unwrap_or_default();
                Ok(VbaVal::Text(f))
            } else {
                let r_cnt = (r1 - r0 + 1) as usize;
                let c_cnt = (c1 - c0 + 1) as usize;
                if r_cnt.saturating_mul(c_cnt) > MAX_VBA_ARRAY_ELEMS {
                    return Err(GridError::VbaError(
                        "Range.Formula array exceeds size limit".into(),
                    ));
                }
                let mut rows = Vec::with_capacity(r_cnt);
                for r in r0..=r1 {
                    let mut row = Vec::with_capacity(c_cnt);
                    for c in c0..=c1 {
                        row.push(CellValue::Text(
                            h.get_cell_formula(sheet, r, c).unwrap_or_default(),
                        ));
                    }
                    rows.push(row);
                }
                Ok(VbaVal::Array(VbaArray::from_2d_excel(rows)?))
            }
        }
        "address" => {
            if r0 == r1 && c0 == c1 {
                Ok(VbaVal::Text(format!(
                    "${}${}",
                    col_idx_to_letters(c0),
                    r0 + 1
                )))
            } else {
                Ok(VbaVal::Text(format!(
                    "${}${}:${}${}",
                    col_idx_to_letters(c0),
                    r0 + 1,
                    col_idx_to_letters(c1),
                    r1 + 1
                )))
            }
        }
        "row" => Ok(VbaVal::Int((r0 + 1) as i64)),
        "column" => Ok(VbaVal::Int((c0 + 1) as i64)),
        "count" => Ok(VbaVal::Int(((r1 - r0 + 1) as i64) * ((c1 - c0 + 1) as i64))),
        "rows" => Ok(VbaVal::Array(VbaArray::from_1d(
            1,
            vec![VbaVal::Int((r1 - r0 + 1) as i64)],
        )?)),
        "columns" => Ok(VbaVal::Array(VbaArray::from_1d(
            1,
            vec![VbaVal::Int((c1 - c0 + 1) as i64)],
        )?)),
        "cells" => {
            if arg_vals.is_empty() {
                return Ok(VbaVal::RangeRef {
                    sheet: sheet.to_string(),
                    r0,
                    c0,
                    r1,
                    c1,
                });
            }
            if arg_vals.len() == 2 {
                let dr = materialize_vba_val(arg_vals[0].clone(), host)?.as_i64()? - 1;
                let dc = materialize_vba_val(arg_vals[1].clone(), host)?.as_i64()? - 1;
                let nr = (r0 as i64) + dr;
                let nc = (c0 as i64) + dc;
                if nr < 0 || nr >= crate::MAX_ROWS as i64 || nc < 0 || nc >= crate::MAX_COLS as i64
                {
                    return Err(GridError::VbaError(
                        "Range.Cells index out of bounds".into(),
                    ));
                }
                return Ok(VbaVal::RangeRef {
                    sheet: sheet.to_string(),
                    r0: nr as u32,
                    c0: nc as u16,
                    r1: nr as u32,
                    c1: nc as u16,
                });
            }
            if arg_vals.len() == 1 {
                let idx = materialize_vba_val(arg_vals[0].clone(), host)?.as_i64()? - 1;
                let width = (c1 - c0 + 1) as i64;
                if idx < 0 {
                    return Err(GridError::VbaError("Range.Cells index must be >= 1".into()));
                }
                let nr = (r0 as i64) + (idx / width);
                let nc = (c0 as i64) + (idx % width);
                if nr > r1 as i64 {
                    return Err(GridError::VbaError(
                        "Range.Cells index out of bounds".into(),
                    ));
                }
                return Ok(VbaVal::RangeRef {
                    sheet: sheet.to_string(),
                    r0: nr as u32,
                    c0: nc as u16,
                    r1: nr as u32,
                    c1: nc as u16,
                });
            }
            Err(GridError::VbaError(
                "Range.Cells expects 1 or 2 indices".into(),
            ))
        }
        "offset" => {
            let dr = arg_vals.first().map_or(Ok(0), |v| {
                materialize_vba_val(v.clone(), host).and_then(|m| m.as_i64())
            })?;
            let dc = arg_vals.get(1).map_or(Ok(0), |v| {
                materialize_vba_val(v.clone(), host).and_then(|m| m.as_i64())
            })?;
            let nr0 = (r0 as i64) + dr;
            let nr1 = (r1 as i64) + dr;
            let nc0 = (c0 as i64) + dc;
            let nc1 = (c1 as i64) + dc;
            if nr0 < 0 || nr1 >= crate::MAX_ROWS as i64 || nc0 < 0 || nc1 >= crate::MAX_COLS as i64
            {
                return Err(GridError::VbaError(
                    "Range.Offset out of worksheet bounds".into(),
                ));
            }
            Ok(VbaVal::RangeRef {
                sheet: sheet.to_string(),
                r0: nr0 as u32,
                c0: nc0 as u16,
                r1: nr1 as u32,
                c1: nc1 as u16,
            })
        }
        _ => Err(GridError::VbaError(format!(
            "unsupported Range member '.{member_low}' in VBA sandbox"
        ))),
    }
}

fn vba_val_to_cell_input(val: &VbaVal) -> Result<String, GridError> {
    match val {
        VbaVal::Empty | VbaVal::Null | VbaVal::Missing => Ok(String::new()),
        VbaVal::Bool(true) => Ok("TRUE".to_string()),
        VbaVal::Bool(false) => Ok("FALSE".to_string()),
        VbaVal::Int(i) => Ok(i.to_string()),
        VbaVal::Float(f) => {
            if f.is_finite() {
                Ok(if *f == 0.0 {
                    "0".to_string()
                } else {
                    f.to_string()
                })
            } else {
                Err(GridError::VbaError(
                    "cannot write non-finite float to cell".into(),
                ))
            }
        }
        VbaVal::Text(s) => Ok(s.clone()),
        VbaVal::Error(e) => Ok(e.as_str().to_string()),
        VbaVal::Array(_)
        | VbaVal::RangeRef { .. }
        | VbaVal::SheetRef(_)
        | VbaVal::WorksheetsRef
        | VbaVal::ApplicationRef
        | VbaVal::ErrObjRef
        | VbaVal::DebugObjRef
        | VbaVal::ModuleRef(_)
        | VbaVal::ObjectRef(_)
        | VbaVal::FormControlRef { .. }
        | VbaVal::FormControlsRef(_)
        | VbaVal::Udt { .. } => Err(GridError::VbaError(
            "cannot write non-scalar object to single cell".into(),
        )),
    }
}

fn assign_range_member_val(
    base: VbaVal,
    member: &str,
    rhs: VbaVal,
    budget: &mut ExecBudget,
    host: &mut Option<&mut dyn VbaWorkbookHost>,
) -> Result<(), GridError> {
    let rhs = resolve_form_control_if_needed(rhs, &budget.heap);
    let m_low = member.to_ascii_lowercase();
    if m_low != "value" && m_low != "value2" && m_low != "formula" {
        return Err(GridError::VbaError(format!(
            "unsupported property assignment '.{member}'"
        )));
    }
    let VbaVal::RangeRef {
        sheet,
        r0,
        c0,
        r1,
        c1,
    } = base
    else {
        return Err(GridError::VbaError(format!(
            "target of '.{member} =' is not a Worksheet Range"
        )));
    };
    let Some(h) = host.as_deref_mut() else {
        return Err(GridError::VbaError(
            "Range property assignment requires workbook macro host".into(),
        ));
    };
    let r_cnt = (r1 - r0 + 1) as usize;
    let c_cnt = (c1 - c0 + 1) as usize;
    if r_cnt.saturating_mul(c_cnt) > MAX_VBA_RANGE_WRITE {
        return Err(GridError::VbaError("Range write exceeds size limit".into()));
    }
    match rhs {
        VbaVal::Array(arr) => {
            for dr in 0..r_cnt {
                for dc in 0..c_cnt {
                    let v = if arr.dims.len() == 2 {
                        let r_lo = arr.dims[0].0;
                        let c_lo = arr.dims[1].0;
                        arr.get(&[r_lo + dr as i64, c_lo + dc as i64])
                            .unwrap_or(VbaVal::Empty)
                    } else if arr.dims.len() == 1 {
                        let lo = arr.dims[0].0;
                        arr.get(&[lo + dc as i64]).unwrap_or(VbaVal::Empty)
                    } else {
                        return Err(GridError::VbaError(
                            "unsupported array dimensions for Range write".into(),
                        ));
                    };
                    let txt = vba_val_to_cell_input(&v)?;
                    h.set_cell_input(&sheet, r0 + dr as u32, c0 + dc as u16, &txt)?;
                }
            }
        }
        scalar => {
            let txt = vba_val_to_cell_input(&scalar)?;
            for r in r0..=r1 {
                for c in c0..=c1 {
                    h.set_cell_input(&sheet, r, c, &txt)?;
                }
            }
        }
    }
    Ok(())
}
