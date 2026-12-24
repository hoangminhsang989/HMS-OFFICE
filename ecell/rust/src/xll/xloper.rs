use std::collections::HashMap;
use std::ffi::c_void;
use std::sync::{Mutex, OnceLock};

use crate::formula::eval::{RefValue, SheetArea};
use crate::formula::EvalValue;
use crate::grid::{CellValue, ExcelError};

pub const XLTYPE_NUM: u32 = 0x0001;
pub const XLTYPE_STR: u32 = 0x0002;
pub const XLTYPE_BOOL: u32 = 0x0004;
pub const XLTYPE_REF: u32 = 0x0008;
pub const XLTYPE_ERR: u32 = 0x0010;
pub const XLTYPE_FLOW: u32 = 0x0020;
pub const XLTYPE_MULTI: u32 = 0x0040;
pub const XLTYPE_MISSING: u32 = 0x0080;
pub const XLTYPE_NIL: u32 = 0x0100;
pub const XLTYPE_SREF: u32 = 0x0400;
pub const XLTYPE_INT: u32 = 0x0800;
pub const XLBIT_XL_FREE: u32 = 0x1000;
pub const XLBIT_DLL_FREE: u32 = 0x4000;
pub const XLTYPE_BIGDATA: u32 = XLTYPE_STR | XLTYPE_INT;
pub const XLTYPE_BASE_MASK: u32 = 0x0FFF;

pub const XLERR_NULL: i32 = 0;
pub const XLERR_DIV0: i32 = 7;
pub const XLERR_VALUE: i32 = 15;
pub const XLERR_REF: i32 = 23;
pub const XLERR_NAME: i32 = 29;
pub const XLERR_NUM: i32 = 36;
pub const XLERR_NA: i32 = 42;
pub const XLERR_GETTING_DATA: i32 = 43;

pub const XLRET_SUCCESS: i32 = 0;
pub const XLRET_ABORT: i32 = 1;
pub const XLRET_INV_XLFN: i32 = 2;
pub const XLRET_INV_COUNT: i32 = 4;
pub const XLRET_INV_XLOPER: i32 = 8;
pub const XLRET_STACK_OVFL: i32 = 16;
pub const XLRET_FAILED: i32 = 32;
pub const XLRET_UNCALCED: i32 = 64;
pub const XLRET_NOT_THREAD_SAFE: i32 = 128;

pub const XL_FREE: i32 = 0x4000;
pub const XL_STACK: i32 = 0x4001;
pub const XL_COERCE: i32 = 0x4002;
pub const XL_SET: i32 = 0x4003;
pub const XL_SHEET_ID: i32 = 0x4004;
pub const XL_SHEET_NM: i32 = 0x4005;
pub const XL_ABORT: i32 = 0x4006;
pub const XL_GET_INST: i32 = 0x4007;
pub const XL_GET_HWND: i32 = 0x4008;
pub const XL_GET_NAME: i32 = 0x4009;

pub const XLF_CALLER: i32 = 89;
pub const XLF_REGISTER: i32 = 149;
pub const XLF_UNREGISTER: i32 = 201;

#[repr(C)]
#[derive(Copy, Clone, Debug, Default)]
pub struct XlRef {
    pub rw_first: u16,
    pub rw_last: u16,
    pub col_first: u8,
    pub col_last: u8,
}

#[repr(C)]
#[derive(Copy, Clone, Debug, Default)]
pub struct XlSRef {
    pub count: u16,
    pub ref_: XlRef,
}

#[repr(C)]
#[derive(Copy, Clone)]
pub struct XlMRef {
    pub count: u16,
    pub reftbl: [XlRef; 1],
}

#[repr(C)]
#[derive(Copy, Clone)]
pub struct XlRefList {
    pub lpmref: *mut XlMRef,
    pub id_sheet: usize,
}

#[repr(C)]
#[derive(Copy, Clone)]
pub struct XlArray {
    pub lparray: *mut XlOper,
    pub rows: u16,
    pub columns: u16,
}

#[repr(C)]
#[derive(Copy, Clone)]
pub struct XlFlow {
    pub valflow: usize,
    pub rw: u16,
    pub col: u8,
    pub xlflow: u8,
}

#[repr(C)]
#[derive(Copy, Clone)]
pub struct XlBigData {
    pub lpb_data: *mut u8,
    pub cb_data: i32,
}

#[repr(C)]
#[derive(Copy, Clone)]
pub union XlVal {
    pub num: f64,
    pub str_ptr: *mut u8,
    pub xbool: u16,
    pub err: u16,
    pub w: i16,
    pub sref: XlSRef,
    pub mref: XlRefList,
    pub array: XlArray,
    pub flow: XlFlow,
    pub bigdata: XlBigData,
}

#[repr(C)]
#[derive(Copy, Clone)]
pub struct XlOper {
    pub val: XlVal,
    pub xltype: u16,
}

impl Default for XlOper {
    fn default() -> Self {
        Self {
            val: XlVal { num: 0.0 },
            xltype: XLTYPE_NIL as u16,
        }
    }
}

#[repr(C)]
#[derive(Copy, Clone, Debug, Default)]
pub struct XlRef12 {
    pub rw_first: i32,
    pub rw_last: i32,
    pub col_first: i32,
    pub col_last: i32,
}

#[repr(C)]
#[derive(Copy, Clone, Debug, Default)]
pub struct XlSRef12 {
    pub count: u16,
    pub ref_: XlRef12,
}

#[repr(C)]
#[derive(Copy, Clone)]
pub struct XlMRef12 {
    pub count: u16,
    pub reftbl: [XlRef12; 1],
}

#[repr(C)]
#[derive(Copy, Clone)]
pub struct XlRefList12 {
    pub lpmref: *mut XlMRef12,
    pub id_sheet: usize,
}

#[repr(C)]
#[derive(Copy, Clone)]
pub struct XlArray12 {
    pub lparray: *mut XlOper12,
    pub rows: i32,
    pub columns: i32,
}

#[repr(C)]
#[derive(Copy, Clone)]
pub struct XlFlow12 {
    pub valflow: usize,
    pub rw: i32,
    pub col: i32,
    pub xlflow: u8,
}

#[repr(C)]
#[derive(Copy, Clone)]
pub struct XlBigData12 {
    pub lpb_data: *mut u8,
    pub cb_data: i32,
}

#[repr(C)]
#[derive(Copy, Clone)]
pub union XlVal12 {
    pub num: f64,
    pub str_ptr: *mut u16,
    pub xbool: i32,
    pub err: i32,
    pub w: i32,
    pub sref: XlSRef12,
    pub mref: XlRefList12,
    pub array: XlArray12,
    pub flow: XlFlow12,
    pub bigdata: XlBigData12,
}

#[repr(C)]
#[derive(Copy, Clone)]
pub struct XlOper12 {
    pub val: XlVal12,
    pub xltype: u32,
}

impl Default for XlOper12 {
    fn default() -> Self {
        Self {
            val: XlVal12 { num: 0.0 },
            xltype: XLTYPE_NIL,
        }
    }
}

#[repr(C)]
pub struct XlFp {
    pub rows: u16,
    pub columns: u16,
    pub array: [f64; 1],
}

#[repr(C)]
pub struct XlFp12 {
    pub rows: i32,
    pub columns: i32,
    pub array: [f64; 1],
}

const _: () = assert!(std::mem::size_of::<XlOper12>() == 32);
const _: () = assert!(std::mem::align_of::<XlOper12>() == 8);
const _: () = assert!(std::mem::size_of::<XlOper>() == 24);
const _: () = assert!(std::mem::align_of::<XlOper>() == 8);

#[derive(Clone, Copy)]
enum HostAllocKind {
    Str12(usize),
    Str4(usize),
    Multi12(usize),
    Multi4(usize),
}

fn host_alloc_map() -> &'static Mutex<HashMap<usize, HostAllocKind>> {
    static MAP: OnceLock<Mutex<HashMap<usize, HostAllocKind>>> = OnceLock::new();
    MAP.get_or_init(|| Mutex::new(HashMap::new()))
}

fn record_host_alloc(ptr: *const c_void, kind: HostAllocKind) {
    if !ptr.is_null() {
        if let Ok(mut map) = host_alloc_map().lock() {
            map.insert(ptr as usize, kind);
        }
    }
}

pub fn alloc_host_xlstr12(s: &str) -> XlOper12 {
    let mut u16s: Vec<u16> = s.encode_utf16().take(32767).collect();
    let char_len = u16s.len();
    let mut buf = Vec::with_capacity(char_len + 2);
    buf.push(char_len as u16);
    buf.append(&mut u16s);
    buf.push(0);
    let total = buf.len();
    let ptr = Box::into_raw(buf.into_boxed_slice()) as *mut u16;
    record_host_alloc(ptr as *const c_void, HostAllocKind::Str12(total));
    XlOper12 {
        val: XlVal12 { str_ptr: ptr },
        xltype: XLTYPE_STR | XLBIT_XL_FREE,
    }
}

pub fn alloc_host_xlstr4(s: &str) -> XlOper {
    let (cow, _, _) = encoding_rs::WINDOWS_1252.encode(s);
    let raw = cow.as_ref();
    let len = raw.len().min(255);
    let mut buf = Vec::with_capacity(len + 2);
    buf.push(len as u8);
    buf.extend_from_slice(&raw[..len]);
    buf.push(0);
    let total = buf.len();
    let ptr = Box::into_raw(buf.into_boxed_slice()) as *mut u8;
    record_host_alloc(ptr as *const c_void, HostAllocKind::Str4(total));
    XlOper {
        val: XlVal { str_ptr: ptr },
        xltype: (XLTYPE_STR | XLBIT_XL_FREE) as u16,
    }
}

pub fn alloc_host_multi12(rows: i32, cols: i32, elems: Vec<XlOper12>) -> XlOper12 {
    let count = elems.len();
    let ptr = Box::into_raw(elems.into_boxed_slice()) as *mut XlOper12;
    record_host_alloc(ptr as *const c_void, HostAllocKind::Multi12(count));
    XlOper12 {
        val: XlVal12 {
            array: XlArray12 {
                lparray: ptr,
                rows,
                columns: cols,
            },
        },
        xltype: XLTYPE_MULTI | XLBIT_XL_FREE,
    }
}

pub fn alloc_host_multi4(rows: u16, cols: u16, elems: Vec<XlOper>) -> XlOper {
    let count = elems.len();
    let ptr = Box::into_raw(elems.into_boxed_slice()) as *mut XlOper;
    record_host_alloc(ptr as *const c_void, HostAllocKind::Multi4(count));
    XlOper {
        val: XlVal {
            array: XlArray {
                lparray: ptr,
                rows,
                columns: cols,
            },
        },
        xltype: (XLTYPE_MULTI | XLBIT_XL_FREE) as u16,
    }
}

/// Safely frees host-allocated payloads inside an `XlOper12` when `xlbitXLFree` is set.
///
/// # Safety
/// `op` must be either null or point to a valid initialized `XlOper12`.
// SAFETY: caller upholds that `op` is null or a valid initialized `XlOper12` pointer.
pub unsafe fn free_host_xloper12(op: *mut XlOper12) {
    if op.is_null() {
        return;
    }
    let xltype = (*op).xltype;
    if (xltype & XLBIT_XL_FREE) == 0 {
        return;
    }
    let base = xltype & XLTYPE_BASE_MASK;
    if base == XLTYPE_STR {
        let p = (*op).val.str_ptr;
        if let Some(HostAllocKind::Str12(n)) = take_host_alloc(p as *const c_void) {
            let _ = Box::from_raw(std::ptr::slice_from_raw_parts_mut(p, n));
        }
    } else if base == XLTYPE_MULTI {
        let p = (*op).val.array.lparray;
        if let Some(HostAllocKind::Multi12(cnt)) = take_host_alloc(p as *const c_void) {
            let slice = std::slice::from_raw_parts_mut(p, cnt);
            for elem in slice.iter_mut() {
                free_host_xloper12(elem as *mut XlOper12);
            }
            let _ = Box::from_raw(std::ptr::slice_from_raw_parts_mut(p, cnt));
        }
    }
    (*op).xltype = XLTYPE_NIL;
    (*op).val = XlVal12 { num: 0.0 };
}

/// Safely frees host-allocated payloads inside an `XlOper` when `xlbitXLFree` is set.
///
/// # Safety
/// `op` must be either null or point to a valid initialized `XlOper`.
// SAFETY: caller upholds that `op` is null or a valid initialized `XlOper` pointer.
pub unsafe fn free_host_xloper4(op: *mut XlOper) {
    if op.is_null() {
        return;
    }
    let xltype = (*op).xltype as u32;
    if (xltype & XLBIT_XL_FREE) == 0 {
        return;
    }
    let base = xltype & XLTYPE_BASE_MASK;
    if base == XLTYPE_STR {
        let p = (*op).val.str_ptr;
        if let Some(HostAllocKind::Str4(n)) = take_host_alloc(p as *const c_void) {
            let _ = Box::from_raw(std::ptr::slice_from_raw_parts_mut(p, n));
        }
    } else if base == XLTYPE_MULTI {
        let p = (*op).val.array.lparray;
        if let Some(HostAllocKind::Multi4(cnt)) = take_host_alloc(p as *const c_void) {
            let slice = std::slice::from_raw_parts_mut(p, cnt);
            for elem in slice.iter_mut() {
                free_host_xloper4(elem as *mut XlOper);
            }
            let _ = Box::from_raw(std::ptr::slice_from_raw_parts_mut(p, cnt));
        }
    }
    (*op).xltype = XLTYPE_NIL as u16;
    (*op).val = XlVal { num: 0.0 };
}

fn take_host_alloc(ptr: *const c_void) -> Option<HostAllocKind> {
    if ptr.is_null() {
        return None;
    }
    host_alloc_map().lock().ok()?.remove(&(ptr as usize))
}

pub fn excel_err_to_xlerr(err: ExcelError) -> i32 {
    use crate::formula::excel_formula_xll_calc::CalcError;
    let calc_err = match err {
        ExcelError::Null => CalcError::Null,
        ExcelError::Div0 => CalcError::Div0,
        ExcelError::Value | ExcelError::Spill | ExcelError::Calc => CalcError::Value,
        ExcelError::Ref => CalcError::Ref,
        ExcelError::Name => CalcError::Name,
        ExcelError::Num => CalcError::Num,
        ExcelError::Na => CalcError::Na,
    };
    calc_err.xlerr_code().unwrap_or(XLERR_VALUE)
}

pub fn xlerr_to_excel_err(code: i32) -> ExcelError {
    match code {
        XLERR_NULL => ExcelError::Null,
        XLERR_DIV0 => ExcelError::Div0,
        XLERR_VALUE => ExcelError::Value,
        XLERR_REF => ExcelError::Ref,
        XLERR_NAME => ExcelError::Name,
        XLERR_NUM => ExcelError::Num,
        XLERR_NA => ExcelError::Na,
        _ => ExcelError::Value,
    }
}

/// Reads an Excel `XLOPER12` length-prefixed UTF-16 string (`XCHAR*`).
///
/// # Safety
/// `ptr` must be null or point to a valid length-prefixed UTF-16 `XCHAR` buffer.
// SAFETY: caller upholds that `ptr` is null or a valid length-prefixed UTF-16 buffer.
pub unsafe fn read_xlstr12(ptr: *const u16) -> String {
    if ptr.is_null() {
        return String::new();
    }
    let len = *ptr as usize;
    if len == 0 {
        return String::new();
    }
    let slice = std::slice::from_raw_parts(ptr.add(1), len);
    String::from_utf16_lossy(slice)
}

/// Reads a null-terminated UTF-16 string (`C%` / `F%`).
///
/// # Safety
/// `ptr` must be null or a valid null-terminated UTF-16 string.
// SAFETY: caller upholds that `ptr` is null or a valid NUL-terminated UTF-16 string.
pub unsafe fn read_cstr16(ptr: *const u16) -> String {
    if ptr.is_null() {
        return String::new();
    }
    let mut len = 0usize;
    while len < 65536 && *ptr.add(len) != 0 {
        len += 1;
    }
    String::from_utf16_lossy(std::slice::from_raw_parts(ptr, len))
}

/// Reads an Excel `XLOPER` byte-length-prefixed Pascal string (`LPSTR`).
///
/// # Safety
/// `ptr` must be null or point to a valid Pascal byte-string buffer.
// SAFETY: caller upholds that `ptr` is null or a valid Pascal byte-string buffer.
pub unsafe fn read_xlstr4(ptr: *const u8) -> String {
    if ptr.is_null() {
        return String::new();
    }
    let len = *ptr as usize;
    if len == 0 {
        return String::new();
    }
    let slice = std::slice::from_raw_parts(ptr.add(1), len);
    let (cow, _, _) = encoding_rs::WINDOWS_1252.decode(slice);
    cow.into_owned()
}

/// Reads a null-terminated ANSI/Windows-1252 string (`C` / `F`).
///
/// # Safety
/// `ptr` must be null or a valid NUL-terminated byte string.
// SAFETY: caller upholds that `ptr` is null or a valid NUL-terminated byte string.
pub unsafe fn read_cstr8(ptr: *const u8) -> String {
    if ptr.is_null() {
        return String::new();
    }
    let mut len = 0usize;
    while len < 65536 && *ptr.add(len) != 0 {
        len += 1;
    }
    let slice = std::slice::from_raw_parts(ptr, len);
    let (cow, _, _) = encoding_rs::WINDOWS_1252.decode(slice);
    cow.into_owned()
}

/// Converts an `XlOper12` back to an engine `EvalValue`.
///
/// # Safety
/// `op` must be null or point to a valid initialized `XlOper12`.
// SAFETY: caller upholds that `op` is null or a valid initialized `XlOper12` pointer.
pub unsafe fn xloper12_to_eval_value(
    op: *const XlOper12,
    depth: usize,
    origin_sheet_idx: usize,
) -> EvalValue {
    if op.is_null() || depth > 8 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let base = (*op).xltype & XLTYPE_BASE_MASK;
    match base {
        XLTYPE_NUM => EvalValue::Scalar(CellValue::Number((*op).val.num)),
        XLTYPE_INT => EvalValue::Scalar(CellValue::Number((*op).val.w as f64)),
        XLTYPE_BOOL => EvalValue::Scalar(CellValue::Bool((*op).val.xbool != 0)),
        XLTYPE_STR => EvalValue::Scalar(CellValue::Text(read_xlstr12((*op).val.str_ptr))),
        XLTYPE_ERR => EvalValue::Scalar(CellValue::Error(xlerr_to_excel_err((*op).val.err))),
        XLTYPE_NIL | XLTYPE_MISSING => EvalValue::Scalar(CellValue::Empty),
        XLTYPE_MULTI => {
            let rows = (*op).val.array.rows;
            let cols = (*op).val.array.columns;
            let ptr = (*op).val.array.lparray;
            if rows <= 0 || cols <= 0 || ptr.is_null() {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
            }
            let r_cnt = rows as usize;
            let c_cnt = cols as usize;
            let Some(total) = r_cnt.checked_mul(c_cnt) else {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
            };
            let slice = std::slice::from_raw_parts(ptr, total);
            let mut grid = Vec::with_capacity(r_cnt);
            for r in 0..r_cnt {
                let mut row = Vec::with_capacity(c_cnt);
                for c in 0..c_cnt {
                    let item = &slice[r * c_cnt + c];
                    let cv = match xloper12_to_eval_value(
                        item as *const XlOper12,
                        depth + 1,
                        origin_sheet_idx,
                    ) {
                        EvalValue::Scalar(v) => v,
                        _ => CellValue::Error(ExcelError::Value),
                    };
                    row.push(cv);
                }
                grid.push(row);
            }
            EvalValue::Array(grid)
        }
        XLTYPE_SREF => {
            let r = (*op).val.sref.ref_;
            if r.rw_first < 0
                || r.col_first < 0
                || r.rw_last < r.rw_first
                || r.col_last < r.col_first
            {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Ref));
            }
            EvalValue::Ref(RefValue {
                areas: vec![SheetArea {
                    sheet_indices: vec![origin_sheet_idx],
                    missing_sheet_key: None,
                    min_row: r.rw_first as u32,
                    max_row: r.rw_last as u32,
                    min_col: r.col_first as u16,
                    max_col: r.col_last as u16,
                }],
            })
        }
        _ => EvalValue::Scalar(CellValue::Error(ExcelError::Value)),
    }
}

/// Converts an `XlOper` (Excel 4) back to an engine `EvalValue`.
///
/// # Safety
/// `op` must be null or point to a valid initialized `XlOper`.
// SAFETY: caller upholds that `op` is null or a valid initialized `XlOper` pointer.
pub unsafe fn xloper4_to_eval_value(
    op: *const XlOper,
    depth: usize,
    origin_sheet_idx: usize,
) -> EvalValue {
    if op.is_null() || depth > 8 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let base = ((*op).xltype as u32) & XLTYPE_BASE_MASK;
    match base {
        XLTYPE_NUM => EvalValue::Scalar(CellValue::Number((*op).val.num)),
        XLTYPE_INT => EvalValue::Scalar(CellValue::Number((*op).val.w as f64)),
        XLTYPE_BOOL => EvalValue::Scalar(CellValue::Bool((*op).val.xbool != 0)),
        XLTYPE_STR => EvalValue::Scalar(CellValue::Text(read_xlstr4((*op).val.str_ptr))),
        XLTYPE_ERR => EvalValue::Scalar(CellValue::Error(xlerr_to_excel_err((*op).val.err as i32))),
        XLTYPE_NIL | XLTYPE_MISSING => EvalValue::Scalar(CellValue::Empty),
        XLTYPE_MULTI => {
            let rows = (*op).val.array.rows as usize;
            let cols = (*op).val.array.columns as usize;
            let ptr = (*op).val.array.lparray;
            if rows == 0 || cols == 0 || ptr.is_null() {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
            }
            let total = rows * cols;
            let slice = std::slice::from_raw_parts(ptr, total);
            let mut grid = Vec::with_capacity(rows);
            for r in 0..rows {
                let mut row = Vec::with_capacity(cols);
                for c in 0..cols {
                    let item = &slice[r * cols + c];
                    let cv = match xloper4_to_eval_value(
                        item as *const XlOper,
                        depth + 1,
                        origin_sheet_idx,
                    ) {
                        EvalValue::Scalar(v) => v,
                        _ => CellValue::Error(ExcelError::Value),
                    };
                    row.push(cv);
                }
                grid.push(row);
            }
            EvalValue::Array(grid)
        }
        XLTYPE_SREF => {
            let r = (*op).val.sref.ref_;
            if r.rw_last < r.rw_first || r.col_last < r.col_first {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Ref));
            }
            EvalValue::Ref(RefValue {
                areas: vec![SheetArea {
                    sheet_indices: vec![origin_sheet_idx],
                    missing_sheet_key: None,
                    min_row: r.rw_first as u32,
                    max_row: r.rw_last as u32,
                    min_col: r.col_first as u16,
                    max_col: r.col_last as u16,
                }],
            })
        }
        _ => EvalValue::Scalar(CellValue::Error(ExcelError::Value)),
    }
}
