use std::collections::BTreeMap;
use std::ffi::{c_void, CString};
use std::fs::File;
use std::io::Read;
use std::path::Path;
use std::sync::atomic::{AtomicU64, Ordering};
use std::sync::{Arc, Mutex, RwLock};

use libloading::Library;
use serde::{Deserialize, Serialize};

use crate::formula::eval::{
    coerce_to_bool, coerce_to_number, coerce_to_text, eval_to_array_grid, EvalContext,
};
use crate::formula::EvalValue;
use crate::grid::{CellCoord, CellValue, ExcelError, GridError, Workbook};

use super::xloper::{
    alloc_host_multi12, alloc_host_multi4, alloc_host_xlstr12, alloc_host_xlstr4,
    excel_err_to_xlerr, free_host_xloper12, free_host_xloper4, read_cstr16, read_cstr8,
    read_xlstr12, read_xlstr4, xloper12_to_eval_value, xloper4_to_eval_value, XlArray, XlArray12,
    XlFp, XlFp12, XlOper, XlOper12, XlRef, XlRef12, XlSRef, XlSRef12, XlVal, XlVal12,
    XLBIT_DLL_FREE, XLERR_REF, XLERR_VALUE, XLF_CALLER, XLF_REGISTER, XLF_UNREGISTER,
    XLRET_INV_COUNT, XLRET_INV_XLFN, XLRET_INV_XLOPER, XLRET_SUCCESS, XLTYPE_BASE_MASK,
    XLTYPE_BOOL, XLTYPE_ERR, XLTYPE_INT, XLTYPE_MISSING, XLTYPE_MULTI, XLTYPE_NIL, XLTYPE_NUM,
    XLTYPE_REF, XLTYPE_SREF, XLTYPE_STR, XL_COERCE, XL_FREE, XL_GET_HWND, XL_GET_INST, XL_GET_NAME,
    XL_SHEET_NM, XL_STACK,
};

pub const PE_MACHINE_X86: u16 = 0x014C;
pub const PE_MACHINE_X64: u16 = 0x8664;

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
pub enum XllParamType {
    DoubleVal,
    DoublePtr,
    I16Val,
    U16Val,
    I32Val,
    I32Ptr,
    BoolVal,
    BoolPtr,
    I16Ptr,
    CStrAnsi,
    CStrUtf16,
    PascalAnsi,
    PascalUtf16,
    CStrAnsiMut,
    CStrUtf16Mut,
    PascalAnsiMut,
    PascalUtf16Mut,
    Fp4,
    Fp12,
    XlOper4Val,
    XlOper12Val,
    XlOper4Ref,
    XlOper12Ref,
    AsyncHandle,
    Void,
}

impl XllParamType {
    fn is_win64_float_reg(self) -> bool {
        matches!(self, XllParamType::DoubleVal)
    }
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct XllSignature {
    pub return_type: XllParamType,
    pub param_types: Vec<XllParamType>,
    pub is_volatile: bool,
    pub is_thread_safe: bool,
    pub is_macro_sheet: bool,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct XllFunctionSpec {
    pub reg_id: u32,
    pub name: String,
    pub export_symbol: String,
    pub type_text: String,
    pub arg_names: Vec<String>,
    pub category: String,
    pub help_text: String,
    pub is_volatile: bool,
    pub is_thread_safe: bool,
    pub is_macro_sheet: bool,
    pub signature: XllSignature,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct XllAddinInfo {
    pub name: String,
    pub path: String,
    #[serde(default = "default_xll_arch")]
    pub arch: String,
    pub functions: Vec<XllFunctionSpec>,
}

fn default_xll_arch() -> String {
    "x64 (Native)".to_string()
}

/// Inspects a PE file's COFF `Machine` field before calling `LoadLibraryW`.
pub fn inspect_pe_machine(path: &Path) -> Result<u16, GridError> {
    let mut f = File::open(path)
        .map_err(|e| GridError::XllError(format!("cannot open XLL '{}': {e}", path.display())))?;
    let mut buf = vec![0u8; 4096];
    let n = f.read(&mut buf).map_err(|e| {
        GridError::XllError(format!("cannot read XLL header '{}': {e}", path.display()))
    })?;
    let data = &buf[..n];
    if data.len() < 0x40 || &data[0..2] != b"MZ" {
        return Err(GridError::XllError(format!(
            "'{}' is not a valid Windows PE DLL/XLL (missing MZ header)",
            path.display()
        )));
    }
    let e_lfanew = u32::from_le_bytes([data[0x3C], data[0x3D], data[0x3E], data[0x3F]]) as usize;
    if e_lfanew.saturating_add(6) > data.len() {
        // Re-read around e_lfanew if header sits past 4 KiB
        let mut full = Vec::new();
        let mut f2 = File::open(path)?;
        f2.read_to_end(&mut full)?;
        return inspect_pe_machine_bytes(&full, path);
    }
    inspect_pe_machine_bytes(data, path)
}

fn inspect_pe_machine_bytes(data: &[u8], path: &Path) -> Result<u16, GridError> {
    if data.len() < 0x40 || &data[0..2] != b"MZ" {
        return Err(GridError::XllError(format!(
            "'{}' is not a valid Windows PE DLL/XLL",
            path.display()
        )));
    }
    let e_lfanew = u32::from_le_bytes([data[0x3C], data[0x3D], data[0x3E], data[0x3F]]) as usize;
    let hdr_end = e_lfanew
        .checked_add(6)
        .ok_or_else(|| GridError::XllError("corrupt PE e_lfanew offset".into()))?;
    if hdr_end > data.len() || &data[e_lfanew..e_lfanew + 4] != b"PE\0\0" {
        return Err(GridError::XllError(format!(
            "'{}' has invalid PE\\0\\0 signature",
            path.display()
        )));
    }
    let machine = u16::from_le_bytes([data[e_lfanew + 4], data[e_lfanew + 5]]);
    Ok(machine)
}

/// Parses an Excel `xlfRegister` `type_text` signature (e.g. `"BBB"`, `"QC%$"`, `"QQQ!"`).
pub fn parse_xll_type_text(type_text: &str) -> Result<XllSignature, GridError> {
    let trimmed = type_text.trim();
    if trimmed.is_empty() {
        return Err(GridError::XllError("empty XLL type_text".into()));
    }
    let bytes = trimmed.as_bytes();
    let mut i = 0usize;
    let mut tokens = Vec::new();
    let mut is_volatile = false;
    let mut is_thread_safe = false;
    let mut is_macro_sheet = false;

    while i < bytes.len() {
        let b = bytes[i];
        match b {
            b'!' => {
                is_volatile = true;
                i += 1;
            }
            b'$' => {
                is_thread_safe = true;
                i += 1;
            }
            b'#' => {
                is_macro_sheet = true;
                i += 1;
            }
            _ => {
                let pct = i + 1 < bytes.len() && bytes[i + 1] == b'%';
                let pt = match (b.to_ascii_uppercase(), pct) {
                    (b'B', false) => XllParamType::DoubleVal,
                    (b'E', false) => XllParamType::DoublePtr,
                    (b'I', false) => XllParamType::I16Val,
                    (b'H', false) => XllParamType::U16Val,
                    (b'J', false) => XllParamType::I32Val,
                    (b'N', false) => XllParamType::I32Ptr,
                    (b'A', false) => XllParamType::BoolVal,
                    (b'L', false) => XllParamType::BoolPtr,
                    (b'M', false) => XllParamType::I16Ptr,
                    (b'C', false) => XllParamType::CStrAnsi,
                    (b'C', true) => XllParamType::CStrUtf16,
                    (b'D', false) => XllParamType::PascalAnsi,
                    (b'D', true) => XllParamType::PascalUtf16,
                    (b'F', false) => XllParamType::CStrAnsiMut,
                    (b'F', true) => XllParamType::CStrUtf16Mut,
                    (b'G', false) => XllParamType::PascalAnsiMut,
                    (b'G', true) => XllParamType::PascalUtf16Mut,
                    (b'K', false) => XllParamType::Fp4,
                    (b'K', true) => XllParamType::Fp12,
                    (b'P', false) => XllParamType::XlOper4Val,
                    (b'Q', false) => XllParamType::XlOper12Val,
                    (b'R', false) => XllParamType::XlOper4Ref,
                    (b'U', false) => XllParamType::XlOper12Ref,
                    (b'X', false) => XllParamType::AsyncHandle,
                    (b'>', false) => XllParamType::Void,
                    _ => {
                        return Err(GridError::XllError(format!(
                            "unsupported XLL type_text code '{}' in '{type_text}'",
                            b as char
                        )));
                    }
                };
                tokens.push(pt);
                i += if pct { 2 } else { 1 };
            }
        }
    }

    if tokens.is_empty() {
        return Err(GridError::XllError(format!(
            "missing return type in XLL type_text '{type_text}'"
        )));
    }
    let return_type = tokens[0];
    let param_types = tokens[1..].to_vec();
    if param_types.len() > 16 {
        return Err(GridError::XllError(format!(
            "XLL function exceeds 16 supported parameters in '{type_text}'"
        )));
    }

    Ok(XllSignature {
        return_type,
        param_types,
        is_volatile,
        is_thread_safe,
        is_macro_sheet,
    })
}

// SAFETY: XLL C-API callback pointer signature matching EXCEL.EXE / XLCALL32.DLL.
type MdCallBackFn = unsafe extern "C" fn(i32, i32, *mut *mut XlOper, *mut XlOper) -> i32;
// SAFETY: XLL C-API 12 callback pointer signature matching EXCEL.EXE / XLCALL32.DLL.
type MdCallBack12Fn = unsafe extern "C" fn(i32, i32, *mut *mut XlOper12, *mut XlOper12) -> i32;
// SAFETY: Standard XLL export `xlAutoOpen` ABI signature.
type XlAutoOpenFn = unsafe extern "C" fn() -> i32;
// SAFETY: Standard XLL export `xlAutoClose` ABI signature.
type XlAutoCloseFn = unsafe extern "C" fn() -> i32;
// SAFETY: Standard XLL export `xlAutoFree` ABI signature.
type XlAutoFreeFn = unsafe extern "C" fn(*mut XlOper);
// SAFETY: Standard XLL export `xlAutoFree12` ABI signature.
type XlAutoFree12Fn = unsafe extern "C" fn(*mut XlOper12);
// SAFETY: Host bootstrap export injecting `MdCallBack12`/`MdCallBack` into companion shims.
type HmsBootstrapFn = unsafe extern "C" fn(MdCallBack12Fn, MdCallBackFn);

enum LoadedXllBackend {
    Native64(Library),
    Bridge32 {
        remote_id: u32,
        bridge: Arc<super::bridge32::X86IpcBridge>,
    },
}

struct LoadedXll {
    id: u64,
    name: String,
    path: String,
    arch: String,
    backend: LoadedXllBackend,
    functions: Vec<XllFunctionSpec>,
}

impl Drop for LoadedXll {
    fn drop(&mut self) {
        match &self.backend {
            LoadedXllBackend::Native64(lib) => {
                // SAFETY: `lib` is a valid loaded PE image and `xlAutoClose` matches the C ABI signature.
                if let Ok(close_fn) = unsafe { lib.get::<XlAutoCloseFn>(b"xlAutoClose\0") } {
                    let _guard = ActiveSessionGuard::push(ActiveXllSession::for_addin(&self.path));
                    // SAFETY: `ActiveSessionGuard` is active and `xlAutoClose` takes no arguments.
                    let _ = unsafe { close_fn() };
                }
            }
            LoadedXllBackend::Bridge32 { remote_id, bridge } => {
                bridge.unload_xll(*remote_id);
            }
        }
    }
}

type FnLookupEntry = (u64, Arc<LoadedXll>, XllFunctionSpec);

/// Thread-safe XLL host managing native x64 `.xll` libraries & 32-bit x86 IPC add-ins.
pub struct XllHost {
    addins: RwLock<Vec<Arc<LoadedXll>>>,
    fn_lookup: RwLock<BTreeMap<String, FnLookupEntry>>,
    non_thread_safe_lock: Mutex<()>,
    next_reg_id: Mutex<u32>,
    next_addin_id: AtomicU64,
    bridge32: Arc<super::bridge32::X86IpcBridge>,
}

impl std::fmt::Debug for XllHost {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        let count = self.addins.read().map(|a| a.len()).unwrap_or(0);
        f.debug_struct("XllHost")
            .field("addin_count", &count)
            .finish()
    }
}

impl Default for XllHost {
    fn default() -> Self {
        Self::new()
    }
}

impl XllHost {
    pub fn new() -> Self {
        Self {
            addins: RwLock::new(Vec::new()),
            fn_lookup: RwLock::new(BTreeMap::new()),
            non_thread_safe_lock: Mutex::new(()),
            next_reg_id: Mutex::new(1),
            next_addin_id: AtomicU64::new(1),
            bridge32: Arc::new(super::bridge32::X86IpcBridge::new()),
        }
    }

    pub fn load_addin(&self, path: &Path) -> Result<XllAddinInfo, GridError> {
        let machine = inspect_pe_machine(path)?;
        if cfg!(target_pointer_width = "64")
            && machine != PE_MACHINE_X64
            && machine != PE_MACHINE_X86
        {
            return Err(GridError::XllError(format!(
                "unsupported PE architecture 0x{:04x} for XLL '{}': expected 0x{:04x} (x64) or 0x{:04x} (x86)",
                machine,
                path.display(),
                PE_MACHINE_X64,
                PE_MACHINE_X86
            )));
        }

        let abs_path = std::fs::canonicalize(path).unwrap_or_else(|_| path.to_path_buf());
        let path_str = abs_path
            .to_str()
            .unwrap_or_else(|| path.to_str().unwrap_or_default())
            .trim_start_matches(r"\\?\")
            .to_string();
        let file_name = path
            .file_name()
            .and_then(|s| s.to_str())
            .unwrap_or(&path_str)
            .to_string();

        // Reject duplicate load of the same path
        {
            let guard = self
                .addins
                .read()
                .map_err(|_| GridError::XllError("XLL registry lock poisoned".into()))?;
            if guard.iter().any(|a| a.path.eq_ignore_ascii_case(&path_str)) {
                return Err(GridError::XllError(format!(
                    "XLL add-in '{file_name}' is already loaded"
                )));
            }
        }

        let (arch, backend, funcs) =
            if cfg!(target_pointer_width = "64") && machine == PE_MACHINE_X86 {
                let mut next_id_guard = self
                    .next_reg_id
                    .lock()
                    .map_err(|_| GridError::XllError("XLL registration lock poisoned".into()))?;
                let (remote_id, funcs32) = self.bridge32.load_xll(&path_str, &mut next_id_guard)?;
                (
                    "x86 (32-bit IPC)".to_string(),
                    LoadedXllBackend::Bridge32 {
                        remote_id,
                        bridge: Arc::clone(&self.bridge32),
                    },
                    funcs32,
                )
            } else {
                // SAFETY: `path` has been validated as an x64/x86 PE XLL image; OS loader runs DllMain cleanly.
                let lib = unsafe { Library::new(path) }.map_err(|e| {
                    GridError::XllError(format!("failed loading XLL '{}': {e}", path.display()))
                })?;

                // SAFETY: Optional companion bootstrap symbol resolved against loaded XLL PE export table.
                if let Ok(bootstrap) =
                    unsafe { lib.get::<HmsBootstrapFn>(b"HmsExcelSetXllCallback\0") }
                {
                    // SAFETY: Callback pointers `MdCallBack12`/`MdCallBack` live for `'static` process lifetime.
                    unsafe {
                        bootstrap(MdCallBack12, MdCallBack);
                    }
                }

                let next_id = {
                    let g = self.next_reg_id.lock().map_err(|_| {
                        GridError::XllError("XLL registration lock poisoned".into())
                    })?;
                    *g
                };

                let mut sess = ActiveXllSession::for_addin(&path_str);
                sess.next_reg_id = next_id;
                let guard = ActiveSessionGuard::push(sess);

                // SAFETY: `xlAutoOpen` conforms to Excel's standard `extern "C" fn() -> i32` XLL entrypoint.
                if let Ok(open_fn) = unsafe { lib.get::<XlAutoOpenFn>(b"xlAutoOpen\0") } {
                    // SAFETY: `ActiveSessionGuard` is pushed for registration callbacks during `xlAutoOpen`.
                    let rc = unsafe { open_fn() };
                    if rc == 0 {
                        return Err(GridError::XllError(format!(
                            "XLL '{}' xlAutoOpen returned failure (0)",
                            file_name
                        )));
                    }
                }

                let finished = guard.pop();
                if let Some(finished) = finished {
                    if let Ok(mut g) = self.next_reg_id.lock() {
                        *g = finished.next_reg_id;
                    }
                    (
                        "x64 (Native)".to_string(),
                        LoadedXllBackend::Native64(lib),
                        finished.functions,
                    )
                } else {
                    (
                        "x64 (Native)".to_string(),
                        LoadedXllBackend::Native64(lib),
                        Vec::new(),
                    )
                }
            };

        let mut addins = self
            .addins
            .write()
            .map_err(|_| GridError::XllError("XLL registry lock poisoned".into()))?;
        let addin_id = self.next_addin_id.fetch_add(1, Ordering::Relaxed);
        let info = XllAddinInfo {
            name: file_name.clone(),
            path: path_str.clone(),
            arch: arch.clone(),
            functions: funcs.clone(),
        };
        addins.push(Arc::new(LoadedXll {
            id: addin_id,
            name: file_name,
            path: path_str,
            arch,
            backend,
            functions: funcs,
        }));
        drop(addins);
        self.rebuild_lookup_locked()?;
        Ok(info)
    }

    pub fn unload_addin(&self, path_or_name: &str) -> Result<Vec<String>, GridError> {
        let needle = path_or_name.trim().trim_start_matches(r"\\?\");
        let mut addins = self
            .addins
            .write()
            .map_err(|_| GridError::XllError("XLL registry lock poisoned".into()))?;
        let pos = addins
            .iter()
            .position(|a| {
                a.path.eq_ignore_ascii_case(needle)
                    || a.name.eq_ignore_ascii_case(needle)
                    || Path::new(&a.name)
                        .file_stem()
                        .and_then(|s| s.to_str())
                        .is_some_and(|st| st.eq_ignore_ascii_case(needle))
            })
            .ok_or_else(|| {
                GridError::XllError(format!("XLL add-in '{path_or_name}' is not loaded"))
            })?;

        let removed = addins.remove(pos);
        let removed_names: Vec<String> = removed.functions.iter().map(|f| f.name.clone()).collect();
        drop(addins);
        self.rebuild_lookup_locked()?;
        drop(removed);
        Ok(removed_names)
    }

    fn rebuild_lookup_locked(&self) -> Result<(), GridError> {
        let addins = self
            .addins
            .read()
            .map_err(|_| GridError::XllError("XLL registry lock poisoned".into()))?;
        let mut lookup = self
            .fn_lookup
            .write()
            .map_err(|_| GridError::XllError("XLL lookup lock poisoned".into()))?;
        lookup.clear();
        for addin in addins.iter() {
            for f in &addin.functions {
                lookup.insert(
                    f.name.to_ascii_lowercase(),
                    (addin.id, Arc::clone(addin), f.clone()),
                );
            }
        }
        Ok(())
    }

    pub fn list_addins(&self) -> Vec<XllAddinInfo> {
        let Ok(addins) = self.addins.read() else {
            return Vec::new();
        };
        addins
            .iter()
            .map(|a| XllAddinInfo {
                name: a.name.clone(),
                path: a.path.clone(),
                arch: a.arch.clone(),
                functions: a.functions.clone(),
            })
            .collect()
    }

    pub fn has_function(&self, name: &str) -> bool {
        self.fn_lookup
            .read()
            .is_ok_and(|m| m.contains_key(&name.to_ascii_lowercase()))
    }

    pub fn is_volatile(&self, name: &str) -> bool {
        self.fn_lookup
            .read()
            .ok()
            .and_then(|m| {
                m.get(&name.to_ascii_lowercase())
                    .map(|(_, _, s)| s.is_volatile)
            })
            .unwrap_or(false)
    }

    pub fn is_thread_safe(&self, name: &str) -> bool {
        self.fn_lookup
            .read()
            .ok()
            .and_then(|m| {
                m.get(&name.to_ascii_lowercase())
                    .map(|(_, _, s)| s.is_thread_safe)
            })
            .unwrap_or(false)
    }

    pub fn has_non_thread_safe_function(&self) -> bool {
        self.fn_lookup
            .read()
            .is_ok_and(|m| m.values().any(|(_, _, s)| !s.is_thread_safe))
    }

    pub fn invoke_function(
        &self,
        name: &str,
        arg_vals: &[Option<EvalValue>],
        ctx: &EvalContext<'_>,
    ) -> EvalValue {
        let key = name.to_ascii_lowercase();
        let (_addin_id, addin, spec) = {
            let Ok(lookup) = self.fn_lookup.read() else {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
            };
            let Some(found) = lookup.get(&key) else {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Name));
            };
            (found.0, Arc::clone(&found.1), found.2.clone())
        };

        if arg_vals.len() > spec.signature.param_types.len() {
            return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
        }

        let _nts_guard = if !spec.signature.is_thread_safe {
            Some(self.non_thread_safe_lock.lock().ok())
        } else {
            None
        };

        let lib = match &addin.backend {
            LoadedXllBackend::Bridge32 { remote_id, bridge } => {
                return bridge.invoke_function(*remote_id, &spec, arg_vals, ctx);
            }
            LoadedXllBackend::Native64(lib) => lib,
        };

        let sym_c = match CString::new(spec.export_symbol.as_str()) {
            Ok(c) => c,
            Err(_) => return EvalValue::Scalar(CellValue::Error(ExcelError::Name)),
        };
        let fn_ptr: *const c_void = {
            // SAFETY: Export symbol pointer extracted from loaded `lib` whose lifetime spans `LoadedXll`.
            let Ok(sym) = (unsafe { lib.get::<*const c_void>(sym_c.as_bytes_with_nul()) }) else {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Name));
            };
            *sym
        };

        // SAFETY: Optional `xlAutoFree12` export matches Excel C-API cleanup signature.
        let auto_free_12 = unsafe { lib.get::<XlAutoFree12Fn>(b"xlAutoFree12\0") }
            .ok()
            .map(|s| *s);
        // SAFETY: Optional `xlAutoFree` export matches Excel C-API cleanup signature.
        let auto_free_4 = unsafe { lib.get::<XlAutoFreeFn>(b"xlAutoFree\0") }
            .ok()
            .map(|s| *s);

        let mut arena = ArgArena::default();
        let mut raw_slots: Vec<ArgSlot> = Vec::with_capacity(spec.signature.param_types.len());
        for (idx, ptype) in spec.signature.param_types.iter().enumerate() {
            let val_opt = arg_vals.get(idx).and_then(|o| o.as_ref());
            match arena.marshal_arg(*ptype, val_opt, ctx) {
                Ok(slot) => raw_slots.push(slot),
                Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
            }
        }

        let mut sess = ActiveXllSession::for_addin(&addin.path);
        sess.workbook = Some(ctx.wb as *const Workbook);
        sess.origin_sheet_idx = ctx.origin_sheet_idx;
        sess.origin_coord = ctx.origin_coord;
        let _sess_guard = ActiveSessionGuard::push(sess);

        // SAFETY: `fn_ptr` points to registered export with `spec.signature` and all `raw_slots` pointers remain pinned in `arena`.
        let ret_raw = unsafe { invoke_win64_abi(fn_ptr, &spec.signature, &raw_slots) };
        // SAFETY: Return value decoded immediately while `arena` and `lib` (and optional `auto_free_*`) remain alive.
        unsafe {
            convert_return_value(
                ret_raw,
                &spec.signature,
                &mut arena,
                auto_free_12,
                auto_free_4,
                ctx.origin_sheet_idx,
            )
        }
    }
}

#[derive(Copy, Clone)]
enum ArgSlot {
    Float64(f64),
    U64(u64),
}

struct BoxedSlot<T> {
    _slot: Box<T>,
}

// Stable heap slots keep pointee addresses fixed across `Vec` reallocations during marshaling.
#[derive(Default)]
struct ArgArena {
    opers12: Vec<BoxedSlot<XlOper12>>,
    opers4: Vec<BoxedSlot<XlOper>>,
    u16_bufs: Vec<Vec<u16>>,
    u8_bufs: Vec<Vec<u8>>,
    multi12_bufs: Vec<Vec<XlOper12>>,
    multi4_bufs: Vec<Vec<XlOper>>,
    fp_bufs: Vec<Vec<u8>>,
    f64_boxes: Vec<BoxedSlot<f64>>,
    i32_boxes: Vec<BoxedSlot<i32>>,
    i16_boxes: Vec<BoxedSlot<i16>>,
    in_place_mut_target: Option<(XllParamType, usize)>,
}

impl ArgArena {
    fn alloc_u16_xlstr(&mut self, s: &str) -> *mut u16 {
        let mut u16s: Vec<u16> = s.encode_utf16().take(32767).collect();
        let mut buf = Vec::with_capacity(u16s.len() + 2);
        buf.push(u16s.len() as u16);
        buf.append(&mut u16s);
        buf.push(0);
        let idx = self.u16_bufs.len();
        self.u16_bufs.push(buf);
        self.u16_bufs[idx].as_mut_ptr()
    }

    fn alloc_u16_cstr(&mut self, s: &str, min_cap: usize) -> (*mut u16, usize) {
        let mut buf: Vec<u16> = s.encode_utf16().collect();
        buf.push(0);
        if buf.len() < min_cap {
            buf.resize(min_cap, 0);
        }
        let idx = self.u16_bufs.len();
        self.u16_bufs.push(buf);
        (self.u16_bufs[idx].as_mut_ptr(), idx)
    }

    fn alloc_u8_xlstr(&mut self, s: &str) -> *mut u8 {
        let (cow, _, _) = encoding_rs::WINDOWS_1252.encode(s);
        let len = cow.len().min(255);
        let mut buf = Vec::with_capacity(len + 2);
        buf.push(len as u8);
        buf.extend_from_slice(&cow[..len]);
        buf.push(0);
        let idx = self.u8_bufs.len();
        self.u8_bufs.push(buf);
        self.u8_bufs[idx].as_mut_ptr()
    }

    fn alloc_u8_cstr(&mut self, s: &str, min_cap: usize) -> (*mut u8, usize) {
        let (cow, _, _) = encoding_rs::WINDOWS_1252.encode(s);
        let mut buf = cow.into_owned();
        buf.push(0);
        if buf.len() < min_cap {
            buf.resize(min_cap, 0);
        }
        let idx = self.u8_bufs.len();
        self.u8_bufs.push(buf);
        (self.u8_bufs[idx].as_mut_ptr(), idx)
    }

    fn build_xloper12(
        &mut self,
        val_opt: Option<&EvalValue>,
        coerce_refs: bool,
        ctx: &EvalContext<'_>,
    ) -> Result<XlOper12, ExcelError> {
        let Some(val) = val_opt else {
            return Ok(XlOper12 {
                val: XlVal12 { w: 0 },
                xltype: XLTYPE_MISSING,
            });
        };
        match val {
            EvalValue::Missing => Ok(XlOper12 {
                val: XlVal12 { w: 0 },
                xltype: XLTYPE_MISSING,
            }),
            EvalValue::Scalar(cv) => Ok(self.cell_to_xloper12(cv)),
            EvalValue::Array(rows) => self.grid_to_xloper12_multi(rows),
            EvalValue::Ref(r) => {
                if r.areas.len() == 1 && r.areas[0].sheet_indices.len() == 1 {
                    let area = &r.areas[0];
                    if coerce_refs && area.min_row == area.max_row && area.min_col == area.max_col {
                        let cv =
                            ctx.get_cell_value(area.sheet_indices[0], area.min_row, area.min_col);
                        return Ok(self.cell_to_xloper12(&cv));
                    }
                    if !coerce_refs && area.sheet_indices[0] == ctx.origin_sheet_idx {
                        return Ok(XlOper12 {
                            val: XlVal12 {
                                sref: XlSRef12 {
                                    count: 1,
                                    ref_: XlRef12 {
                                        rw_first: area.min_row as i32,
                                        rw_last: area.max_row as i32,
                                        col_first: area.min_col as i32,
                                        col_last: area.max_col as i32,
                                    },
                                },
                            },
                            xltype: XLTYPE_SREF,
                        });
                    }
                }
                let grid = eval_to_array_grid(val.clone(), ctx)?;
                self.grid_to_xloper12_multi(&grid)
            }
            EvalValue::RefArray { .. } | EvalValue::Lambda(_) => Err(ExcelError::Value),
        }
    }

    fn cell_to_xloper12(&mut self, cv: &CellValue) -> XlOper12 {
        match cv {
            CellValue::Empty => XlOper12 {
                val: XlVal12 { w: 0 },
                xltype: XLTYPE_NIL,
            },
            CellValue::Number(n) => XlOper12 {
                val: XlVal12 { num: *n },
                xltype: XLTYPE_NUM,
            },
            CellValue::Text(s) => {
                let ptr = self.alloc_u16_xlstr(s);
                XlOper12 {
                    val: XlVal12 { str_ptr: ptr },
                    xltype: XLTYPE_STR,
                }
            }
            CellValue::Bool(b) => XlOper12 {
                val: XlVal12 {
                    xbool: i32::from(*b),
                },
                xltype: XLTYPE_BOOL,
            },
            CellValue::Error(e) => XlOper12 {
                val: XlVal12 {
                    err: excel_err_to_xlerr(*e),
                },
                xltype: XLTYPE_ERR,
            },
        }
    }

    fn grid_to_xloper12_multi(&mut self, rows: &[Vec<CellValue>]) -> Result<XlOper12, ExcelError> {
        let r_cnt = rows.len();
        let c_cnt = rows.first().map_or(0, Vec::len);
        if r_cnt == 0 || c_cnt == 0 {
            return Err(ExcelError::Value);
        }
        let mut flat = Vec::with_capacity(r_cnt * c_cnt);
        for row in rows {
            for cell in row {
                flat.push(self.cell_to_xloper12(cell));
            }
        }
        let idx = self.multi12_bufs.len();
        self.multi12_bufs.push(flat);
        let ptr = self.multi12_bufs[idx].as_mut_ptr();
        Ok(XlOper12 {
            val: XlVal12 {
                array: XlArray12 {
                    lparray: ptr,
                    rows: r_cnt as i32,
                    columns: c_cnt as i32,
                },
            },
            xltype: XLTYPE_MULTI,
        })
    }

    fn build_xloper4(
        &mut self,
        val_opt: Option<&EvalValue>,
        coerce_refs: bool,
        ctx: &EvalContext<'_>,
    ) -> Result<XlOper, ExcelError> {
        let Some(val) = val_opt else {
            return Ok(XlOper {
                val: XlVal { w: 0 },
                xltype: XLTYPE_MISSING as u16,
            });
        };
        match val {
            EvalValue::Missing => Ok(XlOper {
                val: XlVal { w: 0 },
                xltype: XLTYPE_MISSING as u16,
            }),
            EvalValue::Scalar(cv) => Ok(self.cell_to_xloper4(cv)),
            EvalValue::Array(rows) => self.grid_to_xloper4_multi(rows),
            EvalValue::Ref(r) => {
                if r.areas.len() == 1 && r.areas[0].sheet_indices.len() == 1 {
                    let area = &r.areas[0];
                    if coerce_refs && area.min_row == area.max_row && area.min_col == area.max_col {
                        let cv =
                            ctx.get_cell_value(area.sheet_indices[0], area.min_row, area.min_col);
                        return Ok(self.cell_to_xloper4(&cv));
                    }
                    if !coerce_refs && area.sheet_indices[0] == ctx.origin_sheet_idx {
                        return Ok(XlOper {
                            val: XlVal {
                                sref: XlSRef {
                                    count: 1,
                                    ref_: XlRef {
                                        rw_first: area.min_row.min(u16::MAX as u32) as u16,
                                        rw_last: area.max_row.min(u16::MAX as u32) as u16,
                                        col_first: area.min_col.min(u8::MAX as u16) as u8,
                                        col_last: area.max_col.min(u8::MAX as u16) as u8,
                                    },
                                },
                            },
                            xltype: XLTYPE_SREF as u16,
                        });
                    }
                }
                let grid = eval_to_array_grid(val.clone(), ctx)?;
                self.grid_to_xloper4_multi(&grid)
            }
            EvalValue::RefArray { .. } | EvalValue::Lambda(_) => Err(ExcelError::Value),
        }
    }

    fn cell_to_xloper4(&mut self, cv: &CellValue) -> XlOper {
        match cv {
            CellValue::Empty => XlOper {
                val: XlVal { w: 0 },
                xltype: XLTYPE_NIL as u16,
            },
            CellValue::Number(n) => XlOper {
                val: XlVal { num: *n },
                xltype: XLTYPE_NUM as u16,
            },
            CellValue::Text(s) => {
                let ptr = self.alloc_u8_xlstr(s);
                XlOper {
                    val: XlVal { str_ptr: ptr },
                    xltype: XLTYPE_STR as u16,
                }
            }
            CellValue::Bool(b) => XlOper {
                val: XlVal {
                    xbool: u16::from(*b),
                },
                xltype: XLTYPE_BOOL as u16,
            },
            CellValue::Error(e) => XlOper {
                val: XlVal {
                    err: excel_err_to_xlerr(*e) as u16,
                },
                xltype: XLTYPE_ERR as u16,
            },
        }
    }

    fn grid_to_xloper4_multi(&mut self, rows: &[Vec<CellValue>]) -> Result<XlOper, ExcelError> {
        let r_cnt = rows.len();
        let c_cnt = rows.first().map_or(0, Vec::len);
        if r_cnt == 0 || c_cnt == 0 {
            return Err(ExcelError::Value);
        }
        let mut flat = Vec::with_capacity(r_cnt * c_cnt);
        for row in rows {
            for cell in row {
                flat.push(self.cell_to_xloper4(cell));
            }
        }
        let idx = self.multi4_bufs.len();
        self.multi4_bufs.push(flat);
        let ptr = self.multi4_bufs[idx].as_mut_ptr();
        Ok(XlOper {
            val: XlVal {
                array: XlArray {
                    lparray: ptr,
                    rows: r_cnt as u16,
                    columns: c_cnt as u16,
                },
            },
            xltype: XLTYPE_MULTI as u16,
        })
    }

    fn scalar_from_eval(val_opt: Option<&EvalValue>, ctx: &EvalContext<'_>) -> CellValue {
        let Some(v) = val_opt else {
            return CellValue::Empty;
        };
        match v {
            EvalValue::Missing => CellValue::Empty,
            EvalValue::Scalar(cv) => cv.clone(),
            EvalValue::Array(rows) => rows
                .first()
                .and_then(|r| r.first())
                .cloned()
                .unwrap_or(CellValue::Empty),
            EvalValue::Ref(r) => {
                if let Some(area) = r.areas.first() {
                    if let Some(&s_idx) = area.sheet_indices.first() {
                        return ctx.get_cell_value(s_idx, area.min_row, area.min_col);
                    }
                }
                CellValue::Error(ExcelError::Value)
            }
            EvalValue::RefArray { .. } | EvalValue::Lambda(_) => {
                CellValue::Error(ExcelError::Value)
            }
        }
    }

    fn marshal_arg(
        &mut self,
        ptype: XllParamType,
        val_opt: Option<&EvalValue>,
        ctx: &EvalContext<'_>,
    ) -> Result<ArgSlot, ExcelError> {
        match ptype {
            XllParamType::DoubleVal => {
                let cv = Self::scalar_from_eval(val_opt, ctx);
                let n = coerce_to_number(&cv)?;
                Ok(ArgSlot::Float64(n))
            }
            XllParamType::DoublePtr => {
                let cv = Self::scalar_from_eval(val_opt, ctx);
                let n = coerce_to_number(&cv)?;
                let bx = Box::new(n);
                let ptr = bx.as_ref() as *const f64;
                self.f64_boxes.push(BoxedSlot { _slot: bx });
                Ok(ArgSlot::U64(ptr as usize as u64))
            }
            XllParamType::I16Val | XllParamType::U16Val => {
                let cv = Self::scalar_from_eval(val_opt, ctx);
                let n = coerce_to_number(&cv)?;
                Ok(ArgSlot::U64((n.trunc() as i32 as i16 as u16) as u64))
            }
            XllParamType::I32Val => {
                let cv = Self::scalar_from_eval(val_opt, ctx);
                let n = coerce_to_number(&cv)?;
                Ok(ArgSlot::U64((n.trunc() as i32 as u32) as u64))
            }
            XllParamType::I32Ptr => {
                let cv = Self::scalar_from_eval(val_opt, ctx);
                let n = coerce_to_number(&cv)? as i32;
                let bx = Box::new(n);
                let ptr = bx.as_ref() as *const i32;
                self.i32_boxes.push(BoxedSlot { _slot: bx });
                Ok(ArgSlot::U64(ptr as usize as u64))
            }
            XllParamType::BoolVal => {
                let cv = Self::scalar_from_eval(val_opt, ctx);
                let b = coerce_to_bool(&cv)?;
                Ok(ArgSlot::U64(u64::from(b)))
            }
            XllParamType::BoolPtr => {
                let cv = Self::scalar_from_eval(val_opt, ctx);
                let b = coerce_to_bool(&cv)?;
                let bx = Box::new(i16::from(b));
                let ptr = bx.as_ref() as *const i16;
                self.i16_boxes.push(BoxedSlot { _slot: bx });
                Ok(ArgSlot::U64(ptr as usize as u64))
            }
            XllParamType::I16Ptr => {
                let cv = Self::scalar_from_eval(val_opt, ctx);
                let n = coerce_to_number(&cv)? as i16;
                let bx = Box::new(n);
                let ptr = bx.as_ref() as *const i16;
                self.i16_boxes.push(BoxedSlot { _slot: bx });
                Ok(ArgSlot::U64(ptr as usize as u64))
            }
            XllParamType::CStrAnsi => {
                let cv = Self::scalar_from_eval(val_opt, ctx);
                let s = coerce_to_text(&cv)?;
                let (ptr, _) = self.alloc_u8_cstr(&s, 0);
                Ok(ArgSlot::U64(ptr as usize as u64))
            }
            XllParamType::CStrUtf16 => {
                let cv = Self::scalar_from_eval(val_opt, ctx);
                let s = coerce_to_text(&cv)?;
                let (ptr, _) = self.alloc_u16_cstr(&s, 0);
                Ok(ArgSlot::U64(ptr as usize as u64))
            }
            XllParamType::CStrAnsiMut => {
                let cv = Self::scalar_from_eval(val_opt, ctx);
                let s = coerce_to_text(&cv)?;
                let (ptr, idx) = self.alloc_u8_cstr(&s, 512);
                if self.in_place_mut_target.is_none() {
                    self.in_place_mut_target = Some((ptype, idx));
                }
                Ok(ArgSlot::U64(ptr as usize as u64))
            }
            XllParamType::CStrUtf16Mut => {
                let cv = Self::scalar_from_eval(val_opt, ctx);
                let s = coerce_to_text(&cv)?;
                let (ptr, idx) = self.alloc_u16_cstr(&s, 512);
                if self.in_place_mut_target.is_none() {
                    self.in_place_mut_target = Some((ptype, idx));
                }
                Ok(ArgSlot::U64(ptr as usize as u64))
            }
            XllParamType::PascalAnsi => {
                let cv = Self::scalar_from_eval(val_opt, ctx);
                let s = coerce_to_text(&cv)?;
                let ptr = self.alloc_u8_xlstr(&s);
                Ok(ArgSlot::U64(ptr as usize as u64))
            }
            XllParamType::PascalUtf16 => {
                let cv = Self::scalar_from_eval(val_opt, ctx);
                let s = coerce_to_text(&cv)?;
                let ptr = self.alloc_u16_xlstr(&s);
                Ok(ArgSlot::U64(ptr as usize as u64))
            }
            XllParamType::PascalAnsiMut => {
                let cv = Self::scalar_from_eval(val_opt, ctx);
                let s = coerce_to_text(&cv)?;
                let _ = self.alloc_u8_xlstr(&s);
                let idx = self.u8_bufs.len() - 1;
                if self.u8_bufs[idx].len() < 258 {
                    self.u8_bufs[idx].resize(258, 0);
                }
                if self.in_place_mut_target.is_none() {
                    self.in_place_mut_target = Some((ptype, idx));
                }
                Ok(ArgSlot::U64(self.u8_bufs[idx].as_mut_ptr() as usize as u64))
            }
            XllParamType::PascalUtf16Mut => {
                let cv = Self::scalar_from_eval(val_opt, ctx);
                let s = coerce_to_text(&cv)?;
                let _ = self.alloc_u16_xlstr(&s);
                let idx = self.u16_bufs.len() - 1;
                if self.u16_bufs[idx].len() < 514 {
                    self.u16_bufs[idx].resize(514, 0);
                }
                if self.in_place_mut_target.is_none() {
                    self.in_place_mut_target = Some((ptype, idx));
                }
                Ok(ArgSlot::U64(self.u16_bufs[idx].as_mut_ptr() as usize as u64))
            }
            XllParamType::Fp12 => {
                let grid = match val_opt {
                    Some(v) => eval_to_array_grid(v.clone(), ctx)?,
                    None => return Err(ExcelError::Value),
                };
                let r_cnt = grid.len() as i32;
                let c_cnt = grid.first().map_or(0, Vec::len) as i32;
                let mut bytes = Vec::with_capacity(8 + grid.len() * grid[0].len() * 8);
                bytes.extend_from_slice(&r_cnt.to_le_bytes());
                bytes.extend_from_slice(&c_cnt.to_le_bytes());
                for row in grid {
                    for cell in row {
                        let n = coerce_to_number(&cell)?;
                        bytes.extend_from_slice(&n.to_le_bytes());
                    }
                }
                let idx = self.fp_bufs.len();
                self.fp_bufs.push(bytes);
                let ptr = self.fp_bufs[idx].as_mut_ptr() as *const XlFp12;
                Ok(ArgSlot::U64(ptr as usize as u64))
            }
            XllParamType::Fp4 => {
                let grid = match val_opt {
                    Some(v) => eval_to_array_grid(v.clone(), ctx)?,
                    None => return Err(ExcelError::Value),
                };
                let r_cnt = grid.len() as u16;
                let c_cnt = grid.first().map_or(0, Vec::len) as u16;
                let mut bytes = Vec::with_capacity(8 + grid.len() * grid[0].len() * 8);
                bytes.extend_from_slice(&r_cnt.to_le_bytes());
                bytes.extend_from_slice(&c_cnt.to_le_bytes());
                bytes.extend_from_slice(&0u32.to_le_bytes()); // alignment before f64[1] in C struct
                for row in grid {
                    for cell in row {
                        let n = coerce_to_number(&cell)?;
                        bytes.extend_from_slice(&n.to_le_bytes());
                    }
                }
                let idx = self.fp_bufs.len();
                self.fp_bufs.push(bytes);
                let ptr = self.fp_bufs[idx].as_mut_ptr() as *const XlFp;
                Ok(ArgSlot::U64(ptr as usize as u64))
            }
            XllParamType::XlOper12Val | XllParamType::AsyncHandle => {
                let op = self.build_xloper12(val_opt, true, ctx)?;
                let bx = Box::new(op);
                let ptr = bx.as_ref() as *const XlOper12 as usize as u64;
                self.opers12.push(BoxedSlot { _slot: bx });
                Ok(ArgSlot::U64(ptr))
            }
            XllParamType::XlOper12Ref => {
                let op = self.build_xloper12(val_opt, false, ctx)?;
                let bx = Box::new(op);
                let ptr = bx.as_ref() as *const XlOper12 as usize as u64;
                self.opers12.push(BoxedSlot { _slot: bx });
                Ok(ArgSlot::U64(ptr))
            }
            XllParamType::XlOper4Val => {
                let op = self.build_xloper4(val_opt, true, ctx)?;
                let bx = Box::new(op);
                let ptr = bx.as_ref() as *const XlOper as usize as u64;
                self.opers4.push(BoxedSlot { _slot: bx });
                Ok(ArgSlot::U64(ptr))
            }
            XllParamType::XlOper4Ref => {
                let op = self.build_xloper4(val_opt, false, ctx)?;
                let bx = Box::new(op);
                let ptr = bx.as_ref() as *const XlOper as usize as u64;
                self.opers4.push(BoxedSlot { _slot: bx });
                Ok(ArgSlot::U64(ptr))
            }
            XllParamType::Void => Err(ExcelError::Value),
        }
    }
}

enum RawRet {
    F64(f64),
    U64(u64),
}

// Dispatches arbitrary combinations of Win64 ABI float/int register arguments (0..=4)
// plus 8-byte stack slots (args 4..16) cleanly without libffi or UB.
// SAFETY: Caller guarantees `fn_ptr` points to a valid exported function matching `sig` and `slots` hold valid ABI values/pointers.
unsafe fn invoke_win64_abi(fn_ptr: *const c_void, sig: &XllSignature, slots: &[ArgSlot]) -> RawRet {
    let ret_f64 = sig.return_type.is_win64_float_reg();
    let fmask = slots.iter().take(4).enumerate().fold(0u8, |acc, (idx, s)| {
        if matches!(s, ArgSlot::Float64(_)) {
            acc | (1 << idx)
        } else {
            acc
        }
    });
    let f = |i: usize| -> f64 {
        match slots[i] {
            ArgSlot::Float64(v) => v,
            ArgSlot::U64(u) => f64::from_bits(u),
        }
    };
    let u = |i: usize| -> u64 {
        match slots[i] {
            ArgSlot::U64(v) => v,
            ArgSlot::Float64(v) => v.to_bits(),
        }
    };

    macro_rules! call_0 {
        ($fn_ptr:expr) => {
            if ret_f64 {
                // SAFETY: `fn_ptr` arity 0 float-return validated by `XllSignature`.
                let fp: unsafe extern "C" fn() -> f64 = std::mem::transmute($fn_ptr);
                RawRet::F64(fp())
            } else {
                // SAFETY: `fn_ptr` arity 0 gpr-return validated by `XllSignature`.
                let fp: unsafe extern "C" fn() -> u64 = std::mem::transmute($fn_ptr);
                RawRet::U64(fp())
            }
        };
    }

    macro_rules! call_1 {
        ($t0:ty, $a0:expr) => {
            if ret_f64 {
                // SAFETY: `fn_ptr` arity 1 float-return validated by `XllSignature`.
                let fp: unsafe extern "C" fn($t0) -> f64 = std::mem::transmute(fn_ptr);
                RawRet::F64(fp($a0))
            } else {
                // SAFETY: `fn_ptr` arity 1 gpr-return validated by `XllSignature`.
                let fp: unsafe extern "C" fn($t0) -> u64 = std::mem::transmute(fn_ptr);
                RawRet::U64(fp($a0))
            }
        };
    }

    macro_rules! call_2 {
        ($t0:ty, $a0:expr, $t1:ty, $a1:expr) => {
            if ret_f64 {
                // SAFETY: `fn_ptr` arity 2 float-return validated by `XllSignature`.
                let fp: unsafe extern "C" fn($t0, $t1) -> f64 = std::mem::transmute(fn_ptr);
                RawRet::F64(fp($a0, $a1))
            } else {
                // SAFETY: `fn_ptr` arity 2 gpr-return validated by `XllSignature`.
                let fp: unsafe extern "C" fn($t0, $t1) -> u64 = std::mem::transmute(fn_ptr);
                RawRet::U64(fp($a0, $a1))
            }
        };
    }

    macro_rules! call_3 {
        ($t0:ty, $a0:expr, $t1:ty, $a1:expr, $t2:ty, $a2:expr) => {
            if ret_f64 {
                // SAFETY: `fn_ptr` arity 3 float-return validated by `XllSignature`.
                let fp: unsafe extern "C" fn($t0, $t1, $t2) -> f64 = std::mem::transmute(fn_ptr);
                RawRet::F64(fp($a0, $a1, $a2))
            } else {
                // SAFETY: `fn_ptr` arity 3 gpr-return validated by `XllSignature`.
                let fp: unsafe extern "C" fn($t0, $t1, $t2) -> u64 = std::mem::transmute(fn_ptr);
                RawRet::U64(fp($a0, $a1, $a2))
            }
        };
    }

    macro_rules! call_4_plus {
        ($t0:ty, $a0:expr, $t1:ty, $a1:expr, $t2:ty, $a2:expr, $t3:ty, $a3:expr $(, $tn:ty, $an:expr)*) => {
            if ret_f64 {
                // SAFETY: `fn_ptr` arity >= 4 float-return validated by `XllSignature`.
                let fp: unsafe extern "C" fn($t0, $t1, $t2, $t3 $(, $tn)*) -> f64 = std::mem::transmute(fn_ptr);
                RawRet::F64(fp($a0, $a1, $a2, $a3 $(, $an)*))
            } else {
                // SAFETY: `fn_ptr` arity >= 4 gpr-return validated by `XllSignature`.
                let fp: unsafe extern "C" fn($t0, $t1, $t2, $t3 $(, $tn)*) -> u64 = std::mem::transmute(fn_ptr);
                RawRet::U64(fp($a0, $a1, $a2, $a3 $(, $an)*))
            }
        };
    }

    macro_rules! dispatch_4_mask {
        ($m:ident, $($extra_ty:ty, $extra_val:expr),*) => {
            match $m {
                0b0000 => call_4_plus!(u64, u(0), u64, u(1), u64, u(2), u64, u(3) $(, $extra_ty, $extra_val)*),
                0b0001 => call_4_plus!(f64, f(0), u64, u(1), u64, u(2), u64, u(3) $(, $extra_ty, $extra_val)*),
                0b0010 => call_4_plus!(u64, u(0), f64, f(1), u64, u(2), u64, u(3) $(, $extra_ty, $extra_val)*),
                0b0011 => call_4_plus!(f64, f(0), f64, f(1), u64, u(2), u64, u(3) $(, $extra_ty, $extra_val)*),
                0b0100 => call_4_plus!(u64, u(0), u64, u(1), f64, f(2), u64, u(3) $(, $extra_ty, $extra_val)*),
                0b0101 => call_4_plus!(f64, f(0), u64, u(1), f64, f(2), u64, u(3) $(, $extra_ty, $extra_val)*),
                0b0110 => call_4_plus!(u64, u(0), f64, f(1), f64, f(2), u64, u(3) $(, $extra_ty, $extra_val)*),
                0b0111 => call_4_plus!(f64, f(0), f64, f(1), f64, f(2), u64, u(3) $(, $extra_ty, $extra_val)*),
                0b1000 => call_4_plus!(u64, u(0), u64, u(1), u64, u(2), f64, f(3) $(, $extra_ty, $extra_val)*),
                0b1001 => call_4_plus!(f64, f(0), u64, u(1), u64, u(2), f64, f(3) $(, $extra_ty, $extra_val)*),
                0b1010 => call_4_plus!(u64, u(0), f64, f(1), u64, u(2), f64, f(3) $(, $extra_ty, $extra_val)*),
                0b1011 => call_4_plus!(f64, f(0), f64, f(1), u64, u(2), f64, f(3) $(, $extra_ty, $extra_val)*),
                0b1100 => call_4_plus!(u64, u(0), u64, u(1), f64, f(2), f64, f(3) $(, $extra_ty, $extra_val)*),
                0b1101 => call_4_plus!(f64, f(0), u64, u(1), f64, f(2), f64, f(3) $(, $extra_ty, $extra_val)*),
                0b1110 => call_4_plus!(u64, u(0), f64, f(1), f64, f(2), f64, f(3) $(, $extra_ty, $extra_val)*),
                _      => call_4_plus!(f64, f(0), f64, f(1), f64, f(2), f64, f(3) $(, $extra_ty, $extra_val)*),
            }
        };
    }

    match slots.len() {
        0 => call_0!(fn_ptr),
        1 => match fmask {
            0b0001 => call_1!(f64, f(0)),
            _ => call_1!(u64, u(0)),
        },
        2 => match fmask {
            0b0000 => call_2!(u64, u(0), u64, u(1)),
            0b0001 => call_2!(f64, f(0), u64, u(1)),
            0b0010 => call_2!(u64, u(0), f64, f(1)),
            _ => call_2!(f64, f(0), f64, f(1)),
        },
        3 => match fmask {
            0b0000 => call_3!(u64, u(0), u64, u(1), u64, u(2)),
            0b0001 => call_3!(f64, f(0), u64, u(1), u64, u(2)),
            0b0010 => call_3!(u64, u(0), f64, f(1), u64, u(2)),
            0b0011 => call_3!(f64, f(0), f64, f(1), u64, u(2)),
            0b0100 => call_3!(u64, u(0), u64, u(1), f64, f(2)),
            0b0101 => call_3!(f64, f(0), u64, u(1), f64, f(2)),
            0b0110 => call_3!(u64, u(0), f64, f(1), f64, f(2)),
            _ => call_3!(f64, f(0), f64, f(1), f64, f(2)),
        },
        4 => dispatch_4_mask!(fmask,),
        5 => dispatch_4_mask!(fmask, u64, u(4)),
        6 => dispatch_4_mask!(fmask, u64, u(4), u64, u(5)),
        7 => dispatch_4_mask!(fmask, u64, u(4), u64, u(5), u64, u(6)),
        8 => dispatch_4_mask!(fmask, u64, u(4), u64, u(5), u64, u(6), u64, u(7)),
        9 => dispatch_4_mask!(fmask, u64, u(4), u64, u(5), u64, u(6), u64, u(7), u64, u(8)),
        10 => dispatch_4_mask!(
            fmask,
            u64,
            u(4),
            u64,
            u(5),
            u64,
            u(6),
            u64,
            u(7),
            u64,
            u(8),
            u64,
            u(9)
        ),
        11 => dispatch_4_mask!(
            fmask,
            u64,
            u(4),
            u64,
            u(5),
            u64,
            u(6),
            u64,
            u(7),
            u64,
            u(8),
            u64,
            u(9),
            u64,
            u(10)
        ),
        12 => dispatch_4_mask!(
            fmask,
            u64,
            u(4),
            u64,
            u(5),
            u64,
            u(6),
            u64,
            u(7),
            u64,
            u(8),
            u64,
            u(9),
            u64,
            u(10),
            u64,
            u(11)
        ),
        13 => dispatch_4_mask!(
            fmask,
            u64,
            u(4),
            u64,
            u(5),
            u64,
            u(6),
            u64,
            u(7),
            u64,
            u(8),
            u64,
            u(9),
            u64,
            u(10),
            u64,
            u(11),
            u64,
            u(12)
        ),
        14 => dispatch_4_mask!(
            fmask,
            u64,
            u(4),
            u64,
            u(5),
            u64,
            u(6),
            u64,
            u(7),
            u64,
            u(8),
            u64,
            u(9),
            u64,
            u(10),
            u64,
            u(11),
            u64,
            u(12),
            u64,
            u(13)
        ),
        15 => dispatch_4_mask!(
            fmask,
            u64,
            u(4),
            u64,
            u(5),
            u64,
            u(6),
            u64,
            u(7),
            u64,
            u(8),
            u64,
            u(9),
            u64,
            u(10),
            u64,
            u(11),
            u64,
            u(12),
            u64,
            u(13),
            u64,
            u(14)
        ),
        _ => dispatch_4_mask!(
            fmask,
            u64,
            u(4),
            u64,
            u(5),
            u64,
            u(6),
            u64,
            u(7),
            u64,
            u(8),
            u64,
            u(9),
            u64,
            u(10),
            u64,
            u(11),
            u64,
            u(12),
            u64,
            u(13),
            u64,
            u(14),
            u64,
            u(15)
        ),
    }
}

// SAFETY: Caller guarantees `raw` matches `sig.return_type`, pointers in `arena` remain valid, and optional `auto_free_*` belong to the loaded XLL.
unsafe fn convert_return_value(
    raw: RawRet,
    sig: &XllSignature,
    arena: &mut ArgArena,
    auto_free_12: Option<XlAutoFree12Fn>,
    auto_free_4: Option<XlAutoFreeFn>,
    origin_sheet_idx: usize,
) -> EvalValue {
    let RawRet::U64(bits) = raw else {
        let RawRet::F64(v) = raw else {
            // P42-M01: explicit error fallback instead of panic macro.
            return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
        };
        return if v.is_finite() {
            EvalValue::Scalar(CellValue::Number(v))
        } else {
            EvalValue::Scalar(CellValue::Error(ExcelError::Num))
        };
    };

    match sig.return_type {
        XllParamType::DoubleVal => EvalValue::Scalar(CellValue::Error(ExcelError::Value)),
        XllParamType::DoublePtr => {
            let p = bits as usize as *const f64;
            if p.is_null() {
                EvalValue::Scalar(CellValue::Error(ExcelError::Value))
            } else {
                EvalValue::Scalar(CellValue::Number(*p))
            }
        }
        XllParamType::I16Val | XllParamType::I16Ptr => {
            let val = if sig.return_type == XllParamType::I16Ptr {
                let p = bits as usize as *const i16;
                if p.is_null() {
                    return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
                }
                *p as f64
            } else {
                (bits as u16 as i16) as f64
            };
            EvalValue::Scalar(CellValue::Number(val))
        }
        XllParamType::U16Val => EvalValue::Scalar(CellValue::Number((bits as u16) as f64)),
        XllParamType::I32Val | XllParamType::I32Ptr => {
            let val = if sig.return_type == XllParamType::I32Ptr {
                let p = bits as usize as *const i32;
                if p.is_null() {
                    return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
                }
                *p as f64
            } else {
                (bits as u32 as i32) as f64
            };
            EvalValue::Scalar(CellValue::Number(val))
        }
        XllParamType::BoolVal | XllParamType::BoolPtr => {
            let b = if sig.return_type == XllParamType::BoolPtr {
                let p = bits as usize as *const i16;
                if p.is_null() {
                    return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
                }
                *p != 0
            } else {
                (bits as u16) != 0
            };
            EvalValue::Scalar(CellValue::Bool(b))
        }
        XllParamType::CStrAnsi | XllParamType::CStrAnsiMut => {
            let p = bits as usize as *const u8;
            if p.is_null() {
                EvalValue::Scalar(CellValue::Error(ExcelError::Value))
            } else {
                EvalValue::Scalar(CellValue::Text(read_cstr8(p)))
            }
        }
        XllParamType::CStrUtf16 | XllParamType::CStrUtf16Mut => {
            let p = bits as usize as *const u16;
            if p.is_null() {
                EvalValue::Scalar(CellValue::Error(ExcelError::Value))
            } else {
                EvalValue::Scalar(CellValue::Text(read_cstr16(p)))
            }
        }
        XllParamType::PascalAnsi | XllParamType::PascalAnsiMut => {
            let p = bits as usize as *const u8;
            if p.is_null() {
                EvalValue::Scalar(CellValue::Error(ExcelError::Value))
            } else {
                EvalValue::Scalar(CellValue::Text(read_xlstr4(p)))
            }
        }
        XllParamType::PascalUtf16 | XllParamType::PascalUtf16Mut => {
            let p = bits as usize as *const u16;
            if p.is_null() {
                EvalValue::Scalar(CellValue::Error(ExcelError::Value))
            } else {
                EvalValue::Scalar(CellValue::Text(read_xlstr12(p)))
            }
        }
        XllParamType::Fp12 => {
            let p = bits as usize as *const XlFp12;
            if p.is_null() || (*p).rows <= 0 || (*p).columns <= 0 {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
            }
            let r_cnt = (*p).rows as usize;
            let c_cnt = (*p).columns as usize;
            let slice = std::slice::from_raw_parts((*p).array.as_ptr(), r_cnt * c_cnt);
            let grid = slice
                .chunks_exact(c_cnt)
                .map(|row| row.iter().map(|&n| CellValue::Number(n)).collect())
                .collect();
            EvalValue::Array(grid)
        }
        XllParamType::Fp4 => {
            let p = bits as usize as *const XlFp;
            if p.is_null() || (*p).rows == 0 || (*p).columns == 0 {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
            }
            let r_cnt = (*p).rows as usize;
            let c_cnt = (*p).columns as usize;
            let slice = std::slice::from_raw_parts((*p).array.as_ptr(), r_cnt * c_cnt);
            let grid = slice
                .chunks_exact(c_cnt)
                .map(|row| row.iter().map(|&n| CellValue::Number(n)).collect())
                .collect();
            EvalValue::Array(grid)
        }
        XllParamType::XlOper12Val | XllParamType::XlOper12Ref | XllParamType::AsyncHandle => {
            let p = bits as usize as *mut XlOper12;
            if p.is_null() {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
            }
            let val = xloper12_to_eval_value(p, 0, origin_sheet_idx);
            if ((*p).xltype & XLBIT_DLL_FREE) != 0 {
                if let Some(free12) = auto_free_12 {
                    free12(p);
                }
            }
            val
        }
        XllParamType::XlOper4Val | XllParamType::XlOper4Ref => {
            let p = bits as usize as *mut XlOper;
            if p.is_null() {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
            }
            let val = xloper4_to_eval_value(p, 0, origin_sheet_idx);
            if (((*p).xltype as u32) & XLBIT_DLL_FREE) != 0 {
                if let Some(free4) = auto_free_4 {
                    free4(p);
                }
            }
            val
        }
        XllParamType::Void => match arena.in_place_mut_target {
            Some((XllParamType::CStrAnsiMut, idx)) => {
                EvalValue::Scalar(CellValue::Text(read_cstr8(arena.u8_bufs[idx].as_ptr())))
            }
            Some((XllParamType::CStrUtf16Mut, idx)) => {
                EvalValue::Scalar(CellValue::Text(read_cstr16(arena.u16_bufs[idx].as_ptr())))
            }
            Some((XllParamType::PascalAnsiMut, idx)) => {
                EvalValue::Scalar(CellValue::Text(read_xlstr4(arena.u8_bufs[idx].as_ptr())))
            }
            Some((XllParamType::PascalUtf16Mut, idx)) => {
                EvalValue::Scalar(CellValue::Text(read_xlstr12(arena.u16_bufs[idx].as_ptr())))
            }
            _ => EvalValue::Scalar(CellValue::Empty),
        },
    }
}

struct ActiveXllSession {
    addin_path: String,
    functions: Vec<XllFunctionSpec>,
    workbook: Option<*const Workbook>,
    origin_sheet_idx: usize,
    origin_coord: CellCoord,
    next_reg_id: u32,
}

impl ActiveXllSession {
    fn for_addin(path: &str) -> Self {
        Self {
            addin_path: path.to_string(),
            functions: Vec::new(),
            workbook: None,
            origin_sheet_idx: 0,
            origin_coord: CellCoord { row: 0, col: 0 },
            next_reg_id: 1,
        }
    }
}

thread_local! {
    static ACTIVE_SESSIONS: std::cell::RefCell<Vec<ActiveXllSession>> = const { std::cell::RefCell::new(Vec::new()) };
}

struct ActiveSessionGuard {
    active: bool,
}

impl ActiveSessionGuard {
    fn push(sess: ActiveXllSession) -> Self {
        ACTIVE_SESSIONS.with(|s| s.borrow_mut().push(sess));
        Self { active: true }
    }

    fn pop(mut self) -> Option<ActiveXllSession> {
        self.active = false;
        ACTIVE_SESSIONS.with(|s| s.borrow_mut().pop())
    }
}

impl Drop for ActiveSessionGuard {
    fn drop(&mut self) {
        if self.active {
            ACTIVE_SESSIONS.with(|s| {
                let _ = s.borrow_mut().pop();
            });
        }
    }
}

fn with_current_session<R>(f: impl FnOnce(Option<&mut ActiveXllSession>) -> R) -> R {
    ACTIVE_SESSIONS.with(|s| {
        let mut guard = s.borrow_mut();
        f(guard.last_mut())
    })
}

// SAFETY: `rgp_oper` points to `coper` valid `*mut XlOper12` entries and `res` (if non-null) is writable for `XlOper12`.
unsafe fn handle_xl_callback_12(
    xlfn: i32,
    coper: i32,
    rgp_oper: *mut *mut XlOper12,
    res: *mut XlOper12,
) -> i32 {
    if !(0..=255).contains(&coper) {
        return XLRET_INV_COUNT;
    }
    let args: &[*mut XlOper12] = if coper == 0 || rgp_oper.is_null() {
        &[]
    } else {
        std::slice::from_raw_parts(rgp_oper, coper as usize)
    };

    if xlfn == XL_FREE {
        for &p in args {
            free_host_xloper12(p);
        }
        if !res.is_null() {
            *res = XlOper12::default();
        }
        return XLRET_SUCCESS;
    }

    if u32::try_from(xlfn)
        .is_ok_and(crate::formula::excel_formula_xll_calc::xll_fn_bypasses_fpu_guard)
    {
        if !res.is_null() {
            *res = XlOper12 {
                val: XlVal12 { xbool: 1 },
                xltype: XLTYPE_BOOL,
            };
        }
        return XLRET_SUCCESS;
    }

    if xlfn == XL_STACK {
        if !res.is_null() {
            *res = XlOper12 {
                val: XlVal12 { num: 65536.0 },
                xltype: XLTYPE_NUM,
            };
        }
        return XLRET_SUCCESS;
    }

    if xlfn == XL_GET_INST || xlfn == XL_GET_HWND {
        if !res.is_null() {
            *res = XlOper12 {
                val: XlVal12 { w: 1 },
                xltype: XLTYPE_INT,
            };
        }
        return XLRET_SUCCESS;
    }

    with_current_session(|sess_opt| match xlfn {
        XL_GET_NAME => {
            let path = sess_opt
                .as_ref()
                .map(|s| s.addin_path.as_str())
                .unwrap_or("");
            if !res.is_null() {
                *res = alloc_host_xlstr12(path);
            }
            XLRET_SUCCESS
        }
        XLF_CALLER => {
            let Some(sess) = sess_opt else {
                if !res.is_null() {
                    *res = XlOper12 {
                        val: XlVal12 { err: XLERR_REF },
                        xltype: XLTYPE_ERR,
                    };
                }
                return XLRET_SUCCESS;
            };
            if !res.is_null() {
                if sess.workbook.is_some() {
                    *res = XlOper12 {
                        val: XlVal12 {
                            sref: XlSRef12 {
                                count: 1,
                                ref_: XlRef12 {
                                    rw_first: sess.origin_coord.row as i32,
                                    rw_last: sess.origin_coord.row as i32,
                                    col_first: sess.origin_coord.col as i32,
                                    col_last: sess.origin_coord.col as i32,
                                },
                            },
                        },
                        xltype: XLTYPE_SREF,
                    };
                } else {
                    *res = XlOper12 {
                        val: XlVal12 { err: XLERR_REF },
                        xltype: XLTYPE_ERR,
                    };
                }
            }
            XLRET_SUCCESS
        }
        XL_SHEET_NM => {
            let wb_name = "Book1";
            let sheet_name = sess_opt
                .as_ref()
                .and_then(|s| {
                    s.workbook
                        .map(|wb| (&*wb).sheet_by_index(s.origin_sheet_idx).name())
                })
                .unwrap_or("Sheet1");
            if !res.is_null() {
                *res = alloc_host_xlstr12(&format!("[{wb_name}]{sheet_name}"));
            }
            XLRET_SUCCESS
        }
        XL_COERCE => {
            if args.is_empty() || args[0].is_null() {
                return XLRET_INV_XLOPER;
            }
            let src = &*args[0];
            let target_type = args
                .get(1)
                .and_then(|&p| (!p.is_null()).then(|| *p))
                .and_then(|op| match op.xltype & XLTYPE_BASE_MASK {
                    XLTYPE_INT => Some(op.val.w as u32),
                    XLTYPE_NUM => Some(op.val.num as u32),
                    _ => None,
                })
                .unwrap_or(0);
            let out_op = coerce_xloper12(src, target_type, sess_opt.as_deref());
            if !res.is_null() {
                *res = out_op;
            }
            XLRET_SUCCESS
        }
        XLF_REGISTER => {
            let Some(sess) = sess_opt else {
                return XLRET_INV_XLFN;
            };
            register_function_12(args, sess, res)
        }
        XLF_UNREGISTER => {
            if let Some(sess) = sess_opt {
                if let Some(&first) = args.first() {
                    if !first.is_null() {
                        let base = (*first).xltype & XLTYPE_BASE_MASK;
                        if base == XLTYPE_NUM || base == XLTYPE_INT {
                            let id = if base == XLTYPE_INT {
                                (*first).val.w as u32
                            } else {
                                (*first).val.num as u32
                            };
                            sess.functions.retain(|f| f.reg_id != id);
                        } else if base == XLTYPE_STR {
                            let nm = read_xlstr12((*first).val.str_ptr);
                            sess.functions.retain(|f| !f.name.eq_ignore_ascii_case(&nm));
                        }
                    }
                }
            }
            if !res.is_null() {
                *res = XlOper12 {
                    val: XlVal12 { xbool: 1 },
                    xltype: XLTYPE_BOOL,
                };
            }
            XLRET_SUCCESS
        }
        _ => XLRET_INV_XLFN,
    })
}

// SAFETY: Elements of `args` up to `idx` must be valid null or dereferenceable `*mut XlOper12` pointers.
unsafe fn read_op12_opt_str(args: &[*mut XlOper12], idx: usize) -> Option<String> {
    let p = *args.get(idx)?;
    if p.is_null() {
        return None;
    }
    let base = (*p).xltype & XLTYPE_BASE_MASK;
    if base == XLTYPE_STR {
        let s = read_xlstr12((*p).val.str_ptr);
        if s.is_empty() {
            None
        } else {
            Some(s)
        }
    } else {
        None
    }
}

// SAFETY: `args` pointers follow `xlfRegister` `XLOPER12` contract and `res` (if non-null) is writable.
unsafe fn register_function_12(
    args: &[*mut XlOper12],
    sess: &mut ActiveXllSession,
    res: *mut XlOper12,
) -> i32 {
    if args.len() < 3 {
        return XLRET_INV_COUNT;
    }
    let Some(export_symbol) = read_op12_opt_str(args, 1) else {
        if !res.is_null() {
            *res = XlOper12 {
                val: XlVal12 { err: XLERR_VALUE },
                xltype: XLTYPE_ERR,
            };
        }
        return XLRET_INV_XLOPER;
    };
    let Some(type_text) = read_op12_opt_str(args, 2) else {
        if !res.is_null() {
            *res = XlOper12 {
                val: XlVal12 { err: XLERR_VALUE },
                xltype: XLTYPE_ERR,
            };
        }
        return XLRET_INV_XLOPER;
    };
    let Ok(signature) = parse_xll_type_text(&type_text) else {
        if !res.is_null() {
            *res = XlOper12 {
                val: XlVal12 { err: XLERR_VALUE },
                xltype: XLTYPE_ERR,
            };
        }
        return XLRET_INV_XLOPER;
    };

    let fn_name = read_op12_opt_str(args, 3).unwrap_or_else(|| export_symbol.clone());
    let arg_names = read_op12_opt_str(args, 4)
        .map(|s| {
            s.split(',')
                .map(|a| a.trim().to_string())
                .filter(|a| !a.is_empty())
                .collect()
        })
        .unwrap_or_default();
    let category = read_op12_opt_str(args, 6).unwrap_or_else(|| "User Defined".to_string());
    let help_text = read_op12_opt_str(args, 9).unwrap_or_default();

    let reg_id = sess.next_reg_id;
    sess.next_reg_id = sess.next_reg_id.saturating_add(1);

    let spec = XllFunctionSpec {
        reg_id,
        name: fn_name,
        export_symbol,
        type_text,
        arg_names,
        category,
        help_text,
        is_volatile: signature.is_volatile,
        is_thread_safe: signature.is_thread_safe,
        is_macro_sheet: signature.is_macro_sheet,
        signature,
    };
    sess.functions
        .retain(|f| !f.name.eq_ignore_ascii_case(&spec.name));
    sess.functions.push(spec);

    if !res.is_null() {
        *res = XlOper12 {
            val: XlVal12 { num: reg_id as f64 },
            xltype: XLTYPE_NUM,
        };
    }
    XLRET_SUCCESS
}

// SAFETY: `src` must contain valid union fields matching `src.xltype` and live `str_ptr`/`array` pointees.
unsafe fn coerce_xloper12(
    src: &XlOper12,
    target_mask: u32,
    sess_opt: Option<&ActiveXllSession>,
) -> XlOper12 {
    let base = src.xltype & XLTYPE_BASE_MASK;
    if base == XLTYPE_SREF || base == XLTYPE_REF {
        let Some(sess) = sess_opt else {
            return XlOper12 {
                val: XlVal12 { err: XLERR_REF },
                xltype: XLTYPE_ERR,
            };
        };
        let Some(wb_ptr) = sess.workbook else {
            return XlOper12 {
                val: XlVal12 { err: XLERR_REF },
                xltype: XLTYPE_ERR,
            };
        };
        let wb = &*wb_ptr;
        let r = if base == XLTYPE_SREF {
            src.val.sref.ref_
        } else {
            let mref = src.val.mref.lpmref;
            if mref.is_null() || (*mref).count == 0 {
                return XlOper12 {
                    val: XlVal12 { err: XLERR_REF },
                    xltype: XLTYPE_ERR,
                };
            }
            (*mref).reftbl[0]
        };
        if r.rw_first < 0 || r.col_first < 0 || r.rw_last < r.rw_first || r.col_last < r.col_first {
            return XlOper12 {
                val: XlVal12 { err: XLERR_REF },
                xltype: XLTYPE_ERR,
            };
        }
        let r0 = r.rw_first as u32;
        let r1 = r.rw_last as u32;
        let c0 = r.col_first as u16;
        let c1 = r.col_last as u16;
        let s_idx = sess.origin_sheet_idx;
        if r0 == r1 && c0 == c1 && (target_mask & XLTYPE_MULTI) == 0 {
            let cv = wb.get_cell_value_by_index(s_idx, r0, c0);
            return coerce_cell_to_xloper12(&cv, target_mask);
        }
        let rows = (r1 as usize) - (r0 as usize) + 1;
        let cols = (c1 as usize) - (c0 as usize) + 1;
        if rows.checked_mul(cols).is_none_or(|n| n > 262_144) {
            return XlOper12 {
                val: XlVal12 { err: XLERR_VALUE },
                xltype: XLTYPE_ERR,
            };
        }
        let mut elems = Vec::with_capacity(rows * cols);
        for rr in r0..=r1 {
            for cc in c0..=c1 {
                let cv = wb.get_cell_value_by_index(s_idx, rr, cc);
                elems.push(cell_value_to_host_xloper12(&cv));
            }
        }
        return alloc_host_multi12(rows as i32, cols as i32, elems);
    }

    if target_mask == 0 || (base & target_mask) != 0 {
        return match base {
            XLTYPE_STR => alloc_host_xlstr12(&read_xlstr12(src.val.str_ptr)),
            _ => XlOper12 {
                val: src.val,
                xltype: base,
            },
        };
    }

    let origin_sheet_idx = sess_opt.map_or(0, |s| s.origin_sheet_idx);
    let ev = xloper12_to_eval_value(src as *const XlOper12, 0, origin_sheet_idx);
    let cv = match ev {
        EvalValue::Scalar(v) => v,
        EvalValue::Array(rows) => rows
            .first()
            .and_then(|r| r.first())
            .cloned()
            .unwrap_or(CellValue::Empty),
        _ => CellValue::Error(ExcelError::Value),
    };
    coerce_cell_to_xloper12(&cv, target_mask)
}

fn cell_matches_mask(cv: &CellValue, target_mask: u32) -> bool {
    if target_mask == 0 {
        return true;
    }
    let tag = match cv {
        CellValue::Empty => XLTYPE_NIL,
        CellValue::Number(_) => XLTYPE_NUM,
        CellValue::Text(_) => XLTYPE_STR,
        CellValue::Bool(_) => XLTYPE_BOOL,
        CellValue::Error(_) => XLTYPE_ERR,
    };
    (tag & target_mask) != 0
}

fn coerce_cell_to_xloper12(cv: &CellValue, target_mask: u32) -> XlOper12 {
    if cell_matches_mask(cv, target_mask) {
        return cell_value_to_host_xloper12(cv);
    }
    if (target_mask & XLTYPE_NUM) != 0 {
        match coerce_to_number(cv) {
            Ok(n) => XlOper12 {
                val: XlVal12 { num: n },
                xltype: XLTYPE_NUM,
            },
            Err(e) => XlOper12 {
                val: XlVal12 {
                    err: excel_err_to_xlerr(e),
                },
                xltype: XLTYPE_ERR,
            },
        }
    } else if (target_mask & XLTYPE_INT) != 0 {
        match coerce_to_number(cv) {
            Ok(n) => XlOper12 {
                val: XlVal12 {
                    w: n.trunc() as i32,
                },
                xltype: XLTYPE_INT,
            },
            Err(e) => XlOper12 {
                val: XlVal12 {
                    err: excel_err_to_xlerr(e),
                },
                xltype: XLTYPE_ERR,
            },
        }
    } else if (target_mask & XLTYPE_STR) != 0 {
        match coerce_to_text(cv) {
            Ok(s) => alloc_host_xlstr12(&s),
            Err(e) => XlOper12 {
                val: XlVal12 {
                    err: excel_err_to_xlerr(e),
                },
                xltype: XLTYPE_ERR,
            },
        }
    } else if (target_mask & XLTYPE_BOOL) != 0 {
        match coerce_to_bool(cv) {
            Ok(b) => XlOper12 {
                val: XlVal12 {
                    xbool: i32::from(b),
                },
                xltype: XLTYPE_BOOL,
            },
            Err(e) => XlOper12 {
                val: XlVal12 {
                    err: excel_err_to_xlerr(e),
                },
                xltype: XLTYPE_ERR,
            },
        }
    } else {
        XlOper12 {
            val: XlVal12 { err: XLERR_VALUE },
            xltype: XLTYPE_ERR,
        }
    }
}

fn coerce_cell_to_xloper4(cv: &CellValue, target_mask: u32) -> XlOper {
    if cell_matches_mask(cv, target_mask) {
        return cell_value_to_host_xloper4(cv);
    }
    if (target_mask & XLTYPE_NUM) != 0 {
        match coerce_to_number(cv) {
            Ok(n) => XlOper {
                val: XlVal { num: n },
                xltype: XLTYPE_NUM as u16,
            },
            Err(e) => XlOper {
                val: XlVal {
                    err: excel_err_to_xlerr(e) as u16,
                },
                xltype: XLTYPE_ERR as u16,
            },
        }
    } else if (target_mask & XLTYPE_INT) != 0 {
        match coerce_to_number(cv) {
            Ok(n) => XlOper {
                val: XlVal {
                    w: n.trunc() as i16,
                },
                xltype: XLTYPE_INT as u16,
            },
            Err(e) => XlOper {
                val: XlVal {
                    err: excel_err_to_xlerr(e) as u16,
                },
                xltype: XLTYPE_ERR as u16,
            },
        }
    } else if (target_mask & XLTYPE_STR) != 0 {
        match coerce_to_text(cv) {
            Ok(s) => alloc_host_xlstr4(&s),
            Err(e) => XlOper {
                val: XlVal {
                    err: excel_err_to_xlerr(e) as u16,
                },
                xltype: XLTYPE_ERR as u16,
            },
        }
    } else if (target_mask & XLTYPE_BOOL) != 0 {
        match coerce_to_bool(cv) {
            Ok(b) => XlOper {
                val: XlVal {
                    xbool: u16::from(b),
                },
                xltype: XLTYPE_BOOL as u16,
            },
            Err(e) => XlOper {
                val: XlVal {
                    err: excel_err_to_xlerr(e) as u16,
                },
                xltype: XLTYPE_ERR as u16,
            },
        }
    } else {
        XlOper {
            val: XlVal {
                err: XLERR_VALUE as u16,
            },
            xltype: XLTYPE_ERR as u16,
        }
    }
}

fn cell_value_to_host_xloper12(cv: &CellValue) -> XlOper12 {
    match cv {
        CellValue::Empty => XlOper12 {
            val: XlVal12 { w: 0 },
            xltype: XLTYPE_NIL,
        },
        CellValue::Number(n) => XlOper12 {
            val: XlVal12 { num: *n },
            xltype: XLTYPE_NUM,
        },
        CellValue::Text(s) => alloc_host_xlstr12(s),
        CellValue::Bool(b) => XlOper12 {
            val: XlVal12 {
                xbool: i32::from(*b),
            },
            xltype: XLTYPE_BOOL,
        },
        CellValue::Error(e) => XlOper12 {
            val: XlVal12 {
                err: excel_err_to_xlerr(*e),
            },
            xltype: XLTYPE_ERR,
        },
    }
}

fn cell_value_to_host_xloper4(cv: &CellValue) -> XlOper {
    match cv {
        CellValue::Empty => XlOper {
            val: XlVal { w: 0 },
            xltype: XLTYPE_NIL as u16,
        },
        CellValue::Number(n) => XlOper {
            val: XlVal { num: *n },
            xltype: XLTYPE_NUM as u16,
        },
        CellValue::Text(s) => alloc_host_xlstr4(s),
        CellValue::Bool(b) => XlOper {
            val: XlVal {
                xbool: u16::from(*b),
            },
            xltype: XLTYPE_BOOL as u16,
        },
        CellValue::Error(e) => XlOper {
            val: XlVal {
                err: excel_err_to_xlerr(*e) as u16,
            },
            xltype: XLTYPE_ERR as u16,
        },
    }
}

// SAFETY: `rgp_oper` points to `coper` valid `*mut XlOper` entries and `res` (if non-null) is writable for `XlOper`.
unsafe fn handle_xl_callback_4(
    xlfn: i32,
    coper: i32,
    rgp_oper: *mut *mut XlOper,
    res: *mut XlOper,
) -> i32 {
    if !(0..=255).contains(&coper) {
        return XLRET_INV_COUNT;
    }
    let args: &[*mut XlOper] = if coper == 0 || rgp_oper.is_null() {
        &[]
    } else {
        std::slice::from_raw_parts(rgp_oper, coper as usize)
    };

    if xlfn == XL_FREE {
        for &p in args {
            free_host_xloper4(p);
        }
        if !res.is_null() {
            *res = XlOper::default();
        }
        return XLRET_SUCCESS;
    }

    if u32::try_from(xlfn)
        .is_ok_and(crate::formula::excel_formula_xll_calc::xll_fn_bypasses_fpu_guard)
    {
        if !res.is_null() {
            *res = XlOper {
                val: XlVal { xbool: 1 },
                xltype: XLTYPE_BOOL as u16,
            };
        }
        return XLRET_SUCCESS;
    }

    if xlfn == XL_STACK {
        if !res.is_null() {
            *res = XlOper {
                val: XlVal { num: 65536.0 },
                xltype: XLTYPE_NUM as u16,
            };
        }
        return XLRET_SUCCESS;
    }

    with_current_session(|sess_opt| match xlfn {
        XL_GET_NAME => {
            let path = sess_opt
                .as_ref()
                .map(|s| s.addin_path.as_str())
                .unwrap_or("");
            if !res.is_null() {
                *res = alloc_host_xlstr4(path);
            }
            XLRET_SUCCESS
        }
        XLF_CALLER => {
            if !res.is_null() {
                if let Some(sess) = sess_opt.filter(|s| s.workbook.is_some()) {
                    *res = XlOper {
                        val: XlVal {
                            sref: XlSRef {
                                count: 1,
                                ref_: XlRef {
                                    rw_first: sess.origin_coord.row.min(u16::MAX as u32) as u16,
                                    rw_last: sess.origin_coord.row.min(u16::MAX as u32) as u16,
                                    col_first: sess.origin_coord.col.min(u8::MAX as u16) as u8,
                                    col_last: sess.origin_coord.col.min(u8::MAX as u16) as u8,
                                },
                            },
                        },
                        xltype: XLTYPE_SREF as u16,
                    };
                } else {
                    *res = XlOper {
                        val: XlVal {
                            err: XLERR_REF as u16,
                        },
                        xltype: XLTYPE_ERR as u16,
                    };
                }
            }
            XLRET_SUCCESS
        }
        XL_SHEET_NM => {
            let sheet_name = sess_opt
                .as_ref()
                .and_then(|s| {
                    s.workbook
                        .map(|wb| (&*wb).sheet_by_index(s.origin_sheet_idx).name())
                })
                .unwrap_or("Sheet1");
            if !res.is_null() {
                *res = alloc_host_xlstr4(&format!("[Book1]{sheet_name}"));
            }
            XLRET_SUCCESS
        }
        XL_COERCE => {
            if args.is_empty() || args[0].is_null() {
                return XLRET_INV_XLOPER;
            }
            let src = &*args[0];
            let target_mask = if let Some(&tptr) = args.get(1) {
                if !tptr.is_null() {
                    let tb = ((*tptr).xltype as u32) & XLTYPE_BASE_MASK;
                    if tb == XLTYPE_INT {
                        (*tptr).val.w as u32
                    } else if tb == XLTYPE_NUM {
                        (*tptr).val.num as u32
                    } else {
                        0
                    }
                } else {
                    0
                }
            } else {
                0
            };
            let s_idx = sess_opt.as_ref().map_or(0, |s| s.origin_sheet_idx);
            let base = (src.xltype as u32) & XLTYPE_BASE_MASK;
            if base == XLTYPE_SREF {
                let Some(wb_ptr) = sess_opt.as_ref().and_then(|s| s.workbook) else {
                    if !res.is_null() {
                        *res = XlOper {
                            val: XlVal {
                                err: XLERR_REF as u16,
                            },
                            xltype: XLTYPE_ERR as u16,
                        };
                    }
                    return XLRET_SUCCESS;
                };
                let r = src.val.sref.ref_;
                if r.rw_last < r.rw_first || r.col_last < r.col_first {
                    if !res.is_null() {
                        *res = XlOper {
                            val: XlVal {
                                err: XLERR_REF as u16,
                            },
                            xltype: XLTYPE_ERR as u16,
                        };
                    }
                    return XLRET_SUCCESS;
                }
                let r0 = r.rw_first as u32;
                let r1 = r.rw_last as u32;
                let c0 = r.col_first as u16;
                let c1 = r.col_last as u16;
                if r0 == r1 && c0 == c1 && (target_mask & XLTYPE_MULTI) == 0 {
                    if !res.is_null() {
                        let cv = (&*wb_ptr).get_cell_value_by_index(s_idx, r0, c0);
                        *res = coerce_cell_to_xloper4(&cv, target_mask);
                    }
                    return XLRET_SUCCESS;
                }
                let rows = (r1 as usize) - (r0 as usize) + 1;
                let cols = (c1 as usize) - (c0 as usize) + 1;
                if rows.checked_mul(cols).is_none_or(|n| n > 262_144) {
                    if !res.is_null() {
                        *res = XlOper {
                            val: XlVal {
                                err: XLERR_VALUE as u16,
                            },
                            xltype: XLTYPE_ERR as u16,
                        };
                    }
                    return XLRET_SUCCESS;
                }
                let mut elems = Vec::with_capacity(rows * cols);
                for rr in r0..=r1 {
                    for cc in c0..=c1 {
                        elems.push(cell_value_to_host_xloper4(
                            &(&*wb_ptr).get_cell_value_by_index(s_idx, rr, cc),
                        ));
                    }
                }
                if !res.is_null() {
                    *res = alloc_host_multi4(rows as u16, cols as u16, elems);
                }
                return XLRET_SUCCESS;
            }
            if !res.is_null() {
                let cv = match xloper4_to_eval_value(src, 0, s_idx) {
                    EvalValue::Scalar(cv) => cv,
                    EvalValue::Array(rows) => rows
                        .first()
                        .and_then(|r| r.first())
                        .cloned()
                        .unwrap_or(CellValue::Empty),
                    _ => CellValue::Error(ExcelError::Value),
                };
                *res = coerce_cell_to_xloper4(&cv, target_mask);
            }
            XLRET_SUCCESS
        }
        XLF_REGISTER => {
            let Some(sess) = sess_opt else {
                return XLRET_INV_XLFN;
            };
            if args.len() < 3 {
                return XLRET_INV_COUNT;
            }
            let str4 = |idx: usize| -> Option<String> {
                let p = *args.get(idx)?;
                if p.is_null() || (((*p).xltype as u32) & XLTYPE_BASE_MASK) != XLTYPE_STR {
                    return None;
                }
                let s = read_xlstr4((*p).val.str_ptr);
                if s.is_empty() {
                    None
                } else {
                    Some(s)
                }
            };
            let Some(sym) = str4(1) else {
                return XLRET_INV_XLOPER;
            };
            let Some(tt) = str4(2) else {
                return XLRET_INV_XLOPER;
            };
            let Ok(sig) = parse_xll_type_text(&tt) else {
                return XLRET_INV_XLOPER;
            };
            let fn_name = str4(3).unwrap_or_else(|| sym.clone());
            let arg_names = str4(4)
                .map(|s| {
                    s.split(',')
                        .map(|x| x.trim().to_string())
                        .filter(|x| !x.is_empty())
                        .collect()
                })
                .unwrap_or_default();
            let category = str4(6).unwrap_or_else(|| "User Defined".to_string());
            let help_text = str4(9).unwrap_or_default();
            let reg_id = sess.next_reg_id;
            sess.next_reg_id = sess.next_reg_id.saturating_add(1);
            let spec = XllFunctionSpec {
                reg_id,
                name: fn_name,
                export_symbol: sym,
                type_text: tt,
                arg_names,
                category,
                help_text,
                is_volatile: sig.is_volatile,
                is_thread_safe: sig.is_thread_safe,
                is_macro_sheet: sig.is_macro_sheet,
                signature: sig,
            };
            sess.functions
                .retain(|f| !f.name.eq_ignore_ascii_case(&spec.name));
            sess.functions.push(spec);
            if !res.is_null() {
                *res = XlOper {
                    val: XlVal { num: reg_id as f64 },
                    xltype: XLTYPE_NUM as u16,
                };
            }
            XLRET_SUCCESS
        }
        _ => XLRET_INV_XLFN,
    })
}

/// Returns the Excel C-API version (`0x0C00` for Excel 12 / 2007+).
#[no_mangle]
pub extern "C" fn XLCallVer() -> i32 {
    0x0C00
}

/// Host C-API `MdCallBack` entrypoint matching `EXCEL.EXE` / `XLCALL32.DLL` dispatch.
///
/// # Safety
/// Pointer arguments must obey Excel C-API `XLOPER` array contract.
// SAFETY: Pointer arguments follow Excel C-API `XLOPER` array contract (`coper` entries in `rgp_oper`, writable `xloper_res`).
#[no_mangle]
pub unsafe extern "C" fn MdCallBack(
    xlfn: i32,
    coper: i32,
    rgp_oper: *mut *mut XlOper,
    xloper_res: *mut XlOper,
) -> i32 {
    handle_xl_callback_4(xlfn, coper, rgp_oper, xloper_res)
}

/// Host C-API `MdCallBack12` entrypoint matching `EXCEL.EXE` / `XLCALL32.DLL` dispatch.
///
/// # Safety
/// Pointer arguments must obey Excel C-API `XLOPER12` array contract.
// SAFETY: Pointer arguments follow Excel C-API `XLOPER12` array contract (`coper` entries in `rgp_oper`, writable `xloper_res`).
#[no_mangle]
pub unsafe extern "C" fn MdCallBack12(
    xlfn: i32,
    coper: i32,
    rgp_oper: *mut *mut XlOper12,
    xloper_res: *mut XlOper12,
) -> i32 {
    handle_xl_callback_12(xlfn, coper, rgp_oper, xloper_res)
}

/// Host `Excel4v` entrypoint forwarding to `MdCallBack`.
///
/// # Safety
/// Pointer arguments must obey Excel C-API `Excel4v` array contract.
// SAFETY: Pointer arguments follow Excel C-API `Excel4v` array contract (`count` entries in `opers`, writable `oper_res`).
#[no_mangle]
pub unsafe extern "C" fn Excel4v(
    xlfn: i32,
    oper_res: *mut XlOper,
    count: i32,
    opers: *mut *mut XlOper,
) -> i32 {
    handle_xl_callback_4(xlfn, count, opers, oper_res)
}

/// Host `Excel12v` entrypoint forwarding to `MdCallBack12`.
///
/// # Safety
/// Pointer arguments must obey Excel C-API `Excel12v` array contract.
// SAFETY: Pointer arguments follow Excel C-API `Excel12v` array contract (`count` entries in `opers`, writable `oper_res`).
#[no_mangle]
pub unsafe extern "C" fn Excel12v(
    xlfn: i32,
    oper_res: *mut XlOper12,
    count: i32,
    opers: *mut *mut XlOper12,
) -> i32 {
    handle_xl_callback_12(xlfn, count, opers, oper_res)
}

/// Host variadic `Excel4` entrypoint.
///
/// # Safety
/// Variadic arguments must be `count` valid `*mut XlOper` pointers.
// SAFETY: Caller supplies `count` valid `*mut XlOper` variadic arguments and writable `px_res`.
#[no_mangle]
pub unsafe extern "C" fn Excel4(xlfn: i32, px_res: *mut XlOper, count: i32, args: ...) -> i32 {
    if !(0..=255).contains(&count) {
        return XLRET_INV_COUNT;
    }
    if count == 0 {
        return handle_xl_callback_4(xlfn, 0, std::ptr::null_mut(), px_res);
    }
    let p_args: *const *mut XlOper =
        std::mem::transmute::<std::ffi::VaList<'_>, *const *mut XlOper>(args);
    let mut ptrs = Vec::with_capacity(count as usize);
    for i in 0..(count as usize) {
        ptrs.push(*p_args.add(i));
    }
    handle_xl_callback_4(xlfn, count, ptrs.as_mut_ptr(), px_res)
}

/// Host variadic `Excel12` entrypoint.
///
/// # Safety
/// Variadic arguments must be `count` valid `*mut XlOper12` pointers.
// SAFETY: Caller supplies `count` valid `*mut XlOper12` variadic arguments and writable `px_res`.
#[no_mangle]
pub unsafe extern "C" fn Excel12(xlfn: i32, px_res: *mut XlOper12, count: i32, args: ...) -> i32 {
    if !(0..=255).contains(&count) {
        return XLRET_INV_COUNT;
    }
    if count == 0 {
        return handle_xl_callback_12(xlfn, 0, std::ptr::null_mut(), px_res);
    }
    let p_args: *const *mut XlOper12 =
        std::mem::transmute::<std::ffi::VaList<'_>, *const *mut XlOper12>(args);
    let mut ptrs = Vec::with_capacity(count as usize);
    for i in 0..(count as usize) {
        ptrs.push(*p_args.add(i));
    }
    handle_xl_callback_12(xlfn, count, ptrs.as_mut_ptr(), px_res)
}

/// Host `LPenHelper` entrypoint matching `XLCALL32.DLL` export table.
///
/// # Safety
/// Caller pointer follows Excel pen helper convention.
// SAFETY: Follows Excel C-API `LPenHelper` signature; ignores opaque pointer.
#[no_mangle]
pub unsafe extern "C" fn LPenHelper(_w_code: i32, _lpv: *mut c_void) -> i32 {
    0
}
