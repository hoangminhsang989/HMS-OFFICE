use std::io::{Read, Write};
use std::path::PathBuf;
use std::process::{Child, ChildStdin, ChildStdout, Command, Stdio};
use std::sync::mpsc::{self, Receiver};
use std::sync::Mutex;
use std::thread::{self, JoinHandle};
use std::time::Duration;

#[cfg(windows)]
use std::os::windows::process::CommandExt;

use crate::formula::eval::{
    coerce_to_bool, coerce_to_number, coerce_to_text, eval_to_array_grid, EvalContext, RefValue,
    SheetArea,
};
use crate::formula::EvalValue;
use crate::grid::{CellValue, ExcelError, GridError};
use crate::{MAX_COLS, MAX_ROWS};

use super::host::{parse_xll_type_text, XllFunctionSpec, XllParamType};
use super::xloper::{
    excel_err_to_xlerr, xlerr_to_excel_err, XLF_CALLER, XLRET_INV_XLFN, XLRET_INV_XLOPER,
    XLRET_SUCCESS, XLTYPE_BOOL, XLTYPE_ERR, XLTYPE_INT, XLTYPE_MULTI, XLTYPE_NIL, XLTYPE_NUM,
    XLTYPE_STR, XL_COERCE, XL_SHEET_NM,
};

const OP_LOAD: u8 = 0x02;
const OP_UNLOAD: u8 = 0x03;
const OP_INVOKE: u8 = 0x04;
const OP_CB_REQ: u8 = 0x10;
const OP_CB_RESP: u8 = 0x11;
const OP_QUIT: u8 = 0xFF;

const WV_NIL: u8 = 0;
const WV_NUM: u8 = 1;
const WV_STR: u8 = 2;
const WV_BOOL: u8 = 3;
const WV_ERR: u8 = 4;
const WV_INT: u8 = 5;
const WV_MISSING: u8 = 6;
const WV_SREF: u8 = 7;
const WV_MULTI: u8 = 8;
const WV_FP: u8 = 9;

const MAX_IPC_FNS: usize = 16_384;
const MAX_WIRE_MULTI_DEPTH: usize = 32;
const MAX_WIRE_MULTI_ELEMS: usize = 262_144;
const DEFAULT_IPC_TIMEOUT_MS: u64 = 10_000;

struct ChildPipeState {
    child: Child,
    stdin: ChildStdin,
    stdout_rx: Receiver<Result<Vec<u8>, GridError>>,
    reader_thread: Option<JoinHandle<()>>,
}

impl Drop for ChildPipeState {
    fn drop(&mut self) {
        let quit_frame = [1u8, 0, 0, 0, OP_QUIT];
        if self.stdin.write_all(&quit_frame).is_ok() && self.stdin.flush().is_ok() {
            // Wait briefly for OP_QUIT ack so xlAutoClose/FreeLibrary finishes before kill fallback.
            let _ = self.stdout_rx.recv_timeout(Duration::from_millis(250));
            for _ in 0..10 {
                if !matches!(self.child.try_wait(), Ok(None)) {
                    break;
                }
                thread::sleep(Duration::from_millis(15));
            }
        }
        if matches!(self.child.try_wait(), Ok(None)) {
            let _ = self.child.kill();
        }
        let _ = self.child.wait();
        if let Some(h) = self.reader_thread.take() {
            let _ = h.join();
        }
    }
}

fn ipc_timeout() -> Duration {
    if let Ok(ms) = std::env::var("HMS_EXCEL_XLL_IPC_TIMEOUT_MS") {
        if let Ok(v) = ms.trim().parse::<u64>() {
            return Duration::from_millis(v.max(50));
        }
    }
    Duration::from_millis(DEFAULT_IPC_TIMEOUT_MS)
}

/// Out-of-process Win32 x86 subprocess host executing 32-bit `.xll` add-ins over binary pipes.
pub(crate) struct X86IpcBridge {
    proc: Mutex<Option<ChildPipeState>>,
}

impl X86IpcBridge {
    pub(crate) fn new() -> Self {
        Self {
            proc: Mutex::new(None),
        }
    }

    fn ensure_started(slot: &mut Option<ChildPipeState>) -> Result<&mut ChildPipeState, GridError> {
        if let Some(ref mut state) = slot {
            if matches!(state.child.try_wait(), Ok(Some(_)) | Err(_)) {
                *slot = None;
            }
        }
        if slot.is_none() {
            let exe_path = find_x86_host_exe().ok_or_else(|| {
                GridError::XllError(
                    "32-bit x86 XLL bridge helper 'hms_xll_host32.exe' was not found".into(),
                )
            })?;
            let mut cmd = Command::new(&exe_path);
            cmd.stdin(Stdio::piped())
                .stdout(Stdio::piped())
                .stderr(Stdio::null());
            if let Some(bin_dir) = exe_path.parent() {
                cmd.current_dir(bin_dir);
            }
            #[cfg(windows)]
            {
                const CREATE_NO_WINDOW: u32 = 0x0800_0000;
                cmd.creation_flags(CREATE_NO_WINDOW);
            }
            let mut child = cmd.spawn().map_err(|e| {
                GridError::XllError(format!(
                    "failed to spawn 32-bit x86 XLL bridge '{}': {e}",
                    exe_path.display()
                ))
            })?;
            let stdin = child.stdin.take().ok_or_else(|| {
                GridError::XllError("32-bit x86 XLL bridge missing stdin pipe".into())
            })?;
            let mut stdout = child.stdout.take().ok_or_else(|| {
                GridError::XllError("32-bit x86 XLL bridge missing stdout pipe".into())
            })?;
            let (tx, rx) = mpsc::channel();
            let reader_thread = thread::Builder::new()
                .name("hms-xll32-ipc-reader".into())
                .spawn(move || loop {
                    let frame = read_frame_blocking(&mut stdout);
                    let is_err = frame.is_err();
                    if tx.send(frame).is_err() || is_err {
                        break;
                    }
                })
                .map_err(|e| {
                    GridError::XllError(format!("failed to start 32-bit XLL IPC reader: {e}"))
                })?;
            *slot = Some(ChildPipeState {
                child,
                stdin,
                stdout_rx: rx,
                reader_thread: Some(reader_thread),
            });
        }
        slot.as_mut().ok_or_else(|| {
            GridError::XllError("32-bit XLL bridge state missing after spawn".into())
        })
    }

    pub(crate) fn load_xll(
        &self,
        path_str: &str,
        next_reg_id: &mut u32,
    ) -> Result<(u32, Vec<XllFunctionSpec>), GridError> {
        let mut guard = self
            .proc
            .lock()
            .map_err(|_| GridError::XllError("32-bit XLL bridge lock poisoned".into()))?;
        let state = Self::ensure_started(&mut guard)?;

        let mut payload = Vec::with_capacity(5 + path_str.len());
        payload.push(OP_LOAD);
        write_str(&mut payload, path_str);
        if let Err(e) = send_frame(&mut state.stdin, &payload) {
            *guard = None;
            return Err(e);
        }

        let resp = match recv_frame_timeout(&state.stdout_rx) {
            Ok(r) => r,
            Err(e) => {
                *guard = None;
                return Err(e);
            }
        };
        let mut cur = WireCursor::new(&resp);
        let status = cur.read_u8()?;
        if status != 0 {
            let reason = cur
                .read_str()
                .unwrap_or_else(|_| "unknown error".to_string());
            return Err(GridError::XllError(format!(
                "32-bit x86 XLL bridge failed loading '{}': {reason}",
                path_str
            )));
        }
        let remote_id = cur.read_u32()?;
        let fn_count = cur.read_u32()? as usize;
        if fn_count > MAX_IPC_FNS {
            *guard = None;
            return Err(GridError::XllError(
                "32-bit x86 XLL registered function count exceeds IPC bound".into(),
            ));
        }
        let mut specs = Vec::with_capacity(fn_count);
        for _ in 0..fn_count {
            let _host32_reg_id = cur.read_u32()?;
            let export_symbol = cur.read_str()?;
            let type_text = cur.read_str()?;
            let name = cur.read_str()?;
            let arg_names_raw = cur.read_str()?;
            let category = cur.read_str()?;
            let help_text = cur.read_str()?;

            let sig = parse_xll_type_text(&type_text)?;
            let arg_names: Vec<String> = if arg_names_raw.trim().is_empty() {
                Vec::new()
            } else {
                arg_names_raw
                    .split(',')
                    .map(|s| s.trim().to_string())
                    .filter(|s| !s.is_empty())
                    .collect()
            };
            let assigned_id = *next_reg_id;
            *next_reg_id = next_reg_id.saturating_add(1);
            specs.push(XllFunctionSpec {
                reg_id: assigned_id,
                name: if name.trim().is_empty() {
                    export_symbol.clone()
                } else {
                    name
                },
                export_symbol,
                type_text,
                arg_names,
                category: if category.trim().is_empty() {
                    "User Defined".to_string()
                } else {
                    category
                },
                help_text,
                is_volatile: sig.is_volatile,
                is_thread_safe: sig.is_thread_safe,
                is_macro_sheet: sig.is_macro_sheet,
                signature: sig,
            });
        }
        Ok((remote_id, specs))
    }

    pub(crate) fn unload_xll(&self, remote_id: u32) {
        let Ok(mut guard) = self.proc.lock() else {
            return;
        };
        let Some(ref mut state) = *guard else {
            return;
        };
        let mut payload = Vec::with_capacity(5);
        payload.push(OP_UNLOAD);
        payload.extend_from_slice(&remote_id.to_le_bytes());
        if send_frame(&mut state.stdin, &payload).is_err()
            || recv_frame_timeout(&state.stdout_rx).is_err()
        {
            *guard = None;
        }
    }

    pub(crate) fn invoke_function(
        &self,
        remote_id: u32,
        spec: &XllFunctionSpec,
        arg_vals: &[Option<EvalValue>],
        ctx: &EvalContext<'_>,
    ) -> EvalValue {
        let Ok(mut guard) = self.proc.lock() else {
            return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
        };
        let state = match Self::ensure_started(&mut guard) {
            Ok(s) => s,
            Err(_) => return EvalValue::Scalar(CellValue::Error(ExcelError::Value)),
        };

        let mut payload = Vec::with_capacity(128);
        payload.push(OP_INVOKE);
        payload.extend_from_slice(&remote_id.to_le_bytes());
        write_str(&mut payload, &spec.export_symbol);
        payload.push(param_type_wire(spec.signature.return_type));
        payload.extend_from_slice(&(spec.signature.param_types.len() as u32).to_le_bytes());
        for pt in &spec.signature.param_types {
            payload.push(param_type_wire(*pt));
        }
        for (idx, pt) in spec.signature.param_types.iter().enumerate() {
            let val_opt = arg_vals.get(idx).and_then(|o| o.as_ref());
            if let Err(err) = marshal_arg_wire(*pt, val_opt, ctx, &mut payload) {
                return EvalValue::Scalar(CellValue::Error(err));
            }
        }

        if send_frame(&mut state.stdin, &payload).is_err() {
            *guard = None;
            return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
        }

        loop {
            let frame = match recv_frame_timeout(&state.stdout_rx) {
                Ok(f) => f,
                Err(_) => {
                    *guard = None;
                    return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
                }
            };
            let mut cur = WireCursor::new(&frame);
            let Ok(first) = cur.read_u8() else {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
            };
            if first == OP_CB_REQ {
                let mut cb_resp = Vec::with_capacity(64);
                cb_resp.push(OP_CB_RESP);
                handle_callback_request(&mut cur, ctx, &mut cb_resp);
                if send_frame(&mut state.stdin, &cb_resp).is_err() {
                    *guard = None;
                    return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
                }
                continue;
            }
            if first != 0 {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
            }
            return read_wire_to_eval(&mut cur, ctx.origin_sheet_idx, 0)
                .unwrap_or(EvalValue::Scalar(CellValue::Error(ExcelError::Value)));
        }
    }
}

fn find_x86_host_exe() -> Option<PathBuf> {
    for var in ["HMS_EXCEL_XLL_HOST32", "HMS_XLL_HOST32_PATH"] {
        if let Ok(p) = std::env::var(var) {
            let pb = PathBuf::from(p);
            if pb.is_file() {
                return Some(pb);
            }
        }
    }
    let mut bases: Vec<PathBuf> = Vec::new();
    if let Ok(exe) = std::env::current_exe() {
        if let Some(dir) = exe.parent() {
            bases.push(dir.to_path_buf());
        }
    }
    if let Ok(cwd) = std::env::current_dir() {
        bases.push(cwd);
    }
    if let Some(manifest) = option_env!("CARGO_MANIFEST_DIR") {
        bases.push(PathBuf::from(manifest));
    }
    for base in bases {
        for anc in base.ancestors().take(6) {
            for rel in [
                "hms_excel/bin/hms_xll_host32.exe",
                "_internal/hms_excel/bin/hms_xll_host32.exe",
                "bin/hms_xll_host32.exe",
            ] {
                let cand = anc.join(rel);
                if cand.is_file() {
                    return Some(cand);
                }
            }
        }
    }
    None
}

fn send_frame(stdin: &mut ChildStdin, payload: &[u8]) -> Result<(), GridError> {
    let len_bytes = (payload.len() as u32).to_le_bytes();
    stdin
        .write_all(&len_bytes)
        .and_then(|()| stdin.write_all(payload))
        .and_then(|()| stdin.flush())
        .map_err(|e| GridError::XllError(format!("32-bit XLL pipe write error: {e}")))
}

fn read_frame_blocking(stdout: &mut ChildStdout) -> Result<Vec<u8>, GridError> {
    let mut len_buf = [0u8; 4];
    stdout
        .read_exact(&mut len_buf)
        .map_err(|e| GridError::XllError(format!("32-bit XLL pipe read error: {e}")))?;
    let len = u32::from_le_bytes(len_buf) as usize;
    if len > 64 * 1024 * 1024 {
        return Err(GridError::XllError(
            "32-bit XLL pipe frame too large".into(),
        ));
    }
    let mut buf = vec![0u8; len];
    if len > 0 {
        stdout
            .read_exact(&mut buf)
            .map_err(|e| GridError::XllError(format!("32-bit XLL pipe payload error: {e}")))?;
    }
    Ok(buf)
}

fn recv_frame_timeout(rx: &Receiver<Result<Vec<u8>, GridError>>) -> Result<Vec<u8>, GridError> {
    match rx.recv_timeout(ipc_timeout()) {
        Ok(res) => res,
        Err(_) => Err(GridError::XllError(
            "32-bit XLL IPC bridge timed out or disconnected".into(),
        )),
    }
}

fn write_str(out: &mut Vec<u8>, s: &str) {
    out.extend_from_slice(&(s.len() as u32).to_le_bytes());
    out.extend_from_slice(s.as_bytes());
}

struct WireCursor<'a> {
    buf: &'a [u8],
    pos: usize,
}

impl<'a> WireCursor<'a> {
    fn new(buf: &'a [u8]) -> Self {
        Self { buf, pos: 0 }
    }
    fn read_bytes(&mut self, n: usize) -> Result<&'a [u8], GridError> {
        let Some(end) = self.pos.checked_add(n) else {
            return Err(GridError::XllError(
                "truncated 32-bit XLL IPC packet".into(),
            ));
        };
        if end > self.buf.len() {
            return Err(GridError::XllError(
                "truncated 32-bit XLL IPC packet".into(),
            ));
        }
        let s = &self.buf[self.pos..end];
        self.pos = end;
        Ok(s)
    }
    fn read_u8(&mut self) -> Result<u8, GridError> {
        Ok(self.read_bytes(1)?[0])
    }
    fn read_u32(&mut self) -> Result<u32, GridError> {
        let b = self.read_bytes(4)?;
        Ok(u32::from_le_bytes([b[0], b[1], b[2], b[3]]))
    }
    fn read_i32(&mut self) -> Result<i32, GridError> {
        let b = self.read_bytes(4)?;
        Ok(i32::from_le_bytes([b[0], b[1], b[2], b[3]]))
    }
    fn read_f64(&mut self) -> Result<f64, GridError> {
        let b = self.read_bytes(8)?;
        Ok(f64::from_le_bytes([
            b[0], b[1], b[2], b[3], b[4], b[5], b[6], b[7],
        ]))
    }
    fn read_str(&mut self) -> Result<String, GridError> {
        let n = self.read_u32()? as usize;
        let b = self.read_bytes(n)?;
        String::from_utf8(b.to_vec())
            .map_err(|_| GridError::XllError("32-bit XLL IPC frame contained invalid UTF-8".into()))
    }
}

fn param_type_wire(pt: XllParamType) -> u8 {
    match pt {
        XllParamType::DoubleVal => 0,
        XllParamType::DoublePtr => 1,
        XllParamType::I16Val => 2,
        XllParamType::U16Val => 3,
        XllParamType::I32Val => 4,
        XllParamType::I32Ptr => 5,
        XllParamType::BoolVal => 6,
        XllParamType::BoolPtr => 7,
        XllParamType::I16Ptr => 8,
        XllParamType::CStrAnsi => 9,
        XllParamType::CStrUtf16 => 10,
        XllParamType::PascalAnsi => 11,
        XllParamType::PascalUtf16 => 12,
        XllParamType::CStrAnsiMut => 13,
        XllParamType::CStrUtf16Mut => 14,
        XllParamType::PascalAnsiMut => 15,
        XllParamType::PascalUtf16Mut => 16,
        XllParamType::Fp4 => 17,
        XllParamType::Fp12 => 18,
        XllParamType::XlOper4Val => 19,
        XllParamType::XlOper12Val => 20,
        XllParamType::XlOper4Ref => 21,
        XllParamType::XlOper12Ref => 22,
        XllParamType::AsyncHandle => 23,
        XllParamType::Void => 24,
    }
}

fn eval_scalar_from_arg(val_opt: Option<&EvalValue>, ctx: &EvalContext<'_>) -> CellValue {
    let Some(val) = val_opt else {
        return CellValue::Empty;
    };
    match val {
        EvalValue::Missing => CellValue::Empty,
        EvalValue::Scalar(cv) => cv.clone(),
        EvalValue::Array(rows) => rows
            .first()
            .and_then(|r| r.first())
            .cloned()
            .unwrap_or(CellValue::Empty),
        EvalValue::Ref(_) => match eval_to_array_grid(val.clone(), ctx) {
            Ok(grid) => grid
                .first()
                .and_then(|r| r.first())
                .cloned()
                .unwrap_or(CellValue::Empty),
            Err(e) => CellValue::Error(e),
        },
        EvalValue::RefArray { .. } | EvalValue::Lambda(_) => CellValue::Error(ExcelError::Value),
    }
}

fn write_cell_wire(cv: &CellValue, out: &mut Vec<u8>) {
    match cv {
        CellValue::Empty => out.push(WV_NIL),
        CellValue::Number(n) => {
            out.push(WV_NUM);
            out.extend_from_slice(&n.to_le_bytes());
        }
        CellValue::Text(s) => {
            out.push(WV_STR);
            write_str(out, s);
        }
        CellValue::Bool(b) => {
            out.push(WV_BOOL);
            out.push(u8::from(*b));
        }
        CellValue::Error(e) => {
            out.push(WV_ERR);
            out.extend_from_slice(&excel_err_to_xlerr(*e).to_le_bytes());
        }
    }
}

fn marshal_arg_wire(
    pt: XllParamType,
    val_opt: Option<&EvalValue>,
    ctx: &EvalContext<'_>,
    out: &mut Vec<u8>,
) -> Result<(), ExcelError> {
    match pt {
        XllParamType::DoubleVal | XllParamType::DoublePtr => {
            let cv = eval_scalar_from_arg(val_opt, ctx);
            let n = coerce_to_number(&cv)?;
            out.push(WV_NUM);
            out.extend_from_slice(&n.to_le_bytes());
        }
        XllParamType::I16Val
        | XllParamType::U16Val
        | XllParamType::I32Val
        | XllParamType::I32Ptr
        | XllParamType::I16Ptr => {
            let cv = eval_scalar_from_arg(val_opt, ctx);
            let n = coerce_to_number(&cv)?;
            let iv = n.trunc() as i32;
            out.push(WV_INT);
            out.extend_from_slice(&iv.to_le_bytes());
        }
        XllParamType::BoolVal | XllParamType::BoolPtr => {
            let cv = eval_scalar_from_arg(val_opt, ctx);
            let b = coerce_to_bool(&cv)?;
            out.push(WV_BOOL);
            out.push(u8::from(b));
        }
        XllParamType::CStrAnsi
        | XllParamType::CStrUtf16
        | XllParamType::PascalAnsi
        | XllParamType::PascalUtf16
        | XllParamType::CStrAnsiMut
        | XllParamType::CStrUtf16Mut
        | XllParamType::PascalAnsiMut
        | XllParamType::PascalUtf16Mut => {
            let cv = eval_scalar_from_arg(val_opt, ctx);
            let s = coerce_to_text(&cv)?;
            out.push(WV_STR);
            write_str(out, &s);
        }
        XllParamType::Fp4 | XllParamType::Fp12 => {
            let Some(val) = val_opt else {
                return Err(ExcelError::Value);
            };
            let grid = eval_to_array_grid(val.clone(), ctx)?;
            let rows = grid.len();
            let cols = grid.first().map_or(0, Vec::len);
            if rows > 1_048_576 || cols > 16_384 || rows.saturating_mul(cols) > MAX_WIRE_MULTI_ELEMS
            {
                return Err(ExcelError::Value);
            }
            out.push(WV_FP);
            out.extend_from_slice(&(rows as u32).to_le_bytes());
            out.extend_from_slice(&(cols as u32).to_le_bytes());
            for row in grid {
                for cv in row {
                    let n = coerce_to_number(&cv)?;
                    out.extend_from_slice(&n.to_le_bytes());
                }
            }
        }
        XllParamType::XlOper4Ref | XllParamType::XlOper12Ref => {
            if let Some(EvalValue::Ref(r)) = val_opt {
                if let Some(area) = r.areas.first() {
                    if matches!(pt, XllParamType::XlOper4Ref)
                        && (area.max_row > u16::MAX as u32 || area.max_col > u8::MAX as u16)
                    {
                        return Err(ExcelError::Value);
                    }
                    out.push(WV_SREF);
                    out.extend_from_slice(&(area.min_row as i32).to_le_bytes());
                    out.extend_from_slice(&(area.max_row as i32).to_le_bytes());
                    out.extend_from_slice(&(area.min_col as i32).to_le_bytes());
                    out.extend_from_slice(&(area.max_col as i32).to_le_bytes());
                    return Ok(());
                }
            }
            marshal_xloper_value(val_opt, ctx, out)?;
        }
        XllParamType::XlOper4Val | XllParamType::XlOper12Val => {
            marshal_xloper_value(val_opt, ctx, out)?;
        }
        XllParamType::AsyncHandle | XllParamType::Void => out.push(WV_NIL),
    }
    Ok(())
}

fn marshal_xloper_value(
    val_opt: Option<&EvalValue>,
    ctx: &EvalContext<'_>,
    out: &mut Vec<u8>,
) -> Result<(), ExcelError> {
    let Some(val) = val_opt else {
        out.push(WV_MISSING);
        return Ok(());
    };
    match val {
        EvalValue::Missing => out.push(WV_MISSING),
        EvalValue::Scalar(cv) => write_cell_wire(cv, out),
        EvalValue::Array(_) | EvalValue::Ref(_) => {
            let grid = eval_to_array_grid(val.clone(), ctx)?;
            if grid.len() == 1 && grid[0].len() == 1 {
                write_cell_wire(&grid[0][0], out);
            } else {
                let rows = grid.len();
                let cols = grid.first().map_or(0, Vec::len);
                out.push(WV_MULTI);
                out.extend_from_slice(&(rows as u32).to_le_bytes());
                out.extend_from_slice(&(cols as u32).to_le_bytes());
                for r in grid {
                    for cv in r {
                        write_cell_wire(&cv, out);
                    }
                }
            }
        }
        EvalValue::RefArray { .. } | EvalValue::Lambda(_) => {
            write_cell_wire(&CellValue::Error(ExcelError::Value), out)
        }
    }
    Ok(())
}

fn handle_callback_request(cur: &mut WireCursor<'_>, ctx: &EvalContext<'_>, out: &mut Vec<u8>) {
    let Ok(xlfn) = cur.read_i32() else {
        out.extend_from_slice(&XLRET_INV_XLOPER.to_le_bytes());
        out.push(WV_NIL);
        return;
    };
    let Ok(coper) = cur.read_u32() else {
        out.extend_from_slice(&XLRET_INV_XLOPER.to_le_bytes());
        out.push(WV_NIL);
        return;
    };
    if coper > 64 {
        out.extend_from_slice(&XLRET_INV_XLOPER.to_le_bytes());
        out.push(WV_NIL);
        return;
    }
    let mut args = Vec::with_capacity(coper as usize);
    for _ in 0..coper {
        if let Ok(v) = read_wire_to_eval(cur, ctx.origin_sheet_idx, 0) {
            args.push(v);
        }
    }

    match xlfn {
        XLF_CALLER => {
            out.extend_from_slice(&XLRET_SUCCESS.to_le_bytes());
            out.push(WV_SREF);
            out.extend_from_slice(&(ctx.origin_coord.row as i32).to_le_bytes());
            out.extend_from_slice(&(ctx.origin_coord.row as i32).to_le_bytes());
            out.extend_from_slice(&(ctx.origin_coord.col as i32).to_le_bytes());
            out.extend_from_slice(&(ctx.origin_coord.col as i32).to_le_bytes());
        }
        XL_SHEET_NM => {
            let name = ctx.wb.sheet_by_index(ctx.origin_sheet_idx).name();
            out.extend_from_slice(&XLRET_SUCCESS.to_le_bytes());
            out.push(WV_STR);
            write_str(out, &format!("[Book1]{name}"));
        }
        XL_COERCE => {
            out.extend_from_slice(&XLRET_SUCCESS.to_le_bytes());
            let target_mask: u32 = match args.get(1) {
                Some(EvalValue::Scalar(CellValue::Number(n))) => *n as u32,
                _ => 0,
            };
            let Some(src) = args.first() else {
                out.push(WV_NIL);
                return;
            };
            if let EvalValue::Ref(r) = src {
                let Some(area) = r.areas.first() else {
                    out.push(WV_ERR);
                    out.extend_from_slice(&excel_err_to_xlerr(ExcelError::Ref).to_le_bytes());
                    return;
                };
                if area.max_row >= MAX_ROWS
                    || area.max_col >= MAX_COLS
                    || area.max_row < area.min_row
                    || area.max_col < area.min_col
                {
                    out.push(WV_ERR);
                    out.extend_from_slice(&excel_err_to_xlerr(ExcelError::Ref).to_le_bytes());
                    return;
                }
                if area.min_row == area.max_row
                    && area.min_col == area.max_col
                    && (target_mask & XLTYPE_MULTI) == 0
                {
                    let cv = ctx.wb.get_cell_value_by_index(
                        ctx.origin_sheet_idx,
                        area.min_row,
                        area.min_col,
                    );
                    write_coerced_scalar_wire(&cv, target_mask, out);
                    return;
                }
                let rows = (area.max_row - area.min_row + 1) as usize;
                let cols = (area.max_col - area.min_col + 1) as usize;
                if rows.saturating_mul(cols) > 262_144 {
                    out.push(WV_ERR);
                    out.extend_from_slice(&excel_err_to_xlerr(ExcelError::Value).to_le_bytes());
                    return;
                }
                out.push(WV_MULTI);
                out.extend_from_slice(&(rows as u32).to_le_bytes());
                out.extend_from_slice(&(cols as u32).to_le_bytes());
                for rr in area.min_row..=area.max_row {
                    for cc in area.min_col..=area.max_col {
                        let cv = ctx.wb.get_cell_value_by_index(ctx.origin_sheet_idx, rr, cc);
                        write_cell_wire(&cv, out);
                    }
                }
            } else {
                let cv = eval_scalar_from_arg(Some(src), ctx);
                write_coerced_scalar_wire(&cv, target_mask, out);
            }
        }
        _ => {
            out.extend_from_slice(&XLRET_INV_XLFN.to_le_bytes());
            out.push(WV_NIL);
        }
    }
}

fn write_coerced_scalar_wire(cv: &CellValue, target_mask: u32, out: &mut Vec<u8>) {
    if target_mask != 0 {
        let tag = match cv {
            CellValue::Empty => XLTYPE_NIL,
            CellValue::Number(_) => XLTYPE_NUM,
            CellValue::Text(_) => XLTYPE_STR,
            CellValue::Bool(_) => XLTYPE_BOOL,
            CellValue::Error(_) => XLTYPE_ERR,
        };
        if (tag & target_mask) == 0 {
            if (target_mask & XLTYPE_NUM) != 0 {
                match coerce_to_number(cv) {
                    Ok(n) => {
                        out.push(WV_NUM);
                        out.extend_from_slice(&n.to_le_bytes());
                    }
                    Err(e) => write_cell_wire(&CellValue::Error(e), out),
                }
                return;
            }
            if (target_mask & XLTYPE_INT) != 0 {
                match coerce_to_number(cv) {
                    Ok(n) => {
                        out.push(WV_INT);
                        out.extend_from_slice(&(n.trunc() as i32).to_le_bytes());
                    }
                    Err(e) => write_cell_wire(&CellValue::Error(e), out),
                }
                return;
            }
            if (target_mask & XLTYPE_STR) != 0 {
                match coerce_to_text(cv) {
                    Ok(s) => write_cell_wire(&CellValue::Text(s), out),
                    Err(e) => write_cell_wire(&CellValue::Error(e), out),
                }
                return;
            }
            if (target_mask & XLTYPE_BOOL) != 0 {
                match coerce_to_bool(cv) {
                    Ok(b) => write_cell_wire(&CellValue::Bool(b), out),
                    Err(e) => write_cell_wire(&CellValue::Error(e), out),
                }
                return;
            }
        }
    }
    write_cell_wire(cv, out);
}

fn read_wire_to_eval(
    cur: &mut WireCursor<'_>,
    origin_sheet_idx: usize,
    depth: usize,
) -> Result<EvalValue, GridError> {
    if depth > MAX_WIRE_MULTI_DEPTH {
        return Ok(EvalValue::Scalar(CellValue::Error(ExcelError::Value)));
    }
    let tag = cur.read_u8()?;
    match tag {
        WV_NIL | WV_MISSING => Ok(EvalValue::Scalar(CellValue::Empty)),
        WV_NUM => Ok(EvalValue::Scalar(CellValue::Number(cur.read_f64()?))),
        WV_INT => Ok(EvalValue::Scalar(CellValue::Number(cur.read_i32()? as f64))),
        WV_STR => Ok(EvalValue::Scalar(CellValue::Text(cur.read_str()?))),
        WV_BOOL => Ok(EvalValue::Scalar(CellValue::Bool(cur.read_u8()? != 0))),
        WV_ERR => Ok(EvalValue::Scalar(CellValue::Error(xlerr_to_excel_err(
            cur.read_i32()?,
        )))),
        WV_SREF => {
            let r0 = cur.read_i32()?;
            let r1 = cur.read_i32()?;
            let c0 = cur.read_i32()?;
            let c1 = cur.read_i32()?;
            if r0 < 0
                || c0 < 0
                || r1 < r0
                || c1 < c0
                || (r1 as u32) >= MAX_ROWS
                || (c1 as u32) >= MAX_COLS as u32
            {
                return Ok(EvalValue::Scalar(CellValue::Error(ExcelError::Ref)));
            }
            Ok(EvalValue::Ref(RefValue {
                areas: vec![SheetArea {
                    sheet_indices: vec![origin_sheet_idx],
                    missing_sheet_key: None,
                    min_row: r0 as u32,
                    max_row: r1 as u32,
                    min_col: c0 as u16,
                    max_col: c1 as u16,
                }],
            }))
        }
        WV_MULTI => {
            let rows = cur.read_u32()? as usize;
            let cols = cur.read_u32()? as usize;
            if rows == 0 || cols == 0 || rows.saturating_mul(cols) > MAX_WIRE_MULTI_ELEMS {
                return Ok(EvalValue::Scalar(CellValue::Error(ExcelError::Value)));
            }
            let mut grid = Vec::with_capacity(rows);
            for _ in 0..rows {
                let mut row = Vec::with_capacity(cols);
                for _ in 0..cols {
                    let cv = match read_wire_to_eval(cur, origin_sheet_idx, depth + 1)? {
                        EvalValue::Scalar(v) => v,
                        _ => CellValue::Error(ExcelError::Value),
                    };
                    row.push(cv);
                }
                grid.push(row);
            }
            Ok(EvalValue::Array(grid))
        }
        _ => Ok(EvalValue::Scalar(CellValue::Error(ExcelError::Value))),
    }
}
