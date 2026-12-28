use std::collections::HashMap;

use crate::formula::array_class::{
    for_file, is_toolpak_function, is_volatile, signature, Class, RangeNames, Want,
};
use crate::formula::ast::{BinaryOp, Expr, PostfixOp, RefCoord, SheetRefTarget, UnaryOp};
use crate::formula::eval::resolve_structured_ref_area;
use crate::formula::parser::{ooxml_future_function_prefix, parse_formula};
use crate::grid::{CellCoord, ExcelError, GridError, Workbook};
use crate::{MAX_COLS, MAX_ROWS};

/// Binary worksheet formula encoding flavor.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum BiffVariant {
    Biff8,
    Biff12,
}

/// Resolved target of an `EXTERNSHEET` / `BrtXti` entry.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) enum ExternSheetRef {
    SelfSheet(usize),
    SelfSheetRange(usize, usize),
    ExternalSheet { book: String, sheet: String },
    Invalid,
}

/// Workbook/sheet defined-name entry available during RPN decompilation.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct RpnNameEntry {
    pub name: String,
    pub scope_sheet: Option<usize>,
}

/// Result of decompiling a BIFF RPN formula byte stream.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) enum DecompiledRpn {
    Formula(String),
    SharedMaster { base_row: u32, base_col: u16 },
    DataTable { base_row: u32, base_col: u16 },
}

/// Context needed to turn BIFF8/BIFF12 RPN tokens into canonical Excel formula strings.
pub(crate) struct RpnContext<'a> {
    pub variant: BiffVariant,
    pub sheet_names: &'a [String],
    pub extern_sheets: &'a [ExternSheetRef],
    pub defined_names: &'a [RpnNameEntry],
    pub extern_names: &'a HashMap<(u16, u16), String>,
    pub base_row: u32,
    pub base_col: u16,
    pub codepage: u16,
}

#[derive(Debug, Clone)]
struct ExprNode {
    text: String,
    prec: u8,
}

impl ExprNode {
    fn atom(text: impl Into<String>) -> Self {
        Self {
            text: text.into(),
            prec: 100,
        }
    }

    fn with_prec(text: impl Into<String>, prec: u8) -> Self {
        Self {
            text: text.into(),
            prec,
        }
    }

    fn wrap_if_lt(&self, min_prec: u8) -> String {
        if self.prec < min_prec {
            format!("({})", self.text)
        } else {
            self.text.clone()
        }
    }

    fn wrap_if_le(&self, max_prec: u8) -> String {
        if self.prec <= max_prec {
            format!("({})", self.text)
        } else {
            self.text.clone()
        }
    }
}

/// Decodes a BIFF error byte (`0x00..=0x2F`) into [`ExcelError`].
pub(crate) fn excel_error_from_code(code: u8) -> ExcelError {
    match code {
        0x00 => ExcelError::Null,
        0x07 => ExcelError::Div0,
        0x0F => ExcelError::Value,
        0x17 => ExcelError::Ref,
        0x1D => ExcelError::Name,
        0x24 => ExcelError::Num,
        0x2A => ExcelError::Na,
        0x2B => ExcelError::Na,
        0x2C => ExcelError::Spill,
        0x2F => ExcelError::Calc,
        _ => ExcelError::Value,
    }
}

/// Formats a zero-based column index as uppercase Excel column letters (`A`, `B`, ..., `XFD`).
pub(crate) fn col_to_letters(col: u32) -> String {
    let mut n = col + 1;
    let mut chars = Vec::new();
    while n > 0 {
        let rem = ((n - 1) % 26) as u8;
        chars.push((b'A' + rem) as char);
        n = (n - 1) / 26;
    }
    chars.into_iter().rev().collect()
}

/// Formats a single cell coordinate with `$` prefixes according to `row_rel` / `col_rel`.
pub(crate) fn format_cell_ref(row: u32, col: u16, row_rel: bool, col_rel: bool) -> String {
    let mut out = String::with_capacity(8);
    if !col_rel {
        out.push('$');
    }
    out.push_str(&col_to_letters(col as u32));
    if !row_rel {
        out.push('$');
    }
    out.push_str(&(row + 1).to_string());
    out
}

fn needs_sheet_quoting(name: &str) -> bool {
    if name.is_empty() {
        return true;
    }
    let first = name.chars().next().unwrap_or('_');
    if !first.is_alphabetic() && first != '_' && first != '\\' {
        return true;
    }
    let all_simple = name
        .chars()
        .all(|c| c.is_alphanumeric() || c == '_' || c == '.');
    if !all_simple {
        return true;
    }
    // Avoid collision with A1/R1C1-like names (`Sheet` with digits, `R`, `C`, etc.).
    let up = name.to_ascii_uppercase();
    if up == "R" || up == "C" {
        return true;
    }
    let mut alpha_len = 0usize;
    let mut digits_started = false;
    let mut only_alnum = true;
    for b in up.bytes() {
        if !digits_started && b.is_ascii_alphabetic() {
            alpha_len += 1;
        } else if b.is_ascii_digit() {
            digits_started = true;
        } else {
            only_alnum = false;
            break;
        }
    }
    only_alnum && digits_started && (1..=3).contains(&alpha_len)
}

/// Formats a sheet or `Sheet1:Sheet3` prefix with quoting if needed (no trailing `!`).
pub(crate) fn format_sheet_prefix(name: &str) -> String {
    if needs_sheet_quoting(name) {
        let escaped = name.replace('\'', "''");
        format!("'{escaped}'")
    } else {
        name.to_string()
    }
}

fn format_extern_sheet_prefix(ctx: &RpnContext<'_>, ixti: u16) -> Option<String> {
    let entry = ctx.extern_sheets.get(ixti as usize)?;
    match entry {
        ExternSheetRef::SelfSheet(idx) => {
            let name = ctx.sheet_names.get(*idx)?;
            Some(format_sheet_prefix(name))
        }
        ExternSheetRef::SelfSheetRange(first, last) => {
            if first == last {
                let name = ctx.sheet_names.get(*first)?;
                Some(format_sheet_prefix(name))
            } else {
                let s1 = ctx.sheet_names.get(*first)?;
                let s2 = ctx.sheet_names.get(*last)?;
                let combined = format!("{s1}:{s2}");
                if needs_sheet_quoting(s1) || needs_sheet_quoting(s2) {
                    Some(format!("'{}'", combined.replace('\'', "''")))
                } else {
                    Some(combined)
                }
            }
        }
        ExternSheetRef::ExternalSheet { book, sheet } => {
            let raw = format!("[{book}]{sheet}");
            Some(format!("'{}'", raw.replace('\'', "''")))
        }
        ExternSheetRef::Invalid => None,
    }
}

fn max_row_for(variant: BiffVariant) -> u32 {
    match variant {
        BiffVariant::Biff8 => 65_535,
        BiffVariant::Biff12 => MAX_ROWS - 1,
    }
}

fn max_col_for(variant: BiffVariant) -> u16 {
    match variant {
        BiffVariant::Biff8 => 255,
        BiffVariant::Biff12 => MAX_COLS - 1,
    }
}

struct AreaRefSpec {
    r0: u32,
    r1: u32,
    c0: u16,
    c1: u16,
    r0_rel: bool,
    r1_rel: bool,
    c0_rel: bool,
    c1_rel: bool,
}

fn format_area_ref(variant: BiffVariant, area: AreaRefSpec) -> String {
    let AreaRefSpec {
        r0,
        r1,
        c0,
        c1,
        r0_rel,
        r1_rel,
        c0_rel,
        c1_rel,
    } = area;
    let max_r = max_row_for(variant);
    let max_c = max_col_for(variant);
    if r0 == 0 && r1 == max_r && (c0 > 0 || c1 < max_c) {
        let p0 = if c0_rel {
            col_to_letters(c0 as u32)
        } else {
            format!("${}", col_to_letters(c0 as u32))
        };
        let p1 = if c1_rel {
            col_to_letters(c1 as u32)
        } else {
            format!("${}", col_to_letters(c1 as u32))
        };
        return format!("{p0}:{p1}");
    }
    if c0 == 0 && c1 == max_c && (r0 > 0 || r1 < max_r) {
        let p0 = if r0_rel {
            (r0 + 1).to_string()
        } else {
            format!("${}", r0 + 1)
        };
        let p1 = if r1_rel {
            (r1 + 1).to_string()
        } else {
            format!("${}", r1 + 1)
        };
        return format!("{p0}:{p1}");
    }
    let tl = format_cell_ref(r0, c0, r0_rel, c0_rel);
    let br = format_cell_ref(r1, c1, r1_rel, c1_rel);
    format!("{tl}:{br}")
}

fn wrap_rel_row(variant: BiffVariant, base: u32, delta: i32) -> u32 {
    let mod_n = (max_row_for(variant) as i64) + 1;
    let v = (base as i64 + delta as i64).rem_euclid(mod_n);
    v as u32
}

fn wrap_rel_col(variant: BiffVariant, base: u16, delta: i32) -> u16 {
    let mod_n = (max_col_for(variant) as i64) + 1;
    let v = (base as i64 + delta as i64).rem_euclid(mod_n);
    v as u16
}

fn decode_biff8_rel_col_bits(variant: BiffVariant, raw_col: u16) -> (u16, i32, bool, bool) {
    let row_rel = (raw_col & 0x8000) != 0;
    let col_rel = (raw_col & 0x4000) != 0;
    match variant {
        BiffVariant::Biff8 => {
            let col = raw_col & 0x00FF;
            let delta = (col as u8 as i8) as i32;
            (col, delta, row_rel, col_rel)
        }
        BiffVariant::Biff12 => {
            let col = raw_col & 0x3FFF;
            let delta = (((col << 2) as i16) >> 2) as i32;
            (col, delta, row_rel, col_rel)
        }
    }
}

fn strip_excel_fn_prefix(raw: &str) -> &str {
    if let Some(s) = raw.strip_prefix("_xlfn._xlws.") {
        s
    } else if let Some(s) = raw.strip_prefix("_xlfn.") {
        s
    } else if let Some(s) = raw.strip_prefix("_xll.") {
        s
    } else {
        raw
    }
}

fn format_number_literal(n: f64) -> String {
    if !n.is_finite() {
        return "#NUM!".to_string();
    }
    if n == 0.0 {
        return "0".to_string();
    }
    if n.fract() == 0.0 && n.abs() < 1e15 {
        return format!("{n:.0}");
    }
    let s = format!("{n}");
    s
}

fn escape_formula_string(s: &str) -> String {
    let mut out = String::with_capacity(s.len() + 2);
    out.push('"');
    for ch in s.chars() {
        if ch == '"' {
            out.push_str("\"\"");
        } else {
            out.push(ch);
        }
    }
    out.push('"');
    out
}

pub(crate) fn decode_biff8_ansi(bytes: &[u8], codepage: u16) -> String {
    if codepage == 1258 {
        if let Some(cow) =
            encoding_rs::WINDOWS_1258.decode_without_bom_handling_and_without_replacement(bytes)
        {
            return cow.into_owned();
        }
    }
    let enc = match codepage {
        1258 => encoding_rs::WINDOWS_1258,
        1252 | 10000 | 32769 => encoding_rs::WINDOWS_1252,
        1250 => encoding_rs::WINDOWS_1250,
        1251 => encoding_rs::WINDOWS_1251,
        1253 => encoding_rs::WINDOWS_1253,
        1254 => encoding_rs::WINDOWS_1254,
        1255 => encoding_rs::WINDOWS_1255,
        1256 => encoding_rs::WINDOWS_1256,
        1257 => encoding_rs::WINDOWS_1257,
        932 => encoding_rs::SHIFT_JIS,
        936 => encoding_rs::GBK,
        949 => encoding_rs::EUC_KR,
        950 => encoding_rs::BIG5,
        874 => encoding_rs::WINDOWS_874,
        65001 => encoding_rs::UTF_8,
        _ => encoding_rs::WINDOWS_1252,
    };
    let (cow, _, _) = enc.decode(bytes);
    cow.into_owned()
}

pub(crate) fn decode_utf16_le(bytes: &[u8]) -> String {
    let units: Vec<u16> = bytes
        .as_chunks::<2>()
        .0
        .iter()
        .map(|c| u16::from_le_bytes(*c))
        .collect();
    String::from_utf16_lossy(&units)
}

fn read_u16_le(buf: &[u8], pos: &mut usize) -> Result<u16, GridError> {
    let end = pos
        .checked_add(2)
        .filter(|&e| e <= buf.len())
        .ok_or_else(|| GridError::Ooxml("truncated BIFF RPN u16".into()))?;
    let v = u16::from_le_bytes([buf[*pos], buf[*pos + 1]]);
    *pos = end;
    Ok(v)
}

fn read_u32_le(buf: &[u8], pos: &mut usize) -> Result<u32, GridError> {
    let end = pos
        .checked_add(4)
        .filter(|&e| e <= buf.len())
        .ok_or_else(|| GridError::Ooxml("truncated BIFF RPN u32".into()))?;
    let v = u32::from_le_bytes([buf[*pos], buf[*pos + 1], buf[*pos + 2], buf[*pos + 3]]);
    *pos = end;
    Ok(v)
}

fn read_f64_le(buf: &[u8], pos: &mut usize) -> Result<f64, GridError> {
    let end = pos
        .checked_add(8)
        .filter(|&e| e <= buf.len())
        .ok_or_else(|| GridError::Ooxml("truncated BIFF RPN f64".into()))?;
    let v = f64::from_le_bytes(buf[*pos..end].try_into().unwrap());
    *pos = end;
    Ok(v)
}

fn parse_biff8_array_extra(
    extra: &[u8],
    epos: &mut usize,
    codepage: u16,
) -> Result<String, GridError> {
    if epos.checked_add(3).is_none_or(|e| e > extra.len()) {
        return Err(GridError::Ooxml("truncated BIFF8 PtgArray extra".into()));
    }
    let cols = extra[*epos] as usize + 1;
    let rows = u16::from_le_bytes([extra[*epos + 1], extra[*epos + 2]]) as usize + 1;
    *epos += 3;
    let total_cells = rows
        .checked_mul(cols)
        .ok_or_else(|| GridError::Ooxml("BIFF8 PtgArray dimension overflow".into()))?;
    if total_cells > extra.len().saturating_sub(*epos) {
        return Err(GridError::Ooxml("truncated BIFF8 PtgArray elements".into()));
    }

    let mut row_strs = Vec::with_capacity(rows);
    for _ in 0..rows {
        let mut cell_strs = Vec::with_capacity(cols);
        for _ in 0..cols {
            if *epos >= extra.len() {
                return Err(GridError::Ooxml("truncated BIFF8 array element".into()));
            }
            let tag = extra[*epos];
            *epos += 1;
            let text = match tag {
                0x00 => {
                    let Some(end) = epos.checked_add(8).filter(|&e| e <= extra.len()) else {
                        return Err(GridError::Ooxml("truncated BIFF8 array empty".into()));
                    };
                    *epos = end;
                    String::new()
                }
                0x01 => {
                    let n = read_f64_le(extra, epos)?;
                    format_number_literal(n)
                }
                0x02 => {
                    if epos.checked_add(3).is_none_or(|e| e > extra.len()) {
                        return Err(GridError::Ooxml("truncated BIFF8 array str hdr".into()));
                    }
                    let cch = u16::from_le_bytes([extra[*epos], extra[*epos + 1]]) as usize;
                    let grbit = extra[*epos + 2];
                    *epos += 3;
                    let byte_len = if (grbit & 0x01) != 0 {
                        cch.checked_mul(2)
                            .ok_or_else(|| GridError::Ooxml("BIFF8 array str overflow".into()))?
                    } else {
                        cch
                    };
                    let end = epos
                        .checked_add(byte_len)
                        .filter(|&e| e <= extra.len())
                        .ok_or_else(|| {
                            GridError::Ooxml("truncated BIFF8 array str bytes".into())
                        })?;
                    let slice = &extra[*epos..end];
                    *epos = end;
                    let s = if (grbit & 0x01) != 0 {
                        decode_utf16_le(slice)
                    } else {
                        decode_biff8_ansi(slice, codepage)
                    };
                    escape_formula_string(&s)
                }
                0x04 => {
                    let Some(end) = epos.checked_add(8).filter(|&e| e <= extra.len()) else {
                        return Err(GridError::Ooxml("truncated BIFF8 array bool".into()));
                    };
                    let b = extra[*epos] != 0;
                    *epos = end;
                    if b { "TRUE" } else { "FALSE" }.to_string()
                }
                0x10 => {
                    let Some(end) = epos.checked_add(8).filter(|&e| e <= extra.len()) else {
                        return Err(GridError::Ooxml("truncated BIFF8 array err".into()));
                    };
                    let err = excel_error_from_code(extra[*epos]);
                    *epos = end;
                    err.as_str().to_string()
                }
                other => {
                    return Err(GridError::Ooxml(format!(
                        "unsupported BIFF8 array constant element tag 0x{other:02X}"
                    )))
                }
            };
            cell_strs.push(text);
        }
        row_strs.push(cell_strs.join(","));
    }
    Ok(format!("{{{}}}", row_strs.join(";")))
}

fn parse_biff12_array_extra(extra: &[u8], epos: &mut usize) -> Result<String, GridError> {
    if epos.checked_add(8).is_none_or(|e| e > extra.len()) {
        return Err(GridError::Ooxml("truncated BIFF12 PtgArray extra".into()));
    }
    let rows = read_u32_le(extra, epos)? as usize;
    let cols = read_u32_le(extra, epos)? as usize;
    let total_cells = rows
        .checked_mul(cols)
        .ok_or_else(|| GridError::Ooxml("BIFF12 PtgArray dimension overflow".into()))?;
    if rows == 0 || cols == 0 || total_cells > extra.len().saturating_sub(*epos) {
        return Err(GridError::Ooxml(
            "truncated BIFF12 PtgArray elements".into(),
        ));
    }
    let mut row_strs = Vec::with_capacity(rows);
    for _ in 0..rows {
        let mut cell_strs = Vec::with_capacity(cols);
        for _ in 0..cols {
            if *epos >= extra.len() {
                return Err(GridError::Ooxml("truncated BIFF12 array element".into()));
            }
            let tag = extra[*epos];
            *epos += 1;
            let text = match tag {
                0x00 => {
                    let n = read_f64_le(extra, epos)?;
                    format_number_literal(n)
                }
                0x01 => {
                    let cch = read_u16_le(extra, epos)? as usize;
                    let byte_len = cch
                        .checked_mul(2)
                        .ok_or_else(|| GridError::Ooxml("BIFF12 array str overflow".into()))?;
                    let end = epos
                        .checked_add(byte_len)
                        .filter(|&e| e <= extra.len())
                        .ok_or_else(|| {
                            GridError::Ooxml("truncated BIFF12 array str bytes".into())
                        })?;
                    let s = decode_utf16_le(&extra[*epos..end]);
                    *epos = end;
                    escape_formula_string(&s)
                }
                0x02 => {
                    if *epos >= extra.len() {
                        return Err(GridError::Ooxml("truncated BIFF12 array bool".into()));
                    }
                    let b = extra[*epos] != 0;
                    *epos += 1;
                    if b { "TRUE" } else { "FALSE" }.to_string()
                }
                0x04 => {
                    let code = read_u32_le(extra, epos)?;
                    excel_error_from_code(code as u8).as_str().to_string()
                }
                0x10 => String::new(),
                other => {
                    return Err(GridError::Ooxml(format!(
                        "unsupported BIFF12 array constant element tag 0x{other:02X}"
                    )))
                }
            };
            cell_strs.push(text);
        }
        row_strs.push(cell_strs.join(","));
    }
    Ok(format!("{{{}}}", row_strs.join(";")))
}

fn pop_args(stack: &mut Vec<ExprNode>, count: usize) -> Result<Vec<ExprNode>, GridError> {
    if stack.len() < count {
        return Err(GridError::Ooxml(format!(
            "BIFF RPN stack underflow: need {count}, have {}",
            stack.len()
        )));
    }
    let split_at = stack.len() - count;
    Ok(stack.split_off(split_at))
}

fn pop_binary(stack: &mut Vec<ExprNode>) -> Result<(ExprNode, ExprNode), GridError> {
    if stack.len() < 2 {
        return Err(GridError::Ooxml("BIFF RPN binary stack underflow".into()));
    }
    let rhs = stack.pop().unwrap();
    let lhs = stack.pop().unwrap();
    Ok((lhs, rhs))
}

fn call_node(name: &str, args: Vec<ExprNode>) -> ExprNode {
    // `x#` and `@x` are calls in a file
    if args.len() == 1 && name.eq_ignore_ascii_case("ANCHORARRAY") {
        return ExprNode::with_prec(format!("{}#", args[0].wrap_if_lt(95)), 95);
    }
    if args.len() == 1 && name.eq_ignore_ascii_case("SINGLE") {
        return ExprNode::with_prec(format!("@{}", args[0].wrap_if_lt(75)), 75);
    }
    let args: Vec<String> = args.into_iter().map(|a| a.text).collect();
    ExprNode::atom(format!("{name}({})", args.join(",")))
}

/// Decompiles BIFF8 or BIFF12 RPN bytes (`rgce` + trailing `extra`) into an Excel formula string.
pub(crate) fn decompile_rpn(
    ctx: &RpnContext<'_>,
    rgce: &[u8],
    extra: &[u8],
) -> Result<DecompiledRpn, GridError> {
    if rgce.is_empty() {
        return Ok(DecompiledRpn::Formula(String::new()));
    }
    let mut stack: Vec<ExprNode> = Vec::with_capacity(16);
    let mut pos = 0usize;
    let mut epos = 0usize;

    while pos < rgce.len() {
        let raw_ptg = rgce[pos];
        pos += 1;
        let ptg = if raw_ptg >= 0x20 {
            0x20 + (raw_ptg & 0x1F)
        } else {
            raw_ptg
        };

        match ptg {
            0x01 => {
                // PtgExp (shared/array formula master pointer)
                return match ctx.variant {
                    BiffVariant::Biff8 => {
                        let rw = read_u16_le(rgce, &mut pos)? as u32;
                        let col = read_u16_le(rgce, &mut pos)?;
                        Ok(DecompiledRpn::SharedMaster {
                            base_row: rw,
                            base_col: col,
                        })
                    }
                    BiffVariant::Biff12 => {
                        let rw = read_u32_le(rgce, &mut pos)?;
                        let col = if pos.checked_add(4).is_some_and(|e| e <= rgce.len()) {
                            read_u32_le(rgce, &mut pos)? as u16
                        } else if pos.checked_add(2).is_some_and(|e| e <= rgce.len()) {
                            read_u16_le(rgce, &mut pos)?
                        } else if let Some(end) = epos.checked_add(4).filter(|&e| e <= extra.len())
                        {
                            u32::from_le_bytes(extra[epos..end].try_into().unwrap()) as u16
                        } else {
                            ctx.base_col
                        };
                        Ok(DecompiledRpn::SharedMaster {
                            base_row: rw,
                            base_col: col,
                        })
                    }
                };
            }
            0x02 => {
                // PtgTbl (data table formula)
                return match ctx.variant {
                    BiffVariant::Biff8 => {
                        let rw = read_u16_le(rgce, &mut pos)? as u32;
                        let col = read_u16_le(rgce, &mut pos)?;
                        Ok(DecompiledRpn::DataTable {
                            base_row: rw,
                            base_col: col,
                        })
                    }
                    BiffVariant::Biff12 => {
                        let rw = read_u32_le(rgce, &mut pos)?;
                        let col = if pos.checked_add(4).is_some_and(|e| e <= rgce.len()) {
                            read_u32_le(rgce, &mut pos)? as u16
                        } else if pos.checked_add(2).is_some_and(|e| e <= rgce.len()) {
                            read_u16_le(rgce, &mut pos)?
                        } else if let Some(end) = epos.checked_add(4).filter(|&e| e <= extra.len())
                        {
                            u32::from_le_bytes(extra[epos..end].try_into().unwrap()) as u16
                        } else {
                            ctx.base_col
                        };
                        Ok(DecompiledRpn::DataTable {
                            base_row: rw,
                            base_col: col,
                        })
                    }
                };
            }
            0x03 | 0x04 => {
                let (l, r) = pop_binary(&mut stack)?;
                let op = if ptg == 0x03 { "+" } else { "-" };
                let left = l.wrap_if_lt(40);
                let right = if ptg == 0x04 {
                    r.wrap_if_le(40)
                } else {
                    r.wrap_if_lt(40)
                };
                stack.push(ExprNode::with_prec(format!("{left}{op}{right}"), 40));
            }
            0x05 | 0x06 => {
                let (l, r) = pop_binary(&mut stack)?;
                let op = if ptg == 0x05 { "*" } else { "/" };
                let left = l.wrap_if_lt(50);
                let right = if ptg == 0x06 {
                    r.wrap_if_le(50)
                } else {
                    r.wrap_if_lt(50)
                };
                stack.push(ExprNode::with_prec(format!("{left}{op}{right}"), 50));
            }
            0x07 => {
                let (l, r) = pop_binary(&mut stack)?;
                let left = l.wrap_if_lt(60);
                let right = r.wrap_if_le(60);
                stack.push(ExprNode::with_prec(format!("{left}^{right}"), 60));
            }
            0x08 => {
                let (l, r) = pop_binary(&mut stack)?;
                let left = l.wrap_if_lt(30);
                let right = r.wrap_if_lt(30);
                stack.push(ExprNode::with_prec(format!("{left}&{right}"), 30));
            }
            0x09..=0x0E => {
                let (l, r) = pop_binary(&mut stack)?;
                let op = match ptg {
                    0x09 => "<",
                    0x0A => "<=",
                    0x0B => "=",
                    0x0C => ">=",
                    0x0D => ">",
                    _ => "<>",
                };
                let left = l.wrap_if_lt(20);
                let right = r.wrap_if_lt(20);
                stack.push(ExprNode::with_prec(format!("{left}{op}{right}"), 20));
            }
            0x0F..=0x11 => {
                let (l, r) = pop_binary(&mut stack)?;
                let (op, prec) = match ptg {
                    0x0F => (" ", 91u8),
                    0x10 => (",", 90u8),
                    _ => (":", 92u8),
                };
                let left = l.wrap_if_lt(prec);
                let right = r.wrap_if_lt(prec);
                stack.push(ExprNode::with_prec(format!("{left}{op}{right}"), prec));
            }
            0x12 | 0x13 => {
                let a = stack
                    .pop()
                    .ok_or_else(|| GridError::Ooxml("BIFF RPN unary stack underflow".into()))?;
                let sign = if ptg == 0x12 { "+" } else { "-" };
                let inner = a.wrap_if_lt(70);
                stack.push(ExprNode::with_prec(format!("{sign}{inner}"), 70));
            }
            0x14 => {
                let a = stack
                    .pop()
                    .ok_or_else(|| GridError::Ooxml("BIFF RPN percent stack underflow".into()))?;
                let inner = a.wrap_if_lt(80);
                stack.push(ExprNode::with_prec(format!("{inner}%"), 80));
            }
            0x15 => {
                let a = stack
                    .pop()
                    .ok_or_else(|| GridError::Ooxml("BIFF RPN paren stack underflow".into()))?;
                stack.push(ExprNode::atom(format!("({})", a.text)));
            }
            0x16 => {
                stack.push(ExprNode::atom(""));
            }
            0x17 => {
                // PtgStr
                let s = match ctx.variant {
                    BiffVariant::Biff8 => {
                        if pos.checked_add(2).is_none_or(|e| e > rgce.len()) {
                            return Err(GridError::Ooxml("truncated BIFF8 PtgStr".into()));
                        }
                        let cch = rgce[pos] as usize;
                        let grbit = rgce[pos + 1];
                        pos += 2;
                        let blen = if (grbit & 0x01) != 0 {
                            cch.checked_mul(2)
                                .ok_or_else(|| GridError::Ooxml("BIFF8 PtgStr overflow".into()))?
                        } else {
                            cch
                        };
                        let end = pos
                            .checked_add(blen)
                            .filter(|&e| e <= rgce.len())
                            .ok_or_else(|| {
                                GridError::Ooxml("truncated BIFF8 PtgStr chars".into())
                            })?;
                        let slice = &rgce[pos..end];
                        pos = end;
                        if (grbit & 0x01) != 0 {
                            decode_utf16_le(slice)
                        } else {
                            decode_biff8_ansi(slice, ctx.codepage)
                        }
                    }
                    BiffVariant::Biff12 => {
                        let cch = read_u16_le(rgce, &mut pos)? as usize;
                        let blen = cch
                            .checked_mul(2)
                            .ok_or_else(|| GridError::Ooxml("BIFF12 PtgStr overflow".into()))?;
                        let end = pos
                            .checked_add(blen)
                            .filter(|&e| e <= rgce.len())
                            .ok_or_else(|| {
                                GridError::Ooxml("truncated BIFF12 PtgStr chars".into())
                            })?;
                        let s = decode_utf16_le(&rgce[pos..end]);
                        pos = end;
                        s
                    }
                };
                stack.push(ExprNode::atom(escape_formula_string(&s)));
            }
            0x18 => {
                // PtgExtend
                if pos >= rgce.len() {
                    return Err(GridError::Ooxml("truncated BIFF PtgExtend".into()));
                }
                let etpg = rgce[pos];
                pos += 1;
                let skip = match etpg {
                    0x19 | 0x1D => 12,
                    _ => 4,
                };
                let end = pos
                    .checked_add(skip)
                    .filter(|&e| e <= rgce.len())
                    .ok_or_else(|| GridError::Ooxml("truncated BIFF PtgExtend payload".into()))?;
                pos = end;
                stack.push(ExprNode::atom("#REF!"));
            }
            0x19 => {
                // PtgAttr
                let hdr_end = pos
                    .checked_add(3)
                    .filter(|&e| e <= rgce.len())
                    .ok_or_else(|| GridError::Ooxml("truncated BIFF PtgAttr".into()))?;
                let grbit = rgce[pos];
                let w = u16::from_le_bytes([rgce[pos + 1], rgce[pos + 2]]);
                pos = hdr_end;
                if (grbit & 0x04) != 0 {
                    // tAttrChoose: jump table of (w + 1) u16 offsets
                    let tbl_bytes = (w as usize)
                        .checked_add(1)
                        .and_then(|n| n.checked_mul(2))
                        .ok_or_else(|| GridError::Ooxml("BIFF tAttrChoose overflow".into()))?;
                    let end = pos
                        .checked_add(tbl_bytes)
                        .filter(|&e| e <= rgce.len())
                        .ok_or_else(|| GridError::Ooxml("truncated BIFF tAttrChoose".into()))?;
                    pos = end;
                }
                if (grbit & 0x10) != 0 {
                    // tAttrSum
                    let arg = stack.pop().ok_or_else(|| {
                        GridError::Ooxml("BIFF RPN tAttrSum stack underflow".into())
                    })?;
                    stack.push(ExprNode::atom(format!("SUM({})", arg.text)));
                }
            }
            0x1C => {
                if pos >= rgce.len() {
                    return Err(GridError::Ooxml("truncated BIFF PtgErr".into()));
                }
                let err = excel_error_from_code(rgce[pos]);
                pos += 1;
                stack.push(ExprNode::atom(err.as_str()));
            }
            0x1D => {
                if pos >= rgce.len() {
                    return Err(GridError::Ooxml("truncated BIFF PtgBool".into()));
                }
                let b = rgce[pos] != 0;
                pos += 1;
                stack.push(ExprNode::atom(if b { "TRUE" } else { "FALSE" }));
            }
            0x1E => {
                let n = read_u16_le(rgce, &mut pos)?;
                stack.push(ExprNode::atom(n.to_string()));
            }
            0x1F => {
                let n = read_f64_le(rgce, &mut pos)?;
                stack.push(ExprNode::atom(format_number_literal(n)));
            }
            0x20 => {
                // PtgArray
                let skip = match ctx.variant {
                    BiffVariant::Biff8 => 7,
                    BiffVariant::Biff12 => 14,
                };
                let end = pos
                    .checked_add(skip)
                    .filter(|&e| e <= rgce.len())
                    .ok_or_else(|| GridError::Ooxml("truncated BIFF PtgArray".into()))?;
                pos = end;
                let arr_str = match ctx.variant {
                    BiffVariant::Biff8 => parse_biff8_array_extra(extra, &mut epos, ctx.codepage)?,
                    BiffVariant::Biff12 => parse_biff12_array_extra(extra, &mut epos)?,
                };
                stack.push(ExprNode::atom(arr_str));
            }
            0x21 => {
                // PtgFunc
                let iftab = read_u16_le(rgce, &mut pos)?;
                let (raw_name, fixed) = BIFF_FUNCTIONS
                    .get(iftab as usize)
                    .copied()
                    .unwrap_or(("", None));
                if raw_name.is_empty() {
                    return Err(GridError::Ooxml(format!("unknown BIFF PtgFunc id {iftab}")));
                }
                let argc = fixed.ok_or_else(|| {
                    GridError::Ooxml(format!(
                        "BIFF PtgFunc {iftab} ({raw_name}) has variable arity"
                    ))
                })? as usize;
                let args = pop_args(&mut stack, argc)?;
                let fname = strip_excel_fn_prefix(raw_name);
                stack.push(call_node(fname, args));
            }
            0x22 => {
                // PtgFuncVar
                let end = pos
                    .checked_add(3)
                    .filter(|&e| e <= rgce.len())
                    .ok_or_else(|| GridError::Ooxml("truncated BIFF PtgFuncVar".into()))?;
                let cparams = (rgce[pos] & 0x7F) as usize;
                let iftab = u16::from_le_bytes([rgce[pos + 1], rgce[pos + 2]]) & 0x7FFF;
                pos = end;
                if iftab == 255 {
                    if cparams == 0 {
                        return Err(GridError::Ooxml("BIFF PtgFuncVar(255) with 0 args".into()));
                    }
                    let mut args = pop_args(&mut stack, cparams)?;
                    let fn_node = args.remove(0);
                    let fname = strip_excel_fn_prefix(&fn_node.text).to_string();
                    stack.push(call_node(&fname, args));
                } else {
                    let (raw_name, _) = BIFF_FUNCTIONS
                        .get(iftab as usize)
                        .copied()
                        .unwrap_or(("", None));
                    if raw_name.is_empty() {
                        return Err(GridError::Ooxml(format!(
                            "unknown BIFF PtgFuncVar id {iftab}"
                        )));
                    }
                    let args = pop_args(&mut stack, cparams)?;
                    let fname = strip_excel_fn_prefix(raw_name);
                    stack.push(call_node(fname, args));
                }
            }
            0x23 => {
                // PtgName
                let name_idx = match ctx.variant {
                    BiffVariant::Biff8 => {
                        let idx = read_u16_le(rgce, &mut pos)? as usize;
                        let _reserved = read_u16_le(rgce, &mut pos)?;
                        idx
                    }
                    BiffVariant::Biff12 => read_u32_le(rgce, &mut pos)? as usize,
                };
                let text = name_idx
                    .checked_sub(1)
                    .and_then(|i| ctx.defined_names.get(i))
                    .map(|n| n.name.strip_prefix("_xlpm.").unwrap_or(&n.name).to_string())
                    .unwrap_or_else(|| "#NAME?".to_string());
                stack.push(ExprNode::atom(text));
            }
            0x24 | 0x2C => {
                // PtgRef / PtgRefN
                let is_rel_n = ptg == 0x2C;
                let (rw_u, raw_col) = match ctx.variant {
                    BiffVariant::Biff8 => {
                        let r = read_u16_le(rgce, &mut pos)?;
                        let c = read_u16_le(rgce, &mut pos)?;
                        (r as i32, c)
                    }
                    BiffVariant::Biff12 => {
                        let r = read_u32_le(rgce, &mut pos)? as i32;
                        let c = read_u16_le(rgce, &mut pos)?;
                        (r, c)
                    }
                };
                let (col_abs, col_delta, row_rel, col_rel) =
                    decode_biff8_rel_col_bits(ctx.variant, raw_col);
                let (row, col) = if is_rel_n {
                    let r_delta = match ctx.variant {
                        BiffVariant::Biff8 => (rw_u as i16) as i32,
                        BiffVariant::Biff12 => rw_u,
                    };
                    let r = if row_rel {
                        wrap_rel_row(ctx.variant, ctx.base_row, r_delta)
                    } else {
                        rw_u as u32
                    };
                    let c = if col_rel {
                        wrap_rel_col(ctx.variant, ctx.base_col, col_delta)
                    } else {
                        col_abs
                    };
                    (r, c)
                } else {
                    (rw_u as u32, col_abs)
                };
                stack.push(ExprNode::atom(format_cell_ref(row, col, row_rel, col_rel)));
            }
            0x25 | 0x2D => {
                // PtgArea / PtgAreaN
                let is_rel_n = ptg == 0x2D;
                let (r0_raw, r1_raw, c0_raw, c1_raw) = match ctx.variant {
                    BiffVariant::Biff8 => (
                        read_u16_le(rgce, &mut pos)? as i32,
                        read_u16_le(rgce, &mut pos)? as i32,
                        read_u16_le(rgce, &mut pos)?,
                        read_u16_le(rgce, &mut pos)?,
                    ),
                    BiffVariant::Biff12 => (
                        read_u32_le(rgce, &mut pos)? as i32,
                        read_u32_le(rgce, &mut pos)? as i32,
                        read_u16_le(rgce, &mut pos)?,
                        read_u16_le(rgce, &mut pos)?,
                    ),
                };
                let (c0_abs, c0_delta, r0_rel, c0_rel) =
                    decode_biff8_rel_col_bits(ctx.variant, c0_raw);
                let (c1_abs, c1_delta, r1_rel, c1_rel) =
                    decode_biff8_rel_col_bits(ctx.variant, c1_raw);
                let (r0, r1, c0, c1) = if is_rel_n {
                    let rd0 = match ctx.variant {
                        BiffVariant::Biff8 => (r0_raw as i16) as i32,
                        BiffVariant::Biff12 => r0_raw,
                    };
                    let rd1 = match ctx.variant {
                        BiffVariant::Biff8 => (r1_raw as i16) as i32,
                        BiffVariant::Biff12 => r1_raw,
                    };
                    (
                        if r0_rel {
                            wrap_rel_row(ctx.variant, ctx.base_row, rd0)
                        } else {
                            r0_raw as u32
                        },
                        if r1_rel {
                            wrap_rel_row(ctx.variant, ctx.base_row, rd1)
                        } else {
                            r1_raw as u32
                        },
                        if c0_rel {
                            wrap_rel_col(ctx.variant, ctx.base_col, c0_delta)
                        } else {
                            c0_abs
                        },
                        if c1_rel {
                            wrap_rel_col(ctx.variant, ctx.base_col, c1_delta)
                        } else {
                            c1_abs
                        },
                    )
                } else {
                    (r0_raw as u32, r1_raw as u32, c0_abs, c1_abs)
                };
                stack.push(ExprNode::atom(format_area_ref(
                    ctx.variant,
                    AreaRefSpec {
                        r0,
                        r1,
                        c0,
                        c1,
                        r0_rel,
                        r1_rel,
                        c0_rel,
                        c1_rel,
                    },
                )));
            }
            0x26..=0x28 => {
                // PtgMemArea / PtgMemErr / PtgMemNoMem
                let end = pos
                    .checked_add(6)
                    .filter(|&e| e <= rgce.len())
                    .ok_or_else(|| GridError::Ooxml("truncated BIFF PtgMemArea/Err".into()))?;
                pos = end;
            }
            0x29 => {
                // PtgMemFunc: u16 cce (sub-tokens follow immediately inline)
                let _cce = read_u16_le(rgce, &mut pos)?;
            }
            0x2A => {
                let skip = match ctx.variant {
                    BiffVariant::Biff8 => 4,
                    BiffVariant::Biff12 => 6,
                };
                let end = pos
                    .checked_add(skip)
                    .filter(|&e| e <= rgce.len())
                    .ok_or_else(|| GridError::Ooxml("truncated BIFF PtgRefErr".into()))?;
                pos = end;
                stack.push(ExprNode::atom("#REF!"));
            }
            0x2B => {
                let skip = match ctx.variant {
                    BiffVariant::Biff8 => 8,
                    BiffVariant::Biff12 => 12,
                };
                let end = pos
                    .checked_add(skip)
                    .filter(|&e| e <= rgce.len())
                    .ok_or_else(|| GridError::Ooxml("truncated BIFF PtgAreaErr".into()))?;
                pos = end;
                stack.push(ExprNode::atom("#REF!"));
            }
            0x39 => {
                // PtgNameX
                let (ixti, name_idx) = match ctx.variant {
                    BiffVariant::Biff8 => {
                        let i = read_u16_le(rgce, &mut pos)?;
                        let n = read_u16_le(rgce, &mut pos)?;
                        let _res = read_u16_le(rgce, &mut pos)?;
                        (i, n)
                    }
                    BiffVariant::Biff12 => {
                        let i = read_u16_le(rgce, &mut pos)?;
                        let n = read_u32_le(rgce, &mut pos)? as u16;
                        (i, n)
                    }
                };
                let resolved = ctx
                    .extern_names
                    .get(&(ixti, name_idx))
                    .cloned()
                    .or_else(|| {
                        name_idx
                            .checked_sub(1)
                            .and_then(|idx| ctx.defined_names.get(idx as usize))
                            .map(|d| d.name.clone())
                    })
                    .unwrap_or_else(|| "#NAME?".to_string());
                stack.push(ExprNode::atom(resolved));
            }
            0x3A => {
                // PtgRef3d
                let (ixti, rw, raw_col) = match ctx.variant {
                    BiffVariant::Biff8 => (
                        read_u16_le(rgce, &mut pos)?,
                        read_u16_le(rgce, &mut pos)? as u32,
                        read_u16_le(rgce, &mut pos)?,
                    ),
                    BiffVariant::Biff12 => (
                        read_u16_le(rgce, &mut pos)?,
                        read_u32_le(rgce, &mut pos)?,
                        read_u16_le(rgce, &mut pos)?,
                    ),
                };
                let (col, _, row_rel, col_rel) = decode_biff8_rel_col_bits(ctx.variant, raw_col);
                let cell = format_cell_ref(rw, col, row_rel, col_rel);
                if let Some(prefix) = format_extern_sheet_prefix(ctx, ixti) {
                    stack.push(ExprNode::atom(format!("{prefix}!{cell}")));
                } else {
                    stack.push(ExprNode::atom("#REF!"));
                }
            }
            0x3B => {
                // PtgArea3d
                let (ixti, r0, r1, c0_raw, c1_raw) = match ctx.variant {
                    BiffVariant::Biff8 => (
                        read_u16_le(rgce, &mut pos)?,
                        read_u16_le(rgce, &mut pos)? as u32,
                        read_u16_le(rgce, &mut pos)? as u32,
                        read_u16_le(rgce, &mut pos)?,
                        read_u16_le(rgce, &mut pos)?,
                    ),
                    BiffVariant::Biff12 => (
                        read_u16_le(rgce, &mut pos)?,
                        read_u32_le(rgce, &mut pos)?,
                        read_u32_le(rgce, &mut pos)?,
                        read_u16_le(rgce, &mut pos)?,
                        read_u16_le(rgce, &mut pos)?,
                    ),
                };
                let (c0, _, r0_rel, c0_rel) = decode_biff8_rel_col_bits(ctx.variant, c0_raw);
                let (c1, _, r1_rel, c1_rel) = decode_biff8_rel_col_bits(ctx.variant, c1_raw);
                let area = format_area_ref(
                    ctx.variant,
                    AreaRefSpec {
                        r0,
                        r1,
                        c0,
                        c1,
                        r0_rel,
                        r1_rel,
                        c0_rel,
                        c1_rel,
                    },
                );
                if let Some(prefix) = format_extern_sheet_prefix(ctx, ixti) {
                    stack.push(ExprNode::atom(format!("{prefix}!{area}")));
                } else {
                    stack.push(ExprNode::atom("#REF!"));
                }
            }
            0x3C => {
                let skip = match ctx.variant {
                    BiffVariant::Biff8 => 6,
                    BiffVariant::Biff12 => 8,
                };
                let end = pos
                    .checked_add(skip)
                    .filter(|&e| e <= rgce.len())
                    .ok_or_else(|| GridError::Ooxml("truncated BIFF PtgRefErr3d".into()))?;
                pos = end;
                stack.push(ExprNode::atom("#REF!"));
            }
            0x3D => {
                let skip = match ctx.variant {
                    BiffVariant::Biff8 => 10,
                    BiffVariant::Biff12 => 14,
                };
                let end = pos
                    .checked_add(skip)
                    .filter(|&e| e <= rgce.len())
                    .ok_or_else(|| GridError::Ooxml("truncated BIFF PtgAreaErr3d".into()))?;
                pos = end;
                stack.push(ExprNode::atom("#REF!"));
            }
            other => {
                return Err(GridError::Ooxml(format!(
                    "unsupported BIFF RPN token 0x{other:02X} (raw 0x{raw_ptg:02X})"
                )));
            }
        }
    }

    if stack.len() != 1 {
        return Err(GridError::Ooxml(format!(
            "BIFF RPN finished with stack height {} (expected 1)",
            stack.len()
        )));
    }
    Ok(DecompiledRpn::Formula(format!(
        "={}",
        stack.pop().unwrap().text
    )))
}

/// Official Office 16 BIFF function table (`0..=736`) -> `(NAME, fixed_arity)`.
static BIFF_FUNCTIONS: &[(&str, Option<u8>)] = &[
    ("COUNT", None),
    ("IF", None),
    ("ISNA", Some(1)),
    ("ISERROR", Some(1)),
    ("SUM", None),
    ("AVERAGE", None),
    ("MIN", None),
    ("MAX", None),
    ("ROW", None),
    ("COLUMN", None),
    ("NA", Some(0)),
    ("NPV", None),
    ("STDEV", None),
    ("DOLLAR", None),
    ("FIXED", None),
    ("SIN", Some(1)),
    ("COS", Some(1)),
    ("TAN", Some(1)),
    ("ATAN", Some(1)),
    ("PI", Some(0)),
    ("SQRT", Some(1)),
    ("EXP", Some(1)),
    ("LN", Some(1)),
    ("LOG10", Some(1)),
    ("ABS", Some(1)),
    ("INT", Some(1)),
    ("SIGN", Some(1)),
    ("ROUND", Some(2)),
    ("LOOKUP", None),
    ("INDEX", None),
    ("REPT", Some(2)),
    ("MID", Some(3)),
    ("LEN", Some(1)),
    ("VALUE", Some(1)),
    ("TRUE", Some(0)),
    ("FALSE", Some(0)),
    ("AND", None),
    ("OR", None),
    ("NOT", Some(1)),
    ("MOD", Some(2)),
    ("DCOUNT", Some(3)),
    ("DSUM", Some(3)),
    ("DAVERAGE", Some(3)),
    ("DMIN", Some(3)),
    ("DMAX", Some(3)),
    ("DSTDEV", Some(3)),
    ("VAR", None),
    ("DVAR", Some(3)),
    ("TEXT", Some(2)),
    ("LINEST", None),
    ("TREND", None),
    ("LOGEST", None),
    ("GROWTH", None),
    ("GOTO", Some(1)),
    ("HALT", None),
    ("RETURN", None),
    ("PV", None),
    ("FV", None),
    ("NPER", None),
    ("PMT", None),
    ("RATE", None),
    ("MIRR", Some(3)),
    ("IRR", None),
    ("RAND", Some(0)),
    ("MATCH", None),
    ("DATE", Some(3)),
    ("TIME", Some(3)),
    ("DAY", Some(1)),
    ("MONTH", Some(1)),
    ("YEAR", Some(1)),
    ("WEEKDAY", None),
    ("HOUR", Some(1)),
    ("MINUTE", Some(1)),
    ("SECOND", Some(1)),
    ("NOW", Some(0)),
    ("AREAS", Some(1)),
    ("ROWS", Some(1)),
    ("COLUMNS", Some(1)),
    ("OFFSET", None),
    ("ABSREF", Some(2)),
    ("RELREF", Some(2)),
    ("ARGUMENT", None),
    ("SEARCH", None),
    ("TRANSPOSE", Some(1)),
    ("ERROR", None),
    ("STEP", Some(0)),
    ("TYPE", Some(1)),
    ("ECHO", None),
    ("SET.NAME", None),
    ("CALLER", Some(0)),
    ("DEREF", Some(1)),
    ("WINDOWS", None),
    ("SERIES", None),
    ("DOCUMENTS", None),
    ("ACTIVE.CELL", Some(0)),
    ("SELECTION", Some(0)),
    ("RESULT", None),
    ("ATAN2", Some(2)),
    ("ASIN", Some(1)),
    ("ACOS", Some(1)),
    ("CHOOSE", None),
    ("HLOOKUP", None),
    ("VLOOKUP", None),
    ("LINKS", None),
    ("INPUT", None),
    ("ISREF", Some(1)),
    ("GET.FORMULA", Some(1)),
    ("GET.NAME", None),
    ("SET.VALUE", Some(2)),
    ("LOG", None),
    ("EXEC", None),
    ("CHAR", Some(1)),
    ("LOWER", Some(1)),
    ("UPPER", Some(1)),
    ("PROPER", Some(1)),
    ("LEFT", None),
    ("RIGHT", None),
    ("EXACT", Some(2)),
    ("TRIM", Some(1)),
    ("REPLACE", Some(4)),
    ("SUBSTITUTE", None),
    ("CODE", Some(1)),
    ("NAMES", None),
    ("DIRECTORY", None),
    ("FIND", None),
    ("CELL", None),
    ("ISERR", Some(1)),
    ("ISTEXT", Some(1)),
    ("ISNUMBER", Some(1)),
    ("ISBLANK", Some(1)),
    ("T", Some(1)),
    ("N", Some(1)),
    ("FOPEN", None),
    ("FCLOSE", Some(1)),
    ("FSIZE", Some(1)),
    ("FREADLN", Some(1)),
    ("FREAD", Some(2)),
    ("FWRITELN", Some(2)),
    ("FWRITE", Some(2)),
    ("FPOS", None),
    ("DATEVALUE", Some(1)),
    ("TIMEVALUE", Some(1)),
    ("SLN", Some(3)),
    ("SYD", Some(4)),
    ("DDB", None),
    ("GET.DEF", None),
    ("REFTEXT", None),
    ("TEXTREF", None),
    ("INDIRECT", None),
    ("REGISTER", None),
    ("CALL", None),
    ("ADD.BAR", None),
    ("ADD.MENU", None),
    ("ADD.COMMAND", None),
    ("ENABLE.COMMAND", None),
    ("CHECK.COMMAND", None),
    ("RENAME.COMMAND", None),
    ("SHOW.BAR", None),
    ("DELETE.MENU", None),
    ("DELETE.COMMAND", None),
    ("GET.CHART.ITEM", None),
    ("DIALOG.BOX", Some(1)),
    ("CLEAN", Some(1)),
    ("MDETERM", Some(1)),
    ("MINVERSE", Some(1)),
    ("MMULT", Some(2)),
    ("FILES", None),
    ("IPMT", None),
    ("PPMT", None),
    ("COUNTA", None),
    ("CANCEL.KEY", None),
    ("FOR", None),
    ("WHILE", Some(1)),
    ("BREAK", Some(0)),
    ("NEXT", Some(0)),
    ("INITIATE", Some(2)),
    ("REQUEST", Some(2)),
    ("POKE", Some(3)),
    ("EXECUTE", Some(2)),
    ("TERMINATE", Some(1)),
    ("RESTART", None),
    ("HELP", None),
    ("GET.BAR", None),
    ("PRODUCT", None),
    ("FACT", Some(1)),
    ("GET.CELL", None),
    ("GET.WORKSPACE", Some(1)),
    ("GET.WINDOW", None),
    ("GET.DOCUMENT", None),
    ("DPRODUCT", Some(3)),
    ("ISNONTEXT", Some(1)),
    ("GET.NOTE", None),
    ("NOTE", None),
    ("STDEVP", None),
    ("VARP", None),
    ("DSTDEVP", Some(3)),
    ("DVARP", Some(3)),
    ("TRUNC", None),
    ("ISLOGICAL", Some(1)),
    ("DCOUNTA", Some(3)),
    ("DELETE.BAR", Some(1)),
    ("UNREGISTER", Some(1)),
    ("", None),
    ("", None),
    ("USDOLLAR", None),
    ("FINDB", None),
    ("SEARCHB", None),
    ("REPLACEB", Some(4)),
    ("LEFTB", None),
    ("RIGHTB", None),
    ("MIDB", Some(3)),
    ("LENB", Some(1)),
    ("ROUNDUP", Some(2)),
    ("ROUNDDOWN", Some(2)),
    ("ASC", Some(1)),
    ("DBCS", Some(1)),
    ("RANK", None),
    ("", None),
    ("", None),
    ("ADDRESS", None),
    ("DAYS360", None),
    ("TODAY", Some(0)),
    ("VDB", None),
    ("ELSE", Some(0)),
    ("ELSE.IF", Some(1)),
    ("END.IF", Some(0)),
    ("FOR.CELL", None),
    ("MEDIAN", None),
    ("SUMPRODUCT", None),
    ("SINH", Some(1)),
    ("COSH", Some(1)),
    ("TANH", Some(1)),
    ("ASINH", Some(1)),
    ("ACOSH", Some(1)),
    ("ATANH", Some(1)),
    ("DGET", Some(3)),
    ("CREATE.OBJECT", None),
    ("VOLATILE", None),
    ("LAST.ERROR", Some(0)),
    ("CUSTOM.UNDO", None),
    ("CUSTOM.REPEAT", None),
    ("FORMULA.CONVERT", None),
    ("GET.LINK.INFO", None),
    ("TEXT.BOX", None),
    ("INFO", Some(1)),
    ("GROUP", Some(0)),
    ("GET.OBJECT", None),
    ("DB", None),
    ("PAUSE", None),
    ("", None),
    ("", None),
    ("RESUME", None),
    ("FREQUENCY", Some(2)),
    ("ADD.TOOLBAR", None),
    ("DELETE.TOOLBAR", Some(1)),
    ("", None),
    ("RESET.TOOLBAR", Some(1)),
    ("EVALUATE", Some(1)),
    ("GET.TOOLBAR", None),
    ("GET.TOOL", None),
    ("SPELLING.CHECK", None),
    ("ERROR.TYPE", Some(1)),
    ("APP.TITLE", None),
    ("WINDOW.TITLE", None),
    ("SAVE.TOOLBAR", None),
    ("ENABLE.TOOL", Some(3)),
    ("PRESS.TOOL", Some(3)),
    ("REGISTER.ID", None),
    ("GET.WORKBOOK", None),
    ("AVEDEV", None),
    ("BETADIST", None),
    ("GAMMALN", Some(1)),
    ("BETAINV", None),
    ("BINOMDIST", Some(4)),
    ("CHIDIST", Some(2)),
    ("CHIINV", Some(2)),
    ("COMBIN", Some(2)),
    ("CONFIDENCE", Some(3)),
    ("CRITBINOM", Some(3)),
    ("EVEN", Some(1)),
    ("EXPONDIST", Some(3)),
    ("FDIST", Some(3)),
    ("FINV", Some(3)),
    ("FISHER", Some(1)),
    ("FISHERINV", Some(1)),
    ("FLOOR", Some(2)),
    ("GAMMADIST", Some(4)),
    ("GAMMAINV", Some(3)),
    ("CEILING", Some(2)),
    ("HYPGEOMDIST", Some(4)),
    ("LOGNORMDIST", Some(3)),
    ("LOGINV", Some(3)),
    ("NEGBINOMDIST", Some(3)),
    ("NORMDIST", Some(4)),
    ("NORMSDIST", Some(1)),
    ("NORMINV", Some(3)),
    ("NORMSINV", Some(1)),
    ("STANDARDIZE", Some(3)),
    ("ODD", Some(1)),
    ("PERMUT", Some(2)),
    ("POISSON", Some(3)),
    ("TDIST", Some(3)),
    ("WEIBULL", Some(4)),
    ("SUMXMY2", Some(2)),
    ("SUMX2MY2", Some(2)),
    ("SUMX2PY2", Some(2)),
    ("CHITEST", Some(2)),
    ("CORREL", Some(2)),
    ("COVAR", Some(2)),
    ("FORECAST", Some(3)),
    ("FTEST", Some(2)),
    ("INTERCEPT", Some(2)),
    ("PEARSON", Some(2)),
    ("RSQ", Some(2)),
    ("STEYX", Some(2)),
    ("SLOPE", Some(2)),
    ("TTEST", Some(4)),
    ("PROB", None),
    ("DEVSQ", None),
    ("GEOMEAN", None),
    ("HARMEAN", None),
    ("SUMSQ", None),
    ("KURT", None),
    ("SKEW", None),
    ("ZTEST", None),
    ("LARGE", Some(2)),
    ("SMALL", Some(2)),
    ("QUARTILE", Some(2)),
    ("PERCENTILE", Some(2)),
    ("PERCENTRANK", None),
    ("MODE", None),
    ("TRIMMEAN", Some(2)),
    ("TINV", Some(2)),
    ("", None),
    ("MOVIE.COMMAND", None),
    ("GET.MOVIE", None),
    ("CONCATENATE", None),
    ("POWER", Some(2)),
    ("PIVOT.ADD.DATA", None),
    ("GET.PIVOT.TABLE", None),
    ("GET.PIVOT.FIELD", None),
    ("GET.PIVOT.ITEM", None),
    ("RADIANS", Some(1)),
    ("DEGREES", Some(1)),
    ("SUBTOTAL", None),
    ("SUMIF", None),
    ("COUNTIF", Some(2)),
    ("COUNTBLANK", Some(1)),
    ("SCENARIO.GET", None),
    ("OPTIONS.LISTS.GET", Some(1)),
    ("ISPMT", Some(4)),
    ("DATEDIF", Some(3)),
    ("DATESTRING", Some(1)),
    ("NUMBERSTRING", Some(2)),
    ("ROMAN", None),
    ("OPEN.DIALOG", None),
    ("SAVE.DIALOG", None),
    ("VIEW.GET", None),
    ("GETPIVOTDATA", None),
    ("HYPERLINK", None),
    ("PHONETIC", Some(1)),
    ("AVERAGEA", None),
    ("MAXA", None),
    ("MINA", None),
    ("STDEVPA", None),
    ("VARPA", None),
    ("STDEVA", None),
    ("VARA", None),
    ("BAHTTEXT", Some(1)),
    ("THAIDAYOFWEEK", Some(1)),
    ("THAIDIGIT", Some(1)),
    ("THAIMONTHOFYEAR", Some(1)),
    ("THAINUMSOUND", Some(1)),
    ("THAINUMSTRING", Some(1)),
    ("THAISTRINGLENGTH", Some(1)),
    ("ISTHAIDIGIT", Some(1)),
    ("ROUNDBAHTDOWN", Some(1)),
    ("ROUNDBAHTUP", Some(1)),
    ("THAIYEAR", Some(1)),
    ("RTD", None),
    ("CUBEVALUE", None),
    ("CUBEMEMBER", None),
    ("CUBEMEMBERPROPERTY", Some(3)),
    ("CUBERANKEDMEMBER", None),
    ("HEX2BIN", None),
    ("HEX2DEC", Some(1)),
    ("HEX2OCT", None),
    ("DEC2BIN", None),
    ("DEC2HEX", None),
    ("DEC2OCT", None),
    ("OCT2BIN", None),
    ("OCT2HEX", None),
    ("OCT2DEC", Some(1)),
    ("BIN2DEC", Some(1)),
    ("BIN2OCT", None),
    ("BIN2HEX", None),
    ("IMSUB", Some(2)),
    ("IMDIV", Some(2)),
    ("IMPOWER", Some(2)),
    ("IMABS", Some(1)),
    ("IMSQRT", Some(1)),
    ("IMLN", Some(1)),
    ("IMLOG2", Some(1)),
    ("IMLOG10", Some(1)),
    ("IMSIN", Some(1)),
    ("IMCOS", Some(1)),
    ("IMEXP", Some(1)),
    ("IMARGUMENT", Some(1)),
    ("IMCONJUGATE", Some(1)),
    ("IMAGINARY", Some(1)),
    ("IMREAL", Some(1)),
    ("COMPLEX", None),
    ("IMSUM", None),
    ("IMPRODUCT", None),
    ("SERIESSUM", Some(4)),
    ("FACTDOUBLE", Some(1)),
    ("SQRTPI", Some(1)),
    ("QUOTIENT", Some(2)),
    ("DELTA", None),
    ("GESTEP", None),
    ("ISEVEN", Some(1)),
    ("ISODD", Some(1)),
    ("MROUND", Some(2)),
    ("ERF", None),
    ("ERFC", Some(1)),
    ("BESSELJ", Some(2)),
    ("BESSELK", Some(2)),
    ("BESSELY", Some(2)),
    ("BESSELI", Some(2)),
    ("XIRR", None),
    ("XNPV", Some(3)),
    ("PRICEMAT", None),
    ("YIELDMAT", None),
    ("INTRATE", None),
    ("RECEIVED", None),
    ("DISC", None),
    ("PRICEDISC", None),
    ("YIELDDISC", None),
    ("TBILLEQ", Some(3)),
    ("TBILLPRICE", Some(3)),
    ("TBILLYIELD", Some(3)),
    ("PRICE", None),
    ("YIELD", None),
    ("DOLLARDE", Some(2)),
    ("DOLLARFR", Some(2)),
    ("NOMINAL", Some(2)),
    ("EFFECT", Some(2)),
    ("CUMPRINC", Some(6)),
    ("CUMIPMT", Some(6)),
    ("EDATE", Some(2)),
    ("EOMONTH", Some(2)),
    ("YEARFRAC", None),
    ("COUPDAYBS", None),
    ("COUPDAYS", None),
    ("COUPDAYSNC", None),
    ("COUPNCD", None),
    ("COUPNUM", None),
    ("COUPPCD", None),
    ("DURATION", None),
    ("MDURATION", None),
    ("ODDLPRICE", None),
    ("ODDLYIELD", None),
    ("ODDFPRICE", None),
    ("ODDFYIELD", None),
    ("RANDBETWEEN", Some(2)),
    ("WEEKNUM", None),
    ("AMORDEGRC", None),
    ("AMORLINC", None),
    ("CONVERT", Some(3)),
    ("ACCRINT", None),
    ("ACCRINTM", None),
    ("WORKDAY", None),
    ("NETWORKDAYS", None),
    ("GCD", None),
    ("MULTINOMIAL", None),
    ("LCM", None),
    ("FVSCHEDULE", Some(2)),
    ("CUBEKPIMEMBER", None),
    ("CUBESET", None),
    ("CUBESETCOUNT", Some(1)),
    ("IFERROR", Some(2)),
    ("COUNTIFS", None),
    ("SUMIFS", None),
    ("AVERAGEIF", None),
    ("AVERAGEIFS", None),
    ("AGGREGATE", None),
    ("BINOM.DIST", Some(4)),
    ("BINOM.INV", Some(3)),
    ("CONFIDENCE.NORM", Some(3)),
    ("CONFIDENCE.T", Some(3)),
    ("CHISQ.TEST", Some(2)),
    ("F.TEST", Some(2)),
    ("COVARIANCE.P", Some(2)),
    ("COVARIANCE.S", Some(2)),
    ("EXPON.DIST", Some(3)),
    ("GAMMA.DIST", Some(4)),
    ("GAMMA.INV", Some(3)),
    ("MODE.MULT", None),
    ("MODE.SNGL", None),
    ("NORM.DIST", Some(4)),
    ("NORM.INV", Some(3)),
    ("PERCENTILE.EXC", Some(2)),
    ("PERCENTILE.INC", Some(2)),
    ("PERCENTRANK.EXC", None),
    ("PERCENTRANK.INC", None),
    ("POISSON.DIST", Some(3)),
    ("QUARTILE.EXC", Some(2)),
    ("QUARTILE.INC", Some(2)),
    ("RANK.AVG", None),
    ("RANK.EQ", None),
    ("STDEV.S", None),
    ("STDEV.P", None),
    ("T.DIST", Some(3)),
    ("T.DIST.2T", Some(2)),
    ("T.DIST.RT", Some(2)),
    ("T.INV", Some(2)),
    ("T.INV.2T", Some(2)),
    ("VAR.S", None),
    ("VAR.P", None),
    ("WEIBULL.DIST", Some(4)),
    ("NETWORKDAYS.INTL", None),
    ("WORKDAY.INTL", None),
    ("ECMA.CEILING", Some(2)),
    ("ISO.CEILING", None),
    ("", None),
    ("BETA.DIST", None),
    ("BETA.INV", None),
    ("CHISQ.DIST", Some(3)),
    ("CHISQ.DIST.RT", Some(2)),
    ("CHISQ.INV", Some(2)),
    ("CHISQ.INV.RT", Some(2)),
    ("F.DIST", Some(4)),
    ("F.DIST.RT", Some(3)),
    ("F.INV", Some(3)),
    ("F.INV.RT", Some(3)),
    ("HYPGEOM.DIST", Some(5)),
    ("LOGNORM.DIST", Some(4)),
    ("LOGNORM.INV", Some(3)),
    ("NEGBINOM.DIST", Some(4)),
    ("NORM.S.DIST", Some(2)),
    ("NORM.S.INV", Some(1)),
    ("T.TEST", Some(4)),
    ("Z.TEST", None),
    ("ERF.PRECISE", Some(1)),
    ("ERFC.PRECISE", Some(1)),
    ("GAMMALN.PRECISE", Some(1)),
    ("CEILING.PRECISE", None),
    ("FLOOR.PRECISE", None),
    ("ACOT", Some(1)),
    ("ACOTH", Some(1)),
    ("COT", Some(1)),
    ("COTH", Some(1)),
    ("CSC", Some(1)),
    ("CSCH", Some(1)),
    ("SEC", Some(1)),
    ("SECH", Some(1)),
    ("IMTAN", Some(1)),
    ("IMCOT", Some(1)),
    ("IMCSC", Some(1)),
    ("IMCSCH", Some(1)),
    ("IMSEC", Some(1)),
    ("IMSECH", Some(1)),
    ("BITAND", Some(2)),
    ("BITOR", Some(2)),
    ("BITXOR", Some(2)),
    ("BITLSHIFT", Some(2)),
    ("BITRSHIFT", Some(2)),
    ("PERMUTATIONA", Some(2)),
    ("COMBINA", Some(2)),
    ("XOR", None),
    ("PDURATION", Some(3)),
    ("BASE", None),
    ("DECIMAL", Some(2)),
    ("DAYS", Some(2)),
    ("BINOM.DIST.RANGE", None),
    ("GAMMA", Some(1)),
    ("SKEW.P", None),
    ("GAUSS", Some(1)),
    ("PHI", Some(1)),
    ("RRI", Some(3)),
    ("UNICHAR", Some(1)),
    ("UNICODE", Some(1)),
    ("MUNIT", Some(1)),
    ("ARABIC", Some(1)),
    ("ISOWEEKNUM", Some(1)),
    ("NUMBERVALUE", None),
    ("SHEET", None),
    ("SHEETS", None),
    ("FORMULATEXT", Some(1)),
    ("ISFORMULA", Some(1)),
    ("IFNA", Some(2)),
    ("CEILING.MATH", None),
    ("FLOOR.MATH", None),
    ("IMSINH", Some(1)),
    ("IMCOSH", Some(1)),
    ("FILTERXML", Some(2)),
    ("WEBSERVICE", Some(1)),
    ("ENCODEURL", Some(1)),
    ("FORECAST.ETS", None),
    ("FORECAST.ETS.CONFINT", None),
    ("FORECAST.ETS.SEASONALITY", None),
    ("FORECAST.LINEAR", Some(3)),
    ("FORECAST.ETS.STAT", None),
    ("MAXIFS", None),
    ("MINIFS", None),
    ("TEXTJOIN", None),
    ("CONCAT", None),
    ("IFS", None),
    ("SWITCH", None),
    ("SINGLE", Some(1)),
    ("AVERAGE.WEIGHTED", None),
    ("ANCHORARRAY", Some(1)),
    ("_FV", None),
    ("FIELDVALUE", Some(2)),
    ("FILTER", None),
    ("SORT", None),
    ("UNIQUE", None),
    ("RICHSEARCH", Some(2)),
    ("LARGEPROPERTY", Some(3)),
    ("SMALLPROPERTY", Some(3)),
    ("AVERAGEPROPERTY", None),
    ("FINDN", None),
    ("TEXTSLICE", None),
    ("TEXTBEFORE", None),
    ("TEXTAFTER", None),
    ("TEXTSPLIT", None),
    ("_SORT", None),
    ("_ONEDARRAY", Some(2)),
    ("XMATCH", None),
    ("XLOOKUP", None),
    ("SORTBY", None),
    ("RANDARRAY", None),
    ("SEQUENCE", None),
    ("STOCKHISTORY", None),
    ("WRAPROWS", None),
    ("VSTACK", None),
    ("HSTACK", None),
    ("CHOOSEROWS", None),
    ("CHOOSECOLS", None),
    ("LET", None),
    ("LAMBDA", None),
    ("MAKEARRAY", Some(3)),
    ("APPLY", None),
    ("ISLAMBDA", Some(1)),
    ("ARITY", Some(1)),
    ("RECURSE", Some(0)),
    ("PERCENTOF", Some(2)),
    ("VALUETOTEXT", None),
    ("ARRAYTOTEXT", None),
    ("FORMATTEDNUMBER", Some(2)),
    ("TOCOL", None),
    ("TOROW", None),
    ("WRAPCOLS", None),
    ("MAP", None),
    ("REDUCE", Some(3)),
    ("SCAN", Some(3)),
    ("BYROW", None),
    ("BYCOL", None),
    ("ISOMITTED", Some(1)),
    ("EXPAND", None),
    ("TAKE", None),
    ("DROP", None),
    ("PY", None),
    ("", None),
    ("IMAGE", None),
    ("UNIT", Some(2)),
    ("GROUPBY", None),
    ("PIVOTBY", None),
    ("PQSOURCE", Some(1)),
    ("PYTHON_STR", Some(1)),
    ("PYTHON_TYPE", Some(1)),
    ("PYTHON_TYPENAME", Some(1)),
    ("", None),
    ("FIELDFUNCTION", None),
    ("TRANSLATE", None),
    ("DETECTLANGUAGE", Some(1)),
    ("REGEXTEST", None),
    ("REGEXREPLACE", None),
    ("REGEXEXTRACT", None),
    ("TRIMRANGE", None),
    ("IMPORTCSV", None),
    ("IMPORTTEXT", None),
    ("_TRO_TRAILING", Some(1)),
    ("_TRO_LEADING", Some(1)),
    ("_TRO_ALL", Some(1)),
    ("_SP", Some(1)),
    ("_FI", None),
    ("COPILOT", None),
    ("_ARRAY", None),
    ("_ARRAYROW", None),
    ("_LONGTEXT", None),
    ("ENTITY", None),
    ("SETFIELDS", None),
    ("GETFIELDS", None),
    ("REMOVEFIELDS", None),
    ("GETFIELDNAMES", Some(1)),
    ("GETFIELDVALUES", None),
    ("SETENTITYTEXT", Some(2)),
    ("HASFIELD", None),
    ("FLATTEN", None),
    ("ENTITIESFROMTABLE", Some(1)),
    ("_IFLIFTED", None),
    ("COPILOTSOURCES", Some(1)),
    ("TESTFUNCTIONBEGIN", Some(0)),
    ("GRF", None),
    ("RICHERROR", None),
    ("COUNTER", Some(0)),
    ("BROKENRECORD", None),
    ("STREAM", None),
    ("GETRICHERRORS", None),
    ("DBGSTAT", None),
    ("RICHNUMBER", Some(1)),
    ("RICHERNUMBER", Some(1)),
    ("DBGWRITE", Some(2)),
    ("TEST", None),
    ("RICHEVALTEST", None),
    ("AAC", None),
    ("AWC", None),
    ("PARSEDEXPRESSION", Some(1)),
    ("AGE_CONTACTTEST", Some(1)),
    ("FIRSTNAME_CONTACTTEST", Some(1)),
    ("FULLNAME_CONTACTTEST", Some(1)),
    ("LASTNAME_CONTACTTEST", Some(1)),
    ("TRANSLATENAME_CONTACTTEST", Some(2)),
    ("ARRAYVALUE", Some(1)),
    ("RECORD", None),
    ("DISPLAYSTRING_GENERALTEST", Some(1)),
    ("REFIDENTITY", Some(1)),
    ("PQEVALUATE", None),
    ("REFTYPE", Some(1)),
    ("SPREAD", None),
    ("DMNOARGS", Some(1)),
    ("DMONEARG", Some(2)),
    ("DMTWOARGS", Some(3)),
    ("DMVARIADIC", None),
    ("DMMULTIDOTOPERAND", None),
    ("DEPTH", Some(1)),
];

/// Converts [`ExcelError`] into its canonical BIFF error code byte.
pub(crate) fn excel_error_to_code(err: ExcelError) -> u8 {
    match err {
        ExcelError::Null => 0x00,
        ExcelError::Div0 => 0x07,
        ExcelError::Value => 0x0F,
        ExcelError::Ref => 0x17,
        ExcelError::Name => 0x1D,
        ExcelError::Num => 0x24,
        ExcelError::Na => 0x2A,
        ExcelError::Spill => 0x2C,
        ExcelError::Calc => 0x2F,
    }
}

/// Output of compiling a canonical Excel formula string into BIFF8/BIFF12 RPN bytes.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub(crate) struct EncodedRpn {
    pub rgce: Vec<u8>,
    pub extra: Vec<u8>,
}

/// Context used while encoding formula ASTs into BIFF8 or BIFF12 RPN token streams.
pub(crate) struct EncodeRpnContext<'a> {
    pub variant: BiffVariant,
    pub sheet_names: &'a [String],
    pub defined_names: &'a [RpnNameEntry],
    pub default_sheet: Option<usize>,
    pub extern_sheets: Vec<ExternSheetRef>,
    pub addin_ixti: Option<u16>,
    pub addin_names: Vec<String>,
    pub compat_names: Vec<String>,
    /// Names declared by the `LET`/`LAMBDA` calls around the part being encoded.
    params: Vec<String>,
    /// The formula being encoded works on whole ranges.
    array_formula: bool,
    /// The formula of a cell: its own sheet needs no name.
    in_cell: bool,
}

impl<'a> EncodeRpnContext<'a> {
    pub(crate) fn new(
        variant: BiffVariant,
        sheet_names: &'a [String],
        defined_names: &'a [RpnNameEntry],
    ) -> Self {
        Self {
            variant,
            sheet_names,
            defined_names,
            default_sheet: None,
            extern_sheets: Vec::new(),
            addin_ixti: None,
            addin_names: Vec::new(),
            compat_names: Vec::new(),
            params: Vec::new(),
            array_formula: false,
            in_cell: false,
        }
    }

    pub(crate) fn intern_self_sheet(&mut self, idx: usize) -> u16 {
        let target = ExternSheetRef::SelfSheet(idx);
        if let Some(pos) = self.extern_sheets.iter().position(|e| e == &target) {
            return pos as u16;
        }
        let ixti = self.extern_sheets.len() as u16;
        self.extern_sheets.push(target);
        ixti
    }

    pub(crate) fn intern_sheet_range(&mut self, s0: usize, s1: usize) -> u16 {
        let (first, last) = if s0 <= s1 { (s0, s1) } else { (s1, s0) };
        let target = if first == last {
            ExternSheetRef::SelfSheet(first)
        } else {
            ExternSheetRef::SelfSheetRange(first, last)
        };
        if let Some(pos) = self.extern_sheets.iter().position(|e| e == &target) {
            return pos as u16;
        }
        let ixti = self.extern_sheets.len() as u16;
        self.extern_sheets.push(target);
        ixti
    }

    pub(crate) fn intern_addin_name(&mut self, name: &str) -> (u16, u16) {
        let ixti = match self.addin_ixti {
            Some(i) => i,
            None => {
                let i = self.extern_sheets.len() as u16;
                self.extern_sheets.push(ExternSheetRef::ExternalSheet {
                    book: String::new(),
                    sheet: String::new(),
                });
                self.addin_ixti = Some(i);
                i
            }
        };
        if let Some(pos) = self
            .addin_names
            .iter()
            .position(|existing| existing.eq_ignore_ascii_case(name))
        {
            return (ixti, (pos + 1) as u16);
        }
        self.addin_names.push(name.to_string());
        (ixti, self.addin_names.len() as u16)
    }

    /// `.xlsb` keeps `LET`/`LAMBDA` names as hidden workbook names `_xlpm.*`.
    fn intern_param(&mut self, name: &str) -> Option<u16> {
        let known = self.params.iter().any(|p| p.eq_ignore_ascii_case(name));
        known.then(|| self.intern_compat_name(&format!("_xlpm.{name}")))
    }

    /// Functions newer than the file format are called by a hidden name (`_xlfn.XLOOKUP`).
    /// Excel crashes on their numbers.
    fn needs_function_name(&self, iftab: u16) -> bool {
        match self.variant {
            BiffVariant::Biff8 => iftab >= 480,
            BiffVariant::Biff12 => iftab > 484,
        }
    }

    /// Whether a name of `compat_names` is one that the workbook does not know.
    pub(crate) fn is_unknown_name(name: &str) -> bool {
        !name.starts_with("_xl")
    }

    pub(crate) fn intern_compat_name(&mut self, name: &str) -> u16 {
        if let Some(pos) = self
            .compat_names
            .iter()
            .position(|existing| existing.eq_ignore_ascii_case(name))
        {
            return (self.defined_names.len() + pos + 1) as u16;
        }
        self.compat_names.push(name.to_string());
        (self.defined_names.len() + self.compat_names.len()) as u16
    }

    fn find_sheet_idx(&self, name: &str) -> Option<usize> {
        self.sheet_names
            .iter()
            .position(|s| s.eq_ignore_ascii_case(name))
    }

    fn resolve_target_ixti(&mut self, sheet: &SheetRefTarget) -> Option<Option<u16>> {
        match sheet {
            SheetRefTarget::Current if self.in_cell => None,
            SheetRefTarget::Current => self
                .default_sheet
                .map(|idx| Some(self.intern_self_sheet(idx))),
            SheetRefTarget::Sheet(name) => {
                Some(self.find_sheet_idx(name).map(|i| self.intern_self_sheet(i)))
            }
            SheetRefTarget::SheetRange(a, b) => {
                match (self.find_sheet_idx(a), self.find_sheet_idx(b)) {
                    (Some(i0), Some(i1)) => Some(Some(self.intern_sheet_range(i0, i1))),
                    _ => Some(None),
                }
            }
            SheetRefTarget::External { .. } => Some(None),
        }
    }
}

fn find_biff_func(name: &str) -> Option<(u16, Option<u8>)> {
    let bare = strip_excel_fn_prefix(name).to_ascii_uppercase();
    for (idx, &(fn_name, arity)) in BIFF_FUNCTIONS.iter().enumerate() {
        if !fn_name.is_empty() && fn_name == bare {
            return Some((idx as u16, arity));
        }
    }
    None
}

fn encode_rel_col(variant: BiffVariant, coord: RefCoord) -> Result<u16, GridError> {
    let col_mask = max_col_for(variant);
    if coord.col > col_mask {
        return Err(GridError::Ooxml(format!(
            "column index {} out of range for {:?}",
            coord.col, variant
        )));
    }
    let mut raw = coord.col & col_mask;
    if !coord.abs_row {
        raw |= 0x8000;
    }
    if !coord.abs_col {
        raw |= 0x4000;
    }
    Ok(raw)
}

fn emit_biff_string_short(
    variant: BiffVariant,
    s: &str,
    out: &mut Vec<u8>,
) -> Result<(), GridError> {
    match variant {
        BiffVariant::Biff8 => {
            if s.is_ascii() {
                if s.len() > 255 {
                    return Err(GridError::Ooxml("BIFF8 formula string > 255 chars".into()));
                }
                out.push(s.len() as u8);
                out.push(0x00);
                out.extend_from_slice(s.as_bytes());
            } else {
                let units: Vec<u16> = s.encode_utf16().collect();
                if units.len() > 255 {
                    return Err(GridError::Ooxml(
                        "BIFF8 formula string > 255 UTF-16 units".into(),
                    ));
                }
                out.push(units.len() as u8);
                out.push(0x01);
                for u in units {
                    out.extend_from_slice(&u.to_le_bytes());
                }
            }
        }
        BiffVariant::Biff12 => {
            let units: Vec<u16> = s.encode_utf16().collect();
            if units.len() > u16::MAX as usize {
                return Err(GridError::Ooxml(
                    "BIFF12 formula string > 65535 units".into(),
                ));
            }
            out.extend_from_slice(&(units.len() as u16).to_le_bytes());
            for u in units {
                out.extend_from_slice(&u.to_le_bytes());
            }
        }
    }
    Ok(())
}

/// Token of the wanted class: `0x20` reference, `0x40` value, `0x60` array.
fn ptg(base: u8, class: Class) -> u8 {
    base | match class {
        Class::Ref => 0x20,
        Class::Value => 0x40,
        Class::Array => 0x60,
    }
}

fn emit_ptg_name(ctx: &EncodeRpnContext<'_>, one_based_idx: u16, class: Class, rgce: &mut Vec<u8>) {
    rgce.push(ptg(0x03, class));
    match ctx.variant {
        BiffVariant::Biff8 => {
            rgce.extend_from_slice(&one_based_idx.to_le_bytes());
            rgce.extend_from_slice(&0u16.to_le_bytes());
        }
        BiffVariant::Biff12 => {
            rgce.extend_from_slice(&(one_based_idx as u32).to_le_bytes());
        }
    }
}

fn emit_ptg_namex(
    ctx: &EncodeRpnContext<'_>,
    ixti: u16,
    name_idx: u16,
    class: Class,
    rgce: &mut Vec<u8>,
) {
    rgce.push(ptg(0x19, class));
    match ctx.variant {
        BiffVariant::Biff8 => {
            rgce.extend_from_slice(&ixti.to_le_bytes());
            rgce.extend_from_slice(&name_idx.to_le_bytes());
            rgce.extend_from_slice(&0u16.to_le_bytes());
        }
        BiffVariant::Biff12 => {
            rgce.extend_from_slice(&ixti.to_le_bytes());
            rgce.extend_from_slice(&(name_idx as u32).to_le_bytes());
        }
    }
}

fn emit_cell_ref(
    ctx: &mut EncodeRpnContext<'_>,
    sheet: &SheetRefTarget,
    coord: RefCoord,
    class: Class,
    rgce: &mut Vec<u8>,
) -> Result<(), GridError> {
    let max_r = max_row_for(ctx.variant);
    let max_c = max_col_for(ctx.variant);
    let in_bounds = coord.row <= max_r && coord.col <= max_c;
    match ctx.resolve_target_ixti(sheet) {
        None => {
            if !in_bounds {
                rgce.push(ptg(0x0A, class));
                let skip = if ctx.variant == BiffVariant::Biff8 {
                    4
                } else {
                    6
                };
                rgce.extend(std::iter::repeat_n(0u8, skip));
                return Ok(());
            }
            let raw_col = encode_rel_col(ctx.variant, coord)?;
            rgce.push(ptg(0x04, class));
            match ctx.variant {
                BiffVariant::Biff8 => {
                    rgce.extend_from_slice(&(coord.row as u16).to_le_bytes());
                    rgce.extend_from_slice(&raw_col.to_le_bytes());
                }
                BiffVariant::Biff12 => {
                    rgce.extend_from_slice(&coord.row.to_le_bytes());
                    rgce.extend_from_slice(&raw_col.to_le_bytes());
                }
            }
        }
        Some(None) => {
            rgce.push(ptg(0x1C, class));
            let skip = if ctx.variant == BiffVariant::Biff8 {
                6
            } else {
                8
            };
            rgce.extend(std::iter::repeat_n(0u8, skip));
        }
        Some(Some(ixti)) => {
            if !in_bounds {
                rgce.push(ptg(0x1C, class));
                let skip = if ctx.variant == BiffVariant::Biff8 {
                    6
                } else {
                    8
                };
                rgce.extend(std::iter::repeat_n(0u8, skip));
                return Ok(());
            }
            let raw_col = encode_rel_col(ctx.variant, coord)?;
            rgce.push(ptg(0x1A, class));
            rgce.extend_from_slice(&ixti.to_le_bytes());
            match ctx.variant {
                BiffVariant::Biff8 => {
                    rgce.extend_from_slice(&(coord.row as u16).to_le_bytes());
                    rgce.extend_from_slice(&raw_col.to_le_bytes());
                }
                BiffVariant::Biff12 => {
                    rgce.extend_from_slice(&coord.row.to_le_bytes());
                    rgce.extend_from_slice(&raw_col.to_le_bytes());
                }
            }
        }
    }
    Ok(())
}

fn emit_area_ref(
    ctx: &mut EncodeRpnContext<'_>,
    sheet: &SheetRefTarget,
    start: RefCoord,
    end: RefCoord,
    class: Class,
    rgce: &mut Vec<u8>,
) -> Result<(), GridError> {
    let max_r = max_row_for(ctx.variant);
    let max_c = max_col_for(ctx.variant);
    let in_bounds =
        start.row <= max_r && end.row <= max_r && start.col <= max_c && end.col <= max_c;
    let (r0, r0_abs, r1, r1_abs) = if start.row <= end.row {
        (start.row, start.abs_row, end.row, end.abs_row)
    } else {
        (end.row, end.abs_row, start.row, start.abs_row)
    };
    let (c0_col, c0_abs, c1_col, c1_abs) = if start.col <= end.col {
        (start.col, start.abs_col, end.col, end.abs_col)
    } else {
        (end.col, end.abs_col, start.col, start.abs_col)
    };
    let c0 = RefCoord {
        row: r0,
        col: c0_col,
        abs_row: r0_abs,
        abs_col: c0_abs,
    };
    let c1 = RefCoord {
        row: r1,
        col: c1_col,
        abs_row: r1_abs,
        abs_col: c1_abs,
    };
    match ctx.resolve_target_ixti(sheet) {
        None => {
            if !in_bounds {
                rgce.push(ptg(0x0B, class));
                let skip = if ctx.variant == BiffVariant::Biff8 {
                    8
                } else {
                    12
                };
                rgce.extend(std::iter::repeat_n(0u8, skip));
                return Ok(());
            }
            let rc0 = encode_rel_col(ctx.variant, RefCoord { row: r0, ..c0 })?;
            let rc1 = encode_rel_col(ctx.variant, RefCoord { row: r1, ..c1 })?;
            rgce.push(ptg(0x05, class));
            match ctx.variant {
                BiffVariant::Biff8 => {
                    rgce.extend_from_slice(&(r0 as u16).to_le_bytes());
                    rgce.extend_from_slice(&(r1 as u16).to_le_bytes());
                    rgce.extend_from_slice(&rc0.to_le_bytes());
                    rgce.extend_from_slice(&rc1.to_le_bytes());
                }
                BiffVariant::Biff12 => {
                    rgce.extend_from_slice(&r0.to_le_bytes());
                    rgce.extend_from_slice(&r1.to_le_bytes());
                    rgce.extend_from_slice(&rc0.to_le_bytes());
                    rgce.extend_from_slice(&rc1.to_le_bytes());
                }
            }
        }
        Some(None) => {
            rgce.push(ptg(0x1D, class));
            let skip = if ctx.variant == BiffVariant::Biff8 {
                10
            } else {
                14
            };
            rgce.extend(std::iter::repeat_n(0u8, skip));
        }
        Some(Some(ixti)) => {
            if !in_bounds {
                rgce.push(ptg(0x1D, class));
                let skip = if ctx.variant == BiffVariant::Biff8 {
                    10
                } else {
                    14
                };
                rgce.extend(std::iter::repeat_n(0u8, skip));
                return Ok(());
            }
            let rc0 = encode_rel_col(ctx.variant, RefCoord { row: r0, ..c0 })?;
            let rc1 = encode_rel_col(ctx.variant, RefCoord { row: r1, ..c1 })?;
            rgce.push(ptg(0x1B, class));
            rgce.extend_from_slice(&ixti.to_le_bytes());
            match ctx.variant {
                BiffVariant::Biff8 => {
                    rgce.extend_from_slice(&(r0 as u16).to_le_bytes());
                    rgce.extend_from_slice(&(r1 as u16).to_le_bytes());
                    rgce.extend_from_slice(&rc0.to_le_bytes());
                    rgce.extend_from_slice(&rc1.to_le_bytes());
                }
                BiffVariant::Biff12 => {
                    rgce.extend_from_slice(&r0.to_le_bytes());
                    rgce.extend_from_slice(&r1.to_le_bytes());
                    rgce.extend_from_slice(&rc0.to_le_bytes());
                    rgce.extend_from_slice(&rc1.to_le_bytes());
                }
            }
        }
    }
    Ok(())
}

fn encode_array_extra(
    variant: BiffVariant,
    rows: &[Vec<Expr>],
    extra: &mut Vec<u8>,
) -> Result<(), GridError> {
    let row_cnt = rows.len().max(1);
    let col_cnt = rows.first().map(|r| r.len()).unwrap_or(1).max(1);
    if variant == BiffVariant::Biff8 && (col_cnt > 256 || row_cnt > 65536) {
        return Err(GridError::Ooxml(
            "BIFF8 array constant out of bounds".into(),
        ));
    }
    match variant {
        BiffVariant::Biff8 => {
            extra.push((col_cnt - 1) as u8);
            extra.extend_from_slice(&((row_cnt - 1) as u16).to_le_bytes());
        }
        BiffVariant::Biff12 => {
            extra.extend_from_slice(&(row_cnt as u32).to_le_bytes());
            extra.extend_from_slice(&(col_cnt as u32).to_le_bytes());
        }
    }
    for row in rows {
        for cell in row {
            enum Elem {
                Num(f64),
                Text(String),
                Bool(bool),
                Err(ExcelError),
            }
            let elem = match cell {
                Expr::Number(n) => Elem::Num(*n),
                Expr::Unary {
                    op: UnaryOp::Minus,
                    expr,
                } => match expr.as_ref() {
                    Expr::Number(n) => Elem::Num(-n),
                    _ => return Err(GridError::Ooxml("unsupported array element".into())),
                },
                Expr::Unary {
                    op: UnaryOp::Plus,
                    expr,
                } => match expr.as_ref() {
                    Expr::Number(n) => Elem::Num(*n),
                    _ => return Err(GridError::Ooxml("unsupported array element".into())),
                },
                Expr::Text(s) => Elem::Text(s.clone()),
                Expr::Bool(b) => Elem::Bool(*b),
                Expr::Error(e) => Elem::Err(*e),
                _ => return Err(GridError::Ooxml("unsupported array literal element".into())),
            };
            match (variant, elem) {
                (BiffVariant::Biff8, Elem::Num(n)) => {
                    extra.push(0x01);
                    extra.extend_from_slice(&n.to_le_bytes());
                }
                (BiffVariant::Biff8, Elem::Text(s)) => {
                    extra.push(0x02);
                    if s.is_ascii() && s.len() <= u16::MAX as usize {
                        extra.extend_from_slice(&(s.len() as u16).to_le_bytes());
                        extra.push(0x00);
                        extra.extend_from_slice(s.as_bytes());
                    } else {
                        let units: Vec<u16> = s.encode_utf16().collect();
                        extra.extend_from_slice(&(units.len() as u16).to_le_bytes());
                        extra.push(0x01);
                        for u in units {
                            extra.extend_from_slice(&u.to_le_bytes());
                        }
                    }
                }
                (BiffVariant::Biff8, Elem::Bool(b)) => {
                    extra.push(0x04);
                    extra.push(u8::from(b));
                    extra.extend_from_slice(&[0u8; 7]);
                }
                (BiffVariant::Biff8, Elem::Err(e)) => {
                    extra.push(0x10);
                    extra.push(excel_error_to_code(e));
                    extra.extend_from_slice(&[0u8; 7]);
                }
                (BiffVariant::Biff12, Elem::Num(n)) => {
                    extra.push(0x00);
                    extra.extend_from_slice(&n.to_le_bytes());
                }
                (BiffVariant::Biff12, Elem::Text(s)) => {
                    extra.push(0x01);
                    let units: Vec<u16> = s.encode_utf16().collect();
                    extra.extend_from_slice(&(units.len() as u16).to_le_bytes());
                    for u in units {
                        extra.extend_from_slice(&u.to_le_bytes());
                    }
                }
                (BiffVariant::Biff12, Elem::Bool(b)) => {
                    extra.push(0x02);
                    extra.push(u8::from(b));
                }
                (BiffVariant::Biff12, Elem::Err(e)) => {
                    extra.push(0x04);
                    extra.extend_from_slice(&(excel_error_to_code(e) as u32).to_le_bytes());
                }
            }
        }
    }
    Ok(())
}

fn declare_params(function: &str, args: &[Option<Expr>], params: &mut Vec<String>) {
    let step = match function {
        "LET" => 2,
        "LAMBDA" => 1,
        _ => return,
    };
    let last = args.len().saturating_sub(1);
    for arg in args[..last].iter().step_by(step) {
        if let Some(Expr::Name(name)) = arg {
            params.push(name.clone());
        }
    }
}

fn emit_ref_compat_func(
    fn_name: &str,
    expr: &Expr,
    want: Want,
    ctx: &mut EncodeRpnContext<'_>,
    out: &mut EncodedRpn,
) -> Result<(), GridError> {
    let class = signature(fn_name).result_at(want, ctx.array_formula);
    let (iftab, _) = find_biff_func(fn_name)
        .ok_or_else(|| GridError::Ooxml(format!("missing {fn_name} BIFF id")))?;
    if ctx.needs_function_name(iftab) {
        let xlfn = format!("_xlfn.{fn_name}");
        let compat_idx = ctx.intern_compat_name(&xlfn);
        emit_ptg_name(ctx, compat_idx, Class::Ref, &mut out.rgce);
        compile_expr(expr, Want::REF, ctx, out)?;
        out.rgce.push(ptg(0x02, class));
        out.rgce.push(2);
        out.rgce.extend_from_slice(&255u16.to_le_bytes());
    } else {
        compile_expr(expr, Want::REF, ctx, out)?;
        out.rgce.push(ptg(0x01, class));
        out.rgce.extend_from_slice(&iftab.to_le_bytes());
    }
    Ok(())
}

fn compile_expr(
    expr: &Expr,
    want: Want,
    ctx: &mut EncodeRpnContext<'_>,
    out: &mut EncodedRpn,
) -> Result<(), GridError> {
    match expr {
        Expr::Number(n) => {
            if n.is_finite() && n.fract() == 0.0 && *n >= 0.0 && *n <= 65_535.0 {
                out.rgce.push(0x1E);
                out.rgce.extend_from_slice(&(*n as u16).to_le_bytes());
            } else {
                out.rgce.push(0x1F);
                out.rgce.extend_from_slice(&n.to_le_bytes());
            }
        }
        Expr::Text(s) => {
            out.rgce.push(0x17);
            emit_biff_string_short(ctx.variant, s, &mut out.rgce)?;
        }
        Expr::Bool(b) => {
            out.rgce.push(0x1D);
            out.rgce.push(u8::from(*b));
        }
        Expr::Error(e) => {
            out.rgce.push(0x1C);
            out.rgce.push(excel_error_to_code(*e));
        }
        Expr::Name(name) => {
            if let Some(idx) = ctx.intern_param(name) {
                emit_ptg_name(ctx, idx, want.class, &mut out.rgce);
                return Ok(());
            }
            let active_scope = ctx.default_sheet;
            let idx = ctx
                .defined_names
                .iter()
                .position(|dn| dn.name.eq_ignore_ascii_case(name) && dn.scope_sheet == active_scope)
                .or_else(|| {
                    ctx.defined_names.iter().position(|dn| {
                        dn.name.eq_ignore_ascii_case(name) && dn.scope_sheet.is_none()
                    })
                });
            if let Some(pos) = idx {
                emit_ptg_name(ctx, (pos + 1) as u16, want.class, &mut out.rgce);
            } else {
                // Excel keeps an unknown name as a workbook name without a formula
                let idx = ctx.intern_compat_name(name);
                emit_ptg_name(ctx, idx, want.class, &mut out.rgce);
            }
        }
        Expr::ScopedName { sheet, name } => {
            let scope_idx = match sheet {
                SheetRefTarget::Sheet(s) => ctx.find_sheet_idx(s),
                _ => None,
            };
            let idx = ctx
                .defined_names
                .iter()
                .position(|dn| dn.name.eq_ignore_ascii_case(name) && dn.scope_sheet == scope_idx);
            if let Some(pos) = idx {
                emit_ptg_name(ctx, (pos + 1) as u16, want.class, &mut out.rgce);
            } else {
                // Excel keeps an unknown name as a workbook name without a formula
                let idx = ctx.intern_compat_name(name);
                emit_ptg_name(ctx, idx, want.class, &mut out.rgce);
            }
        }
        Expr::ArrayLit(rows) => {
            // Always the array class, as Excel does: 0x20 inside an operator stops Excel.
            out.rgce.push(0x60);
            let skip = if ctx.variant == BiffVariant::Biff8 {
                7
            } else {
                14
            };
            out.rgce.extend(std::iter::repeat_n(0u8, skip));
            encode_array_extra(ctx.variant, rows, &mut out.extra)?;
        }
        Expr::CellRef { sheet, coord } => {
            emit_cell_ref(ctx, sheet, *coord, want.class, &mut out.rgce)?;
        }
        Expr::RangeRef { sheet, start, end } => {
            emit_area_ref(ctx, sheet, *start, *end, want.class, &mut out.rgce)?;
        }
        Expr::ColRange {
            sheet,
            start_col,
            end_col,
            abs_start,
            abs_end,
        } => {
            let max_r = max_row_for(ctx.variant);
            emit_area_ref(
                ctx,
                sheet,
                RefCoord {
                    row: 0,
                    col: *start_col,
                    abs_row: true,
                    abs_col: *abs_start,
                },
                RefCoord {
                    row: max_r,
                    col: *end_col,
                    abs_row: true,
                    abs_col: *abs_end,
                },
                want.class,
                &mut out.rgce,
            )?;
        }
        Expr::RowRange {
            sheet,
            start_row,
            end_row,
            abs_start,
            abs_end,
        } => {
            let max_c = max_col_for(ctx.variant);
            emit_area_ref(
                ctx,
                sheet,
                RefCoord {
                    row: *start_row,
                    col: 0,
                    abs_row: *abs_start,
                    abs_col: true,
                },
                RefCoord {
                    row: *end_row,
                    col: max_c,
                    abs_row: *abs_end,
                    abs_col: true,
                },
                want.class,
                &mut out.rgce,
            )?;
        }
        Expr::R1C1Ref { sheet, coord } => {
            let (r, c) = coord.resolve(0, 0);
            emit_cell_ref(
                ctx,
                sheet,
                RefCoord {
                    row: r,
                    col: c,
                    abs_row: matches!(coord.row, crate::formula::R1C1Axis::Abs(_)),
                    abs_col: matches!(coord.col, crate::formula::R1C1Axis::Abs(_)),
                },
                want.class,
                &mut out.rgce,
            )?;
        }
        Expr::R1C1Range { sheet, start, end } => {
            let (r0, c0) = start.resolve(0, 0);
            let (r1, c1) = end.resolve(0, 0);
            emit_area_ref(
                ctx,
                sheet,
                RefCoord {
                    row: r0,
                    col: c0,
                    abs_row: matches!(start.row, crate::formula::R1C1Axis::Abs(_)),
                    abs_col: matches!(start.col, crate::formula::R1C1Axis::Abs(_)),
                },
                RefCoord {
                    row: r1,
                    col: c1,
                    abs_row: matches!(end.row, crate::formula::R1C1Axis::Abs(_)),
                    abs_col: matches!(end.col, crate::formula::R1C1Axis::Abs(_)),
                },
                want.class,
                &mut out.rgce,
            )?;
        }
        Expr::R1C1ColRange { sheet, start, end } => {
            let max_r = max_row_for(ctx.variant);
            let c0 = start.resolve(0, crate::MAX_COLS as u32) as u16;
            let c1 = end.resolve(0, crate::MAX_COLS as u32) as u16;
            emit_area_ref(
                ctx,
                sheet,
                RefCoord {
                    row: 0,
                    col: c0,
                    abs_row: true,
                    abs_col: matches!(start, crate::formula::R1C1Axis::Abs(_)),
                },
                RefCoord {
                    row: max_r,
                    col: c1,
                    abs_row: true,
                    abs_col: matches!(end, crate::formula::R1C1Axis::Abs(_)),
                },
                want.class,
                &mut out.rgce,
            )?;
        }
        Expr::R1C1RowRange { sheet, start, end } => {
            let max_c = max_col_for(ctx.variant);
            let r0 = start.resolve(0, crate::MAX_ROWS);
            let r1 = end.resolve(0, crate::MAX_ROWS);
            emit_area_ref(
                ctx,
                sheet,
                RefCoord {
                    row: r0,
                    col: 0,
                    abs_row: matches!(start, crate::formula::R1C1Axis::Abs(_)),
                    abs_col: true,
                },
                RefCoord {
                    row: r1,
                    col: max_c,
                    abs_row: matches!(end, crate::formula::R1C1Axis::Abs(_)),
                    abs_col: true,
                },
                want.class,
                &mut out.rgce,
            )?;
        }
        Expr::StructuredRef { .. } | Expr::DynamicCall { .. } => {
            return Err(GridError::Ooxml(
                "structured/dynamic call formulas are not representable in raw BIFF RPN".into(),
            ));
        }
        Expr::Paren(inner) => {
            compile_expr(inner, want, ctx, out)?;
            if !matches!(**inner, Expr::Union(_)) {
                out.rgce.push(0x15); // a union brings its own
            }
        }
        Expr::Unary { op, expr } => match op {
            UnaryOp::Plus => {
                compile_expr(expr, want.operand(ctx.array_formula), ctx, out)?;
                out.rgce.push(0x12);
            }
            UnaryOp::Minus => {
                compile_expr(expr, want.operand(ctx.array_formula), ctx, out)?;
                out.rgce.push(0x13);
            }
            UnaryOp::ImplicitIntersect => {
                emit_ref_compat_func("SINGLE", expr, want, ctx, out)?;
            }
        },
        Expr::Postfix { op, expr } => match op {
            PostfixOp::Percent => {
                compile_expr(expr, want.operand(ctx.array_formula), ctx, out)?;
                out.rgce.push(0x14);
            }
            PostfixOp::SpillRange => {
                emit_ref_compat_func("ANCHORARRAY", expr, want, ctx, out)?;
            }
        },
        Expr::Binary { op, left, right } => {
            let operand = want.operand(ctx.array_formula);
            compile_expr(left, operand, ctx, out)?;
            compile_expr(right, operand, ctx, out)?;
            let code = match op {
                BinaryOp::Add => 0x03,
                BinaryOp::Sub => 0x04,
                BinaryOp::Mul => 0x05,
                BinaryOp::Div => 0x06,
                BinaryOp::Power => 0x07,
                BinaryOp::Concat => 0x08,
                BinaryOp::Lt => 0x09,
                BinaryOp::Le => 0x0A,
                BinaryOp::Eq => 0x0B,
                BinaryOp::Ge => 0x0C,
                BinaryOp::Gt => 0x0D,
                BinaryOp::Ne => 0x0E,
            };
            out.rgce.push(code);
        }
        Expr::Intersect(l, r) => {
            compile_expr(l, Want::REF, ctx, out)?;
            compile_expr(r, Want::REF, ctx, out)?;
            out.rgce.push(0x0F);
        }
        Expr::Range(l, r) => {
            compile_expr(l, Want::REF, ctx, out)?;
            compile_expr(r, Want::REF, ctx, out)?;
            out.rgce.push(0x11);
        }
        Expr::Union(items) => {
            if items.is_empty() {
                return Err(GridError::Ooxml("empty union in BIFF formula".into()));
            }
            compile_expr(&items[0], Want::REF, ctx, out)?;
            for it in &items[1..] {
                compile_expr(it, Want::REF, ctx, out)?;
                out.rgce.push(0x10);
            }
            out.rgce.push(0x15);
        }
        Expr::Call { name, args } => {
            if args.len() > 254 {
                return Err(GridError::Ooxml(
                    "too many function arguments for BIFF".into(),
                ));
            }
            let up = strip_excel_fn_prefix(name).to_ascii_uppercase();
            let sig = signature(&up);
            let class = sig.result_at(want, ctx.array_formula);
            let arg_want = |i: usize, ctx: &EncodeRpnContext<'_>| {
                sig.arg(&up, i, args.len(), want, ctx.array_formula)
            };
            let known = find_biff_func(name)
                .filter(|_| ctx.variant != BiffVariant::Biff8 || !is_toolpak_function(&up));
            if let Some((iftab, fixed)) = known {
                if ctx.needs_function_name(iftab) {
                    let prefix = match ctx.variant {
                        BiffVariant::Biff8 => "_xlfn.",
                        BiffVariant::Biff12 => {
                            ooxml_future_function_prefix(&up).unwrap_or("_xlfn.")
                        }
                    };
                    let compat_idx = ctx.intern_compat_name(&format!("{prefix}{up}"));
                    emit_ptg_name(ctx, compat_idx, Class::Ref, &mut out.rgce);
                    let outer = ctx.params.len();
                    if ctx.variant == BiffVariant::Biff12 {
                        declare_params(&up, args, &mut ctx.params);
                    }
                    let is_declared = |i: usize| match up.as_str() {
                        "LET" => i.is_multiple_of(2) && i + 1 < args.len(),
                        "LAMBDA" => i + 1 < args.len(),
                        _ => false,
                    };
                    for (i, a) in args.iter().enumerate() {
                        match a {
                            Some(Expr::Name(n)) if is_declared(i) && ctx.params.len() > outer => {
                                if let Some(idx) = ctx.intern_param(n) {
                                    emit_ptg_name(ctx, idx, Class::Ref, &mut out.rgce);
                                }
                            }
                            Some(sub) => {
                                let want = arg_want(i, ctx);
                                compile_expr(sub, want, ctx, out)?;
                            }
                            None => out.rgce.push(0x16),
                        }
                    }
                    ctx.params.truncate(outer);
                    out.rgce.push(ptg(0x02, class));
                    out.rgce.push((args.len() + 1) as u8);
                    out.rgce.extend_from_slice(&255u16.to_le_bytes());
                } else {
                    for (i, a) in args.iter().enumerate() {
                        match a {
                            Some(sub) => {
                                let want = arg_want(i, ctx);
                                compile_expr(sub, want, ctx, out)?;
                            }
                            None => out.rgce.push(0x16),
                        }
                    }
                    if fixed == Some(args.len() as u8) && !args.iter().any(|a| a.is_none()) {
                        out.rgce.push(ptg(0x01, class));
                        out.rgce.extend_from_slice(&iftab.to_le_bytes());
                    } else {
                        out.rgce.push(ptg(0x02, class));
                        out.rgce.push(args.len() as u8);
                        out.rgce.extend_from_slice(&iftab.to_le_bytes());
                    }
                }
            } else {
                if let Some(idx) = ctx.intern_param(name) {
                    emit_ptg_name(ctx, idx, Class::Ref, &mut out.rgce); // a LAMBDA kept in a LET name
                } else {
                    let bare = strip_excel_fn_prefix(name);
                    if ctx.variant == BiffVariant::Biff8 && is_toolpak_function(&up) {
                        let (ixti, nidx) = ctx.intern_addin_name(bare);
                        emit_ptg_namex(ctx, ixti, nidx, Class::Ref, &mut out.rgce);
                    } else {
                        let idx = ctx.intern_compat_name(bare);
                        emit_ptg_name(ctx, idx, Class::Ref, &mut out.rgce);
                    }
                }
                for (i, a) in args.iter().enumerate() {
                    match a {
                        Some(sub) => {
                            let want = arg_want(i, ctx);
                            compile_expr(sub, want, ctx, out)?;
                        }
                        None => out.rgce.push(0x16),
                    }
                }
                out.rgce.push(ptg(0x02, class));
                out.rgce.push((args.len() + 1) as u8);
                out.rgce.extend_from_slice(&255u16.to_le_bytes());
            }
        }
    }
    Ok(())
}

fn compile_whole(
    expr: &Expr,
    want: Want,
    ctx: &mut EncodeRpnContext<'_>,
) -> Result<EncodedRpn, GridError> {
    let mut out = EncodedRpn::default();
    compile_expr(expr, want, ctx, &mut out)?;
    if matches!(expr, Expr::Union(_)) {
        out.rgce.pop(); // no parentheses around a whole formula
    }
    Ok(out)
}

fn parse_for_rpn(formula: &str) -> Result<Expr, GridError> {
    let trimmed = formula.trim();
    let body = trimmed.strip_prefix('=').unwrap_or(trimmed);
    parse_formula(body)
        .map_err(|e| GridError::Ooxml(format!("cannot compile formula {formula:?}: {e}")))
}

/// Compiles the formula of a workbook name into BIFF8/BIFF12 RPN bytecode (`rgce` + `extra`).
/// Excel works names out as arrays.
pub(crate) fn encode_formula_rpn(
    formula: &str,
    ctx: &mut EncodeRpnContext<'_>,
) -> Result<EncodedRpn, GridError> {
    let expr = parse_for_rpn(formula)?;
    ctx.array_formula = true;
    let done = compile_whole(&expr, Want::REF, ctx);
    ctx.array_formula = false;
    done
}

/// What a formula cell holds in an `.xls` or `.xlsb` file.
#[derive(Debug, Clone)]
pub(crate) enum CellRpn {
    Ordinary(EncodedRpn),
    /// The first cell of an array formula, which fills the cells up to the given one.
    Array {
        rpn: EncodedRpn,
        last: CellCoord,
    },
    /// A cell filled by the array formula of another cell.
    PartOf(CellCoord),
}

impl CellRpn {
    /// Formula tokens of the cell record itself: a cell of an array formula points to its first.
    pub(crate) fn cell_tokens(&self, variant: BiffVariant, own: CellCoord) -> EncodedRpn {
        let first = match self {
            CellRpn::Ordinary(rpn) => return rpn.clone(),
            CellRpn::Array { .. } => own,
            CellRpn::PartOf(first) => *first,
        };
        let mut out = EncodedRpn::default();
        out.rgce.push(0x01); // PtgExp
        match variant {
            BiffVariant::Biff8 => {
                out.rgce
                    .extend_from_slice(&(first.row as u16).to_le_bytes());
                out.rgce.extend_from_slice(&first.col.to_le_bytes());
            }
            BiffVariant::Biff12 => {
                out.rgce.extend_from_slice(&first.row.to_le_bytes());
                out.extra
                    .extend_from_slice(&(first.col as u32).to_le_bytes());
            }
        }
        out
    }
}

/// The formula of one cell, or its part of an array formula. `None`: the cell holds a plain value.
pub(crate) fn encode_cell(
    wb: &Workbook,
    sheet_idx: usize,
    coord: CellCoord,
    formula: Option<&str>,
    range_names: &RangeNames,
    ctx: &mut EncodeRpnContext<'_>,
) -> Option<CellRpn> {
    let ws = wb.sheet_by_index(sheet_idx);
    let Some(formula) = formula else {
        let first = ws.spill_origin_for(coord)?;
        let filled = ws.get_record(first).is_some_and(|r| r.formula.is_some());
        return (first != coord && filled).then_some(CellRpn::PartOf(first));
    };
    let broken = || {
        CellRpn::Ordinary(EncodedRpn {
            rgce: vec![0x1C, 0x17],
            extra: Vec::new(),
        })
    };
    let Ok(parsed) = parse_for_rpn(formula) else {
        return Some(broken());
    };
    let (mut expr, needs_array) = for_file(&parsed, range_names);
    tables_to_ranges(&mut expr, wb, sheet_idx, coord, ctx.variant);
    let spill = ws.spill_bounds(coord);
    ctx.array_formula = needs_array || spill.is_some();
    ctx.in_cell = true;
    let want = if ctx.array_formula {
        Want::ARRAY
    } else {
        Want::VALUE
    };
    let done = compile_whole(&expr, want, ctx);
    let is_array = std::mem::take(&mut ctx.array_formula);
    ctx.in_cell = false;
    let Ok(mut rpn) = done else {
        return Some(broken());
    };
    if is_volatile(&expr) {
        rpn.rgce.splice(0..0, [0x19, 0x01, 0x00, 0x00]); // worked out again on every change
    }
    Some(if is_array {
        let (_, _, row, col) = spill.unwrap_or((coord.row, coord.col, coord.row, coord.col));
        let last = CellCoord {
            row: row.min(max_row_for(ctx.variant)),
            col: col.min(max_col_for(ctx.variant)),
        };
        CellRpn::Array { rpn, last }
    } else {
        CellRpn::Ordinary(rpn)
    })
}

/// These formats have no table references that older Excel understands: the ranges take their
/// place. So does `C1#` in `.xls`, where no cell knows how far its array may grow.
fn tables_to_ranges(
    expr: &mut Expr,
    wb: &Workbook,
    sheet_idx: usize,
    coord: CellCoord,
    variant: BiffVariant,
) {
    if let Expr::Postfix {
        op: PostfixOp::SpillRange,
        expr: first,
    } = expr
    {
        if let (BiffVariant::Biff8, Expr::CellRef { sheet, coord: at }) = (variant, &**first) {
            let ws = match sheet {
                SheetRefTarget::Current => Some(wb.sheet_by_index(sheet_idx)),
                SheetRefTarget::Sheet(name) => wb.sheet(name).ok(),
                _ => None,
            };
            let origin = CellCoord {
                row: at.row,
                col: at.col,
            };
            if let Some((_, _, row, col)) = ws.and_then(|ws| ws.spill_bounds(origin)) {
                *expr = Expr::RangeRef {
                    sheet: sheet.clone(),
                    start: *at,
                    end: RefCoord { row, col, ..*at },
                };
                return;
            }
        }
    }
    let each = |args: &mut [Option<Expr>]| {
        for arg in args.iter_mut().flatten() {
            tables_to_ranges(arg, wb, sheet_idx, coord, variant);
        }
    };
    match expr {
        Expr::StructuredRef { sheet, table, spec } => {
            let area = resolve_structured_ref_area(
                sheet,
                table.as_deref(),
                spec,
                sheet_idx,
                Some(coord),
                wb,
            );
            *expr = match area {
                Ok(area) => {
                    let sheet = match area.sheet_indices.first() {
                        Some(&idx) if idx != sheet_idx => {
                            SheetRefTarget::Sheet(wb.sheet_by_index(idx).name().to_string())
                        }
                        _ => SheetRefTarget::Current,
                    };
                    let at = |row, col| RefCoord {
                        row,
                        col,
                        abs_row: true,
                        abs_col: true,
                    };
                    let start = at(area.min_row, area.min_col);
                    let end = at(area.max_row, area.max_col);
                    if start == end {
                        Expr::CellRef {
                            sheet,
                            coord: start,
                        }
                    } else {
                        Expr::RangeRef { sheet, start, end }
                    }
                }
                Err(e) => Expr::Error(e),
            };
        }
        Expr::Paren(e) | Expr::Unary { expr: e, .. } | Expr::Postfix { expr: e, .. } => {
            tables_to_ranges(e, wb, sheet_idx, coord, variant);
        }
        Expr::Binary { left, right, .. }
        | Expr::Intersect(left, right)
        | Expr::Range(left, right) => {
            tables_to_ranges(left, wb, sheet_idx, coord, variant);
            tables_to_ranges(right, wb, sheet_idx, coord, variant);
        }
        Expr::Union(items) => {
            for item in items {
                tables_to_ranges(item, wb, sheet_idx, coord, variant);
            }
        }
        Expr::Call { args, .. } => each(args),
        Expr::DynamicCall { callee, args } => {
            each(args);
            tables_to_ranges(callee, wb, sheet_idx, coord, variant);
        }
        _ => {}
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn roundtrip(variant: BiffVariant, formula: &str) -> String {
        let sheets = vec![
            "Sheet1".to_string(),
            "Sales Q1".to_string(),
            "Sheet3".to_string(),
        ];
        let names = vec![RpnNameEntry {
            name: "TaxRate".to_string(),
            scope_sheet: None,
        }];
        let mut enc_ctx = EncodeRpnContext::new(variant, &sheets, &names);
        let encoded = encode_formula_rpn(formula, &mut enc_ctx).expect("encode should succeed");
        let mut all_names = names.clone();
        for c in &enc_ctx.compat_names {
            all_names.push(RpnNameEntry {
                name: c.clone(),
                scope_sheet: None,
            });
        }
        let mut ext_names: HashMap<(u16, u16), String> = HashMap::new();
        if let Some(ixti) = enc_ctx.addin_ixti {
            for (i, nm) in enc_ctx.addin_names.iter().enumerate() {
                ext_names.insert((ixti, (i + 1) as u16), nm.clone());
            }
        }
        let dec_ctx = RpnContext {
            variant,
            sheet_names: &sheets,
            extern_sheets: &enc_ctx.extern_sheets,
            defined_names: &all_names,
            extern_names: &ext_names,
            base_row: 0,
            base_col: 0,
            codepage: 65001,
        };
        match decompile_rpn(&dec_ctx, &encoded.rgce, &encoded.extra).expect("decompile") {
            DecompiledRpn::Formula(f) => f,
            other => panic!("expected formula, got {other:?}"),
        }
    }

    #[test]
    fn encode_roundtrip_biff8_and_biff12_formulas() {
        for variant in [BiffVariant::Biff8, BiffVariant::Biff12] {
            assert_eq!(roundtrip(variant, "=(A1+B1)*2-3^2"), "=(A1+B1)*2-3^2");
            assert_eq!(
                roundtrip(variant, "=$A$1&\" / \"&TRUE"),
                "=$A$1&\" / \"&TRUE"
            );
            assert_eq!(
                roundtrip(variant, "=IF(A1>=10,,\"low\")"),
                "=IF(A1>=10,,\"low\")"
            );
            assert_eq!(
                roundtrip(variant, "=SUM(A1:B4,'Sales Q1'!$C$2:D5)"),
                "=SUM(A1:B4,'Sales Q1'!$C$2:D5)"
            );
            assert_eq!(roundtrip(variant, "=TaxRate*100%"), "=TaxRate*100%");
            assert_eq!(
                roundtrip(variant, "=XLOOKUP(A1,B1:B5,C1:C5,\"none\")"),
                "=XLOOKUP(A1,B1:B5,C1:C5,\"none\")"
            );
            assert_eq!(
                roundtrip(variant, "=IFERROR(1/0,\"Safe\")"),
                "=IFERROR(1/0,\"Safe\")"
            );
            assert_eq!(roundtrip(variant, "=MYCUSTOMUDF(1,2)"), "=MYCUSTOMUDF(1,2)");
            assert_eq!(
                roundtrip(variant, "={-1,2;\"ok\",FALSE}"),
                "={-1,2;\"ok\",FALSE}"
            );
            assert_eq!(roundtrip(variant, "=SUM($A5:B$1)"), "=SUM($A$1:B5)");
            assert_eq!(roundtrip(variant, "=#N/A"), "=#N/A");
        }
        // BIFF12 handles full 1M x 16K coords beyond BIFF8 limits
        assert_eq!(
            roundtrip(BiffVariant::Biff12, "=XFD1048576+1"),
            "=XFD1048576+1"
        );
        // Out-of-bounds BIFF8 ref safely degrades to #REF!
        assert_eq!(roundtrip(BiffVariant::Biff8, "=XFD1048576+1"), "=#REF!+1");
    }
}
