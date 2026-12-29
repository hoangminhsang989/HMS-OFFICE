use std::collections::{BTreeMap, HashMap};
use std::io::{Cursor, Write};
use std::path::Path;

use cfb::CompoundFile;
use zeroize::Zeroizing;

use super::biff8::{is_unencrypted_biff8_record, md5_digest, Rc4};
use super::formula_rpn::{
    encode_cell, encode_formula_rpn, excel_error_to_code, BiffVariant, CellRpn, EncodeRpnContext,
    EncodedRpn, ExternSheetRef, RpnNameEntry,
};
use super::{biff8_builtin_code, biff_code_from_border, biff_code_from_fill_pattern};
use crate::formula::array_class::range_names;
use crate::grid::{
    BorderEdge, CalcMode, CellCoord, CellHyperlink, CellStyle, CellValue, DefinedName, FillPattern,
    GridError, HorizontalAlign, PageOrientation, PrintCommentsMode, PrintErrorsMode, PrintOrder,
    SheetVisibility, UnderlineStyle, VerticalAlign, WindowViewMode, Workbook, Worksheet,
};
use crate::ooxml::theme::DEFAULT_INDEXED_COLORS;
use crate::ooxml::{px_to_ooxml_col_width, reverse_builtin_num_fmt, row_height_px_to_pt};

const BIFF8_MAX_ROWS: u32 = 65_536;
const BIFF8_MAX_COLS: u16 = 256;
const MAX_BIFF8_PAYLOAD: usize = 8224;

/// Versions up to 0.1.2 wrote `0x0DBB`: their files do not mark ranges taken as one cell.
const BOF_BUILD: u16 = 0x0DBC;

#[inline]
fn push_rec(out: &mut Vec<u8>, id: u16, payload: &[u8]) -> Result<usize, GridError> {
    if payload.len() > MAX_BIFF8_PAYLOAD {
        return Err(GridError::Ooxml(format!(
            "BIFF8 record 0x{id:04X} payload {} exceeds 8224 bytes",
            payload.len()
        )));
    }
    let off = out.len();
    out.extend_from_slice(&id.to_le_bytes());
    out.extend_from_slice(&(payload.len() as u16).to_le_bytes());
    out.extend_from_slice(payload);
    Ok(off)
}

fn push_bof(out: &mut Vec<u8>, substream_type: u16) -> usize {
    let mut p = [0u8; 16];
    p[0..2].copy_from_slice(&0x0600u16.to_le_bytes());
    p[2..4].copy_from_slice(&substream_type.to_le_bytes());
    p[4..6].copy_from_slice(&BOF_BUILD.to_le_bytes());
    p[6..8].copy_from_slice(&0x07CCu16.to_le_bytes());
    p[8..12].copy_from_slice(&0x0000_0040u32.to_le_bytes());
    p[12..16].copy_from_slice(&0x0000_0600u32.to_le_bytes());
    let off = out.len();
    out.extend_from_slice(&0x0809u16.to_le_bytes());
    out.extend_from_slice(&16u16.to_le_bytes());
    out.extend_from_slice(&p);
    off
}

fn push_short_unicode_str(out: &mut Vec<u8>, s: &str) {
    let units: Vec<u16> = s.encode_utf16().collect();
    let capped = units.len().min(255);
    out.push(capped as u8);
    if s.is_ascii() {
        out.push(0x00);
        out.extend_from_slice(&s.as_bytes()[..capped]);
    } else {
        out.push(0x01);
        for &u in &units[..capped] {
            out.extend_from_slice(&u.to_le_bytes());
        }
    }
}

fn push_xl_unicode_str(out: &mut Vec<u8>, s: &str) {
    let units: Vec<u16> = s.encode_utf16().collect();
    let capped = units.len().min(u16::MAX as usize);
    out.extend_from_slice(&(capped as u16).to_le_bytes());
    if s.is_ascii() {
        out.push(0x00);
        out.extend_from_slice(&s.as_bytes()[..capped]);
    } else {
        out.push(0x01);
        for &u in &units[..capped] {
            out.extend_from_slice(&u.to_le_bytes());
        }
    }
}

fn build_palette_and_resolver(wb: &Workbook) -> ([u32; 64], HashMap<u32, u16>) {
    let mut palette = DEFAULT_INDEXED_COLORS;
    let mut rgb_to_icv: HashMap<u32, u16> = HashMap::new();
    let mut used_slots = [false; 64];

    // Reserve black(8) and white(9) so high-contrast defaults stay intact.
    used_slots[8] = true;
    used_slots[9] = true;

    let mut collect_rgb = |rgb: u32| {
        let masked = rgb & 0x00FF_FFFF;
        if let Some(pos) = palette[8..64].iter().position(|&c| c == masked) {
            let icv = (8 + pos) as u16;
            used_slots[8 + pos] = true;
            rgb_to_icv.entry(masked).or_insert(icv);
        }
    };

    let mut all_rgbs: Vec<u32> = Vec::new();
    let mut record_rgb = |opt: Option<u32>| {
        if let Some(rgb) = opt {
            let masked = rgb & 0x00FF_FFFF;
            collect_rgb(masked);
            if !all_rgbs.contains(&masked) {
                all_rgbs.push(masked);
            }
        }
    };

    for idx in 0..wb.styles().len() {
        let st = wb.styles().get(idx as u32);
        record_rgb(st.font.color_rgb);
        record_rgb(st.fill.fg_rgb);
        record_rgb(st.fill.bg_rgb);
        record_rgb(st.borders.left.color_rgb);
        record_rgb(st.borders.right.color_rgb);
        record_rgb(st.borders.top.color_rgb);
        record_rgb(st.borders.bottom.color_rgb);
        record_rgb(st.borders.diagonal_down.color_rgb);
        record_rgb(st.borders.diagonal_up.color_rgb);
    }
    for s_idx in 0..wb.sheet_count() {
        record_rgb(wb.sheet_by_index(s_idx).tab_color_rgb());
    }

    // Place any custom RGBs missing from DEFAULT_INDEXED_COLORS into free slots 8..64.
    for rgb in all_rgbs {
        if rgb_to_icv.contains_key(&rgb) {
            continue;
        }
        if let Some(free_slot) = (8..64).find(|&i| !used_slots[i]) {
            palette[free_slot] = rgb;
            used_slots[free_slot] = true;
            rgb_to_icv.insert(rgb, free_slot as u16);
        } else {
            // Palette full: find closest Euclidean match in slots 8..64.
            let r0 = ((rgb >> 16) & 0xFF) as i32;
            let g0 = ((rgb >> 8) & 0xFF) as i32;
            let b0 = (rgb & 0xFF) as i32;
            let best = (8..64)
                .min_by_key(|&i| {
                    let c = palette[i];
                    let dr = ((c >> 16) & 0xFF) as i32 - r0;
                    let dg = ((c >> 8) & 0xFF) as i32 - g0;
                    let db = (c & 0xFF) as i32 - b0;
                    dr * dr + dg * dg + db * db
                })
                .unwrap_or(8);
            rgb_to_icv.insert(rgb, best as u16);
        }
    }

    (palette, rgb_to_icv)
}

#[inline]
fn resolve_color_icv(
    opt: Option<u32>,
    fallback: u16,
    palette: &[u32; 64],
    map: &HashMap<u32, u16>,
) -> u16 {
    let Some(rgb) = opt.map(|v| v & 0x00FF_FFFF) else {
        return fallback;
    };
    if let Some(&icv) = map.get(&rgb) {
        return icv;
    }
    if let Some(pos) = palette[8..64].iter().position(|&c| c == rgb) {
        return (8 + pos) as u16;
    }
    fallback
}

fn push_font_record(
    out: &mut Vec<u8>,
    font: &crate::grid::FontStyle,
    color_icv: u16,
) -> Result<(), GridError> {
    let dy_height = (font.size.clamp(1.0, 409.0) * 20.0).round() as u16;
    let mut grbit = 0u16;
    if font.bold {
        grbit |= 0x0001;
    }
    if font.italic {
        grbit |= 0x0002;
    }
    if font.strikethrough {
        grbit |= 0x0008;
    }
    let bls: u16 = if font.bold { 700 } else { 400 };
    let uls: u8 = match font.underline {
        UnderlineStyle::None => 0,
        UnderlineStyle::Single => 1,
        UnderlineStyle::Double => 2,
        UnderlineStyle::SingleAccounting => 0x21,
        UnderlineStyle::DoubleAccounting => 0x22,
    };
    let mut payload = Vec::with_capacity(64);
    payload.extend_from_slice(&dy_height.to_le_bytes());
    payload.extend_from_slice(&grbit.to_le_bytes());
    payload.extend_from_slice(&color_icv.to_le_bytes());
    payload.extend_from_slice(&bls.to_le_bytes());
    payload.extend_from_slice(&0u16.to_le_bytes()); // sss
    payload.push(uls);
    payload.push(0); // bFamily
    payload.push(1); // bCharSet
    payload.push(0); // reserved
    let name = if font.name.trim().is_empty() {
        "Calibri"
    } else {
        font.name.trim()
    };
    push_short_unicode_str(&mut payload, name);
    push_rec(out, 0x0031, &payload).map(|_| ())
}

fn push_xf_record(
    out: &mut Vec<u8>,
    style: &CellStyle,
    ifnt: u16,
    ifmt: u16,
    is_style_xf: bool,
    palette: &[u32; 64],
    color_map: &HashMap<u32, u16>,
) -> Result<(), GridError> {
    let mut prot = 0u16;
    if style.protection.locked {
        prot |= 0x0001;
    }
    if style.protection.hidden {
        prot |= 0x0002;
    }
    if is_style_xf {
        prot |= 0x0004 | (0x0FFF << 4);
    }

    let h = match style.alignment.horizontal {
        HorizontalAlign::General => 0,
        HorizontalAlign::Left => 1,
        HorizontalAlign::Center => 2,
        HorizontalAlign::Right => 3,
        HorizontalAlign::Fill => 4,
        HorizontalAlign::Justify => 5,
        HorizontalAlign::CenterAcrossSelection => 6,
        HorizontalAlign::Distributed => 7,
    };
    let v = match style.alignment.vertical {
        VerticalAlign::Top => 0,
        VerticalAlign::Center => 1,
        VerticalAlign::Bottom => 2,
        VerticalAlign::Justify => 3,
        VerticalAlign::Distributed => 4,
    };
    let b6 = (h & 0x07) | if style.alignment.wrap_text { 0x08 } else { 0 } | ((v & 0x07) << 4);
    let b7 = match style.alignment.text_rotation {
        0 => 0u8,
        r @ 1..=90 => r as u8,
        r @ -90..=-1 => (90 + (-r)) as u8,
        255 => 255u8,
        _ => 0u8,
    };
    let b8 = (style.alignment.indent & 0x0F)
        | if style.alignment.shrink_to_fit {
            0x10
        } else {
            0
        };
    // Mark all 6 attribute groups dirty on cell XFs so EXCEL.EXE honors them over Normal.
    let b9 = if is_style_xf { 0x00u8 } else { 0xFCu8 };

    let edge_bits = |edge: &BorderEdge| -> (u8, u16) {
        let code = biff_code_from_border(edge.line_style, edge.weight);
        let icv = if code == 0 {
            64
        } else {
            resolve_color_icv(edge.color_rgb, 64, palette, color_map)
        };
        (code, icv)
    };
    let (l_code, l_icv) = edge_bits(&style.borders.left);
    let (r_code, r_icv) = edge_bits(&style.borders.right);
    let (t_code, t_icv) = edge_bits(&style.borders.top);
    let (b_code, b_icv) = edge_bits(&style.borders.bottom);
    let diag_down = style.borders.diagonal_down.line_style != crate::grid::BorderLineStyle::None;
    let diag_up = style.borders.diagonal_up.line_style != crate::grid::BorderLineStyle::None;
    let diag_edge = if diag_down {
        &style.borders.diagonal_down
    } else {
        &style.borders.diagonal_up
    };
    let (d_code, d_icv) = edge_bits(diag_edge);
    let diag_bits = (if diag_down { 1u32 } else { 0 }) | (if diag_up { 2u32 } else { 0 });

    let b10: u32 = (l_code as u32 & 0x0F)
        | ((r_code as u32 & 0x0F) << 4)
        | ((t_code as u32 & 0x0F) << 8)
        | ((b_code as u32 & 0x0F) << 12)
        | ((l_icv as u32 & 0x7F) << 16)
        | ((r_icv as u32 & 0x7F) << 23)
        | (diag_bits << 30);

    let fls = biff_code_from_fill_pattern(style.fill.pattern);
    let b14: u32 = (t_icv as u32 & 0x7F)
        | ((b_icv as u32 & 0x7F) << 7)
        | ((d_icv as u32 & 0x7F) << 14)
        | ((d_code as u32 & 0x0F) << 21)
        | ((fls as u32 & 0x3F) << 26);

    let (fg_icv, bg_icv) = if style.fill.pattern == FillPattern::None {
        (64u16, 65u16)
    } else {
        (
            resolve_color_icv(style.fill.fg_rgb, 64, palette, color_map),
            resolve_color_icv(style.fill.bg_rgb, 65, palette, color_map),
        )
    };
    let b18: u16 = (fg_icv & 0x7F) | ((bg_icv & 0x7F) << 7);

    let mut payload = [0u8; 20];
    payload[0..2].copy_from_slice(&ifnt.to_le_bytes());
    payload[2..4].copy_from_slice(&ifmt.to_le_bytes());
    payload[4..6].copy_from_slice(&prot.to_le_bytes());
    payload[6] = b6;
    payload[7] = b7;
    payload[8] = b8;
    payload[9] = b9;
    payload[10..14].copy_from_slice(&b10.to_le_bytes());
    payload[14..18].copy_from_slice(&b14.to_le_bytes());
    payload[18..20].copy_from_slice(&b18.to_le_bytes());
    push_rec(out, 0x00E0, &payload).map(|_| ())
}

fn push_xfext_if_overflow(
    out: &mut Vec<u8>,
    ixfe: u16,
    style: &CellStyle,
    palette: &[u32; 64],
) -> Result<(), GridError> {
    let mut exts: Vec<(u16, u32)> = Vec::new();
    let check_color = |opt: Option<u32>| -> Option<u32> {
        let rgb = opt? & 0x00FF_FFFF;
        if palette[8..64].contains(&rgb) {
            None
        } else {
            Some(rgb)
        }
    };
    if let Some(rgb) = check_color(style.font.color_rgb) {
        exts.push((13, rgb));
    }
    if style.fill.pattern != FillPattern::None {
        if let Some(rgb) = check_color(style.fill.fg_rgb) {
            exts.push((4, rgb));
        }
        if let Some(rgb) = check_color(style.fill.bg_rgb) {
            exts.push((5, rgb));
        }
    }
    if let Some(rgb) = check_color(style.borders.top.color_rgb) {
        exts.push((7, rgb));
    }
    if let Some(rgb) = check_color(style.borders.bottom.color_rgb) {
        exts.push((8, rgb));
    }
    if let Some(rgb) = check_color(style.borders.left.color_rgb) {
        exts.push((9, rgb));
    }
    if let Some(rgb) = check_color(style.borders.right.color_rgb) {
        exts.push((10, rgb));
    }
    if let Some(rgb) = check_color(style.borders.diagonal_down.color_rgb)
        .or_else(|| check_color(style.borders.diagonal_up.color_rgb))
    {
        exts.push((11, rgb));
    }
    if exts.is_empty() {
        return Ok(());
    }
    let mut payload = Vec::with_capacity(20 + exts.len() * 20);
    payload.extend_from_slice(&0x087Du16.to_le_bytes());
    payload.extend_from_slice(&[0u8; 10]); // grbitFrt + reserved
    payload.extend_from_slice(&0u16.to_le_bytes());
    payload.extend_from_slice(&ixfe.to_le_bytes());
    payload.extend_from_slice(&0u16.to_le_bytes());
    payload.extend_from_slice(&(exts.len() as u16).to_le_bytes());
    for (ext_type, rgb) in exts {
        payload.extend_from_slice(&ext_type.to_le_bytes());
        payload.extend_from_slice(&20u16.to_le_bytes()); // cb: 4B hdr + 16B FullColorExt
        payload.extend_from_slice(&2u16.to_le_bytes()); // xclrType = RGB
        payload.extend_from_slice(&0i16.to_le_bytes()); // nTint
        payload.push(((rgb >> 16) & 0xFF) as u8);
        payload.push(((rgb >> 8) & 0xFF) as u8);
        payload.push((rgb & 0xFF) as u8);
        payload.push(0xFF);
        payload.extend_from_slice(&[0u8; 8]); // dwReserved per MS-XLS 2.5.155
    }
    push_rec(out, 0x087D, &payload).map(|_| ())
}

fn push_sst_with_continue(
    out: &mut Vec<u8>,
    strings: &[String],
    total_refs: u32,
) -> Result<(Vec<(u32, u16)>, u16), GridError> {
    // MS-XLS 2.4.107: keep EXTSST bucket count <= 128 so payload stays well below 8,224 bytes.
    let ds_st = strings.len().div_ceil(128).max(8);
    let mut buckets: Vec<(u32, u16)> = Vec::with_capacity(128);
    let mut cur: Vec<u8> = Vec::with_capacity(MAX_BIFF8_PAYLOAD);
    cur.extend_from_slice(&total_refs.to_le_bytes());
    cur.extend_from_slice(&(strings.len() as u32).to_le_bytes());

    let mut is_first_rec = true;
    let mut rec_stream_start = out.len();

    let flush = |out: &mut Vec<u8>,
                 cur: &mut Vec<u8>,
                 is_first: &mut bool,
                 start: &mut usize|
     -> Result<(), GridError> {
        let id = if *is_first { 0x00FC } else { 0x003C };
        push_rec(out, id, cur)?;
        *is_first = false;
        cur.clear();
        *start = out.len();
        Ok(())
    };

    for (idx, s) in strings.iter().enumerate() {
        let unicode = !s.is_ascii();
        let units: Vec<u16> = if unicode {
            s.encode_utf16().collect()
        } else {
            Vec::new()
        };
        let char_len = if unicode {
            units.len().min(u16::MAX as usize)
        } else {
            s.len().min(u16::MAX as usize)
        };
        let step = if unicode { 2 } else { 1 };

        // Start of a new XLUnicodeString requires 3-byte header + >= 1 char (or 0 for empty).
        let min_needed = if char_len > 0 { 3 + step } else { 3 };
        if cur.len() + min_needed > MAX_BIFF8_PAYLOAD {
            flush(out, &mut cur, &mut is_first_rec, &mut rec_stream_start)?;
        }
        if idx % ds_st == 0 {
            let ib = (rec_stream_start + 4 + cur.len()) as u32;
            let cb = (4 + cur.len()) as u16;
            buckets.push((ib, cb));
        }

        cur.extend_from_slice(&(char_len as u16).to_le_bytes());
        cur.push(if unicode { 0x01 } else { 0x00 });

        let mut written = 0usize;
        while written < char_len {
            let avail = MAX_BIFF8_PAYLOAD - cur.len();
            let take = (avail / step).min(char_len - written);
            if take == 0 {
                flush(out, &mut cur, &mut is_first_rec, &mut rec_stream_start)?;
                // Continuation of string character array MUST begin with 1-byte grbit.
                cur.push(if unicode { 0x01 } else { 0x00 });
                continue;
            }
            if unicode {
                for &u in &units[written..written + take] {
                    cur.extend_from_slice(&u.to_le_bytes());
                }
            } else {
                cur.extend_from_slice(&s.as_bytes()[written..written + take]);
            }
            written += take;
        }
    }

    flush(out, &mut cur, &mut is_first_rec, &mut rec_stream_start)?;
    Ok((buckets, ds_st.min(u16::MAX as usize) as u16))
}

fn push_continued_formula_string(out: &mut Vec<u8>, s: &str) -> Result<(), GridError> {
    let unicode = !s.is_ascii();
    let units: Vec<u16> = if unicode {
        s.encode_utf16().collect()
    } else {
        Vec::new()
    };
    let char_len = if unicode {
        units.len().min(u16::MAX as usize)
    } else {
        s.len().min(u16::MAX as usize)
    };
    let step = if unicode { 2 } else { 1 };
    let mut cur = Vec::with_capacity(256);
    cur.extend_from_slice(&(char_len as u16).to_le_bytes());
    cur.push(if unicode { 0x01 } else { 0x00 });

    let mut is_first = true;
    let mut written = 0usize;
    while written < char_len {
        let avail = MAX_BIFF8_PAYLOAD - cur.len();
        let take = (avail / step).min(char_len - written);
        if take == 0 {
            let id = if is_first { 0x0207 } else { 0x003C };
            push_rec(out, id, &cur)?;
            is_first = false;
            cur.clear();
            cur.push(if unicode { 0x01 } else { 0x00 });
            continue;
        }
        if unicode {
            for &u in &units[written..written + take] {
                cur.extend_from_slice(&u.to_le_bytes());
            }
        } else {
            cur.extend_from_slice(&s.as_bytes()[written..written + take]);
        }
        written += take;
    }
    let id = if is_first { 0x0207 } else { 0x003C };
    push_rec(out, id, &cur)?;
    Ok(())
}

/// Notes that fit the sheet size of `.xls`, in the order they are written.
fn biff8_comments(ws: &Worksheet) -> Vec<(CellCoord, &crate::grid::CellComment)> {
    let mut comments: Vec<_> = ws
        .comments()
        .iter()
        .filter(|(c, cm)| c.row < BIFF8_MAX_ROWS && c.col < BIFF8_MAX_COLS && !cm.text.is_empty())
        .map(|(&c, cm)| (c, cm))
        .collect();
    comments.sort_by_key(|(c, _)| (c.row, c.col));
    comments
}

fn push_escher(out: &mut Vec<u8>, ver_inst: u16, kind: u16, body: &[u8]) {
    out.extend_from_slice(&ver_inst.to_le_bytes());
    out.extend_from_slice(&kind.to_le_bytes());
    out.extend_from_slice(&(body.len() as u32).to_le_bytes());
    out.extend_from_slice(body);
}

fn escher_props(props: &[(u16, u32)]) -> Vec<u8> {
    props
        .iter()
        .flat_map(|(id, v)| id.to_le_bytes().into_iter().chain(v.to_le_bytes()))
        .collect()
}

/// Shape ids are handed out in blocks of 1024; every drawing owns whole blocks.
const SHAPE_ID_BLOCK: u32 = 1024;

/// First shape id of the drawing of every sheet (`None`: no notes, so no drawing).
fn plan_note_drawings(wb: &Workbook) -> Vec<Option<(u32, usize)>> {
    let mut block = 1u32;
    (0..wb.sheet_count())
        .map(|i| {
            let count = biff8_comments(wb.sheet_by_index(i)).len();
            (count > 0).then(|| {
                let first = block * SHAPE_ID_BLOCK;
                block += (count as u32 + 1).div_ceil(SHAPE_ID_BLOCK);
                (first, count)
            })
        })
        .collect()
}

/// MSODRAWINGGROUP: the table of all drawings; Excel refuses notes without it.
fn push_note_drawing_group(
    out: &mut Vec<u8>,
    drawings: &[Option<(u32, usize)>],
) -> Result<(), GridError> {
    let mut blocks = Vec::new();
    let (mut shapes, mut id_end) = (0u32, 0u32);
    let used: Vec<(u32, usize)> = drawings.iter().flatten().copied().collect();
    for (idx, &(first, count)) in used.iter().enumerate() {
        let mut left = count as u32 + 1;
        shapes += left;
        id_end = first + left;
        while left > 0 {
            let here = left.min(SHAPE_ID_BLOCK);
            blocks.extend_from_slice(&(idx as u32 + 1).to_le_bytes());
            blocks.extend_from_slice(&here.to_le_bytes());
            left -= here;
        }
    }
    if used.is_empty() {
        return Ok(());
    }
    let mut fdgg = Vec::with_capacity(16 + blocks.len());
    for v in [
        id_end,
        (blocks.len() / 8) as u32 + 1,
        shapes,
        used.len() as u32,
    ] {
        fdgg.extend_from_slice(&v.to_le_bytes());
    }
    fdgg.extend_from_slice(&blocks);
    let mut body = Vec::new();
    push_escher(&mut body, 0x0000, 0xF006, &fdgg);
    let defaults = escher_props(&[
        (0x00BF, 0x0008_0008),
        (0x0181, 0x0800_0041),
        (0x01C0, 0x0800_0040),
    ]);
    push_escher(&mut body, 0x0033, 0xF00B, &defaults);
    let mut colors = Vec::with_capacity(16);
    for v in [0x0800_000Du32, 0x0800_000C, 0x0800_0017, 0x1000_00F7] {
        colors.extend_from_slice(&v.to_le_bytes());
    }
    push_escher(&mut body, 0x0040, 0xF11E, &colors);
    let mut data = Vec::new();
    push_escher(&mut data, 0x000F, 0xF000, &body);
    push_rec_with_continue(out, 0x00EB, &data)
}

/// Writes a record that may be longer than one record can hold.
fn push_rec_with_continue(out: &mut Vec<u8>, id: u16, data: &[u8]) -> Result<(), GridError> {
    for (i, part) in data.chunks(MAX_BIFF8_PAYLOAD).enumerate() {
        push_rec(out, if i == 0 { id } else { 0x003C }, part)?;
    }
    Ok(())
}

/// The hidden yellow box of a note, without the text record that follows it.
fn note_shape(coord: CellCoord, shape_id: u32) -> Vec<u8> {
    let mut body = Vec::with_capacity(150);
    let mut fsp = shape_id.to_le_bytes().to_vec();
    fsp.extend_from_slice(&0x0A00u32.to_le_bytes()); // has an anchor and a shape type
    push_escher(&mut body, 0x0CA2, 0xF00A, &fsp); // text box
    let props = escher_props(&[
        (0x0080, shape_id << 8), // text id
        (0x008B, 2),
        (0x00BF, 0x0008_0008),
        (0x0158, 0),
        (0x0181, 0x0800_0050),
        (0x0183, 0x0800_0050),
        (0x0185, 0x1000_01F4),
        (0x01BF, 0x0010_0010),
        (0x01C0, 0x0800_0051),
        (0x01C3, 0x1000_01F4),
        (0x0201, 0x0800_0051),
        (0x0203, 0x1000_01F4),
        (0x023F, 0x0003_0003),
        (0x03BF, 0x0002_0002), // hidden until the mouse is over the cell
    ]);
    push_escher(&mut body, 0x00E3, 0xF00B, &props);
    let col = (coord.col + 1).min(BIFF8_MAX_COLS - 3);
    let row = (coord.row.saturating_sub(1)).min(BIFF8_MAX_ROWS - 5) as u16;
    let mut anchor = Vec::with_capacity(18);
    for v in [3, col, 240, row, 128, col + 2, 240, row + 4, 205] {
        anchor.extend_from_slice(&v.to_le_bytes());
    }
    push_escher(&mut body, 0x0000, 0xF010, &anchor);
    push_escher(&mut body, 0x0000, 0xF011, &[]);

    // The container also holds the 8 bytes of the text record, written after OBJ.
    let mut out = Vec::with_capacity(body.len() + 8);
    out.extend_from_slice(&0x000Fu16.to_le_bytes());
    out.extend_from_slice(&0xF004u16.to_le_bytes());
    out.extend_from_slice(&(body.len() as u32 + 8).to_le_bytes());
    out.extend_from_slice(&body);
    out
}

/// Start of the drawing of a sheet: headers and the invisible root shape.
fn note_drawing_head(drawing_id: u16, first_id: u32, shapes: &[Vec<u8>]) -> Vec<u8> {
    let mut root = Vec::with_capacity(40);
    push_escher(&mut root, 0x0001, 0xF009, &[0u8; 16]);
    let mut fsp = first_id.to_le_bytes().to_vec();
    fsp.extend_from_slice(&5u32.to_le_bytes());
    push_escher(&mut root, 0x0002, 0xF00A, &fsp);
    let mut group = Vec::with_capacity(48);
    push_escher(&mut group, 0x000F, 0xF004, &root);

    let shapes_len: usize = shapes.iter().map(|s| s.len() + 8).sum();
    let count = shapes.len() as u32 + 1;
    let mut dg = count.to_le_bytes().to_vec();
    dg.extend_from_slice(&(first_id + count - 1).to_le_bytes());

    let mut out = Vec::with_capacity(80);
    let group_len = (group.len() + shapes_len) as u32;
    out.extend_from_slice(&0x000Fu16.to_le_bytes());
    out.extend_from_slice(&0xF002u16.to_le_bytes());
    out.extend_from_slice(&(16 + 8 + group_len).to_le_bytes());
    push_escher(&mut out, drawing_id << 4, 0xF008, &dg);
    out.extend_from_slice(&0x000Fu16.to_le_bytes());
    out.extend_from_slice(&0xF003u16.to_le_bytes());
    out.extend_from_slice(&group_len.to_le_bytes());
    out.extend_from_slice(&group);
    out
}

fn push_biff8_comments(
    out: &mut Vec<u8>,
    ws: &Worksheet,
    drawing_id: u16,
    first_id: u32,
) -> Result<(), GridError> {
    let comments = biff8_comments(ws);
    let shapes: Vec<Vec<u8>> = comments
        .iter()
        .enumerate()
        .map(|(idx, (coord, _))| note_shape(*coord, first_id + idx as u32 + 1))
        .collect();
    let head = note_drawing_head(drawing_id, first_id, &shapes);

    for (idx, (_, cmt)) in comments.iter().enumerate() {
        let obj_id = (idx + 1) as u16;
        // MSODRAWING
        if idx == 0 {
            push_rec(
                out,
                0x00EC,
                &[head.as_slice(), shapes[0].as_slice()].concat(),
            )?;
        } else {
            push_rec(out, 0x00EC, &shapes[idx])?;
        }
        // OBJ (ftCmo: ot = 0x0019 Note)
        let mut obj = Vec::with_capacity(52);
        obj.extend_from_slice(&0x0015u16.to_le_bytes()); // ftCmo
        obj.extend_from_slice(&18u16.to_le_bytes());
        obj.extend_from_slice(&0x0019u16.to_le_bytes()); // ot Note
        obj.extend_from_slice(&obj_id.to_le_bytes());
        obj.extend_from_slice(&0x4011u16.to_le_bytes());
        obj.extend_from_slice(&[0u8; 12]);
        obj.extend_from_slice(&0x000Du16.to_le_bytes()); // ftNts
        obj.extend_from_slice(&22u16.to_le_bytes());
        obj.extend_from_slice(&(first_id + idx as u32 + 1).to_le_bytes()); // unique id
        obj.extend_from_slice(&[0u8; 18]);
        obj.extend_from_slice(&[0u8; 4]); // ftEnd
        push_rec(out, 0x005D, &obj)?;
        // MSODRAWING: the text of the shape follows
        push_rec(out, 0x00EC, &[0x00, 0x00, 0x0D, 0xF0, 0, 0, 0, 0])?;

        // TXO + CONTINUE(text) + CONTINUE(runs)
        let unicode = !cmt.text.is_ascii();
        let units: Vec<u16> = if unicode {
            cmt.text.encode_utf16().collect()
        } else {
            Vec::new()
        };
        let char_len = if unicode {
            units.len().min(u16::MAX as usize)
        } else {
            cmt.text.len().min(u16::MAX as usize)
        };
        let mut txo = [0u8; 18];
        txo[0..2].copy_from_slice(&0x0212u16.to_le_bytes());
        txo[10..12].copy_from_slice(&(char_len as u16).to_le_bytes());
        txo[12..14].copy_from_slice(&16u16.to_le_bytes()); // 2 runs * 8 bytes
        push_rec(out, 0x01B6, &txo)?;

        let step = if unicode { 2 } else { 1 };
        let mut written = 0usize;
        while written < char_len || written == 0 {
            let mut cont = Vec::with_capacity(256);
            cont.push(if unicode { 0x01 } else { 0x00 });
            let avail = MAX_BIFF8_PAYLOAD - 1;
            let take = (avail / step).min(char_len - written);
            if unicode {
                for &u in &units[written..written + take] {
                    cont.extend_from_slice(&u.to_le_bytes());
                }
            } else {
                cont.extend_from_slice(&cmt.text.as_bytes()[written..written + take]);
            }
            push_rec(out, 0x003C, &cont)?;
            written += take;
            if written >= char_len {
                break;
            }
        }
        let mut runs = [0u8; 16];
        runs[8..10].copy_from_slice(&(char_len as u16).to_le_bytes());
        push_rec(out, 0x003C, &runs)?;
    }

    // NOTE (0x001C), all of them after the shapes
    for (idx, (coord, cmt)) in comments.iter().enumerate() {
        let mut note = Vec::with_capacity(32);
        note.extend_from_slice(&(coord.row as u16).to_le_bytes());
        note.extend_from_slice(&coord.col.to_le_bytes());
        note.extend_from_slice(&0u16.to_le_bytes()); // grbit
        note.extend_from_slice(&((idx + 1) as u16).to_le_bytes());
        let author = cmt.author.as_deref().unwrap_or("HMS-ECELL");
        push_xl_unicode_str(&mut note, author);
        note.push(0); // padding byte required by MS-XLS Note
        push_rec(out, 0x001C, &note)?;
    }
    Ok(())
}

/// Full path of a link to a file on this computer, given as a path or as `file:///`.
fn local_link_path(target: &str) -> Option<String> {
    let path = target
        .get(..8)
        .filter(|p| p.eq_ignore_ascii_case("file:///"))
        .map_or(target, |_| &target[8..]);
    let b = path.as_bytes();
    let has_drive =
        b.len() > 2 && b[0].is_ascii_alphabetic() && b[1] == b':' && matches!(b[2], b'\\' | b'/');
    has_drive.then(|| path.replace('/', "\\"))
}

fn push_file_moniker(data: &mut Vec<u8>, path: &str) {
    // FileMoniker CLSID {00000303-0000-0000-C000-000000000046}
    data.extend_from_slice(&[0x03, 0x03, 0, 0, 0, 0, 0, 0, 0xC0, 0, 0, 0, 0, 0, 0, 0x46]);
    data.extend_from_slice(&0u16.to_le_bytes()); // levels up
    let ansi: Vec<u8> = path
        .chars()
        .map(|c| if c.is_ascii() { c as u8 } else { b'_' })
        .chain([0])
        .collect();
    data.extend_from_slice(&(ansi.len() as u32).to_le_bytes());
    data.extend_from_slice(&ansi);
    data.extend_from_slice(&[0xFF, 0xFF, 0xAD, 0xDE]);
    data.extend_from_slice(&[0u8; 20]);
    if path.is_ascii() {
        data.extend_from_slice(&0u32.to_le_bytes());
    } else {
        let wide: Vec<u8> = path.encode_utf16().flat_map(u16::to_le_bytes).collect();
        data.extend_from_slice(&(wide.len() as u32 + 6).to_le_bytes());
        data.extend_from_slice(&(wide.len() as u32).to_le_bytes());
        data.extend_from_slice(&3u16.to_le_bytes());
        data.extend_from_slice(&wide);
    }
}

fn push_biff8_hyperlink(
    out: &mut Vec<u8>,
    coord: CellCoord,
    link: &CellHyperlink,
) -> Result<(), GridError> {
    if coord.row >= BIFF8_MAX_ROWS || coord.col >= BIFF8_MAX_COLS {
        return Ok(());
    }
    let has_target = !link.target.is_empty();
    let has_display = link.display.as_deref().is_some_and(|s| !s.is_empty());
    let has_loc = link.location.as_deref().is_some_and(|s| !s.is_empty());
    if !has_target && !has_loc {
        return Ok(());
    }

    // Excel keeps \\server paths as plain text, local paths as a file moniker, the rest as a URL.
    let is_unc = link.target.starts_with("\\\\");
    let local = local_link_path(&link.target);
    let is_absolute = is_unc || link.target.contains(':');
    let mut flags: u32 = 0;
    if has_target {
        flags |= 0x01; // hasMoniker
        if is_absolute {
            flags |= 0x02;
        }
        if is_unc {
            flags |= 0x100; // moniker saved as a string
        }
    }
    if has_loc {
        flags |= 0x08;
    }
    if has_display {
        flags |= 0x04 | 0x10;
    }

    let push_u32_utf16z = |buf: &mut Vec<u8>, s: &str| {
        let mut units: Vec<u16> = s.encode_utf16().collect();
        units.push(0);
        buf.extend_from_slice(&(units.len() as u32).to_le_bytes());
        for u in units {
            buf.extend_from_slice(&u.to_le_bytes());
        }
    };

    let mut data = Vec::with_capacity(128);
    data.extend_from_slice(&(coord.row as u16).to_le_bytes());
    data.extend_from_slice(&(coord.row as u16).to_le_bytes());
    data.extend_from_slice(&coord.col.to_le_bytes());
    data.extend_from_slice(&coord.col.to_le_bytes());
    // StdLink CLSID {79EAC9D0-BAF9-11CE-8C82-00AA004BA90B}
    data.extend_from_slice(&[
        0xD0, 0xC9, 0xEA, 0x79, 0xF9, 0xBA, 0xCE, 0x11, 0x8C, 0x82, 0x00, 0xAA, 0x00, 0x4B, 0xA9,
        0x0B,
    ]);
    data.extend_from_slice(&2u32.to_le_bytes()); // streamVersion
    data.extend_from_slice(&flags.to_le_bytes());
    if let Some(disp) = link.display.as_deref().filter(|s| !s.is_empty()) {
        push_u32_utf16z(&mut data, disp);
    }
    if has_target && is_unc {
        push_u32_utf16z(&mut data, &link.target);
    } else if let Some(path) = &local {
        push_file_moniker(&mut data, path);
    } else if has_target {
        // URL Moniker CLSID {79EAC9E0-BAF9-11CE-8C82-00AA004BA90B}
        data.extend_from_slice(&[
            0xE0, 0xC9, 0xEA, 0x79, 0xF9, 0xBA, 0xCE, 0x11, 0x8C, 0x82, 0x00, 0xAA, 0x00, 0x4B,
            0xA9, 0x0B,
        ]);
        let mut units: Vec<u16> = link.target.encode_utf16().collect();
        units.push(0);
        let cb = (units.len() * 2) as u32;
        data.extend_from_slice(&cb.to_le_bytes());
        for u in units {
            data.extend_from_slice(&u.to_le_bytes());
        }
    }
    if let Some(loc) = link.location.as_deref().filter(|s| !s.is_empty()) {
        push_u32_utf16z(&mut data, loc);
    }
    push_rec(out, 0x01B8, &data)?;

    if let Some(tip) = link.tooltip.as_deref().filter(|s| !s.is_empty()) {
        let mut qt = Vec::with_capacity(32);
        qt.extend_from_slice(&0x0800u16.to_le_bytes());
        qt.extend_from_slice(&(coord.row as u16).to_le_bytes());
        qt.extend_from_slice(&(coord.row as u16).to_le_bytes());
        qt.extend_from_slice(&coord.col.to_le_bytes());
        qt.extend_from_slice(&coord.col.to_le_bytes());
        for u in tip.encode_utf16() {
            qt.extend_from_slice(&u.to_le_bytes());
        }
        qt.extend_from_slice(&0u16.to_le_bytes());
        push_rec(out, 0x0800, &qt)?;
    }
    Ok(())
}

fn encrypt_biff8_standard_rc4_stream(stream: &mut [u8], h0: &[u8; 5]) {
    let key_for_block = |blk: u32| -> Zeroizing<Vec<u8>> {
        let mut input = Zeroizing::new(Vec::with_capacity(9));
        input.extend_from_slice(h0);
        input.extend_from_slice(&blk.to_le_bytes());
        Zeroizing::new(md5_digest(&input).to_vec())
    };
    let mut cur_block = 0u32;
    let mut rc4 = Rc4::new(&key_for_block(0));
    let mut stream_off = 0usize;
    let mut pos = 0usize;

    while pos + 4 <= stream.len() {
        let id = u16::from_le_bytes([stream[pos], stream[pos + 1]]);
        let len = u16::from_le_bytes([stream[pos + 2], stream[pos + 3]]) as usize;
        let data_start = pos + 4;
        let Some(rec_end) = data_start.checked_add(len).filter(|&e| e <= stream.len()) else {
            break;
        };
        for _ in 0..4 {
            let blk = (stream_off / 1024) as u32;
            if blk != cur_block {
                cur_block = blk;
                rc4 = Rc4::new(&key_for_block(blk));
            }
            let _ = rc4.next_byte();
            stream_off += 1;
        }
        let skip_all = is_unencrypted_biff8_record(id);
        for i in 0..len {
            let blk = (stream_off / 1024) as u32;
            if blk != cur_block {
                cur_block = blk;
                rc4 = Rc4::new(&key_for_block(blk));
            }
            let k = rc4.next_byte();
            if !skip_all && !(id == 0x0085 && i < 4) {
                stream[data_start + i] ^= k;
            }
            stream_off += 1;
        }
        pos = rec_end;
    }
}

fn build_filepass_rc4_record(password: &str) -> Result<(Vec<u8>, Zeroizing<[u8; 5]>), GridError> {
    let pw_u16 = Zeroizing::new(
        password
            .encode_utf16()
            .flat_map(|u| u.to_le_bytes())
            .collect::<Vec<u8>>(),
    );
    let mut salt = Zeroizing::new([0u8; 16]);
    getrandom::getrandom(&mut *salt)
        .map_err(|e| GridError::UnsupportedCrypto(format!("RNG failure: {e}")))?;

    let pw_md5 = Zeroizing::new(md5_digest(&pw_u16));
    let mut inter = Zeroizing::new(Vec::with_capacity((5 + 16) * 16));
    for _ in 0..16 {
        inter.extend_from_slice(&pw_md5[..5]);
        inter.extend_from_slice(&*salt);
    }
    let inter_hash = Zeroizing::new(md5_digest(&inter));
    let mut h0 = Zeroizing::new([0u8; 5]);
    h0.copy_from_slice(&inter_hash[..5]);

    let mut verifier = Zeroizing::new([0u8; 16]);
    getrandom::getrandom(&mut *verifier)
        .map_err(|e| GridError::UnsupportedCrypto(format!("RNG failure: {e}")))?;
    let ver_hash = Zeroizing::new(md5_digest(&*verifier));
    let mut enc_ver_buf = Zeroizing::new(Vec::with_capacity(32));
    enc_ver_buf.extend_from_slice(&*verifier);
    enc_ver_buf.extend_from_slice(&*ver_hash);

    let mut b0_input = Zeroizing::new(Vec::with_capacity(9));
    b0_input.extend_from_slice(&*h0);
    b0_input.extend_from_slice(&0u32.to_le_bytes());
    let b0_key = Zeroizing::new(md5_digest(&b0_input));
    let mut rc4 = Rc4::new(&*b0_key);
    rc4.apply(&mut enc_ver_buf);

    let mut payload = Vec::with_capacity(54);
    payload.extend_from_slice(&0x0001u16.to_le_bytes()); // RC4
    payload.extend_from_slice(&0x0001u16.to_le_bytes()); // vMajor
    payload.extend_from_slice(&0x0001u16.to_le_bytes()); // vMinor
    payload.extend_from_slice(&*salt);
    payload.extend_from_slice(&enc_ver_buf);
    Ok((payload, h0))
}

/// Serializes a [`Workbook`] into an OLE2 Compound File Binary (`.xls`, BIFF8) byte vector.
pub fn write_xls_bytes(wb: &Workbook, password: Option<&str>) -> Result<Vec<u8>, GridError> {
    let sheet_names: Vec<String> = wb.sheet_names().into_iter().map(str::to_string).collect();
    if sheet_names.is_empty() {
        return Err(GridError::Ooxml(
            "cannot write .xls with zero worksheets".into(),
        ));
    }

    // 1. Build palette & deduplicated style components (fonts, formats, cell XFs)
    let (palette, color_map) = build_palette_and_resolver(wb);

    let mut fmt_ids: Vec<u16> = Vec::with_capacity(wb.styles().len());
    let mut custom_fmts: Vec<(u16, String)> = Vec::new();
    let mut custom_fmt_map: HashMap<String, u16> = HashMap::new();
    let mut next_fmt_id: u16 = 164;

    let mut font_map: HashMap<(crate::grid::FontStyle, u16), u16> = HashMap::new();
    let mut fonts: Vec<(crate::grid::FontStyle, u16)> = Vec::new();
    let default_font = wb.styles().get(0).font.clone();
    let default_font_icv = resolve_color_icv(default_font.color_rgb, 0x7FFF, &palette, &color_map);
    // Reserve BIFF8 slots 0..=3 (slot 4 is skipped by BIFF8 spec; custom fonts begin at index 5).
    for _ in 0..4 {
        fonts.push((default_font.clone(), default_font_icv));
    }
    font_map.insert((default_font, default_font_icv), 0);

    let mut style_ifnt: Vec<u16> = Vec::with_capacity(wb.styles().len());
    for sid in 0..wb.styles().len() {
        let st = wb.styles().get(sid as u32);
        let fmt_id = if let Some(bi) = reverse_builtin_num_fmt(&st.num_format) {
            bi as u16
        } else if let Some(&existing) = custom_fmt_map.get(&st.num_format) {
            existing
        } else {
            let assigned = next_fmt_id;
            next_fmt_id = next_fmt_id.saturating_add(1);
            custom_fmt_map.insert(st.num_format.clone(), assigned);
            custom_fmts.push((assigned, st.num_format.clone()));
            assigned
        };
        fmt_ids.push(fmt_id);

        let ficv = resolve_color_icv(st.font.color_rgb, 0x7FFF, &palette, &color_map);
        let fkey = (st.font.clone(), ficv);
        let f_idx = if let Some(&existing) = font_map.get(&fkey) {
            existing
        } else {
            let raw_idx = fonts.len();
            // BIFF8 font index 4 does not exist: slot index maps +1 when raw_idx >= 4.
            let biff_idx = if raw_idx >= 4 { raw_idx + 1 } else { raw_idx } as u16;
            fonts.push(fkey.clone());
            font_map.insert(fkey, biff_idx);
            biff_idx
        };
        style_ifnt.push(f_idx);
    }

    // 2. Encode formulas & defined names + intern SST strings
    let filtered_names: Vec<&DefinedName> = wb
        .defined_names()
        .iter()
        .filter(|dn| !dn.name.starts_with("_xlfn."))
        .collect();
    let rpn_names: Vec<RpnNameEntry> = filtered_names
        .iter()
        .map(|dn| RpnNameEntry {
            name: dn.name.clone(),
            scope_sheet: dn.scope.as_deref().and_then(|s| wb.sheet_index(s)),
        })
        .collect();

    let mut enc_ctx = EncodeRpnContext::new(BiffVariant::Biff8, &sheet_names, &rpn_names);
    enc_ctx.intern_self_sheet(0); // ensure ixti 0 always exists

    let mut encoded_names: Vec<(&DefinedName, EncodedRpn)> =
        Vec::with_capacity(filtered_names.len());
    for (idx, dn) in filtered_names.iter().enumerate() {
        enc_ctx.default_sheet = rpn_names[idx].scope_sheet;
        let fmla = encode_formula_rpn(&dn.formula_or_ref, &mut enc_ctx).unwrap_or(EncodedRpn {
            rgce: vec![0x1C, 0x17],
            extra: Vec::new(),
        });
        encoded_names.push((*dn, fmla));
    }

    let mut sst_strings: Vec<String> = Vec::new();
    let mut sst_index: HashMap<String, u32> = HashMap::new();
    let mut total_sst_refs: u32 = 0;
    let mut intern_sst = |s: &str| -> u32 {
        total_sst_refs = total_sst_refs.saturating_add(1);
        if let Some(&id) = sst_index.get(s) {
            return id;
        }
        let id = sst_strings.len() as u32;
        sst_strings.push(s.to_owned());
        sst_index.insert(s.to_owned(), id);
        id
    };

    type SheetCellVec = Vec<(CellCoord, u16, CellValue, Option<String>, Option<CellRpn>)>;
    let mut per_sheet_cells: Vec<SheetCellVec> = Vec::with_capacity(wb.sheet_count());

    let range_names = range_names(wb);
    for s_idx in 0..wb.sheet_count() {
        let ws = wb.sheet_by_index(s_idx);
        enc_ctx.default_sheet = Some(s_idx);
        let mut cells: SheetCellVec = Vec::new();
        for (coord, rec) in ws.iter_records() {
            if coord.row >= BIFF8_MAX_ROWS || coord.col >= BIFF8_MAX_COLS {
                continue;
            }
            let xf_idx = (15 + rec.style_id as usize).min(u16::MAX as usize) as u16;
            let resolved = wb.resolve_value(&rec.value);
            let encoded_fmla = encode_cell(
                wb,
                s_idx,
                coord,
                rec.formula.as_deref(),
                &range_names,
                &mut enc_ctx,
            );
            if encoded_fmla.is_none() {
                if let CellValue::Text(ref txt) = resolved {
                    let _ = intern_sst(txt);
                }
            }
            cells.push((coord, xf_idx, resolved, rec.formula.clone(), encoded_fmla));
        }
        cells.sort_by_key(|(c, _, _, _, _)| (c.row, c.col));
        per_sheet_cells.push(cells);
    }

    // 3. Emit Workbook Globals substream
    let mut stream = Vec::with_capacity(8192);
    push_bof(&mut stream, 0x0005);

    let rc4_cipher: Option<Zeroizing<[u8; 5]>> = match password.filter(|p| !p.is_empty()) {
        Some(pw) => {
            let (fp_payload, h0) = build_filepass_rc4_record(pw)?;
            push_rec(&mut stream, 0x002F, &fp_payload)?;
            Some(h0)
        }
        None => None,
    };

    push_rec(&mut stream, 0x00E1, &0x04B0u16.to_le_bytes())?; // INTERFACEHDR
    push_rec(&mut stream, 0x00C1, &[0u8; 2])?; // MMS
    push_rec(&mut stream, 0x00E2, &[])?; // INTERFACEEND
    push_rec(&mut stream, 0x0042, &0x04B0u16.to_le_bytes())?; // CODEPAGE UTF-16

    if let Some(fs) = wb.file_sharing() {
        let mut fsh = Vec::with_capacity(8);
        let flags: u16 = if fs.read_only_recommended { 1 } else { 0 };
        fsh.extend_from_slice(&flags.to_le_bytes());
        let hash = match fs.password_verifier {
            Some(crate::grid::PasswordVerifier::LegacyXor { hash }) => hash,
            _ => 0,
        };
        fsh.extend_from_slice(&hash.to_le_bytes());
        if let Some(ref u) = fs.user_name {
            push_xl_unicode_str(&mut fsh, u);
        } else {
            fsh.extend_from_slice(&[0, 0, 0]);
        }
        push_rec(&mut stream, 0x005B, &fsh)?;
        if let Some(ref u) = fs.user_name {
            let mut wa = Vec::new();
            push_xl_unicode_str(&mut wa, u);
            push_rec(&mut stream, 0x005C, &wa)?;
        }
    }

    let mut win1 = [0u8; 18];
    win1[4..6].copy_from_slice(&0x3800u16.to_le_bytes());
    win1[6..8].copy_from_slice(&0x2000u16.to_le_bytes());
    win1[8..10].copy_from_slice(&0x0038u16.to_le_bytes());
    win1[14..16].copy_from_slice(&1u16.to_le_bytes());
    win1[16..18].copy_from_slice(&0x0258u16.to_le_bytes());
    push_rec(&mut stream, 0x003D, &win1)?; // WINDOW1

    push_rec(
        &mut stream,
        0x0022,
        &(if wb.options().date_1904 { 1u16 } else { 0u16 }).to_le_bytes(),
    )?; // DATEMODE
    push_rec(
        &mut stream,
        0x000D,
        &(if wb.options().calc_mode == CalcMode::Manual {
            0u16
        } else {
            1u16
        })
        .to_le_bytes(),
    )?; // CALCMODE
    push_rec(&mut stream, 0x000E, &1u16.to_le_bytes())?; // PRECISION

    if let Some(wp) = wb.workbook_protection() {
        push_rec(
            &mut stream,
            0x0012,
            &(if wp.lock_structure { 1u16 } else { 0u16 }).to_le_bytes(),
        )?;
        push_rec(
            &mut stream,
            0x0019,
            &(if wp.lock_windows { 1u16 } else { 0u16 }).to_le_bytes(),
        )?;
        if let Some(crate::grid::PasswordVerifier::LegacyXor { hash }) = wp.password_verifier {
            push_rec(&mut stream, 0x0013, &hash.to_le_bytes())?;
        }
    }

    // PALETTE (56 RGB entries 8..63)
    {
        let mut pal_buf = Vec::with_capacity(2 + 56 * 4);
        pal_buf.extend_from_slice(&56u16.to_le_bytes());
        for &rgb in &palette[8..64] {
            pal_buf.push(((rgb >> 16) & 0xFF) as u8);
            pal_buf.push(((rgb >> 8) & 0xFF) as u8);
            pal_buf.push((rgb & 0xFF) as u8);
            pal_buf.push(0);
        }
        push_rec(&mut stream, 0x0092, &pal_buf)?;
    }

    for (f, icv) in &fonts {
        push_font_record(&mut stream, f, *icv)?;
    }

    for (id, code) in &custom_fmts {
        let mut fbuf = Vec::with_capacity(8 + code.len() * 2);
        fbuf.extend_from_slice(&id.to_le_bytes());
        push_xl_unicode_str(&mut fbuf, code);
        push_rec(&mut stream, 0x041E, &fbuf)?;
    }

    let default_style = wb.styles().get(0);
    // Emit 15 style XFs (indices 0..=14) so cell XF indices begin cleanly at 15.
    for _ in 0..15 {
        push_xf_record(&mut stream, default_style, 0, 0, true, &palette, &color_map)?;
    }
    for sid in 0..wb.styles().len() {
        let st = wb.styles().get(sid as u32);
        push_xf_record(
            &mut stream,
            st,
            style_ifnt[sid],
            fmt_ids[sid],
            false,
            &palette,
            &color_map,
        )?;
    }
    // Emit XFEXT when workbook needed >56 custom colors beyond palette
    for sid in 0..wb.styles().len() {
        let st = wb.styles().get(sid as u32);
        push_xfext_if_overflow(&mut stream, (15 + sid) as u16, st, &palette)?;
    }
    push_rec(&mut stream, 0x0293, &[0x00, 0x80, 0x00, 0xFF])?; // STYLE: Built-in Normal

    // BOUNDSHEET placeholders (remember data start offset of each record to patch lbPlyPos!)
    let mut boundsheet_pos_offsets: Vec<usize> = Vec::with_capacity(wb.sheet_count());
    for s_idx in 0..wb.sheet_count() {
        let ws = wb.sheet_by_index(s_idx);
        let mut bs = Vec::with_capacity(32);
        bs.extend_from_slice(&0u32.to_le_bytes()); // patched later
        let vis = match ws.visibility() {
            SheetVisibility::Visible => 0u8,
            SheetVisibility::Hidden => 1u8,
            SheetVisibility::VeryHidden => 2u8,
        };
        bs.push(vis);
        bs.push(0x00); // worksheet
        push_short_unicode_str(&mut bs, ws.name());
        let rec_off = push_rec(&mut stream, 0x0085, &bs)?;
        boundsheet_pos_offsets.push(rec_off + 4);
    }

    // SUPBOOK[0] = SelfDoc, optional SUPBOOK[1] = AddIn + EXTERNNAME, then EXTERNSHEET
    let ctab = wb.sheet_count() as u16;
    {
        let mut sb = [0u8; 4];
        sb[0..2].copy_from_slice(&ctab.to_le_bytes());
        sb[2..4].copy_from_slice(&0x0401u16.to_le_bytes());
        push_rec(&mut stream, 0x01AE, &sb)?;
    }
    if enc_ctx.addin_ixti.is_some() {
        push_rec(&mut stream, 0x01AE, &[0x01, 0x00, 0x01, 0x3A])?; // AddIn SUPBOOK
        for addin_nm in &enc_ctx.addin_names {
            let mut en = Vec::with_capacity(16 + addin_nm.len() * 2);
            en.extend_from_slice(&0u16.to_le_bytes());
            en.extend_from_slice(&0u32.to_le_bytes());
            push_short_unicode_str(&mut en, addin_nm);
            en.extend_from_slice(&2u16.to_le_bytes()); // cce=2
            en.extend_from_slice(&[0x1C, 0x17]); // PtgErr #REF!, as Excel does
            push_rec(&mut stream, 0x0023, &en)?;
        }
    }
    {
        let mut es = Vec::with_capacity(2 + enc_ctx.extern_sheets.len() * 6);
        es.extend_from_slice(&(enc_ctx.extern_sheets.len() as u16).to_le_bytes());
        for ref_item in &enc_ctx.extern_sheets {
            match *ref_item {
                ExternSheetRef::SelfSheet(s) => {
                    es.extend_from_slice(&0u16.to_le_bytes());
                    es.extend_from_slice(&(s as u16).to_le_bytes());
                    es.extend_from_slice(&(s as u16).to_le_bytes());
                }
                ExternSheetRef::SelfSheetRange(s0, s1) => {
                    es.extend_from_slice(&0u16.to_le_bytes());
                    es.extend_from_slice(&(s0 as u16).to_le_bytes());
                    es.extend_from_slice(&(s1 as u16).to_le_bytes());
                }
                ExternSheetRef::ExternalSheet { .. } => {
                    es.extend_from_slice(&1u16.to_le_bytes());
                    es.extend_from_slice(&0xFFFEu16.to_le_bytes());
                    es.extend_from_slice(&0xFFFEu16.to_le_bytes());
                }
                ExternSheetRef::Invalid => {
                    es.extend_from_slice(&0u16.to_le_bytes());
                    es.extend_from_slice(&0xFFFFu16.to_le_bytes());
                    es.extend_from_slice(&0xFFFFu16.to_le_bytes());
                }
            }
        }
        push_rec(&mut stream, 0x0017, &es)?;
    }

    // NAME (0x0018) records
    for (dn, fmla) in &encoded_names {
        let rgce = &fmla.rgce;
        let extra = &fmla.extra;
        let mut grbit = 0u16;
        if dn.hidden {
            grbit |= 0x0001;
        }
        let itab: u16 = dn
            .scope
            .as_deref()
            .and_then(|s| wb.sheet_index(s))
            .map(|i| (i + 1) as u16)
            .unwrap_or(0);

        let builtin_code = biff8_builtin_code(&dn.name);
        if builtin_code.is_some() {
            grbit |= 0x0020;
        }
        let mut nm_data = Vec::with_capacity(24 + dn.name.len() * 2 + rgce.len() + extra.len());
        let cch: u8 = if builtin_code.is_some() {
            1
        } else {
            let cnt = if dn.name.is_ascii() {
                dn.name.len()
            } else {
                dn.name.encode_utf16().count()
            };
            cnt.min(255) as u8
        };
        nm_data.extend_from_slice(&grbit.to_le_bytes());
        nm_data.push(0); // chKey
        nm_data.push(cch);
        nm_data.extend_from_slice(&(rgce.len() as u16).to_le_bytes());
        nm_data.extend_from_slice(&0u16.to_le_bytes()); // ixals
        nm_data.extend_from_slice(&itab.to_le_bytes());
        nm_data.extend_from_slice(&[0u8; 4]); // menu/desc/help/status lengths
        if let Some(code) = builtin_code {
            nm_data.push(0x00); // compressed 1 byte
            nm_data.push(code);
        } else if dn.name.is_ascii() {
            nm_data.push(0x00);
            nm_data.extend_from_slice(&dn.name.as_bytes()[..cch as usize]);
        } else {
            nm_data.push(0x01);
            for u in dn.name.encode_utf16().take(cch as usize) {
                nm_data.extend_from_slice(&u.to_le_bytes());
            }
        }
        nm_data.extend_from_slice(rgce);
        nm_data.extend_from_slice(extra);
        push_rec(&mut stream, 0x0018, &nm_data)?;
    }

    // BIFF8 Excel 2007+ compatibility hidden function NAME records (_xlfn.*)
    for compat_nm in &enc_ctx.compat_names {
        let unknown = EncodeRpnContext::is_unknown_name(compat_nm);
        // hidden + func + func command, unless Excel is to look for the name itself
        let grbit: u16 = if unknown { 0 } else { 0x000B };
        let cch = compat_nm.encode_utf16().count().min(255) as u8;
        let rgce: &[u8] = if unknown { &[] } else { &[0x1C, 0x1D] }; // #NAME?
        let mut nm_data = Vec::with_capacity(24 + compat_nm.len() * 2);
        nm_data.extend_from_slice(&grbit.to_le_bytes());
        nm_data.push(0); // chKey
        nm_data.push(if compat_nm.is_ascii() {
            compat_nm.len().min(255) as u8
        } else {
            cch
        });
        nm_data.extend_from_slice(&(rgce.len() as u16).to_le_bytes());
        nm_data.extend_from_slice(&0u16.to_le_bytes()); // ixals
        nm_data.extend_from_slice(&0u16.to_le_bytes()); // itab (workbook)
        nm_data.extend_from_slice(&[0u8; 4]); // menu/desc/help/status lengths
        if compat_nm.is_ascii() {
            let take_n = compat_nm.len().min(255);
            nm_data.push(0x00);
            nm_data.extend_from_slice(&compat_nm.as_bytes()[..take_n]);
        } else {
            nm_data.push(0x01);
            for u in compat_nm.encode_utf16().take(255) {
                nm_data.extend_from_slice(&u.to_le_bytes());
            }
        }
        nm_data.extend_from_slice(rgce);
        push_rec(&mut stream, 0x0018, &nm_data)?;
    }

    let note_drawings = plan_note_drawings(wb);
    push_note_drawing_group(&mut stream, &note_drawings)?;

    // SST + CONTINUE + EXTSST
    let (sst_buckets, ds_st) = push_sst_with_continue(&mut stream, &sst_strings, total_sst_refs)?;
    {
        let mut extsst = Vec::with_capacity(2 + sst_buckets.len() * 8);
        extsst.extend_from_slice(&ds_st.to_le_bytes());
        for (ib, cb) in sst_buckets {
            extsst.extend_from_slice(&ib.to_le_bytes());
            extsst.extend_from_slice(&cb.to_le_bytes());
            extsst.extend_from_slice(&0u16.to_le_bytes());
        }
        push_rec(&mut stream, 0x00FF, &extsst)?;
    }

    push_rec(&mut stream, 0x000A, &[])?; // EOF Workbook Globals

    // 4. Emit Worksheet Substreams & patch BOUNDSHEET offsets
    for s_idx in 0..wb.sheet_count() {
        let ws = wb.sheet_by_index(s_idx);
        let bof_off = push_bof(&mut stream, 0x0010);
        let patch_at = boundsheet_pos_offsets[s_idx];
        stream[patch_at..patch_at + 4].copy_from_slice(&(bof_off as u32).to_le_bytes());

        let ps = ws.page_setup();
        let def_row_twips = (row_height_px_to_pt(ws.default_row_px()) * 20.0).round() as u16;
        push_rec(
            &mut stream,
            0x0225,
            &[
                0x00,
                0x00,
                (def_row_twips & 0xFF) as u8,
                (def_row_twips >> 8) as u8,
            ],
        )?; // DEFAULTROWHEIGHT

        let mut wsbool: u16 = 0x0401;
        if ws.outline_summary_below() {
            wsbool |= 0x0040;
        }
        if ws.outline_summary_right() {
            wsbool |= 0x0080;
        }
        if ps.fit_to_page {
            wsbool |= 0x0100;
        }
        push_rec(&mut stream, 0x0081, &wsbool.to_le_bytes())?; // WSBOOL

        // Page breaks & print setup
        if !ws.manual_row_breaks().is_empty() {
            let mut brks: Vec<u16> = ws
                .manual_row_breaks()
                .iter()
                .copied()
                .filter(|&r| r > 0 && r < BIFF8_MAX_ROWS)
                .map(|r| r as u16)
                .collect();
            brks.truncate(1026);
            let mut pb = Vec::with_capacity(2 + brks.len() * 6);
            pb.extend_from_slice(&(brks.len() as u16).to_le_bytes());
            for r in brks {
                pb.extend_from_slice(&r.to_le_bytes());
                pb.extend_from_slice(&0u16.to_le_bytes());
                pb.extend_from_slice(&255u16.to_le_bytes());
            }
            push_rec(&mut stream, 0x001B, &pb)?;
        }
        if !ws.manual_col_breaks().is_empty() {
            let mut brks: Vec<u16> = ws
                .manual_col_breaks()
                .iter()
                .copied()
                .filter(|&c| c > 0 && c < BIFF8_MAX_COLS)
                .collect();
            brks.truncate(1026);
            let mut pb = Vec::with_capacity(2 + brks.len() * 6);
            pb.extend_from_slice(&(brks.len() as u16).to_le_bytes());
            for c in brks {
                pb.extend_from_slice(&c.to_le_bytes());
                pb.extend_from_slice(&0u16.to_le_bytes());
                pb.extend_from_slice(&65535u16.to_le_bytes());
            }
            push_rec(&mut stream, 0x001A, &pb)?;
        }

        if !ps.header_footer.odd_header.is_empty() {
            let mut hb = Vec::new();
            push_xl_unicode_str(&mut hb, &ps.header_footer.odd_header);
            push_rec(&mut stream, 0x0014, &hb)?;
        }
        if !ps.header_footer.odd_footer.is_empty() {
            let mut fb = Vec::new();
            push_xl_unicode_str(&mut fb, &ps.header_footer.odd_footer);
            push_rec(&mut stream, 0x0015, &fb)?;
        }
        push_rec(
            &mut stream,
            0x0083,
            &(if ps.options.horizontal_centered {
                1u16
            } else {
                0u16
            })
            .to_le_bytes(),
        )?;
        push_rec(
            &mut stream,
            0x0084,
            &(if ps.options.vertical_centered {
                1u16
            } else {
                0u16
            })
            .to_le_bytes(),
        )?;
        push_rec(&mut stream, 0x0026, &ps.margins.left.to_le_bytes())?;
        push_rec(&mut stream, 0x0027, &ps.margins.right.to_le_bytes())?;
        push_rec(&mut stream, 0x0028, &ps.margins.top.to_le_bytes())?;
        push_rec(&mut stream, 0x0029, &ps.margins.bottom.to_le_bytes())?;
        push_rec(
            &mut stream,
            0x002B,
            &(if ps.options.gridlines { 1u16 } else { 0u16 }).to_le_bytes(),
        )?;
        push_rec(
            &mut stream,
            0x002A,
            &(if ps.options.headings { 1u16 } else { 0u16 }).to_le_bytes(),
        )?;

        {
            let mut setup = [0u8; 34];
            let paper = (ps.paper_size.to_typelib_i32().max(1)) as u16;
            setup[0..2].copy_from_slice(&paper.to_le_bytes());
            setup[2..4].copy_from_slice(&ps.scale.to_le_bytes());
            let page_start = ps.first_page_number.unwrap_or(1) as u16;
            setup[4..6].copy_from_slice(&page_start.to_le_bytes());
            setup[6..8].copy_from_slice(&ps.fit_to_width.to_le_bytes());
            setup[8..10].copy_from_slice(&ps.fit_to_height.to_le_bytes());
            let mut sgrbit: u16 = 0;
            if ps.page_order == PrintOrder::OverThenDown {
                sgrbit |= 0x0001;
            }
            if ps.orientation == PageOrientation::Portrait {
                sgrbit |= 0x0002;
            }
            if ps.black_and_white {
                sgrbit |= 0x0008;
            }
            if ps.draft {
                sgrbit |= 0x0010;
            }
            match ps.print_comments {
                PrintCommentsMode::None => {}
                PrintCommentsMode::InPlace => sgrbit |= 0x0020,
                PrintCommentsMode::End => sgrbit |= 0x0020 | 0x0200,
            }
            if ps.first_page_number.is_some() {
                sgrbit |= 0x0080;
            }
            let err_bits: u16 = match ps.print_errors {
                PrintErrorsMode::Displayed => 0,
                PrintErrorsMode::Blank => 1,
                PrintErrorsMode::Dash => 2,
                PrintErrorsMode::Na => 3,
            };
            sgrbit |= err_bits << 10;
            setup[10..12].copy_from_slice(&sgrbit.to_le_bytes());
            setup[12..14].copy_from_slice(&(ps.horizontal_dpi.unwrap_or(600) as u16).to_le_bytes());
            setup[14..16].copy_from_slice(&(ps.vertical_dpi.unwrap_or(600) as u16).to_le_bytes());
            setup[16..24].copy_from_slice(&ps.margins.header.to_le_bytes());
            setup[24..32].copy_from_slice(&ps.margins.footer.to_le_bytes());
            setup[32..34].copy_from_slice(&1u16.to_le_bytes());
            push_rec(&mut stream, 0x00A1, &setup)?;
        }

        if !ps.header_footer.is_default() {
            let hf = &ps.header_footer;
            let mut hfe = Vec::with_capacity(64);
            hfe.extend_from_slice(&0x089Cu16.to_le_bytes());
            hfe.extend_from_slice(&[0u8; 26]); // frt + guid
            let mut hgrbit = 0u16;
            if hf.different_odd_even {
                hgrbit |= 0x0001;
            }
            if hf.different_first {
                hgrbit |= 0x0002;
            }
            if hf.scale_with_doc {
                hgrbit |= 0x0004;
            }
            if hf.align_with_margins {
                hgrbit |= 0x0008;
            }
            hfe.extend_from_slice(&hgrbit.to_le_bytes());
            let parts = [
                &hf.odd_header,
                &hf.odd_footer,
                &hf.even_header,
                &hf.even_footer,
                &hf.first_header,
                &hf.first_footer,
            ];
            for p in &parts {
                let cnt = if p.is_ascii() {
                    p.len()
                } else {
                    p.encode_utf16().count()
                }
                .min(255);
                hfe.extend_from_slice(&(cnt as u16).to_le_bytes());
            }
            for p in &parts {
                if p.is_empty() {
                    continue;
                }
                if p.is_ascii() {
                    hfe.push(0x00);
                    hfe.extend_from_slice(&p.as_bytes()[..p.len().min(255)]);
                } else {
                    hfe.push(0x01);
                    for u in p.encode_utf16().take(255) {
                        hfe.extend_from_slice(&u.to_le_bytes());
                    }
                }
            }
            push_rec(&mut stream, 0x089C, &hfe)?;
        }

        // Sheet protection: Excel wants it here, before the columns
        if let Some(sp) = ws.sheet_protection() {
            for (id, on) in [
                (0x0012, sp.sheet),
                (0x00DD, sp.scenarios),
                (0x0063, sp.objects),
            ] {
                if on {
                    push_rec(&mut stream, id, &1u16.to_le_bytes())?;
                }
            }
            if let Some(crate::grid::PasswordVerifier::LegacyXor { hash }) = sp.password_verifier {
                push_rec(&mut stream, 0x0013, &hash.to_le_bytes())?;
            }
        }

        push_rec(&mut stream, 0x0055, &8u16.to_le_bytes())?; // DEFCOLWIDTH

        // COLINFO (0x007D)
        let mut custom_cols: Vec<u16> = ws
            .col_widths()
            .keys()
            .chain(ws.col_styles().keys())
            .chain(ws.manual_hidden_cols().iter())
            .chain(ws.col_outline_levels().keys())
            .chain(ws.collapsed_outline_cols().iter())
            .copied()
            .filter(|&c| c < BIFF8_MAX_COLS)
            .collect();
        custom_cols.sort_unstable();
        custom_cols.dedup();
        for col in custom_cols {
            let chars = ws
                .get_col_width_override(col)
                .ok()
                .flatten()
                .map(|px| px_to_ooxml_col_width(px, ws.digit_px()))
                .filter(|&w| w > 0.0)
                .unwrap_or(px_to_ooxml_col_width(ws.default_col_px(), ws.digit_px()));
            let coldx = (chars * 256.0).round().clamp(0.0, 65535.0) as u16;
            let ixfe = ws
                .get_col_style_override(col)
                .ok()
                .flatten()
                .map(|sid| (15 + sid as usize) as u16)
                .unwrap_or(15);
            let mut cgrbit = 0u16;
            if ws.is_col_hidden(col).unwrap_or(false) {
                cgrbit |= 0x0001;
            }
            if ws.get_col_width_override(col).ok().flatten().is_some() {
                cgrbit |= 0x0002;
            }
            let level = ws.get_col_outline_level(col).min(7) as u16;
            cgrbit |= level << 8;
            if ws.collapsed_outline_cols().contains(&col) {
                cgrbit |= 0x1000;
            }
            let mut ci = [0u8; 12];
            ci[0..2].copy_from_slice(&col.to_le_bytes());
            ci[2..4].copy_from_slice(&col.to_le_bytes());
            ci[4..6].copy_from_slice(&coldx.to_le_bytes());
            ci[6..8].copy_from_slice(&ixfe.to_le_bytes());
            ci[8..10].copy_from_slice(&cgrbit.to_le_bytes());
            push_rec(&mut stream, 0x007D, &ci)?;
        }

        // DIMENSIONS (0x0200)
        let cells = &per_sheet_cells[s_idx];
        let mut by_row: BTreeMap<u32, Vec<usize>> = BTreeMap::new();
        for (idx, (coord, _, _, _, _)) in cells.iter().enumerate() {
            by_row.entry(coord.row).or_default().push(idx);
        }
        let mut meta_rows: Vec<u32> = ws
            .row_heights()
            .keys()
            .chain(ws.row_styles().keys())
            .chain(ws.manual_hidden_rows().iter())
            .chain(ws.filter_hidden_rows().iter())
            .chain(ws.row_outline_levels().keys())
            .chain(ws.collapsed_outline_rows().iter())
            .copied()
            .filter(|&r| r < BIFF8_MAX_ROWS)
            .collect();
        meta_rows.extend(by_row.keys().copied());
        meta_rows.sort_unstable();
        meta_rows.dedup();

        let (dim_r0, dim_r1, dim_c0, dim_c1) = if cells.is_empty() {
            (0u32, 0u32, 0u16, 0u16)
        } else {
            let r0 = by_row.keys().next().copied().unwrap_or(0);
            let r1 = by_row.keys().next_back().copied().unwrap_or(0) + 1;
            let c0 = cells.iter().map(|(c, _, _, _, _)| c.col).min().unwrap_or(0);
            let c1 = cells.iter().map(|(c, _, _, _, _)| c.col).max().unwrap_or(0) + 1;
            (r0, r1, c0, c1)
        };
        {
            let mut dim = [0u8; 14];
            dim[0..4].copy_from_slice(&dim_r0.to_le_bytes());
            dim[4..8].copy_from_slice(&dim_r1.to_le_bytes());
            dim[8..10].copy_from_slice(&dim_c0.to_le_bytes());
            dim[10..12].copy_from_slice(&dim_c1.to_le_bytes());
            push_rec(&mut stream, 0x0200, &dim)?;
        }

        // ROW records (0x0208)
        for &r in &meta_rows {
            let row_cells = by_row.get(&r);
            let c_mic = row_cells
                .and_then(|v| v.first().map(|&i| cells[i].0.col))
                .unwrap_or(0);
            let c_mac = row_cells
                .and_then(|v| v.last().map(|&i| cells[i].0.col + 1))
                .unwrap_or(0);
            let custom_h = ws.get_row_height_override(r).ok().flatten();
            let miy_rw = match custom_h {
                Some(px) => (row_height_px_to_pt(px) * 20.0).round().clamp(1.0, 32767.0) as u16,
                None => def_row_twips,
            };
            let mut rflags = 0x0100u16;
            let level = ws.get_row_outline_level(r).min(7) as u16;
            rflags |= level;
            if ws.collapsed_outline_rows().contains(&r) {
                rflags |= 0x0010;
            }
            if ws.is_row_hidden(r).unwrap_or(false) {
                rflags |= 0x0020;
            }
            if custom_h.is_some() {
                rflags |= 0x0040;
            }
            let rstyle = ws.get_row_style_override(r).ok().flatten();
            let mut ixfe_flags = 15u16;
            if let Some(sid) = rstyle {
                rflags |= 0x0080;
                ixfe_flags = ((15 + sid as usize).min(0x0FFF)) as u16;
            }
            let mut rbuf = [0u8; 16];
            rbuf[0..2].copy_from_slice(&(r as u16).to_le_bytes());
            rbuf[2..4].copy_from_slice(&c_mic.to_le_bytes());
            rbuf[4..6].copy_from_slice(&c_mac.to_le_bytes());
            rbuf[6..8].copy_from_slice(&miy_rw.to_le_bytes());
            rbuf[12..14].copy_from_slice(&rflags.to_le_bytes());
            rbuf[14..16].copy_from_slice(&ixfe_flags.to_le_bytes());
            push_rec(&mut stream, 0x0208, &rbuf)?;
        }

        // Cell records
        for (coord, ixfe, resolved, _, encoded_fmla) in cells {
            let rw = (coord.row as u16).to_le_bytes();
            let col = coord.col.to_le_bytes();
            let xf = ixfe.to_le_bytes();

            if let Some(cell_rpn) = encoded_fmla {
                let fmla = cell_rpn.cell_tokens(BiffVariant::Biff8, *coord);
                let rgce = &fmla.rgce;
                let extra = &fmla.extra;
                let mut fbuf = Vec::with_capacity(22 + rgce.len() + extra.len());
                fbuf.extend_from_slice(&rw);
                fbuf.extend_from_slice(&col);
                fbuf.extend_from_slice(&xf);
                let mut inline_str: Option<&str> = None;
                match resolved {
                    CellValue::Number(n) => fbuf.extend_from_slice(&n.to_le_bytes()),
                    CellValue::Text(s) => {
                        fbuf.extend_from_slice(&[0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0xFF, 0xFF]);
                        inline_str = Some(s.as_str());
                    }
                    CellValue::Bool(b) => {
                        fbuf.extend_from_slice(&[
                            0x01,
                            0x00,
                            if *b { 1 } else { 0 },
                            0x00,
                            0x00,
                            0x00,
                            0xFF,
                            0xFF,
                        ]);
                    }
                    CellValue::Error(e) => {
                        fbuf.extend_from_slice(&[
                            0x02,
                            0x00,
                            excel_error_to_code(*e),
                            0x00,
                            0x00,
                            0x00,
                            0xFF,
                            0xFF,
                        ]);
                    }
                    CellValue::Empty => {
                        fbuf.extend_from_slice(&[0x03, 0x00, 0x00, 0x00, 0x00, 0x00, 0xFF, 0xFF]);
                    }
                }
                fbuf.extend_from_slice(&0x0002u16.to_le_bytes()); // grbit: fCalcOnLoad
                fbuf.extend_from_slice(&0u32.to_le_bytes()); // chn
                fbuf.extend_from_slice(&(rgce.len() as u16).to_le_bytes());
                fbuf.extend_from_slice(rgce);
                fbuf.extend_from_slice(extra);
                push_rec(&mut stream, 0x0006, &fbuf)?;
                if let CellRpn::Array { rpn, last } = cell_rpn {
                    let mut a = Vec::with_capacity(14 + rpn.rgce.len() + rpn.extra.len());
                    a.extend_from_slice(&rw);
                    a.extend_from_slice(&(last.row as u16).to_le_bytes());
                    a.extend_from_slice(&[coord.col as u8, last.col as u8]);
                    a.extend_from_slice(&[0u8; 6]); // flags, chn
                    a.extend_from_slice(&(rpn.rgce.len() as u16).to_le_bytes());
                    a.extend_from_slice(&rpn.rgce);
                    a.extend_from_slice(&rpn.extra);
                    push_rec(&mut stream, 0x0221, &a)?; // ARRAY
                }
                if let Some(txt) = inline_str {
                    push_continued_formula_string(&mut stream, txt)?;
                }
                continue;
            }

            match resolved {
                CellValue::Empty => {
                    let mut d = [0u8; 6];
                    d[0..2].copy_from_slice(&rw);
                    d[2..4].copy_from_slice(&col);
                    d[4..6].copy_from_slice(&xf);
                    push_rec(&mut stream, 0x0201, &d)?;
                }
                CellValue::Number(n) => {
                    let mut d = [0u8; 14];
                    d[0..2].copy_from_slice(&rw);
                    d[2..4].copy_from_slice(&col);
                    d[4..6].copy_from_slice(&xf);
                    d[6..14].copy_from_slice(&n.to_le_bytes());
                    push_rec(&mut stream, 0x0203, &d)?;
                }
                CellValue::Bool(b) => {
                    let mut d = [0u8; 8];
                    d[0..2].copy_from_slice(&rw);
                    d[2..4].copy_from_slice(&col);
                    d[4..6].copy_from_slice(&xf);
                    d[6] = if *b { 1 } else { 0 };
                    d[7] = 0;
                    push_rec(&mut stream, 0x0205, &d)?;
                }
                CellValue::Error(e) => {
                    let mut d = [0u8; 8];
                    d[0..2].copy_from_slice(&rw);
                    d[2..4].copy_from_slice(&col);
                    d[4..6].copy_from_slice(&xf);
                    d[6] = excel_error_to_code(*e);
                    d[7] = 1;
                    push_rec(&mut stream, 0x0205, &d)?;
                }
                CellValue::Text(txt) => {
                    let isst = sst_index.get(txt).copied().unwrap_or(0);
                    let mut d = [0u8; 10];
                    d[0..2].copy_from_slice(&rw);
                    d[2..4].copy_from_slice(&col);
                    d[4..6].copy_from_slice(&xf);
                    d[6..10].copy_from_slice(&isst.to_le_bytes());
                    push_rec(&mut stream, 0x00FD, &d)?;
                }
            }
        }

        // Comments (OBJ + TXO + NOTE)
        if let Some((first_id, _)) = note_drawings[s_idx] {
            let drawing_id = note_drawings[..=s_idx].iter().flatten().count() as u16;
            push_biff8_comments(&mut stream, ws, drawing_id, first_id)?;
        }

        // WINDOW2 (0x023E) + optional PANE (0x0041)
        let (fr_rows, fr_cols) = ws.freeze_panes();
        let has_freeze = fr_rows > 0 || fr_cols > 0;
        {
            let mut w2 = [0u8; 18];
            let mut wflags: u16 = 0x0020; // fDefaultHdr
            for (on, flag) in [
                (ws.show_formulas(), 0x0001),
                (ws.show_zeros(), 0x0010),
                (ws.right_to_left(), 0x0040),
                (ws.show_outline_symbols(), 0x0080),
            ] {
                if on {
                    wflags |= flag;
                }
            }
            if ws.show_gridlines() {
                wflags |= 0x0002;
            }
            if ws.show_headings() {
                wflags |= 0x0004;
            }
            if has_freeze {
                wflags |= 0x0008 | 0x0100; // fFrozen | fFrozenNoSplit
            }
            if s_idx == 0 {
                wflags |= 0x0200 | 0x0400; // fSelected | fActive
            }
            if ws.window_view() == WindowViewMode::PageBreakPreview {
                wflags |= 0x0800;
            }
            w2[0..2].copy_from_slice(&wflags.to_le_bytes());
            w2[6..10].copy_from_slice(&0x0000_0040u32.to_le_bytes()); // icvHdr
            w2[10..12].copy_from_slice(&0u16.to_le_bytes());
            w2[12..14].copy_from_slice(&0u16.to_le_bytes());
            push_rec(&mut stream, 0x023E, &w2)?;

            if has_freeze {
                let mut pane = [0u8; 10];
                pane[0..2].copy_from_slice(&(fr_cols.min(BIFF8_MAX_COLS - 1)).to_le_bytes());
                pane[2..4]
                    .copy_from_slice(&((fr_rows.min(BIFF8_MAX_ROWS - 1)) as u16).to_le_bytes());
                pane[4..6]
                    .copy_from_slice(&((fr_rows.min(BIFF8_MAX_ROWS - 1)) as u16).to_le_bytes());
                pane[6..8].copy_from_slice(&(fr_cols.min(BIFF8_MAX_COLS - 1)).to_le_bytes());
                let active_pane: u16 = match (fr_rows > 0, fr_cols > 0) {
                    (true, true) => 0,
                    (false, true) => 1,
                    _ => 2,
                };
                pane[8..10].copy_from_slice(&active_pane.to_le_bytes());
                push_rec(&mut stream, 0x0041, &pane)?;
            }
        }

        // Page Layout PLV (0x088B)
        if ws.window_view() == WindowViewMode::PageLayout {
            let mut plv = [0u8; 16];
            plv[0..2].copy_from_slice(&0x088Bu16.to_le_bytes());
            plv[12..14].copy_from_slice(&100u16.to_le_bytes());
            plv[14..16].copy_from_slice(&0x0001u16.to_le_bytes());
            push_rec(&mut stream, 0x088B, &plv)?;
        }

        // MERGEDCELLS (0x00E5) chunks of up to 1026 merges
        let merges: Vec<(CellCoord, CellCoord)> = ws
            .merged_ranges()
            .iter()
            .copied()
            .filter(|(tl, br)| {
                br.row < BIFF8_MAX_ROWS
                    && br.col < BIFF8_MAX_COLS
                    && tl.row <= br.row
                    && tl.col <= br.col
            })
            .collect();
        for chunk in merges.chunks(1026) {
            let mut mb = Vec::with_capacity(2 + chunk.len() * 8);
            mb.extend_from_slice(&(chunk.len() as u16).to_le_bytes());
            for (tl, br) in chunk {
                mb.extend_from_slice(&(tl.row as u16).to_le_bytes());
                mb.extend_from_slice(&(br.row as u16).to_le_bytes());
                mb.extend_from_slice(&tl.col.to_le_bytes());
                mb.extend_from_slice(&br.col.to_le_bytes());
            }
            push_rec(&mut stream, 0x00E5, &mb)?;
        }

        // Hyperlinks
        let mut hlinks: Vec<(CellCoord, &CellHyperlink)> = ws
            .hyperlinks()
            .iter()
            .filter(|(c, _)| c.row < BIFF8_MAX_ROWS && c.col < BIFF8_MAX_COLS)
            .map(|(&c, h)| (c, h))
            .collect();
        hlinks.sort_by_key(|(c, _)| (c.row, c.col));
        for (coord, link) in hlinks {
            push_biff8_hyperlink(&mut stream, coord, link)?;
        }

        // Tab color SHEETEXT (0x0862)
        if let Some(tab_rgb) = ws.tab_color_rgb() {
            let icv = resolve_color_icv(Some(tab_rgb), 64, &palette, &color_map);
            let mut sext = [0u8; 20];
            sext[0..2].copy_from_slice(&0x0862u16.to_le_bytes());
            sext[12..16].copy_from_slice(&20u32.to_le_bytes());
            sext[16..18].copy_from_slice(&(icv & 0x7F).to_le_bytes());
            push_rec(&mut stream, 0x0862, &sext)?;
        }

        // Sheet protection: what stays allowed
        if let Some(sp) = ws.sheet_protection() {
            let mut dw: u32 = 0;
            if !sp.objects {
                dw |= 0x0001;
            }
            if !sp.scenarios {
                dw |= 0x0002;
            }
            if sp.allow_format_cells {
                dw |= 0x0004;
            }
            if sp.allow_format_columns {
                dw |= 0x0008;
            }
            if sp.allow_format_rows {
                dw |= 0x0010;
            }
            if sp.allow_insert_columns {
                dw |= 0x0020;
            }
            if sp.allow_insert_rows {
                dw |= 0x0040;
            }
            if sp.allow_insert_hyperlinks {
                dw |= 0x0080;
            }
            if sp.allow_delete_columns {
                dw |= 0x0100;
            }
            if sp.allow_delete_rows {
                dw |= 0x0200;
            }
            if sp.allow_select_locked_cells {
                dw |= 0x0400;
            }
            if sp.allow_sort {
                dw |= 0x0800;
            }
            if sp.allow_auto_filter {
                dw |= 0x1000;
            }
            if sp.allow_pivot_tables {
                dw |= 0x2000;
            }
            if sp.allow_select_unlocked_cells {
                dw |= 0x4000;
            }
            let mut fh = [0u8; 23];
            fh[0..2].copy_from_slice(&0x0867u16.to_le_bytes());
            fh[12..14].copy_from_slice(&2u16.to_le_bytes());
            fh[14] = 1;
            fh[15..19].copy_from_slice(&u32::MAX.to_le_bytes()); // Excel refuses any other size
            fh[19..23].copy_from_slice(&dw.to_le_bytes());
            push_rec(&mut stream, 0x0867, &fh)?;
        }

        push_rec(&mut stream, 0x000A, &[])?; // EOF Worksheet
    }

    if let Some(h0) = rc4_cipher {
        encrypt_biff8_standard_rc4_stream(&mut stream, &h0);
    }

    // Wrap Workbook stream inside OLE2 Compound File Binary
    let cur = Cursor::new(Vec::new());
    let mut comp = CompoundFile::create(cur)
        .map_err(|e| GridError::Ooxml(format!("create OLE2 .xls container: {e}")))?;
    {
        let mut s = comp
            .create_stream("Workbook")
            .map_err(|e| GridError::Ooxml(format!("create Workbook stream: {e}")))?;
        s.write_all(&stream)
            .map_err(|e| GridError::Io(e.to_string()))?;
    }
    Ok(comp.into_inner().into_inner())
}

/// Writes a [`Workbook`] to disk as a native `.xls` (BIFF8 OLE2) file.
pub fn write_xls_path(wb: &Workbook, path: &Path, password: Option<&str>) -> Result<(), GridError> {
    let bytes = write_xls_bytes(wb, password)?;
    crate::safe_write::write_file(path, &bytes)?;
    Ok(())
}
