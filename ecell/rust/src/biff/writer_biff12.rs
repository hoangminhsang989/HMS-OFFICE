use std::collections::{BTreeMap, HashMap};
use std::io::{Cursor, Write};
use std::path::Path;

use zip::write::SimpleFileOptions;
use zip::ZipWriter;

use super::formula_rpn::{
    encode_cell, encode_formula_rpn, excel_error_to_code, BiffVariant, CellRpn, EncodeRpnContext,
    EncodedRpn, ExternSheetRef, RpnNameEntry,
};
use super::{biff8_builtin_code, biff_code_from_border, biff_code_from_fill_pattern};
use crate::formula::array_class::range_names;
use crate::grid::{
    BorderEdge, CalcMode, CellComment, CellCoord, CellHyperlink, CellStyle, CellValue, DefinedName,
    FillPattern, GridError, HorizontalAlign, PageOrientation, PrintCommentsMode, PrintErrorsMode,
    PrintOrder, SheetVisibility, UnderlineStyle, VerticalAlign, WindowViewMode, Workbook,
    Worksheet,
};
use crate::ooxml::{
    escape_ooxml_text, px_to_ooxml_col_width, reverse_builtin_num_fmt, row_height_px_to_pt,
};

/// `xl/metadata.bin` as Excel writes it. A cell that points to its one entry holds a dynamic array
/// formula; without it Excel shows the formula in braces.
const DYNAMIC_ARRAY_METADATA: &[u8] = &[
    0xCC, 0x02, 0x00, 0xCE, 0x02, 0x04, 0x01, 0x00, 0x00, 0x00, 0xCF, 0x02, 0x18, 0xB0, 0xC0, 0x6A,
    0xD8, 0xC0, 0xD4, 0x01, 0x00, 0x06, 0x00, 0x00, 0x00, 0x58, 0x00, 0x4C, 0x00, 0x44, 0x00, 0x41,
    0x00, 0x50, 0x00, 0x52, 0x00, 0xD0, 0x02, 0x00, 0xD3, 0x02, 0x14, 0x01, 0x00, 0x00, 0x00, 0x06,
    0x00, 0x00, 0x00, 0x58, 0x00, 0x4C, 0x00, 0x44, 0x00, 0x41, 0x00, 0x50, 0x00, 0x52, 0x00, 0x34,
    0x00, 0x23, 0x04, 0x02, 0x00, 0x02, 0x00, 0x80, 0x20, 0x00, 0x81, 0x20, 0x02, 0x01, 0x00, 0x24,
    0x00, 0x35, 0x00, 0xD4, 0x02, 0x00, 0xD1, 0x02, 0x08, 0x01, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00,
    0x00, 0x33, 0x0C, 0x01, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0xD2,
    0x02, 0x00, 0xCD, 0x02, 0x00,
];

/// Names the program: a reader knows by it that ranges taken as one cell are marked in the file.
const APP_PROPS: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>HMS-ECELL</Application></Properties>"#;

#[inline]
fn push_brt(out: &mut Vec<u8>, id: u16, payload: &[u8]) {
    if id < 0x80 {
        out.push(id as u8);
    } else {
        out.push(((id & 0x7F) as u8) | 0x80);
        out.push((id >> 7) as u8);
    }
    let mut len = payload.len();
    loop {
        let mut b = (len & 0x7F) as u8;
        len >>= 7;
        if len != 0 {
            b |= 0x80;
            out.push(b);
        } else {
            out.push(b);
            break;
        }
    }
    out.extend_from_slice(payload);
}

#[inline]
fn push_wide_str(out: &mut Vec<u8>, s: &str) {
    let units: Vec<u16> = s.encode_utf16().collect();
    out.extend_from_slice(&(units.len() as u32).to_le_bytes());
    for u in units {
        out.extend_from_slice(&u.to_le_bytes());
    }
}

#[inline]
fn push_null_wide_str(out: &mut Vec<u8>, opt: Option<&str>) {
    match opt {
        Some(s) => push_wide_str(out, s),
        None => out.extend_from_slice(&0xFFFF_FFFFu32.to_le_bytes()),
    }
}

#[inline]
fn push_brt_color(out: &mut Vec<u8>, rgb_opt: Option<u32>, fallback_auto_flags: u8) {
    if let Some(rgb) = rgb_opt {
        out.push(0x04 | 0x01); // xclrType=2 (RGB), fValidRGBA=1
        out.push(0); // index
        out.extend_from_slice(&0i16.to_le_bytes()); // nTint
        out.push(((rgb >> 16) & 0xFF) as u8);
        out.push(((rgb >> 8) & 0xFF) as u8);
        out.push((rgb & 0xFF) as u8);
        out.push(0xFF);
    } else {
        out.push(fallback_auto_flags); // xclrType=0 Auto
        out.extend_from_slice(&[0u8; 7]);
    }
}

fn build_styles_bin(wb: &Workbook) -> Vec<u8> {
    let mut out = Vec::with_capacity(4096);
    push_brt(&mut out, 0x0116, &[]); // BrtBeginStyleSheet

    let mut custom_fmts: Vec<(u16, String)> = Vec::new();
    let mut custom_fmt_map: HashMap<String, u16> = HashMap::new();
    let mut next_fmt_id: u16 = 164;

    let mut fonts: Vec<crate::grid::FontStyle> = Vec::new();
    let mut font_map: HashMap<crate::grid::FontStyle, u16> = HashMap::new();

    // MS-XLSB requires fills 0 (None) and 1 (Gray125) first.
    let mut fills: Vec<crate::grid::FillStyle> = vec![
        crate::grid::FillStyle::default(),
        crate::grid::FillStyle {
            pattern: FillPattern::Gray16, // placeholder Gray125 slot
            fg_rgb: None,
            bg_rgb: None,
            gradient_degree: 0,
        },
    ];
    let mut fill_map: HashMap<crate::grid::FillStyle, u16> = HashMap::new();
    fill_map.insert(fills[0].clone(), 0);

    let mut borders: Vec<crate::grid::BordersStyle> = vec![crate::grid::BordersStyle::default()];
    let mut border_map: HashMap<crate::grid::BordersStyle, u16> = HashMap::new();
    border_map.insert(borders[0], 0);

    struct XfEntry<'a> {
        fmt_id: u16,
        font_id: u16,
        fill_id: u16,
        border_id: u16,
        style: &'a CellStyle,
    }
    let mut xfs: Vec<XfEntry<'_>> = Vec::with_capacity(wb.styles().len());

    for sid in 0..wb.styles().len() {
        let st = wb.styles().get(sid as u32);
        let fmt_id = if let Some(bi) = reverse_builtin_num_fmt(&st.num_format) {
            bi as u16
        } else if let Some(&id) = custom_fmt_map.get(&st.num_format) {
            id
        } else {
            let id = next_fmt_id;
            next_fmt_id = next_fmt_id.saturating_add(1);
            custom_fmt_map.insert(st.num_format.clone(), id);
            custom_fmts.push((id, st.num_format.clone()));
            id
        };

        let font_id = if let Some(&id) = font_map.get(&st.font) {
            id
        } else {
            let id = fonts.len() as u16;
            fonts.push(st.font.clone());
            font_map.insert(st.font.clone(), id);
            id
        };

        let fill_id = if st.fill.pattern == FillPattern::None {
            0
        } else if let Some(&id) = fill_map.get(&st.fill) {
            id
        } else {
            let id = fills.len() as u16;
            fills.push(st.fill.clone());
            fill_map.insert(st.fill.clone(), id);
            id
        };

        let border_id = if let Some(&id) = border_map.get(&st.borders) {
            id
        } else {
            let id = borders.len() as u16;
            borders.push(st.borders);
            border_map.insert(st.borders, id);
            id
        };

        xfs.push(XfEntry {
            fmt_id,
            font_id,
            fill_id,
            border_id,
            style: st,
        });
    }

    if !custom_fmts.is_empty() {
        push_brt(&mut out, 0x0267, &(custom_fmts.len() as u32).to_le_bytes()); // BrtBeginFmts
        for (id, code) in &custom_fmts {
            let mut p = Vec::with_capacity(8 + code.len() * 2);
            p.extend_from_slice(&id.to_le_bytes());
            push_wide_str(&mut p, code);
            push_brt(&mut out, 0x002C, &p); // BrtFmt
        }
        push_brt(&mut out, 0x0268, &[]); // BrtEndFmts
    }

    push_brt(&mut out, 0x0263, &(fonts.len() as u32).to_le_bytes()); // BrtBeginFonts
    for f in &fonts {
        let dy = (f.size.clamp(1.0, 409.0) * 20.0).round() as u16;
        let mut grbit = 0u16;
        if f.italic {
            grbit |= 0x0002;
        }
        if f.strikethrough {
            grbit |= 0x0008;
        }
        let bls: u16 = if f.bold { 700 } else { 400 };
        let uls: u8 = match f.underline {
            UnderlineStyle::None => 0,
            UnderlineStyle::Single => 1,
            UnderlineStyle::Double => 2,
            UnderlineStyle::SingleAccounting => 0x21,
            UnderlineStyle::DoubleAccounting => 0x22,
        };
        let mut p = Vec::with_capacity(48);
        p.extend_from_slice(&dy.to_le_bytes());
        p.extend_from_slice(&grbit.to_le_bytes());
        p.extend_from_slice(&bls.to_le_bytes());
        p.extend_from_slice(&0u16.to_le_bytes()); // sss
        p.push(uls);
        p.push(2); // family
        p.push(0); // charset
        p.push(0); // unused
        push_brt_color(&mut p, f.color_rgb, 0x00);
        p.push(0); // bFontScheme: none, or Excel would show the font of the theme instead
        let name = if f.name.trim().is_empty() {
            "Calibri"
        } else {
            f.name.trim()
        };
        push_wide_str(&mut p, name);
        push_brt(&mut out, 0x002B, &p); // BrtFont
    }
    push_brt(&mut out, 0x0264, &[]); // BrtEndFonts

    push_brt(&mut out, 0x025B, &(fills.len() as u32).to_le_bytes()); // BrtBeginFills
    for fl in &fills {
        let fls = biff_code_from_fill_pattern(fl.pattern) as u32;
        let mut p = Vec::with_capacity(68);
        p.extend_from_slice(&fls.to_le_bytes());
        push_brt_color(&mut p, fl.fg_rgb, 0x00);
        push_brt_color(&mut p, fl.bg_rgb, 0x00);
        p.extend_from_slice(&[0u8; 48]); // gradient fields (68B per MS-XLSB / EXCEL.EXE)
        push_brt(&mut out, 0x002D, &p); // BrtFill
    }
    push_brt(&mut out, 0x025C, &[]); // BrtEndFills

    push_brt(&mut out, 0x0265, &(borders.len() as u32).to_le_bytes()); // BrtBeginBorders
    for br in &borders {
        let diag_down = br.diagonal_down.line_style != crate::grid::BorderLineStyle::None;
        let diag_up = br.diagonal_up.line_style != crate::grid::BorderLineStyle::None;
        let flags = (if diag_down { 0x01 } else { 0 }) | (if diag_up { 0x02 } else { 0 });
        let diag_edge = if diag_down {
            &br.diagonal_down
        } else {
            &br.diagonal_up
        };
        let mut p = Vec::with_capacity(51);
        p.push(flags);
        let push_edge = |buf: &mut Vec<u8>, edge: &BorderEdge| {
            let dg = biff_code_from_border(edge.line_style, edge.weight);
            buf.push(dg);
            buf.push(0);
            push_brt_color(buf, if dg == 0 { None } else { edge.color_rgb }, 0x00);
        };
        // MS-XLSB 2.4.307 order: top, bottom, left, right, diag
        push_edge(&mut p, &br.top);
        push_edge(&mut p, &br.bottom);
        push_edge(&mut p, &br.left);
        push_edge(&mut p, &br.right);
        push_edge(&mut p, diag_edge);
        push_brt(&mut out, 0x002E, &p); // BrtBorder
    }
    push_brt(&mut out, 0x0266, &[]); // BrtEndBorders

    // CellStyleXFs (1 Normal XF)
    push_brt(&mut out, 0x0272, &1u32.to_le_bytes()); // BrtBeginCellStyleXFs
    {
        let mut xf = [0u8; 16];
        xf[0..2].copy_from_slice(&0xFFFFu16.to_le_bytes()); // ixfeParent = none
        xf[12] = 0x10; // vertical bottom (2 << 3)
        xf[13] = 0x10; // locked = true
        push_brt(&mut out, 0x002F, &xf);
    }
    push_brt(&mut out, 0x0273, &[]); // BrtEndCellStyleXFs

    // CellXFs
    push_brt(&mut out, 0x0269, &(xfs.len() as u32).to_le_bytes()); // BrtBeginCellXFs
    for (idx, xf) in xfs.iter().enumerate() {
        let st = xf.style;
        let h = match st.alignment.horizontal {
            HorizontalAlign::General => 0,
            HorizontalAlign::Left => 1,
            HorizontalAlign::Center => 2,
            HorizontalAlign::Right => 3,
            HorizontalAlign::Fill => 4,
            HorizontalAlign::Justify => 5,
            HorizontalAlign::CenterAcrossSelection => 6,
            HorizontalAlign::Distributed => 7,
        };
        let v = match st.alignment.vertical {
            VerticalAlign::Top => 0,
            VerticalAlign::Center => 1,
            VerticalAlign::Bottom => 2,
            VerticalAlign::Justify => 3,
            VerticalAlign::Distributed => 4,
        };
        let f1 = (h & 0x07) | ((v & 0x07) << 3) | if st.alignment.wrap_text { 0x40 } else { 0 };
        let trot = match st.alignment.text_rotation {
            0 => 0u8,
            r @ 1..=90 => r as u8,
            r @ -90..=-1 => (90 + (-r)) as u8,
            255 => 255u8,
            _ => 0u8,
        };
        let mut f2 = if st.alignment.shrink_to_fit {
            0x01u8
        } else {
            0
        };
        if st.protection.locked {
            f2 |= 0x10;
        }
        if st.protection.hidden {
            f2 |= 0x20;
        }
        let f3 = if idx > 0 { 0xFCu8 } else { 0x00u8 };

        let mut p = [0u8; 16];
        p[0..2].copy_from_slice(&0u16.to_le_bytes()); // ixfeParent = 0
        p[2..4].copy_from_slice(&xf.fmt_id.to_le_bytes());
        p[4..6].copy_from_slice(&xf.font_id.to_le_bytes());
        p[6..8].copy_from_slice(&xf.fill_id.to_le_bytes());
        p[8..10].copy_from_slice(&xf.border_id.to_le_bytes());
        p[10] = trot;
        p[11] = st.alignment.indent;
        p[12] = f1;
        p[13] = f2;
        p[14] = f3;
        p[15] = 0;
        push_brt(&mut out, 0x002F, &p); // BrtXF
    }
    push_brt(&mut out, 0x026A, &[]); // BrtEndCellXFs

    push_brt(&mut out, 0x026B, &1u32.to_le_bytes()); // BrtBeginStyles
    {
        let mut st_rec = Vec::with_capacity(24);
        st_rec.extend_from_slice(&0u32.to_le_bytes()); // grfxf
        st_rec.extend_from_slice(&1u16.to_le_bytes()); // fBuiltIn=1
        st_rec.push(0); // iBuiltin = Normal
        st_rec.push(0xFF); // iLevel
        push_wide_str(&mut st_rec, "Normal");
        push_brt(&mut out, 0x0030, &st_rec); // BrtStyle
    }
    push_brt(&mut out, 0x026C, &[]); // BrtEndStyles

    push_brt(&mut out, 0x01F9, &0u32.to_le_bytes()); // BrtBeginDXFs
    push_brt(&mut out, 0x01FA, &[]); // BrtEndDXFs
    {
        let mut ts = Vec::with_capacity(80);
        ts.extend_from_slice(&0u32.to_le_bytes()); // cnt
        push_wide_str(&mut ts, "TableStyleMedium2"); // rgchDefTableStyle
        push_wide_str(&mut ts, "PivotStyleLight16"); // rgchDefPivotStyle
        push_brt(&mut out, 0x01FC, &ts); // BrtBeginTableStyles
    }
    push_brt(&mut out, 0x01FD, &[]); // BrtEndTableStyles

    push_brt(&mut out, 0x0117, &[]); // BrtEndStyleSheet
    out
}

fn build_shared_strings_bin(strings: &[String], total_refs: u32) -> Vec<u8> {
    let mut out = Vec::with_capacity(16 + strings.len() * 24);
    let mut hdr = [0u8; 8];
    hdr[0..4].copy_from_slice(&total_refs.to_le_bytes());
    hdr[4..8].copy_from_slice(&(strings.len() as u32).to_le_bytes());
    push_brt(&mut out, 0x009F, &hdr); // BrtBeginSst
    for s in strings {
        let mut item = Vec::with_capacity(5 + s.len() * 2);
        item.push(0); // flags: plain
        push_wide_str(&mut item, s);
        push_brt(&mut out, 0x0013, &item); // BrtSSTItem
    }
    push_brt(&mut out, 0x00A0, &[]); // BrtEndSst
    out
}

fn build_comments_bin(ws: &Worksheet) -> Option<Vec<u8>> {
    if ws.comments().is_empty() {
        return None;
    }
    let mut authors: Vec<String> = Vec::new();
    let mut author_map: HashMap<String, u32> = HashMap::new();
    let mut list: Vec<(CellCoord, &CellComment)> = ws
        .comments()
        .iter()
        .filter(|(_, cm)| !cm.text.is_empty())
        .map(|(&c, cm)| (c, cm))
        .collect();
    if list.is_empty() {
        return None;
    }
    list.sort_by_key(|(c, _)| (c.row, c.col));

    for &(_, cm) in &list {
        let auth = cm.author.as_deref().unwrap_or("HMS-ECELL").to_string();
        author_map.entry(auth).or_insert_with(|| {
            let idx = authors.len() as u32;
            authors.push(cm.author.as_deref().unwrap_or("HMS-ECELL").to_string());
            idx
        });
    }

    let mut out = Vec::with_capacity(256);
    push_brt(&mut out, 0x0274, &[]); // BrtBeginComments
    push_brt(&mut out, 0x0276, &[]); // BrtBeginCommentAuthors
    for auth in &authors {
        let mut p = Vec::with_capacity(4 + auth.len() * 2);
        push_wide_str(&mut p, auth);
        push_brt(&mut out, 0x0278, &p); // BrtCommentAuthor
    }
    push_brt(&mut out, 0x0277, &[]); // BrtEndCommentAuthors
    push_brt(&mut out, 0x0279, &[]); // BrtBeginCommentList
    for (coord, cm) in list {
        let aid = author_map
            .get(cm.author.as_deref().unwrap_or("HMS-ECELL"))
            .copied()
            .unwrap_or(0);
        let mut bc = [0u8; 36]; // iauthor(4) + rfx(16) + guid(16)
        bc[0..4].copy_from_slice(&aid.to_le_bytes());
        bc[4..8].copy_from_slice(&coord.row.to_le_bytes());
        bc[8..12].copy_from_slice(&coord.row.to_le_bytes());
        bc[12..16].copy_from_slice(&(coord.col as u32).to_le_bytes());
        bc[16..20].copy_from_slice(&(coord.col as u32).to_le_bytes());
        push_brt(&mut out, 0x027B, &bc); // BrtBeginComment
        let mut txt = Vec::with_capacity(5 + cm.text.len() * 2);
        txt.push(0); // BrtRichStr flags
        push_wide_str(&mut txt, &cm.text);
        push_brt(&mut out, 0x027D, &txt); // BrtCommentText
        push_brt(&mut out, 0x027C, &[]); // BrtEndComment
    }
    push_brt(&mut out, 0x027A, &[]); // BrtEndCommentList
    push_brt(&mut out, 0x0275, &[]); // BrtEndComments
    Some(out)
}

fn encode_biff12_sheet_protection(sp: &crate::grid::SheetProtection) -> Vec<u8> {
    let mut p = vec![0u8; 66];
    let w_pw = match sp.password_verifier {
        Some(crate::grid::PasswordVerifier::LegacyXor { hash }) => hash,
        _ => 0,
    };
    p[0..2].copy_from_slice(&w_pw.to_le_bytes());
    let flags: [u32; 16] = [
        u32::from(sp.sheet),
        u32::from(!sp.objects),
        u32::from(!sp.scenarios),
        u32::from(sp.allow_format_cells),
        u32::from(sp.allow_format_columns),
        u32::from(sp.allow_format_rows),
        u32::from(sp.allow_insert_columns),
        u32::from(sp.allow_insert_rows),
        u32::from(sp.allow_insert_hyperlinks),
        u32::from(sp.allow_delete_columns),
        u32::from(sp.allow_delete_rows),
        u32::from(sp.allow_select_locked_cells),
        u32::from(sp.allow_sort),
        u32::from(sp.allow_auto_filter),
        u32::from(sp.allow_pivot_tables),
        u32::from(sp.allow_select_unlocked_cells),
    ];
    for (idx, val) in flags.iter().enumerate() {
        p[2 + idx * 4..6 + idx * 4].copy_from_slice(&val.to_le_bytes());
    }
    p
}

type SheetCellEntry = (CellCoord, u16, CellValue, Option<String>, Option<CellRpn>);
type RelTuple = (String, String, String, bool);

fn build_rels_xml(entries: &[RelTuple]) -> Vec<u8> {
    let mut xml = String::from(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"#,
    );
    for (rid, rtype, target, ext) in entries {
        xml.push_str(r#"<Relationship Id=""#);
        xml.push_str(&escape_ooxml_text(rid));
        xml.push_str(r#"" Type=""#);
        xml.push_str(&escape_ooxml_text(rtype));
        xml.push_str(r#"" Target=""#);
        xml.push_str(&escape_ooxml_text(target));
        if *ext {
            xml.push_str(r#"" TargetMode="External""#);
        } else {
            xml.push('"');
        }
        xml.push_str("/>");
    }
    xml.push_str("</Relationships>");
    xml.into_bytes()
}

fn build_sheet_bin_and_rels(
    wb: &Workbook,
    ws: &Worksheet,
    sheet_idx: usize,
    cells: &[SheetCellEntry],
    sst_index: &HashMap<String, u32>,
    has_comments: Option<&str>,
) -> (Vec<u8>, Vec<RelTuple>) {
    let mut out = Vec::with_capacity(4096);
    let mut sh_rels: Vec<(String, String, String, bool)> = Vec::new();
    let mut next_rid = 1usize;

    push_brt(&mut out, 0x0081, &[]); // BrtBeginSheet

    let ps = ws.page_setup();
    // BrtWsProp (0x0093)
    {
        let mut p = Vec::with_capacity(23);
        let mut flags: u16 = 0x0400;
        if ws.outline_summary_below() {
            flags |= 0x0040;
        }
        if ws.outline_summary_right() {
            flags |= 0x0080;
        }
        if ps.fit_to_page {
            flags |= 0x0100;
        }
        p.extend_from_slice(&flags.to_le_bytes());
        p.push(0); // byte 2 flags
        push_brt_color(&mut p, ws.tab_color_rgb(), 0x00);
        p.extend_from_slice(&0xFFFF_FFFFu32.to_le_bytes()); // rwSync
        p.extend_from_slice(&0xFFFF_FFFFu32.to_le_bytes()); // colSync
        push_wide_str(&mut p, ""); // strName
        push_brt(&mut out, 0x0093, &p);
    }

    // BrtWsDim (0x0094)
    {
        let mut dim = [0u8; 16];
        if let (Some((min_r, _)), Some((max_r, _))) = (
            cells.first().map(|(c, ..)| (c.row, c.col)),
            cells.last().map(|(c, ..)| (c.row, c.col)),
        ) {
            let min_c = cells.iter().map(|(c, ..)| c.col as u32).min().unwrap_or(0);
            let max_c = cells.iter().map(|(c, ..)| c.col as u32).max().unwrap_or(0);
            dim[0..4].copy_from_slice(&min_r.to_le_bytes());
            dim[4..8].copy_from_slice(&max_r.to_le_bytes());
            dim[8..12].copy_from_slice(&min_c.to_le_bytes());
            dim[12..16].copy_from_slice(&max_c.to_le_bytes());
        }
        push_brt(&mut out, 0x0094, &dim);
    }

    // BrtBeginWsViews + BrtWsView2 (0x0089) + optional BrtPane (0x0097)
    push_brt(&mut out, 0x0085, &[]);
    {
        let mut wflags: u16 = 0x0280; // fDspRuler | fDefaultHdr
        for (on, flag) in [
            (ws.show_formulas(), 0x0002),
            (ws.show_zeros(), 0x0010),
            (ws.right_to_left(), 0x0020),
            (ws.show_outline_symbols(), 0x0100),
        ] {
            if on {
                wflags |= flag;
            }
        }
        if ws.show_gridlines() {
            wflags |= 0x0004;
        }
        if ws.show_headings() {
            wflags |= 0x0008;
        }
        if sheet_idx == 0 {
            wflags |= 0x0040; // fSelected
        }
        let xl_view: u32 = match ws.window_view() {
            WindowViewMode::Normal => 0,
            WindowViewMode::PageBreakPreview => 1,
            WindowViewMode::PageLayout => 2,
        };
        let mut wv = [0u8; 30];
        wv[0..2].copy_from_slice(&wflags.to_le_bytes());
        wv[2..6].copy_from_slice(&xl_view.to_le_bytes());
        wv[14..16].copy_from_slice(&64u16.to_le_bytes()); // icvHdr
        let zoom = ws.zoom_scale().unwrap_or(100);
        wv[18..20].copy_from_slice(&zoom.to_le_bytes()); // wScale
        wv[26..30].copy_from_slice(&0u32.to_le_bytes());
        push_brt(&mut out, 0x0089, &wv);

        let (fr, fc) = ws.freeze_panes();
        if fr > 0 || fc > 0 {
            let mut pane = [0u8; 29];
            pane[0..8].copy_from_slice(&(fc as f64).to_le_bytes());
            pane[8..16].copy_from_slice(&(fr as f64).to_le_bytes());
            pane[16..20].copy_from_slice(&fr.to_le_bytes());
            pane[20..24].copy_from_slice(&(fc as u32).to_le_bytes());
            let active_pane: u32 = match (fr > 0, fc > 0) {
                (true, true) => 0,
                (false, true) => 1,
                _ => 2,
            };
            pane[24..28].copy_from_slice(&active_pane.to_le_bytes());
            pane[28] = 0x03; // frozen + frozenNoSplit
            push_brt(&mut out, 0x0097, &pane);
        }
        push_brt(&mut out, 0x008A, &[]); // BrtEndWsView
    }
    push_brt(&mut out, 0x0086, &[]); // BrtEndWsViews

    // BrtWsFmtInfo (0x01E5)
    let def_twips = (row_height_px_to_pt(ws.default_row_px()) * 20.0).round() as u16;
    {
        let mut fmt_info = [0u8; 12];
        fmt_info[0..4].copy_from_slice(&0xFFFF_FFFFu32.to_le_bytes());
        fmt_info[4..6].copy_from_slice(&8u16.to_le_bytes());
        fmt_info[6..8].copy_from_slice(&def_twips.to_le_bytes());
        push_brt(&mut out, 0x01E5, &fmt_info);
    }

    // ColInfos
    let mut custom_cols: Vec<u16> = ws
        .col_widths()
        .keys()
        .chain(ws.col_styles().keys())
        .chain(ws.manual_hidden_cols().iter())
        .chain(ws.col_outline_levels().keys())
        .chain(ws.collapsed_outline_cols().iter())
        .copied()
        .collect();
    custom_cols.sort_unstable();
    custom_cols.dedup();
    if !custom_cols.is_empty() {
        push_brt(&mut out, 0x0186, &[]); // BrtBeginColInfos
        for col in custom_cols {
            let has_w = ws.get_col_width_override(col).ok().flatten().is_some();
            let chars = ws
                .get_col_width_override(col)
                .ok()
                .flatten()
                .map(|px| px_to_ooxml_col_width(px, ws.digit_px()))
                .filter(|&w| w > 0.0)
                .unwrap_or(px_to_ooxml_col_width(ws.default_col_px(), ws.digit_px()));
            let coldx = (chars * 256.0).round().clamp(0.0, u32::MAX as f64) as u32;
            let ixfe = ws.get_col_style_override(col).ok().flatten().unwrap_or(0);
            let mut cflags = 0u16;
            if ws.is_col_hidden(col).unwrap_or(false) {
                cflags |= 0x0001;
            }
            if has_w {
                cflags |= 0x0002;
            }
            cflags |= (ws.get_col_outline_level(col).min(7) as u16) << 8;
            if ws.collapsed_outline_cols().contains(&col) {
                cflags |= 0x1000;
            }
            let mut ci = [0u8; 18];
            ci[0..4].copy_from_slice(&(col as u32).to_le_bytes());
            ci[4..8].copy_from_slice(&(col as u32).to_le_bytes());
            ci[8..12].copy_from_slice(&coldx.to_le_bytes());
            ci[12..16].copy_from_slice(&ixfe.to_le_bytes());
            ci[16..18].copy_from_slice(&cflags.to_le_bytes());
            push_brt(&mut out, 0x003C, &ci);
        }
        push_brt(&mut out, 0x0187, &[]); // BrtEndColInfos
    }

    // SheetData
    push_brt(&mut out, 0x0091, &[]); // BrtBeginSheetData
    let mut by_row: BTreeMap<u32, Vec<usize>> = BTreeMap::new();
    for (idx, (coord, ..)) in cells.iter().enumerate() {
        by_row.entry(coord.row).or_default().push(idx);
    }
    let mut all_rows: Vec<u32> = ws
        .row_heights()
        .keys()
        .chain(ws.row_styles().keys())
        .chain(ws.manual_hidden_rows().iter())
        .chain(ws.filter_hidden_rows().iter())
        .chain(ws.row_outline_levels().keys())
        .chain(ws.collapsed_outline_rows().iter())
        .copied()
        .collect();
    all_rows.extend(by_row.keys().copied());
    all_rows.sort_unstable();
    all_rows.dedup();

    for r in all_rows {
        let custom_h = ws.get_row_height_override(r).ok().flatten();
        let miy = match custom_h {
            Some(px) => (row_height_px_to_pt(px) * 20.0).round().clamp(1.0, 65535.0) as u16,
            None => def_twips,
        };
        let row_style = ws.get_row_style_override(r).ok().flatten();
        let ixfe = row_style.unwrap_or(0);
        let mut rflags = ws.get_row_outline_level(r).min(7);
        if ws.collapsed_outline_rows().contains(&r) {
            rflags |= 0x08;
        }
        if ws.is_row_hidden(r).unwrap_or(false) {
            rflags |= 0x10;
        }
        if custom_h.is_some() {
            rflags |= 0x20;
        }
        if row_style.is_some() {
            rflags |= 0x40;
        }
        let mut rh = [0u8; 17]; // 4(rw)+4(ixfe)+2(miyRw)+3(flags)+4(ccolspan=0) per MS-XLSB 2.4.748
        rh[0..4].copy_from_slice(&r.to_le_bytes());
        rh[4..8].copy_from_slice(&ixfe.to_le_bytes());
        rh[8..10].copy_from_slice(&miy.to_le_bytes());
        rh[11] = rflags;
        push_brt(&mut out, 0x0000, &rh); // BrtRowHdr

        if let Some(indices) = by_row.get(&r) {
            for &idx in indices {
                let (coord, style_id, resolved, _, encoded_fmla) = &cells[idx];
                let col_b = (coord.col as u32).to_le_bytes();
                let xf_b = (*style_id as u32).to_le_bytes();

                if let Some(cell_rpn) = encoded_fmla {
                    let fmla = cell_rpn.cell_tokens(BiffVariant::Biff12, *coord);
                    let mut d = Vec::with_capacity(32 + fmla.rgce.len() + fmla.extra.len());
                    d.extend_from_slice(&col_b);
                    d.extend_from_slice(&xf_b);
                    let record = match resolved {
                        CellValue::Text(s) => {
                            push_wide_str(&mut d, s);
                            0x0008 // BrtFmlaString
                        }
                        CellValue::Number(n) => {
                            d.extend_from_slice(&n.to_le_bytes());
                            0x0009 // BrtFmlaNum
                        }
                        CellValue::Bool(b) => {
                            d.push(u8::from(*b));
                            0x000A // BrtFmlaBool
                        }
                        CellValue::Error(e) => {
                            d.push(excel_error_to_code(*e));
                            0x000B // BrtFmlaError
                        }
                        CellValue::Empty => {
                            push_wide_str(&mut d, "");
                            0x0008
                        }
                    };
                    d.extend_from_slice(&0x0002u16.to_le_bytes()); // fCalcOnLoad
                    push_rpn(&mut d, &fmla);
                    if let CellRpn::Array { rpn, last } = cell_rpn {
                        let fixed = ws
                            .get_record(*coord)
                            .is_some_and(|rec| rec.array.get().is_some());
                        if !fixed {
                            push_brt(&mut out, 0x0031, &1u32.to_le_bytes()); // BrtCellMeta: dynamic
                        }
                        push_brt(&mut out, record, &d);
                        let mut a = Vec::with_capacity(32 + rpn.rgce.len() + rpn.extra.len());
                        for edge in [coord.row, last.row, coord.col as u32, last.col as u32] {
                            a.extend_from_slice(&edge.to_le_bytes());
                        }
                        a.push(0);
                        push_rpn(&mut a, rpn);
                        push_brt(&mut out, 0x01AA, &a); // BrtArrFmla
                    } else {
                        push_brt(&mut out, record, &d);
                    }
                    continue;
                }

                match resolved {
                    CellValue::Empty => {
                        let mut d = [0u8; 8];
                        d[0..4].copy_from_slice(&col_b);
                        d[4..8].copy_from_slice(&xf_b);
                        push_brt(&mut out, 0x0001, &d); // BrtCellBlank
                    }
                    CellValue::Number(n) => {
                        let mut d = [0u8; 16];
                        d[0..4].copy_from_slice(&col_b);
                        d[4..8].copy_from_slice(&xf_b);
                        d[8..16].copy_from_slice(&n.to_le_bytes());
                        push_brt(&mut out, 0x0005, &d); // BrtCellReal
                    }
                    CellValue::Bool(b) => {
                        let mut d = [0u8; 9];
                        d[0..4].copy_from_slice(&col_b);
                        d[4..8].copy_from_slice(&xf_b);
                        d[8] = if *b { 1 } else { 0 };
                        push_brt(&mut out, 0x0004, &d); // BrtCellBool
                    }
                    CellValue::Error(e) => {
                        let mut d = [0u8; 9];
                        d[0..4].copy_from_slice(&col_b);
                        d[4..8].copy_from_slice(&xf_b);
                        d[8] = excel_error_to_code(*e);
                        push_brt(&mut out, 0x0003, &d); // BrtCellError
                    }
                    CellValue::Text(txt) => {
                        let isst = sst_index.get(txt).copied().unwrap_or(0);
                        let mut d = [0u8; 12];
                        d[0..4].copy_from_slice(&col_b);
                        d[4..8].copy_from_slice(&xf_b);
                        d[8..12].copy_from_slice(&isst.to_le_bytes());
                        push_brt(&mut out, 0x0007, &d); // BrtCellIsst
                    }
                }
            }
        }
    }
    push_brt(&mut out, 0x0092, &[]); // BrtEndSheetData

    // Sheet protection
    if let Some(sp) = ws.sheet_protection() {
        push_brt(&mut out, 0x0217, &encode_biff12_sheet_protection(sp));
    }

    // Merge cells
    if !ws.merged_ranges().is_empty() {
        push_brt(
            &mut out,
            0x00B1,
            &(ws.merged_ranges().len() as u32).to_le_bytes(),
        );
        for (tl, br) in ws.merged_ranges() {
            let mut m = [0u8; 16];
            m[0..4].copy_from_slice(&tl.row.to_le_bytes());
            m[4..8].copy_from_slice(&br.row.to_le_bytes());
            m[8..12].copy_from_slice(&(tl.col as u32).to_le_bytes());
            m[12..16].copy_from_slice(&(br.col as u32).to_le_bytes());
            push_brt(&mut out, 0x00B0, &m);
        }
        push_brt(&mut out, 0x00B2, &[]);
    }

    // Hyperlinks
    let mut hlinks: Vec<(CellCoord, &CellHyperlink)> =
        ws.hyperlinks().iter().map(|(&c, h)| (c, h)).collect();
    hlinks.sort_by_key(|(c, _)| (c.row, c.col));
    for (coord, link) in hlinks {
        let rid = if !link.target.is_empty() {
            let id = format!("rId{next_rid}");
            next_rid += 1;
            sh_rels.push((
                id.clone(),
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"
                    .to_string(),
                link.target.clone(),
                true,
            ));
            id
        } else {
            String::new()
        };
        let mut hl = Vec::with_capacity(48);
        hl.extend_from_slice(&coord.row.to_le_bytes());
        hl.extend_from_slice(&coord.row.to_le_bytes());
        hl.extend_from_slice(&(coord.col as u32).to_le_bytes());
        hl.extend_from_slice(&(coord.col as u32).to_le_bytes());
        push_wide_str(&mut hl, &rid);
        push_null_wide_str(&mut hl, link.location.as_deref());
        push_null_wide_str(&mut hl, link.tooltip.as_deref());
        push_null_wide_str(&mut hl, link.display.as_deref());
        push_brt(&mut out, 0x01EE, &hl);
    }

    // Print options & margins & page setup
    {
        // Excel always sets this reserved bit. (The one that says "no printer settings" in the
        // page setup below must stay clear: with it Excel ignores the paper size.)
        let mut po = 0x0010u16;
        if ps.options.horizontal_centered {
            po |= 0x0001;
        }
        if ps.options.vertical_centered {
            po |= 0x0002;
        }
        if ps.options.headings {
            po |= 0x0004;
        }
        if ps.options.gridlines {
            po |= 0x0008;
        }
        push_brt(&mut out, 0x01DD, &po.to_le_bytes());

        let mut mg = [0u8; 48];
        mg[0..8].copy_from_slice(&ps.margins.left.to_le_bytes());
        mg[8..16].copy_from_slice(&ps.margins.right.to_le_bytes());
        mg[16..24].copy_from_slice(&ps.margins.top.to_le_bytes());
        mg[24..32].copy_from_slice(&ps.margins.bottom.to_le_bytes());
        mg[32..40].copy_from_slice(&ps.margins.header.to_le_bytes());
        mg[40..48].copy_from_slice(&ps.margins.footer.to_le_bytes());
        push_brt(&mut out, 0x01DC, &mg);

        let mut setup = Vec::with_capacity(38);
        setup.extend_from_slice(&(ps.paper_size.to_typelib_i32().max(1) as u32).to_le_bytes());
        setup.extend_from_slice(&(ps.scale as u32).to_le_bytes());
        setup.extend_from_slice(&(ps.horizontal_dpi.unwrap_or(600)).to_le_bytes());
        setup.extend_from_slice(&(ps.vertical_dpi.unwrap_or(600)).to_le_bytes());
        setup.extend_from_slice(&1u32.to_le_bytes()); // copies
        setup.extend_from_slice(&ps.first_page_number.unwrap_or(1).to_le_bytes());
        setup.extend_from_slice(&(ps.fit_to_width as u32).to_le_bytes());
        setup.extend_from_slice(&(ps.fit_to_height as u32).to_le_bytes());
        let mut sgrbit = 0u16;
        if ps.page_order == PrintOrder::OverThenDown {
            sgrbit |= 0x0001;
        }
        if ps.orientation == PageOrientation::Landscape {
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
            PrintCommentsMode::End => sgrbit |= 0x0020 | 0x0100,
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
        sgrbit |= err_bits << 9;
        setup.extend_from_slice(&sgrbit.to_le_bytes());
        push_null_wide_str(&mut setup, None); // szRelId
        push_brt(&mut out, 0x01DE, &setup);

        if !ps.header_footer.is_default() {
            let hf = &ps.header_footer;
            let mut hfb = Vec::with_capacity(64);
            let mut hflags = 0u16;
            if hf.different_odd_even {
                hflags |= 0x0001;
            }
            if hf.different_first {
                hflags |= 0x0002;
            }
            if hf.scale_with_doc {
                hflags |= 0x0004;
            }
            if hf.align_with_margins {
                hflags |= 0x0008;
            }
            hfb.extend_from_slice(&hflags.to_le_bytes());
            fn opt_str(s: &str) -> Option<&str> {
                (!s.is_empty()).then_some(s)
            }
            push_null_wide_str(&mut hfb, opt_str(&hf.odd_header));
            push_null_wide_str(&mut hfb, opt_str(&hf.odd_footer));
            push_null_wide_str(&mut hfb, opt_str(&hf.even_header));
            push_null_wide_str(&mut hfb, opt_str(&hf.even_footer));
            push_null_wide_str(&mut hfb, opt_str(&hf.first_header));
            push_null_wide_str(&mut hfb, opt_str(&hf.first_footer));
            push_brt(&mut out, 0x01DF, &hfb); // BrtBeginHeaderFooter
            push_brt(&mut out, 0x01E0, &[]); // BrtEndHeaderFooter: Excel refuses the file without it
        }
    }

    // Manual page breaks
    if !ws.manual_row_breaks().is_empty() {
        let mut hdr = [0u8; 8];
        let cnt = ws.manual_row_breaks().len() as u32;
        hdr[0..4].copy_from_slice(&cnt.to_le_bytes());
        hdr[4..8].copy_from_slice(&cnt.to_le_bytes());
        push_brt(&mut out, 0x0188, &hdr);
        for &r in ws.manual_row_breaks() {
            let mut brk = [0u8; 20];
            brk[0..4].copy_from_slice(&r.to_le_bytes());
            brk[8..12].copy_from_slice(&16383u32.to_le_bytes());
            brk[12..16].copy_from_slice(&1u32.to_le_bytes());
            push_brt(&mut out, 0x018C, &brk);
        }
        push_brt(&mut out, 0x0189, &[]);
    }
    if !ws.manual_col_breaks().is_empty() {
        let mut hdr = [0u8; 8];
        let cnt = ws.manual_col_breaks().len() as u32;
        hdr[0..4].copy_from_slice(&cnt.to_le_bytes());
        hdr[4..8].copy_from_slice(&cnt.to_le_bytes());
        push_brt(&mut out, 0x018A, &hdr);
        for &c in ws.manual_col_breaks() {
            let mut brk = [0u8; 20];
            brk[0..4].copy_from_slice(&(c as u32).to_le_bytes());
            brk[8..12].copy_from_slice(&1048575u32.to_le_bytes());
            brk[12..16].copy_from_slice(&1u32.to_le_bytes());
            push_brt(&mut out, 0x018C, &brk);
        }
        push_brt(&mut out, 0x018B, &[]);
    }

    if let Some(c_rel_target) = has_comments {
        let rid = format!("rId{next_rid}");
        sh_rels.push((
            rid,
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
                .to_string(),
            c_rel_target.to_string(),
            false,
        ));
    }

    push_brt(&mut out, 0x0082, &[]); // BrtEndSheet
    let _ = wb;
    (out, sh_rels)
}

/// Serializes a [`Workbook`] into an unencrypted `.xlsb` (BIFF12 ZIP) byte vector, or into an
/// MS-OFFCRYPTO Agile AES-256-CBC OLE2 container when `password` is `Some(non_empty)`.
pub fn write_xlsb_bytes(wb: &Workbook, password: Option<&str>) -> Result<Vec<u8>, GridError> {
    let sheet_names: Vec<String> = wb.sheet_names().into_iter().map(str::to_string).collect();
    if sheet_names.is_empty() {
        return Err(GridError::Ooxml(
            "cannot write .xlsb with zero worksheets".into(),
        ));
    }

    // 1. Encode formulas & defined names + intern SST strings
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

    let mut enc_ctx = EncodeRpnContext::new(BiffVariant::Biff12, &sheet_names, &rpn_names);
    enc_ctx.intern_self_sheet(0);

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

    type SheetCellVec = Vec<(CellCoord, u16, CellValue, Option<String>, Option<CellRpn>)>;
    let mut per_sheet_cells: Vec<SheetCellVec> = Vec::with_capacity(wb.sheet_count());
    let range_names = range_names(wb);
    for s_idx in 0..wb.sheet_count() {
        let ws = wb.sheet_by_index(s_idx);
        enc_ctx.default_sheet = Some(s_idx);
        let mut cells: SheetCellVec = Vec::new();
        for (coord, rec) in ws.iter_records() {
            let xf_idx = rec.style_id as u16;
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
                    total_sst_refs = total_sst_refs.saturating_add(1);
                    if !sst_index.contains_key(txt) {
                        let id = sst_strings.len() as u32;
                        sst_strings.push(txt.clone());
                        sst_index.insert(txt.clone(), id);
                    }
                }
            }
            cells.push((coord, xf_idx, resolved, rec.formula.clone(), encoded_fmla));
        }
        cells.sort_by_key(|(c, ..)| (c.row, c.col));
        per_sheet_cells.push(cells);
    }

    // 2. Build xl/workbook.bin + rels
    let mut wb_bin = Vec::with_capacity(2048);
    push_brt(&mut wb_bin, 0x0083, &[]); // BrtBeginBook

    {
        let mut wbp = Vec::with_capacity(12);
        wbp.extend_from_slice(&(if wb.options().date_1904 { 1u32 } else { 0u32 }).to_le_bytes());
        wbp.extend_from_slice(&0u32.to_le_bytes());
        push_wide_str(&mut wbp, "");
        push_brt(&mut wb_bin, 0x0099, &wbp); // BrtWbProp
    }

    if let Some(wp) = wb.workbook_protection() {
        let mut bp = [0u8; 6];
        if let Some(crate::grid::PasswordVerifier::LegacyXor { hash }) = wp.password_verifier {
            bp[0..2].copy_from_slice(&hash.to_le_bytes());
        }
        if let Some(crate::grid::PasswordVerifier::LegacyXor { hash }) =
            wp.revisions_password_verifier
        {
            bp[2..4].copy_from_slice(&hash.to_le_bytes());
        }
        let mut flags = 0u16;
        if wp.lock_structure {
            flags |= 0x0001;
        }
        if wp.lock_windows {
            flags |= 0x0002;
        }
        bp[4..6].copy_from_slice(&flags.to_le_bytes());
        push_brt(&mut wb_bin, 0x0216, &bp);
    }

    if let Some(fs) = wb.file_sharing() {
        let mut fsp = Vec::with_capacity(16);
        let flags: u16 = if fs.read_only_recommended { 1 } else { 0 };
        fsp.extend_from_slice(&flags.to_le_bytes());
        let hash = match fs.password_verifier {
            Some(crate::grid::PasswordVerifier::LegacyXor { hash }) => hash,
            _ => 0,
        };
        fsp.extend_from_slice(&hash.to_le_bytes());
        push_null_wide_str(&mut fsp, fs.user_name.as_deref());
        push_brt(&mut wb_bin, 0x0224, &fsp);
    }

    push_brt(&mut wb_bin, 0x0087, &[]); // BrtBeginBookViews
    {
        let mut bv = [0u8; 29];
        bv[8..12].copy_from_slice(&0x3800u32.to_le_bytes());
        bv[12..16].copy_from_slice(&0x2000u32.to_le_bytes());
        bv[16..20].copy_from_slice(&600u32.to_le_bytes());
        bv[28] = 0x38; // fHScroll | fVScroll | fTabs
        push_brt(&mut wb_bin, 0x009E, &bv); // BrtBookView
    }
    push_brt(&mut wb_bin, 0x0088, &[]); // BrtEndBookViews

    push_brt(&mut wb_bin, 0x008F, &[]); // BrtBeginBundleShs
    let mut wb_rels: Vec<(String, String, String, bool)> = Vec::new();
    for s_idx in 0..wb.sheet_count() {
        let ws = wb.sheet_by_index(s_idx);
        let rid = format!("rId{}", s_idx + 1);
        wb_rels.push((
            rid.clone(),
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"
                .to_string(),
            format!("worksheets/sheet{}.bin", s_idx + 1),
            false,
        ));
        let mut bsh = Vec::with_capacity(32);
        let state = match ws.visibility() {
            SheetVisibility::Visible => 0u32,
            SheetVisibility::Hidden => 1u32,
            SheetVisibility::VeryHidden => 2u32,
        };
        bsh.extend_from_slice(&state.to_le_bytes());
        bsh.extend_from_slice(&((s_idx + 1) as u32).to_le_bytes());
        push_null_wide_str(&mut bsh, Some(&rid));
        push_wide_str(&mut bsh, ws.name());
        push_brt(&mut wb_bin, 0x009C, &bsh); // BrtBundleSh
    }
    push_brt(&mut wb_bin, 0x0090, &[]); // BrtEndBundleShs

    // BrtBeginExternals
    push_brt(&mut wb_bin, 0x0161, &[]);
    push_brt(&mut wb_bin, 0x0165, &[]); // BrtSupSelf (0B per MS-XLSB)
    if enc_ctx.addin_ixti.is_some() {
        push_brt(&mut wb_bin, 0x0163, &[]); // BrtSupAddin
        for addin_nm in &enc_ctx.addin_names {
            let mut en = Vec::with_capacity(16 + addin_nm.len() * 2);
            en.extend_from_slice(&0u32.to_le_bytes());
            push_wide_str(&mut en, addin_nm);
            push_wide_str(&mut en, "");
            push_brt(&mut wb_bin, 0x0168, &en); // BrtExternName
        }
    }
    {
        let mut xti = Vec::with_capacity(4 + enc_ctx.extern_sheets.len() * 12);
        xti.extend_from_slice(&(enc_ctx.extern_sheets.len() as u32).to_le_bytes());
        for r in &enc_ctx.extern_sheets {
            match *r {
                ExternSheetRef::SelfSheet(s) => {
                    xti.extend_from_slice(&0u32.to_le_bytes());
                    xti.extend_from_slice(&(s as i32).to_le_bytes());
                    xti.extend_from_slice(&(s as i32).to_le_bytes());
                }
                ExternSheetRef::SelfSheetRange(s0, s1) => {
                    xti.extend_from_slice(&0u32.to_le_bytes());
                    xti.extend_from_slice(&(s0 as i32).to_le_bytes());
                    xti.extend_from_slice(&(s1 as i32).to_le_bytes());
                }
                ExternSheetRef::ExternalSheet { .. } => {
                    xti.extend_from_slice(&1u32.to_le_bytes());
                    xti.extend_from_slice(&(-2i32).to_le_bytes());
                    xti.extend_from_slice(&(-2i32).to_le_bytes());
                }
                ExternSheetRef::Invalid => {
                    xti.extend_from_slice(&0u32.to_le_bytes());
                    xti.extend_from_slice(&(-1i32).to_le_bytes());
                    xti.extend_from_slice(&(-1i32).to_le_bytes());
                }
            }
        }
        push_brt(&mut wb_bin, 0x016A, &xti); // BrtXti
    }
    push_brt(&mut wb_bin, 0x0162, &[]); // BrtEndExternals

    // Defined names (BrtName 0x0027)
    for (dn, fmla) in &encoded_names {
        let rgce = &fmla.rgce;
        let extra = &fmla.extra;
        let mut flags = 0u32;
        if dn.hidden {
            flags |= 0x0001;
        }
        let raw_name = if let Some(stripped) = dn.name.strip_prefix("_xlnm.") {
            flags |= 0x0020;
            stripped
        } else if biff8_builtin_code(&dn.name).is_some() {
            flags |= 0x0020;
            dn.name.as_str()
        } else {
            dn.name.as_str()
        };
        let itab = dn
            .scope
            .as_deref()
            .and_then(|s| wb.sheet_index(s))
            .map(|i| i as u32)
            .unwrap_or(0xFFFF_FFFF);
        let mut nm = Vec::with_capacity(32 + raw_name.len() * 2 + rgce.len() + extra.len());
        nm.extend_from_slice(&flags.to_le_bytes());
        nm.push(0); // chKey
        nm.extend_from_slice(&itab.to_le_bytes());
        push_wide_str(&mut nm, raw_name);
        nm.extend_from_slice(&(rgce.len() as u32).to_le_bytes());
        nm.extend_from_slice(rgce);
        nm.extend_from_slice(&(extra.len() as u32).to_le_bytes()); // cbExtra
        nm.extend_from_slice(extra);
        push_null_wide_str(&mut nm, None);
        push_brt(&mut wb_bin, 0x0027, &nm);
    }

    // Hidden names behind functions newer than the format and behind LET/LAMBDA names
    for name in &enc_ctx.compat_names {
        if EncodeRpnContext::is_unknown_name(name) {
            let mut nm = vec![0u8; 5]; // flags, chKey
            nm.extend_from_slice(&u32::MAX.to_le_bytes()); // whole workbook
            push_wide_str(&mut nm, name);
            nm.extend_from_slice(&[0u8; 8]); // no formula
            push_null_wide_str(&mut nm, None);
            push_brt(&mut wb_bin, 0x0027, &nm);
            continue;
        }
        let flags: u32 = if name.starts_with("_xlpm.") {
            0x0002_0019
        } else {
            0x0002_000B
        };
        let mut nm = Vec::with_capacity(48 + name.len() * 2);
        nm.extend_from_slice(&flags.to_le_bytes());
        nm.push(0); // chKey
        nm.extend_from_slice(&u32::MAX.to_le_bytes()); // whole workbook
        push_wide_str(&mut nm, name);
        nm.extend_from_slice(&2u32.to_le_bytes());
        nm.extend_from_slice(&[0x1C, 0x1D]); // #NAME?
        nm.extend_from_slice(&0u32.to_le_bytes());
        for _ in 0..5 {
            push_null_wide_str(&mut nm, None); // comment, menu, description, help, status bar
        }
        push_brt(&mut wb_bin, 0x0027, &nm);
    }

    // BrtCalcProp (0x009D)
    {
        let mut cp = [0u8; 26];
        cp[0..4].copy_from_slice(&145621u32.to_le_bytes());
        let mode: u32 = if wb.options().calc_mode == CalcMode::Manual {
            0
        } else {
            1
        };
        cp[4..8].copy_from_slice(&mode.to_le_bytes());
        cp[8..12].copy_from_slice(&100u32.to_le_bytes());
        cp[12..20].copy_from_slice(&0.001f64.to_le_bytes());
        cp[24..26].copy_from_slice(&0x0033u16.to_le_bytes());
        push_brt(&mut wb_bin, 0x009D, &cp);
    }
    push_brt(&mut wb_bin, 0x0084, &[]); // BrtEndBook

    let styles_bin = build_styles_bin(wb);
    let styles_rid = format!("rId{}", wb_rels.len() + 1);
    wb_rels.push((
        styles_rid,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles".to_string(),
        "styles.bin".to_string(),
        false,
    ));

    let sst_bin =
        (!sst_strings.is_empty()).then(|| build_shared_strings_bin(&sst_strings, total_sst_refs));
    if sst_bin.is_some() {
        let sst_rid = format!("rId{}", wb_rels.len() + 1);
        wb_rels.push((
            sst_rid,
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings"
                .to_string(),
            "sharedStrings.bin".to_string(),
            false,
        ));
    }

    let has_arrays = per_sheet_cells
        .iter()
        .flatten()
        .any(|(.., rpn)| matches!(rpn, Some(CellRpn::Array { .. })));
    if has_arrays {
        wb_rels.push((
            format!("rId{}", wb_rels.len() + 1),
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata"
                .to_string(),
            "metadata.bin".to_string(),
            false,
        ));
    }

    // 3. Assemble ZIP container
    let mut zip_buf = Cursor::new(Vec::with_capacity(8192));
    {
        let mut zw = ZipWriter::new(&mut zip_buf);
        let opts =
            SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);

        let mut ct = String::from(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="bin" ContentType="application/vnd.ms-excel.sheet.binary.macroEnabled.main"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/styles.bin" ContentType="application/vnd.ms-excel.styles"/>"#,
        );
        if sst_bin.is_some() {
            ct.push_str(
                r#"<Override PartName="/xl/sharedStrings.bin" ContentType="application/vnd.ms-excel.sharedStrings"/>"#,
            );
        }
        let mut comment_parts: Vec<(String, Vec<u8>)> = Vec::new();
        for s_idx in 0..wb.sheet_count() {
            ct.push_str(&format!(
                r#"<Override PartName="/xl/worksheets/sheet{}.bin" ContentType="application/vnd.ms-excel.worksheet"/>"#,
                s_idx + 1
            ));
            if let Some(c_bin) = build_comments_bin(wb.sheet_by_index(s_idx)) {
                let c_part = format!("xl/comments{}.bin", s_idx + 1);
                ct.push_str(&format!(
                    r#"<Override PartName="/{c_part}" ContentType="application/vnd.ms-excel.comments"/>"#,
                ));
                comment_parts.push((c_part, c_bin));
            }
        }
        if has_arrays {
            ct.push_str(
                r#"<Override PartName="/xl/metadata.bin" ContentType="application/vnd.ms-excel.sheetMetadata"/>"#,
            );
        }
        ct.push_str(
            r#"<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>"#,
        );
        ct.push_str("</Types>");

        let mut write_part = |path: &str, data: &[u8]| -> Result<(), GridError> {
            zw.start_file(path, opts)
                .map_err(|e| GridError::Ooxml(format!("ZIP start '{path}': {e}")))?;
            zw.write_all(data).map_err(|e| GridError::Io(e.to_string()))
        };

        write_part("[Content_Types].xml", ct.as_bytes())?;
        write_part(
            "_rels/.rels",
            &build_rels_xml(&[
                (
                    "rId1".to_string(),
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"
                        .to_string(),
                    "xl/workbook.bin".to_string(),
                    false,
                ),
                (
                    "rId2".to_string(),
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties"
                        .to_string(),
                    "docProps/app.xml".to_string(),
                    false,
                ),
            ]),
        )?;
        write_part("docProps/app.xml", APP_PROPS.as_bytes())?;
        if has_arrays {
            write_part("xl/metadata.bin", DYNAMIC_ARRAY_METADATA)?;
        }
        write_part("xl/workbook.bin", &wb_bin)?;
        write_part("xl/_rels/workbook.bin.rels", &build_rels_xml(&wb_rels))?;
        write_part("xl/styles.bin", &styles_bin)?;
        if let Some(sb) = &sst_bin {
            write_part("xl/sharedStrings.bin", sb)?;
        }

        let comment_lookup: HashMap<usize, String> = comment_parts
            .iter()
            .filter_map(|(p, _)| {
                let stem = p.strip_prefix("xl/comments")?.strip_suffix(".bin")?;
                let num = stem.parse::<usize>().ok()?;
                Some((num - 1, format!("../comments{num}.bin")))
            })
            .collect();

        for (s_idx, sheet_cells) in per_sheet_cells.iter().enumerate() {
            let ws = wb.sheet_by_index(s_idx);
            let c_rel = comment_lookup.get(&s_idx).map(String::as_str);
            let (sh_bin, sh_rels) =
                build_sheet_bin_and_rels(wb, ws, s_idx, sheet_cells, &sst_index, c_rel);
            write_part(&format!("xl/worksheets/sheet{}.bin", s_idx + 1), &sh_bin)?;
            if !sh_rels.is_empty() {
                write_part(
                    &format!("xl/worksheets/_rels/sheet{}.bin.rels", s_idx + 1),
                    &build_rels_xml(&sh_rels),
                )?;
            }
        }
        for (c_part, c_bin) in &comment_parts {
            write_part(c_part, c_bin)?;
        }

        zw.finish()
            .map_err(|e| GridError::Ooxml(format!("ZIP finish .xlsb: {e}")))?;
    }

    let plain = zip_buf.into_inner();
    match password.filter(|p| !p.is_empty()) {
        Some(pw) => crate::crypto::encrypt_offcrypto_agile_xlsx(&plain, pw),
        None => Ok(plain),
    }
}

fn push_rpn(out: &mut Vec<u8>, rpn: &EncodedRpn) {
    for part in [&rpn.rgce, &rpn.extra] {
        out.extend_from_slice(&(part.len() as u32).to_le_bytes());
        out.extend_from_slice(part);
    }
}

/// Writes a [`Workbook`] to disk as `.xlsb` (BIFF12 ZIP, optionally MS-OFFCRYPTO encrypted).
pub fn write_xlsb_path(
    wb: &Workbook,
    path: &Path,
    password: Option<&str>,
) -> Result<(), GridError> {
    let bytes = write_xlsb_bytes(wb, password)?;
    crate::safe_write::write_file(path, &bytes)?;
    Ok(())
}
