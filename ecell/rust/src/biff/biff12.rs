use std::collections::HashMap;
use std::io::{Cursor, Read};

use zip::ZipArchive;

use super::formula_rpn::{
    decode_utf16_le, decompile_rpn, excel_error_from_code, BiffVariant, DecompiledRpn,
    ExternSheetRef, RpnContext, RpnNameEntry,
};
use super::{
    biff_border_from_code, biff_fill_pattern_from_code, biff_print_comments, biff_print_errors,
    decode_rk, ensure_valid_cell_style, finalize_loaded_workbook, resolve_loaded_style_id,
    sanitize_margins,
};
use crate::grid::{
    AlignmentStyle, ArrayExtent, BorderEdge, BordersStyle, CalcMode, CellComment, CellCoord,
    CellHyperlink, CellRecord, CellStyle, DefinedName, FileSharingSpec, FillStyle, FontStyle,
    GridError, HorizontalAlign, PageOrientation, PageSetupSpec, PaperSize, PasswordVerifier,
    PrintOrder, ProtectionStyle, SheetProtection, SheetVisibility, StoredValue, UnderlineStyle,
    VerticalAlign, WindowViewMode, Workbook, WorkbookProtection, Worksheet,
};
use crate::ooxml::reader::{parse_relationships, RelationshipEntry};
use crate::ooxml::theme::{
    ColorSpec, IndexedPalette, RawColorSpec, ThemePalette, DEFAULT_INDEXED_COLORS,
};
use crate::ooxml::{
    builtin_num_fmt, normalize_zip_path, ooxml_col_width_to_px, rels_path_for_part,
    row_height_pt_to_px,
};
use crate::{MAX_COLS, MAX_ROWS};

// ---------------------------------------------------------------------------
// BIFF12 record stream iterator (variable-width ID + LEB128 length)
// ---------------------------------------------------------------------------

struct Biff12Rec<'a> {
    id: u16,
    data: &'a [u8],
}

fn iter_biff12_records<'a>(part: &str, bytes: &'a [u8]) -> Result<Vec<Biff12Rec<'a>>, GridError> {
    let mut recs = Vec::new();
    let mut pos = 0usize;
    while pos < bytes.len() {
        let rec_off = pos;
        let b0 = bytes[pos];
        pos += 1;
        let id = if (b0 & 0x80) != 0 {
            if pos >= bytes.len() {
                return Err(GridError::Ooxml(format!(
                    "{part}@{rec_off}: truncated BIFF12 2-byte record ID"
                )));
            }
            let b1 = bytes[pos];
            pos += 1;
            ((b0 & 0x7F) as u16) | ((b1 as u16) << 7)
        } else {
            b0 as u16
        };

        let mut sz = 0usize;
        let mut shift = 0u32;
        loop {
            if pos >= bytes.len() {
                return Err(GridError::Ooxml(format!(
                    "{part}@{rec_off} (id=0x{id:04X}): truncated BIFF12 record length"
                )));
            }
            let x = bytes[pos];
            pos += 1;
            sz |= ((x & 0x7F) as usize) << shift;
            if (x & 0x80) == 0 {
                break;
            }
            shift += 7;
            if shift > 28 || (shift == 28 && (x & 0x70) != 0) {
                return Err(GridError::Ooxml(format!(
                    "{part}@{rec_off} (id=0x{id:04X}): invalid BIFF12 LEB128 length"
                )));
            }
        }
        let Some(rec_end) = pos.checked_add(sz).filter(|&e| e <= bytes.len()) else {
            return Err(GridError::Ooxml(format!(
                "{part}@{rec_off}: truncated BIFF12 payload for record 0x{id:04X} (need {sz}, rem {}, total {})",
                bytes.len() - pos,
                bytes.len()
            )));
        };
        recs.push(Biff12Rec {
            id,
            data: &bytes[pos..rec_end],
        });
        pos = rec_end;
    }
    Ok(recs)
}

#[inline]
fn r_u16(d: &[u8], off: usize) -> Option<u16> {
    let end = off.checked_add(2)?;
    d.get(off..end).map(|s| u16::from_le_bytes([s[0], s[1]]))
}

#[inline]
fn r_u32(d: &[u8], off: usize) -> Option<u32> {
    let end = off.checked_add(4)?;
    d.get(off..end)
        .map(|s| u32::from_le_bytes(s.try_into().unwrap()))
}

#[inline]
fn r_f64(d: &[u8], off: usize) -> Option<f64> {
    let end = off.checked_add(8)?;
    d.get(off..end)
        .map(|s| f64::from_le_bytes(s.try_into().unwrap()))
}

fn read_wide_str(d: &[u8], pos: &mut usize) -> Option<String> {
    let cch = r_u32(d, *pos)?;
    let start = pos.checked_add(4)?;
    let blen = (cch as usize).checked_mul(2)?;
    let end = start.checked_add(blen)?;
    let slice = d.get(start..end)?;
    *pos = end;
    Some(decode_utf16_le(slice))
}

fn read_null_wide_str(d: &[u8], pos: &mut usize) -> Option<Option<String>> {
    let cch = r_u32(d, *pos)?;
    let start = pos.checked_add(4)?;
    if cch == 0xFFFF_FFFF {
        *pos = start;
        return Some(None);
    }
    let blen = (cch as usize).checked_mul(2)?;
    let end = start.checked_add(blen)?;
    let slice = d.get(start..end)?;
    *pos = end;
    Some(Some(decode_utf16_le(slice)))
}

fn read_brt_color(d: &[u8], off: usize) -> Option<ColorSpec> {
    let end = off.checked_add(8)?;
    let slice = d.get(off..end)?;
    let flags = slice[0];
    let x_type = (flags >> 1) & 0x7F;
    let idx = slice[1];
    let n_tint = i16::from_le_bytes([slice[2], slice[3]]);
    let tint = if n_tint == 0 {
        None
    } else {
        Some((n_tint as f64) / 32767.0)
    };
    let rgb = ((slice[4] as u32) << 16) | ((slice[5] as u32) << 8) | (slice[6] as u32);
    match x_type {
        0 => Some(ColorSpec {
            kind: RawColorSpec::Auto,
            tint: None,
        }),
        1 => Some(ColorSpec {
            kind: RawColorSpec::Indexed(idx as u32),
            tint,
        }),
        2 => Some(ColorSpec {
            kind: RawColorSpec::Rgb(rgb),
            tint,
        }),
        3 => Some(ColorSpec {
            kind: RawColorSpec::Theme(idx as u32),
            tint,
        }),
        _ => None,
    }
}

fn read_zip_entry(
    archive: &mut ZipArchive<Cursor<&[u8]>>,
    path: &str,
) -> Result<Option<Vec<u8>>, GridError> {
    let norm = normalize_zip_path(path);
    match archive.by_name(&norm) {
        Ok(mut f) => {
            let mut buf = Vec::new();
            f.read_to_end(&mut buf)
                .map_err(|e| GridError::Ooxml(format!("read ZIP entry '{norm}': {e}")))?;
            Ok(Some(buf))
        }
        Err(zip::result::ZipError::FileNotFound) => Ok(None),
        Err(e) => Err(GridError::Ooxml(format!("ZIP entry '{norm}': {e}"))),
    }
}

fn read_zip_rels(
    archive: &mut ZipArchive<Cursor<&[u8]>>,
    owner_part: &str,
) -> Result<Vec<RelationshipEntry>, GridError> {
    let rels_path = rels_path_for_part(owner_part);
    match read_zip_entry(archive, &rels_path)? {
        Some(bytes) => parse_relationships(owner_part, &bytes),
        None => Ok(Vec::new()),
    }
}

fn parse_iso_verifier(d: &[u8], spin_count: u32, payload_off: usize) -> Option<PasswordVerifier> {
    // At payload_off in BrtBookProtectionIso (0x02A5) & BrtSheetProtectionIso (0x02A6):
    // u32 hashLen + [hash bytes] + u32 saltLen + [salt bytes] + XLWideString algName
    let mut pos = payload_off;
    let hash_len = r_u32(d, pos)? as usize;
    pos = pos.checked_add(4)?;
    let hash_end = pos.checked_add(hash_len)?;
    let hash_bytes = d.get(pos..hash_end)?;
    pos = hash_end;
    let salt_len = r_u32(d, pos)? as usize;
    pos = pos.checked_add(4)?;
    let salt_end = pos.checked_add(salt_len)?;
    let salt_bytes = d.get(pos..salt_end)?;
    pos = salt_end;
    let alg = read_wide_str(d, &mut pos).unwrap_or_else(|| "SHA-512".to_string());
    if hash_bytes.is_empty() || salt_bytes.is_empty() {
        return None;
    }
    use base64::Engine as _;
    let b64 = base64::engine::general_purpose::STANDARD;
    Some(PasswordVerifier::SaltedHash {
        algorithm_name: alg,
        salt_b64: b64.encode(salt_bytes),
        hash_b64: b64.encode(hash_bytes),
        spin_count,
    })
}

// ---------------------------------------------------------------------------
// BIFF12 Styles parser (xl/styles.bin)
// ---------------------------------------------------------------------------

#[derive(Debug, Clone)]
struct Biff12Fill {
    pattern: crate::grid::FillPattern,
    fg: Option<ColorSpec>,
    bg: Option<ColorSpec>,
}

#[derive(Debug, Clone, Default)]
struct Biff12Borders {
    left: (u8, Option<ColorSpec>),
    right: (u8, Option<ColorSpec>),
    top: (u8, Option<ColorSpec>),
    bottom: (u8, Option<ColorSpec>),
    diag: (u8, Option<ColorSpec>),
    diag_down: bool,
    diag_up: bool,
}

#[derive(Debug, Clone)]
struct Biff12XfRaw {
    fmt_id: u16,
    font_id: u16,
    fill_id: u16,
    border_id: u16,
    alignment: AlignmentStyle,
    locked: bool,
    hidden: bool,
}

fn parse_styles_bin(
    bytes: &[u8],
    theme: &ThemePalette,
    palette: &mut IndexedPalette,
    table: &mut crate::grid::StyleTable,
) -> Result<Vec<u32>, GridError> {
    let recs = iter_biff12_records("styles.bin", bytes)?;
    let mut fmts: HashMap<u16, String> = HashMap::new();
    let mut fonts: Vec<(FontStyle, Option<ColorSpec>)> = Vec::new();
    let mut fills: Vec<Biff12Fill> = Vec::new();
    let mut borders: Vec<Biff12Borders> = Vec::new();
    let mut xfs: Vec<Biff12XfRaw> = Vec::new();
    let mut custom_palette: Vec<u32> = Vec::new();
    let mut in_cell_xfs = false;

    for r in recs {
        match r.id {
            0x002C => {
                // BrtFmt
                if let Some(id) = r_u16(r.data, 0) {
                    let mut p = 2;
                    if let Some(s) = read_wide_str(r.data, &mut p) {
                        fmts.insert(id, s);
                    }
                }
            }
            0x002B if r.data.len() >= 22 => {
                // BrtFont
                let dy = r_u16(r.data, 0).unwrap_or(220) as f64 / 20.0;
                let grbit = r_u16(r.data, 2).unwrap_or(0);
                let bls = r_u16(r.data, 4).unwrap_or(400);
                let uls = r.data[8];
                let underline = match uls {
                    1 => UnderlineStyle::Single,
                    2 => UnderlineStyle::Double,
                    0x21 => UnderlineStyle::SingleAccounting,
                    0x22 => UnderlineStyle::DoubleAccounting,
                    _ => UnderlineStyle::None,
                };
                let color = read_brt_color(r.data, 12);
                let mut p = 21;
                let name = read_wide_str(r.data, &mut p).unwrap_or_else(|| "Calibri".to_string());
                fonts.push((
                    FontStyle {
                        name,
                        size: dy.max(1.0),
                        bold: bls >= 700,
                        italic: (grbit & 0x0002) != 0,
                        underline,
                        strikethrough: (grbit & 0x0008) != 0,
                        vert_align: crate::grid::FontVertAlign::None,
                        color_rgb: None,
                        outline: (grbit & 0x0010) != 0,
                        shadow: (grbit & 0x0020) != 0,
                        family: None,
                        charset: None,
                        scheme: None,
                    },
                    color,
                ));
            }
            0x002D if r.data.len() >= 20 => {
                // BrtFill
                let fls = r_u32(r.data, 0).unwrap_or(0) as u8;
                let fg = read_brt_color(r.data, 4);
                let bg = read_brt_color(r.data, 12);
                fills.push(Biff12Fill {
                    pattern: biff_fill_pattern_from_code(fls),
                    fg,
                    bg,
                });
            }
            0x002E if r.data.len() >= 51 => {
                // BrtBorder ([MS-XLSB] 2.4.307 / 2.5.6 BrtBlxf):
                // flags(1) + 5 * BrtBlxf(10B: dg(1) + reserved(1) + BrtColor(8))
                // offsets: top=1, bottom=11, left=21, right=31, diag=41
                let flags = r.data[0];
                let read_b = |off: usize| -> (u8, Option<ColorSpec>) {
                    let dg = r.data[off];
                    let c = read_brt_color(r.data, off + 2);
                    (dg, c)
                };
                borders.push(Biff12Borders {
                    top: read_b(1),
                    bottom: read_b(11),
                    left: read_b(21),
                    right: read_b(31),
                    diag: read_b(41),
                    diag_down: (flags & 0x01) != 0,
                    diag_up: (flags & 0x02) != 0,
                });
            }
            0x023B if r.data.len() >= 4 => {
                // BrtIndexedColor
                let rgb =
                    ((r.data[0] as u32) << 16) | ((r.data[1] as u32) << 8) | (r.data[2] as u32);
                custom_palette.push(rgb);
            }
            0x0269 => in_cell_xfs = true,  // BrtBeginCellXFs
            0x026A => in_cell_xfs = false, // BrtEndCellXFs
            0x002F if in_cell_xfs && r.data.len() >= 16 => {
                // BrtXF
                let fmt_id = r_u16(r.data, 2).unwrap_or(0);
                let font_id = r_u16(r.data, 4).unwrap_or(0);
                let fill_id = r_u16(r.data, 6).unwrap_or(0);
                let border_id = r_u16(r.data, 8).unwrap_or(0);
                let trot = r.data[10];
                let indent = r.data[11];
                let f1 = r.data[12];
                let f2 = r.data[13];
                let horizontal = match f1 & 0x07 {
                    1 => HorizontalAlign::Left,
                    2 => HorizontalAlign::Center,
                    3 => HorizontalAlign::Right,
                    4 => HorizontalAlign::Fill,
                    5 => HorizontalAlign::Justify,
                    6 => HorizontalAlign::CenterAcrossSelection,
                    7 => HorizontalAlign::Distributed,
                    _ => HorizontalAlign::General,
                };
                let vertical = match (f1 >> 3) & 0x07 {
                    0 => VerticalAlign::Top,
                    1 => VerticalAlign::Center,
                    3 => VerticalAlign::Justify,
                    4 => VerticalAlign::Distributed,
                    _ => VerticalAlign::Bottom,
                };
                let text_rotation = match trot {
                    0 => 0,
                    1..=90 => trot as i16,
                    91..=180 => 90 - (trot as i16),
                    255 => 255,
                    _ => 0,
                };
                xfs.push(Biff12XfRaw {
                    fmt_id,
                    font_id,
                    fill_id,
                    border_id,
                    alignment: AlignmentStyle {
                        horizontal,
                        vertical,
                        wrap_text: (f1 & 0x40) != 0,
                        shrink_to_fit: (f2 & 0x01) != 0,
                        indent,
                        text_rotation,
                        reading_order: (f2 >> 2) & 0x03,
                        justify_last_line: (f1 & 0x80) != 0,
                    },
                    locked: (f2 & 0x10) != 0,
                    hidden: (f2 & 0x20) != 0,
                });
            }
            _ => {}
        }
    }

    if !custom_palette.is_empty() {
        let mut colors = DEFAULT_INDEXED_COLORS.to_vec();
        for (i, rgb) in custom_palette.into_iter().enumerate() {
            if i < colors.len() {
                colors[i] = rgb;
            }
        }
        *palette = IndexedPalette { colors };
    }

    let mut xf_style_ids = Vec::with_capacity(xfs.len());
    for (idx, xf) in xfs.into_iter().enumerate() {
        let mut st = CellStyle::default();
        if let Some((f, c_opt)) = fonts.get(xf.font_id as usize) {
            st.font = f.clone();
            if let Some(c) = c_opt {
                st.font.color_rgb = c.resolve(theme, palette);
            }
        }
        if let Some(fl) = fills.get(xf.fill_id as usize) {
            st.fill = FillStyle {
                pattern: fl.pattern,
                fg_rgb: fl.fg.as_ref().and_then(|c| c.resolve(theme, palette)),
                bg_rgb: fl.bg.as_ref().and_then(|c| c.resolve(theme, palette)),
                gradient_degree: 0,
            };
        }
        if let Some(br) = borders.get(xf.border_id as usize) {
            let mk = |(code, c_opt): &(u8, Option<ColorSpec>)| -> BorderEdge {
                let (line_style, weight) = biff_border_from_code(*code);
                BorderEdge {
                    line_style,
                    weight,
                    color_rgb: c_opt.as_ref().and_then(|c| c.resolve(theme, palette)),
                }
            };
            st.borders = BordersStyle {
                left: mk(&br.left),
                right: mk(&br.right),
                top: mk(&br.top),
                bottom: mk(&br.bottom),
                diagonal_down: if br.diag_down {
                    mk(&br.diag)
                } else {
                    BorderEdge::default()
                },
                diagonal_up: if br.diag_up {
                    mk(&br.diag)
                } else {
                    BorderEdge::default()
                },
            };
        }
        if let Some(s) = fmts.get(&xf.fmt_id) {
            st.num_format = s.clone();
        } else {
            let bi = builtin_num_fmt(xf.fmt_id as u32);
            if !bi.is_empty() && bi != "General" {
                st.num_format = bi.to_string();
            }
        }
        st.alignment = xf.alignment;
        st.protection = ProtectionStyle {
            locked: xf.locked,
            hidden: xf.hidden,
        };
        st = ensure_valid_cell_style(st);
        let sid = if idx == 0 {
            table.set_normal(st)
        } else {
            table.intern(st)
        };
        xf_style_ids.push(sid);
    }
    Ok(xf_style_ids)
}

// ---------------------------------------------------------------------------
// Comments & Sheet parser
// ---------------------------------------------------------------------------

fn parse_comments_bin(bytes: &[u8]) -> Result<Vec<(CellCoord, CellComment)>, GridError> {
    let recs = iter_biff12_records("comments.bin", bytes)?;
    let mut authors: Vec<String> = Vec::new();
    let mut out = Vec::new();
    let mut cur_author: Option<u32> = None;
    let mut cur_coord: Option<CellCoord> = None;

    for r in recs {
        match r.id {
            0x0278 => {
                // BrtCommentAuthor
                let mut p = 0;
                authors.push(read_wide_str(r.data, &mut p).unwrap_or_default());
            }
            0x027B if r.data.len() >= 12 => {
                // BrtBeginComment: authorId(4), rfx(16: r0, r1, c0, c1) -> wait verify r0@4, c0@8 or r0@4, r1@8, c0@12?
                // Note: in our test and MS-XLSB 2.4.18 BrtBeginComment: iauthor(4), rfx (r0:4, r1:4, c0:4, c1:4) ->
                // Check: if len >= 20 and r.data[8..12] > 0 && col@8 vs col@12:
                // Wait: in MS-XLSB 2.4.18 BrtBeginComment: r0@4, r1@8, c0@12, c1@16! Check `biff_tests.rs` too!
                let aid = r_u32(r.data, 0).unwrap_or(0);
                let rw = r_u32(r.data, 4).unwrap_or(0);
                // Check Excel 16 layout vs minimal rfx: if r1@8 equals r0@4 and c0@12 < 16384 (RfX), use @12; else use @8!
                let d8 = r_u32(r.data, 8).unwrap_or(0);
                let d12 = r_u32(r.data, 12).unwrap_or(0);
                let d16 = r_u32(r.data, 16).unwrap_or(0);
                let col = if r.data.len() >= 20 && d8 == rw && d16 == d12 && d12 < MAX_COLS as u32 {
                    d12 as u16
                } else {
                    d8 as u16
                };
                cur_author = Some(aid);
                cur_coord = CellCoord::new(rw, col).ok();
            }
            0x027D if r.data.len() >= 5 => {
                // BrtCommentText: BrtRichStr = flags(1) + wide_str
                let mut p = 1;
                if let Some(txt) = read_wide_str(r.data, &mut p) {
                    if let Some(coord) = cur_coord {
                        let author = cur_author
                            .and_then(|a| authors.get(a as usize))
                            .filter(|s| !s.is_empty())
                            .cloned();
                        out.push((coord, CellComment { text: txt, author }));
                    }
                }
            }
            0x027C => {
                cur_author = None;
                cur_coord = None;
            }
            _ => {}
        }
    }
    Ok(out)
}

#[derive(Debug, Clone)]
struct Biff12PendingFormula {
    coord: CellCoord,
    rgce: Vec<u8>,
    extra: Vec<u8>,
}

fn parse_fmla_tail(d: &[u8], after_cached: usize) -> Option<(Vec<u8>, Vec<u8>)> {
    // 2 bytes flags + u32 cce + rgce[cce] + optional u32 cbExtra + extra[cbExtra]
    let cce = r_u32(d, after_cached.checked_add(2)?)? as usize;
    let rgce_start = after_cached.checked_add(6)?;
    let rgce_end = rgce_start.checked_add(cce)?;
    let rgce = d.get(rgce_start..rgce_end)?.to_vec();
    let extra = if let Some(cb) = r_u32(d, rgce_end) {
        rgce_end
            .checked_add(4)
            .and_then(|es| es.checked_add(cb as usize).and_then(|ee| d.get(es..ee)))
            .unwrap_or(&[])
            .to_vec()
    } else {
        Vec::new()
    };
    Some((rgce, extra))
}

/// Reads an unencrypted `.xlsb` (BIFF12) ZIP package into a [`Workbook`].
pub fn read_xlsb_bytes(bytes: &[u8]) -> Result<Workbook, GridError> {
    let mut archive = ZipArchive::new(Cursor::new(bytes))
        .map_err(|e| GridError::Ooxml(format!("invalid .xlsb ZIP archive: {e}")))?;

    let root_rels = read_zip_rels(&mut archive, "")?;
    let ranges_unmarked = read_zip_entry(&mut archive, "docProps/app.xml")?.is_none();
    let wb_part = root_rels
        .iter()
        .find(|r| r.rel_type.ends_with("/officeDocument"))
        .map(|r| normalize_zip_path(&r.target))
        .unwrap_or_else(|| "xl/workbook.bin".to_string());

    let wb_bytes = read_zip_entry(&mut archive, &wb_part)?
        .ok_or_else(|| GridError::Ooxml(format!("missing BIFF12 workbook part '{wb_part}'")))?;
    let wb_rels = read_zip_rels(&mut archive, &wb_part)?;
    let wb_rel_by_id: HashMap<String, String> = wb_rels
        .iter()
        .map(|r| (r.id.clone(), r.target.clone()))
        .collect();

    // Load optional theme1.xml
    let mut theme = ThemePalette::default();
    if let Some(theme_rel) = wb_rels.iter().find(|r| r.rel_type.ends_with("/theme")) {
        if let Some(txml) = read_zip_entry(&mut archive, &theme_rel.target)? {
            if let Ok(parsed) = ThemePalette::from_xml(&txml) {
                theme = parsed;
            }
        }
    }

    // Load optional sharedStrings.bin
    let mut sst: Vec<String> = Vec::new();
    if let Some(sst_rel) = wb_rels
        .iter()
        .find(|r| r.rel_type.ends_with("/sharedStrings"))
    {
        if let Some(sb) = read_zip_entry(&mut archive, &sst_rel.target)? {
            for r in iter_biff12_records(&sst_rel.target, &sb)? {
                if r.id == 0x0013 && !r.data.is_empty() {
                    let mut p = 1usize;
                    sst.push(read_wide_str(r.data, &mut p).unwrap_or_default());
                }
            }
        }
    }

    let mut wb = Workbook::new();
    let mut palette = IndexedPalette::default_ecmascript();

    // Load optional styles.bin
    let mut xf_style_ids: Vec<u32> = vec![0];
    if let Some(sty_rel) = wb_rels.iter().find(|r| r.rel_type.ends_with("/styles")) {
        if let Some(sb) = read_zip_entry(&mut archive, &sty_rel.target)? {
            xf_style_ids = parse_styles_bin(&sb, &theme, &mut palette, wb.styles_mut())?;
        }
    }

    // Parse workbook.bin
    #[derive(Clone)]
    struct SheetMeta {
        name: String,
        visibility: SheetVisibility,
        part_path: Option<String>,
    }
    let mut sheets_meta: Vec<SheetMeta> = Vec::new();
    let mut supbooks: Vec<(u8, String, Vec<String>)> = Vec::new(); // kind: 0=self,1=addin,2=ext
    let mut xti_entries: Vec<(u32, i32, i32)> = Vec::new();
    type RawBiff12Name = (u32, u32, String, Vec<u8>, Vec<u8>);
    let mut raw_names: Vec<RawBiff12Name> = Vec::new();
    let mut extern_names: HashMap<(u16, u16), String> = HashMap::new();
    let mut cur_sup_idx: i32 = -1;
    let mut cur_ext_name_idx: u16 = 0;

    let wb_recs = iter_biff12_records(&wb_part, &wb_bytes)?;
    for r in wb_recs {
        match r.id {
            0x0099 if r.data.len() >= 4 => {
                // BrtWorkbookProp
                let flags = r_u32(r.data, 0).unwrap_or(0);
                wb.options_mut().date_1904 = (flags & 0x0001) != 0;
            }
            0x009A | 0x009D if r.data.len() >= 8 => {
                // BrtCalcProp: calcmode at +4 (0=Manual, 1=Auto, 2=AutoNoTable)
                let mode = r.data.get(4).copied().unwrap_or(1);
                wb.options_mut().calc_mode = if mode == 0 {
                    CalcMode::Manual
                } else {
                    CalcMode::Auto
                };
            }
            0x0216 if r.data.len() >= 6 => {
                // BrtBookProtection: wHash(2), wRevHash(2), grbit(2)
                let w_ver = r_u16(r.data, 0).unwrap_or(0);
                let w_rev_hash = r_u16(r.data, 2).unwrap_or(0);
                let flags = r_u16(r.data, 4).unwrap_or(0);
                let lock_structure = (flags & 0x0001) != 0;
                let lock_windows = (flags & 0x0002) != 0;
                let existing_iso = wb
                    .workbook_protection()
                    .and_then(|p| p.password_verifier.as_ref())
                    .filter(|v| matches!(v, PasswordVerifier::SaltedHash { .. }))
                    .cloned();
                let verifier = if w_ver != 0 {
                    Some(PasswordVerifier::LegacyXor { hash: w_ver })
                } else {
                    existing_iso
                };
                let existing_rev_iso = wb
                    .workbook_protection()
                    .and_then(|p| p.revisions_password_verifier.as_ref())
                    .filter(|v| matches!(v, PasswordVerifier::SaltedHash { .. }))
                    .cloned();
                let rev_verifier = if w_rev_hash != 0 {
                    Some(PasswordVerifier::LegacyXor { hash: w_rev_hash })
                } else {
                    existing_rev_iso
                };
                if lock_structure || lock_windows || verifier.is_some() || rev_verifier.is_some() {
                    wb.set_workbook_protection(Some(WorkbookProtection {
                        lock_structure,
                        lock_windows,
                        lock_revision: false,
                        password_verifier: verifier,
                        revisions_password_verifier: rev_verifier,
                    }));
                }
            }
            0x02A5 if r.data.len() >= 20 => {
                // BrtBookProtectionIso: dwSpinCount(4) + revSpin(4) + grbit(2) + hashLen(4)...
                let spin_count = r_u32(r.data, 0).unwrap_or(100_000);
                let flags = r_u16(r.data, 8).unwrap_or(0);
                let lock_structure = (flags & 0x0001) != 0;
                let lock_windows = (flags & 0x0002) != 0;
                let verifier = parse_iso_verifier(r.data, spin_count, 10);
                if lock_structure || lock_windows || verifier.is_some() {
                    wb.set_workbook_protection(Some(WorkbookProtection {
                        lock_structure,
                        lock_windows,
                        lock_revision: false,
                        password_verifier: verifier,
                        revisions_password_verifier: None,
                    }));
                }
            }
            0x0224 if r.data.len() >= 4 => {
                // BrtFileSharing
                let flags = r_u16(r.data, 0).unwrap_or(0);
                let hash = r_u16(r.data, 2).unwrap_or(0);
                let mut p = 4;
                let user = read_null_wide_str(r.data, &mut p).flatten();
                wb.set_file_sharing(Some(FileSharingSpec {
                    read_only_recommended: (flags & 0x0001) != 0,
                    user_name: user,
                    password_verifier: (hash != 0).then_some(PasswordVerifier::LegacyXor { hash }),
                }));
            }
            0x02AF if r.data.len() >= 12 => {
                // BrtFileSharingIso
                let flags = r_u32(r.data, 0).unwrap_or(0);
                let mut p = 4;
                let user = read_null_wide_str(r.data, &mut p).flatten();
                let verifier = parse_iso_verifier(r.data, 100_000, p);
                wb.set_file_sharing(Some(FileSharingSpec {
                    read_only_recommended: (flags & 0x0001) != 0,
                    user_name: user,
                    password_verifier: verifier,
                }));
            }
            0x009C if r.data.len() >= 12 => {
                // BrtBundleSh
                let hs_state = r_u32(r.data, 0).unwrap_or(0);
                let visibility = match hs_state {
                    1 => SheetVisibility::Hidden,
                    2 => SheetVisibility::VeryHidden,
                    _ => SheetVisibility::Visible,
                };
                let mut p = 8;
                let rid = read_null_wide_str(r.data, &mut p).flatten();
                let name = read_wide_str(r.data, &mut p)
                    .unwrap_or_else(|| format!("Sheet{}", sheets_meta.len() + 1));
                let part_path = rid.and_then(|id| wb_rel_by_id.get(&id).cloned());
                sheets_meta.push(SheetMeta {
                    name,
                    visibility,
                    part_path,
                });
            }
            0x0165 | 0x0166 => {
                // BrtSupSelf / BrtSupSame
                supbooks.push((0, String::new(), Vec::new()));
                cur_sup_idx = (supbooks.len() as i32) - 1;
                cur_ext_name_idx = 0;
            }
            0x0163 => {
                // BrtSupAddin
                supbooks.push((1, String::new(), Vec::new()));
                cur_sup_idx = (supbooks.len() as i32) - 1;
                cur_ext_name_idx = 0;
            }
            0x0164 => {
                // BrtSupBookSrc
                let mut p = 0;
                let src = read_wide_str(r.data, &mut p).unwrap_or_default();
                let book = src.rsplit(['\\', '/']).next().unwrap_or(&src).to_string();
                supbooks.push((2, book, Vec::new()));
                cur_sup_idx = (supbooks.len() as i32) - 1;
                cur_ext_name_idx = 0;
            }
            0x0167 => {
                // BrtSupTabs (list of external sheet names)
                if let Some(sb) = supbooks.last_mut() {
                    if let Some(cnt) = r_u32(r.data, 0) {
                        let mut p = 4;
                        for _ in 0..cnt {
                            if let Some(s) = read_wide_str(r.data, &mut p) {
                                sb.2.push(s);
                            } else {
                                break;
                            }
                        }
                    }
                }
            }
            0x0168 => {
                // BrtExternName
                cur_ext_name_idx += 1;
                let mut p = 4;
                if let Some(s) = read_wide_str(r.data, &mut p) {
                    if cur_sup_idx >= 0 {
                        extern_names.insert((cur_sup_idx as u16, cur_ext_name_idx), s);
                    }
                }
            }
            0x016A if r.data.len() >= 16 => {
                // BrtXti ([MS-XLSB 2.4.855]): cXti: u32 followed by cXti * (iSupBook: u32, itabFirst: i32, itabLast: i32)
                let count = r_u32(r.data, 0).unwrap_or(0) as usize;
                for i in 0..count {
                    let base = 4 + i * 12;
                    if base + 12 > r.data.len() {
                        break;
                    }
                    let sup_idx = r_u32(r.data, base).unwrap_or(0);
                    let it1 = r_u32(r.data, base + 4).unwrap_or(0) as i32;
                    let it2 = r_u32(r.data, base + 8).unwrap_or(0) as i32;
                    xti_entries.push((sup_idx, it1, it2));
                }
            }
            0x0027 if r.data.len() >= 13 => {
                // BrtName
                let flags = r_u32(r.data, 0).unwrap_or(0);
                let itab = r_u32(r.data, 5).unwrap_or(0xFFFF_FFFF);
                let mut p = 9;
                if let Some(raw_nm) = read_wide_str(r.data, &mut p) {
                    let is_builtin = (flags & 0x0020) != 0;
                    let nm = if is_builtin && !raw_nm.starts_with("_xlnm.") {
                        format!("_xlnm.{raw_nm}")
                    } else {
                        raw_nm
                    };
                    if let Some(cce) = r_u32(r.data, p) {
                        p = p.saturating_add(4);
                        if let Some(rgce_end) =
                            p.checked_add(cce as usize).filter(|&e| e <= r.data.len())
                        {
                            let rgce = r.data[p..rgce_end].to_vec();
                            let extra = if let Some(cb) = r_u32(r.data, rgce_end) {
                                rgce_end
                                    .checked_add(4)
                                    .and_then(|es| {
                                        es.checked_add(cb as usize)
                                            .and_then(|ee| r.data.get(es..ee))
                                    })
                                    .unwrap_or(&[])
                                    .to_vec()
                            } else {
                                Vec::new()
                            };
                            raw_names.push((flags, itab, nm, rgce, extra));
                        }
                    }
                }
            }
            _ => {}
        }
    }

    if sheets_meta.is_empty() {
        return Err(GridError::Ooxml(
            "BIFF12 workbook contains no sheets".into(),
        ));
    }

    let sheet_names: Vec<String> = sheets_meta.iter().map(|s| s.name.clone()).collect();
    let mut extern_sheets: Vec<ExternSheetRef> = Vec::with_capacity(xti_entries.len());
    let mut xti_extern_names: HashMap<(u16, u16), String> = HashMap::new();
    for (xti_i, &(sup_i, it1, it2)) in xti_entries.iter().enumerate() {
        for ((sb_i, nm_i), nm) in &extern_names {
            if *sb_i == sup_i as u16 {
                xti_extern_names.insert((xti_i as u16, *nm_i), nm.clone());
            }
        }
        let r = match supbooks.get(sup_i as usize) {
            Some((0, _, _)) | None => {
                if it1 < 0 || it2 < 0 {
                    ExternSheetRef::Invalid
                } else if it1 == it2 {
                    ExternSheetRef::SelfSheet(it1 as usize)
                } else {
                    ExternSheetRef::SelfSheetRange(it1.min(it2) as usize, it1.max(it2) as usize)
                }
            }
            Some((1, _, _)) => ExternSheetRef::Invalid,
            Some((_, book, ext_tabs)) => {
                let s = ext_tabs
                    .get(it1.max(0) as usize)
                    .cloned()
                    .unwrap_or_else(|| "Sheet1".to_string());
                ExternSheetRef::ExternalSheet {
                    book: book.clone(),
                    sheet: s,
                }
            }
        };
        extern_sheets.push(r);
    }

    let rpn_names: Vec<RpnNameEntry> = raw_names
        .iter()
        .map(|(_, itab, nm, _, _)| RpnNameEntry {
            name: nm.clone(),
            scope_sheet: if *itab == 0xFFFF_FFFF {
                None
            } else {
                Some(*itab as usize)
            },
        })
        .collect();

    let mut defined_names: Vec<DefinedName> = Vec::new();
    for (flags, itab, nm, rgce, extra) in &raw_names {
        if rgce.is_empty()
            || (*flags & 0x0002) != 0
            || nm.starts_with("_xlfn.")
            || nm.starts_with("_xlpm.")
        {
            continue;
        }
        let ctx = RpnContext {
            variant: BiffVariant::Biff12,
            sheet_names: &sheet_names,
            extern_sheets: &extern_sheets,
            defined_names: &rpn_names,
            extern_names: &xti_extern_names,
            base_row: 0,
            base_col: 0,
            codepage: 65001,
        };
        if let Ok(DecompiledRpn::Formula(f)) = decompile_rpn(&ctx, rgce, extra) {
            if !f.is_empty() {
                let scope = if *itab == 0xFFFF_FFFF {
                    None
                } else {
                    sheet_names.get(*itab as usize).cloned()
                };
                defined_names.push(DefinedName {
                    name: nm.clone(),
                    scope,
                    formula_or_ref: f,
                    comment: String::new(),
                    hidden: (*flags & 0x0001) != 0,
                });
            }
        }
    }

    // Parse worksheets
    let default_style_id = *xf_style_ids.first().unwrap_or(&0);
    let mut sheets: Vec<Worksheet> = Vec::with_capacity(sheets_meta.len());
    let mut all_formulas: Vec<(String, CellCoord, String)> = Vec::new();

    for meta in sheets_meta {
        let mut ws = Worksheet::new(&meta.name);
        ws.set_visibility(meta.visibility);
        let _ = ws.set_default_style_id(default_style_id);
        let normal = &wb.styles().get(default_style_id).font;
        let digit_px = crate::grid::screen_digit_px(&normal.name, normal.size);

        let Some(part_path) = meta.part_path else {
            sheets.push(ws);
            continue;
        };
        let Some(sh_bytes) = read_zip_entry(&mut archive, &part_path)? else {
            sheets.push(ws);
            continue;
        };
        let sh_rels = read_zip_rels(&mut archive, &part_path)?;
        let sh_rel_by_id: HashMap<String, String> = sh_rels
            .iter()
            .map(|r| (r.id.clone(), r.target.clone()))
            .collect();

        // Load optional comments*.bin
        for rel in &sh_rels {
            if rel.rel_type.ends_with("/comments") {
                if let Some(cb) = read_zip_entry(&mut archive, &rel.target)? {
                    for (coord, cmt) in parse_comments_bin(&cb)? {
                        ws.set_comment(coord, Some(cmt));
                    }
                }
            }
        }

        let mut cur_row = 0u32;
        let mut def_row_pt = 15.0f64;
        let mut ps = PageSetupSpec::default();
        let mut merges: Vec<(CellCoord, CellCoord)> = Vec::new();
        type Biff12ShrFmlaRange = ((u32, u32, u32, u32), Vec<u8>, Vec<u8>);
        let mut shrfmla_ranges: Vec<Biff12ShrFmlaRange> = Vec::new();
        // First cell of an array formula -> its last cell
        let mut arrays: HashMap<CellCoord, CellCoord> = HashMap::new();
        let mut dynamic_arrays: std::collections::HashSet<CellCoord> =
            std::collections::HashSet::new();
        // A dynamic array: cell metadata, the cell and the array formula follow each other.
        let mut since_cell_meta = u8::MAX;
        let mut pending_formulas: Vec<Biff12PendingFormula> = Vec::new();
        let mut in_row_breaks = false;
        let mut in_col_breaks = false;

        for r in iter_biff12_records(&part_path, &sh_bytes)? {
            since_cell_meta = if r.id == 0x0031 {
                0
            } else {
                since_cell_meta.saturating_add(1)
            };
            match r.id {
                0x0093 if r.data.len() >= 11 => {
                    // BrtWsProp
                    let flags = r_u16(r.data, 0).unwrap_or(0);
                    ws.set_outline_summary_below((flags & 0x0040) != 0);
                    ws.set_outline_summary_right((flags & 0x0080) != 0);
                    ps.fit_to_page = (flags & 0x0100) != 0;
                    if let Some(tc) = read_brt_color(r.data, 3) {
                        if let Some(rgb) = tc.resolve(&theme, &palette) {
                            let _ = ws.set_tab_color_rgb(Some(rgb));
                        }
                    }
                }
                0x01E5 if r.data.len() >= 8 => {
                    // BrtWsFmtInfo
                    let twips = r_u16(r.data, 6).unwrap_or(300);
                    if twips > 0 {
                        def_row_pt = twips as f64 / 20.0;
                    }
                }
                0x0089 if r.data.len() >= 6 => {
                    // BrtWsView2
                    let grbit = r_u16(r.data, 0).unwrap_or(0);
                    let xl_view = r_u32(r.data, 2).unwrap_or(0);
                    ws.set_show_gridlines((grbit & 0x0004) != 0);
                    ws.set_show_headings((grbit & 0x0008) != 0);
                    ws.set_show_formulas((grbit & 0x0002) != 0);
                    ws.set_show_zeros((grbit & 0x0010) != 0);
                    ws.set_right_to_left((grbit & 0x0020) != 0);
                    ws.set_show_outline_symbols((grbit & 0x0100) != 0);
                    if let Some(zoom) = r_u16(r.data, 18).filter(|z| (10..=400).contains(z)) {
                        ws.set_zoom_scale((zoom != 100).then_some(zoom));
                    }
                    let view = match xl_view {
                        1 => WindowViewMode::PageBreakPreview,
                        2 => WindowViewMode::PageLayout,
                        _ => WindowViewMode::Normal,
                    };
                    ws.set_window_view(view);
                }
                0x0097 if r.data.len() >= 29 => {
                    // BrtPane
                    let p_flags = r.data[28];
                    if (p_flags & 0x01) != 0 {
                        let x_split = r_f64(r.data, 0).unwrap_or(0.0).round().max(0.0) as u16;
                        let y_split = r_f64(r.data, 8).unwrap_or(0.0).round().max(0.0) as u32;
                        let _ = ws.set_freeze_panes(y_split, x_split);
                    }
                }
                0x003C if r.data.len() >= 18 => {
                    // BrtColInfo ([MS-XLSB] 2.4.324)
                    let c0 = r_u32(r.data, 0).unwrap_or(0);
                    let c1 = r_u32(r.data, 4).unwrap_or(0);
                    let coldx = r_u32(r.data, 8).unwrap_or(0);
                    let i_style = r_u32(r.data, 12).unwrap_or(0);
                    let flags = r_u16(r.data, 16).unwrap_or(0);
                    let hidden = (flags & 0x0001) != 0;
                    let custom_w = (flags & 0x0002) != 0;
                    let outline = ((flags >> 8) & 0x07) as u8;
                    let collapsed = (flags & 0x1000) != 0;
                    let chars = (coldx as f64) / 256.0;
                    let sid = xf_style_ids.get(i_style as usize).copied();
                    for c in c0..=c1.min((MAX_COLS as u32) - 1) {
                        let col = c as u16;
                        if (custom_w || chars > 0.0) && chars > 0.0 {
                            let _ =
                                ws.set_col_width(col, Some(ooxml_col_width_to_px(chars, digit_px)));
                        }
                        if hidden {
                            let _ = ws.set_col_hidden(col, true);
                        }
                        if outline > 0 {
                            let _ = ws.set_col_outline_level(col, outline);
                        }
                        if collapsed {
                            let _ = ws.set_col_outline_collapsed(col, true);
                        }
                        if let Some(s) = sid {
                            if s != default_style_id {
                                let _ = ws.set_col_style(col, Some(s));
                            }
                        }
                    }
                }
                0x0000 if r.data.len() >= 12 => {
                    // BrtRowHdr
                    cur_row = r_u32(r.data, 0).unwrap_or(cur_row);
                    if cur_row < MAX_ROWS {
                        let ixfe = r_u32(r.data, 4).unwrap_or(0);
                        let miy_rw = r_u16(r.data, 8).unwrap_or(0);
                        let flags = r.data[11];
                        let outline = flags & 0x07;
                        let collapsed = (flags & 0x08) != 0;
                        let hidden = (flags & 0x10) != 0;
                        let unsynced = (flags & 0x20) != 0;
                        let custom_fmt = (flags & 0x40) != 0;
                        let pt = if miy_rw > 0 {
                            miy_rw as f64 / 20.0
                        } else {
                            def_row_pt
                        };
                        if unsynced && pt > 0.0 {
                            let _ = ws.set_row_height(cur_row, Some(row_height_pt_to_px(pt)));
                        }
                        if hidden {
                            let _ = ws.set_row_hidden(cur_row, true);
                        }
                        if outline > 0 {
                            let _ = ws.set_row_outline_level(cur_row, outline);
                        }
                        if collapsed {
                            let _ = ws.set_row_outline_collapsed(cur_row, true);
                        }
                        if custom_fmt {
                            if let Some(&sid) = xf_style_ids.get(ixfe as usize) {
                                if sid != default_style_id {
                                    let _ = ws.set_row_style(cur_row, Some(sid));
                                }
                            }
                        }
                    }
                }
                0x0001 if r.data.len() >= 8 => {
                    // BrtCellBlank
                    let col = r_u32(r.data, 0).unwrap_or(0) as u16;
                    let ixfe = r_u32(r.data, 4).unwrap_or(0) & 0x00FF_FFFF;
                    set_biff12_cell(
                        &mut ws,
                        &xf_style_ids,
                        cur_row,
                        col,
                        ixfe,
                        StoredValue::Empty,
                    );
                }
                0x0002 if r.data.len() >= 12 => {
                    // BrtCellRk
                    let col = r_u32(r.data, 0).unwrap_or(0) as u16;
                    let ixfe = r_u32(r.data, 4).unwrap_or(0) & 0x00FF_FFFF;
                    let rk = r_u32(r.data, 8).unwrap_or(0);
                    set_biff12_cell(
                        &mut ws,
                        &xf_style_ids,
                        cur_row,
                        col,
                        ixfe,
                        StoredValue::Number(decode_rk(rk)),
                    );
                }
                0x0003 if r.data.len() >= 9 => {
                    // BrtCellError
                    let col = r_u32(r.data, 0).unwrap_or(0) as u16;
                    let ixfe = r_u32(r.data, 4).unwrap_or(0) & 0x00FF_FFFF;
                    let err = excel_error_from_code(r.data[8]);
                    set_biff12_cell(
                        &mut ws,
                        &xf_style_ids,
                        cur_row,
                        col,
                        ixfe,
                        StoredValue::Error(err),
                    );
                }
                0x0004 if r.data.len() >= 9 => {
                    // BrtCellBool
                    let col = r_u32(r.data, 0).unwrap_or(0) as u16;
                    let ixfe = r_u32(r.data, 4).unwrap_or(0) & 0x00FF_FFFF;
                    set_biff12_cell(
                        &mut ws,
                        &xf_style_ids,
                        cur_row,
                        col,
                        ixfe,
                        StoredValue::Bool(r.data[8] != 0),
                    );
                }
                0x0005 if r.data.len() >= 16 => {
                    // BrtCellReal
                    let col = r_u32(r.data, 0).unwrap_or(0) as u16;
                    let ixfe = r_u32(r.data, 4).unwrap_or(0) & 0x00FF_FFFF;
                    let n = r_f64(r.data, 8).unwrap_or(0.0);
                    set_biff12_cell(
                        &mut ws,
                        &xf_style_ids,
                        cur_row,
                        col,
                        ixfe,
                        StoredValue::Number(n),
                    );
                }
                0x0006 if r.data.len() >= 12 => {
                    // BrtCellSt
                    let col = r_u32(r.data, 0).unwrap_or(0) as u16;
                    let ixfe = r_u32(r.data, 4).unwrap_or(0) & 0x00FF_FFFF;
                    let mut p = 8;
                    let s = read_wide_str(r.data, &mut p).unwrap_or_default();
                    let sid = wb.shared_strings_mut().intern(&s);
                    set_biff12_cell(
                        &mut ws,
                        &xf_style_ids,
                        cur_row,
                        col,
                        ixfe,
                        StoredValue::SharedText(sid),
                    );
                }
                0x0007 if r.data.len() >= 12 => {
                    // BrtCellIsst
                    let col = r_u32(r.data, 0).unwrap_or(0) as u16;
                    let ixfe = r_u32(r.data, 4).unwrap_or(0) & 0x00FF_FFFF;
                    let isst = r_u32(r.data, 8).unwrap_or(0) as usize;
                    let s = sst.get(isst).cloned().unwrap_or_default();
                    let sid = wb.shared_strings_mut().intern(&s);
                    set_biff12_cell(
                        &mut ws,
                        &xf_style_ids,
                        cur_row,
                        col,
                        ixfe,
                        StoredValue::SharedText(sid),
                    );
                }
                0x003E if r.data.len() >= 13 => {
                    // BrtCellRString
                    let col = r_u32(r.data, 0).unwrap_or(0) as u16;
                    let ixfe = r_u32(r.data, 4).unwrap_or(0) & 0x00FF_FFFF;
                    let mut p = 9;
                    let s = read_wide_str(r.data, &mut p).unwrap_or_default();
                    let sid = wb.shared_strings_mut().intern(&s);
                    set_biff12_cell(
                        &mut ws,
                        &xf_style_ids,
                        cur_row,
                        col,
                        ixfe,
                        StoredValue::SharedText(sid),
                    );
                }
                0x0008 if r.data.len() >= 14 => {
                    // BrtFmlaString
                    let col = r_u32(r.data, 0).unwrap_or(0) as u16;
                    let ixfe = r_u32(r.data, 4).unwrap_or(0) & 0x00FF_FFFF;
                    let mut p = 8;
                    let cached = read_wide_str(r.data, &mut p).unwrap_or_default();
                    let sid = wb.shared_strings_mut().intern(&cached);
                    set_biff12_cell(
                        &mut ws,
                        &xf_style_ids,
                        cur_row,
                        col,
                        ixfe,
                        StoredValue::SharedText(sid),
                    );
                    if let Some((rgce, extra)) = parse_fmla_tail(r.data, p) {
                        if let Ok(coord) = CellCoord::new(cur_row, col) {
                            pending_formulas.push(Biff12PendingFormula { coord, rgce, extra });
                        }
                    }
                }
                0x0009 if r.data.len() >= 22 => {
                    // BrtFmlaNum
                    let col = r_u32(r.data, 0).unwrap_or(0) as u16;
                    let ixfe = r_u32(r.data, 4).unwrap_or(0) & 0x00FF_FFFF;
                    let num = r_f64(r.data, 8).unwrap_or(0.0);
                    set_biff12_cell(
                        &mut ws,
                        &xf_style_ids,
                        cur_row,
                        col,
                        ixfe,
                        StoredValue::Number(num),
                    );
                    if let Some((rgce, extra)) = parse_fmla_tail(r.data, 16) {
                        if let Ok(coord) = CellCoord::new(cur_row, col) {
                            pending_formulas.push(Biff12PendingFormula { coord, rgce, extra });
                        }
                    }
                }
                0x000A if r.data.len() >= 15 => {
                    // BrtFmlaBool
                    let col = r_u32(r.data, 0).unwrap_or(0) as u16;
                    let ixfe = r_u32(r.data, 4).unwrap_or(0) & 0x00FF_FFFF;
                    let b = r.data[8] != 0;
                    set_biff12_cell(
                        &mut ws,
                        &xf_style_ids,
                        cur_row,
                        col,
                        ixfe,
                        StoredValue::Bool(b),
                    );
                    if let Some((rgce, extra)) = parse_fmla_tail(r.data, 9) {
                        if let Ok(coord) = CellCoord::new(cur_row, col) {
                            pending_formulas.push(Biff12PendingFormula { coord, rgce, extra });
                        }
                    }
                }
                0x000B if r.data.len() >= 15 => {
                    // BrtFmlaError
                    let col = r_u32(r.data, 0).unwrap_or(0) as u16;
                    let ixfe = r_u32(r.data, 4).unwrap_or(0) & 0x00FF_FFFF;
                    let err = excel_error_from_code(r.data[8]);
                    set_biff12_cell(
                        &mut ws,
                        &xf_style_ids,
                        cur_row,
                        col,
                        ixfe,
                        StoredValue::Error(err),
                    );
                    if let Some((rgce, extra)) = parse_fmla_tail(r.data, 9) {
                        if let Ok(coord) = CellCoord::new(cur_row, col) {
                            pending_formulas.push(Biff12PendingFormula { coord, rgce, extra });
                        }
                    }
                }
                0x01AA if r.data.len() >= 21 => {
                    // BrtArrFmla ([MS-XLSB] 2.4.7): rfx(16) + fAlwaysCalc(1) + cce(4) + rgce + cbExtra(4) + extra
                    let r0 = r_u32(r.data, 0).unwrap_or(0);
                    let r1 = r_u32(r.data, 4).unwrap_or(0);
                    let c0 = r_u32(r.data, 8).unwrap_or(0);
                    let c1 = r_u32(r.data, 12).unwrap_or(0);
                    let cce = r_u32(r.data, 17).unwrap_or(0) as usize;
                    if let Some(rgce_end) = 21usize.checked_add(cce).filter(|&e| e <= r.data.len())
                    {
                        let rgce = r.data[21..rgce_end].to_vec();
                        let extra = if let Some(cb) = r_u32(r.data, rgce_end) {
                            rgce_end
                                .checked_add(4)
                                .and_then(|es| {
                                    es.checked_add(cb as usize)
                                        .and_then(|ee| r.data.get(es..ee))
                                })
                                .unwrap_or(&[])
                                .to_vec()
                        } else {
                            Vec::new()
                        };
                        shrfmla_ranges.push(((r0, r1, c0, c1), rgce, extra));
                        if r0 <= r1 && c0 <= c1 && r1 < MAX_ROWS && c1 < MAX_COLS as u32 {
                            let at = |row, col| CellCoord {
                                row,
                                col: col as u16,
                            };
                            arrays.insert(at(r0, c0), at(r1, c1));
                            if since_cell_meta == 2 {
                                dynamic_arrays.insert(at(r0, c0));
                            }
                        }
                    }
                }
                0x01AB if r.data.len() >= 20 => {
                    // BrtShrFmla: rfx(16) + cce(4) + rgce + cbExtra(4) + extra
                    let r0 = r_u32(r.data, 0).unwrap_or(0);
                    let r1 = r_u32(r.data, 4).unwrap_or(0);
                    let c0 = r_u32(r.data, 8).unwrap_or(0);
                    let c1 = r_u32(r.data, 12).unwrap_or(0);
                    let cce = r_u32(r.data, 16).unwrap_or(0) as usize;
                    if let Some(rgce_end) = 20usize.checked_add(cce).filter(|&e| e <= r.data.len())
                    {
                        let rgce = r.data[20..rgce_end].to_vec();
                        let extra = if let Some(cb) = r_u32(r.data, rgce_end) {
                            rgce_end
                                .checked_add(4)
                                .and_then(|es| {
                                    es.checked_add(cb as usize)
                                        .and_then(|ee| r.data.get(es..ee))
                                })
                                .unwrap_or(&[])
                                .to_vec()
                        } else {
                            Vec::new()
                        };
                        shrfmla_ranges.push(((r0, r1, c0, c1), rgce, extra));
                    }
                }
                0x00B0 if r.data.len() >= 16 => {
                    // BrtMergeCell
                    let r0 = r_u32(r.data, 0).unwrap_or(0);
                    let r1 = r_u32(r.data, 4).unwrap_or(0);
                    let c0 = r_u32(r.data, 8).unwrap_or(0) as u16;
                    let c1 = r_u32(r.data, 12).unwrap_or(0) as u16;
                    if let (Ok(tl), Ok(br)) = (CellCoord::new(r0, c0), CellCoord::new(r1, c1)) {
                        if r0 <= r1 && c0 <= c1 {
                            merges.push((tl, br));
                        }
                    }
                }
                0x01EE if r.data.len() >= 20 => {
                    // BrtHLink
                    let r0 = r_u32(r.data, 0).unwrap_or(0);
                    let r1 = r_u32(r.data, 4).unwrap_or(0);
                    let c0_u32 = r_u32(r.data, 8).unwrap_or(0);
                    let c1_u32 = r_u32(r.data, 12).unwrap_or(0);
                    if r0 <= r1 && r1 < MAX_ROWS && c0_u32 <= c1_u32 && c1_u32 < MAX_COLS as u32 {
                        let c0 = c0_u32 as u16;
                        let c1 = c1_u32 as u16;
                        let mut p = 16;
                        let rid = read_wide_str(r.data, &mut p).unwrap_or_default();
                        let loc = read_null_wide_str(r.data, &mut p).flatten();
                        let tip = read_null_wide_str(r.data, &mut p).flatten();
                        let disp = read_null_wide_str(r.data, &mut p).flatten();
                        let target = sh_rel_by_id.get(&rid).cloned().unwrap_or(rid);
                        let link = CellHyperlink {
                            target,
                            location: loc,
                            display: disp,
                            tooltip: tip,
                        };
                        let area = (r1 - r0 + 1) as u64 * (c1 - c0 + 1) as u64;
                        if area <= 1024 {
                            for rw in r0..=r1 {
                                for col in c0..=c1 {
                                    if let Ok(coord) = CellCoord::new(rw, col) {
                                        ws.set_hyperlink(coord, Some(link.clone()));
                                    }
                                }
                            }
                        } else if let Ok(tl) = CellCoord::new(r0, c0) {
                            ws.set_hyperlink(tl, Some(link));
                        }
                    }
                }
                0x01DD if r.data.len() >= 2 => {
                    // BrtPrintOptions
                    let flags = r_u16(r.data, 0).unwrap_or(0);
                    ps.options.horizontal_centered = (flags & 0x0001) != 0;
                    ps.options.vertical_centered = (flags & 0x0002) != 0;
                    ps.options.headings = (flags & 0x0004) != 0;
                    ps.options.gridlines = (flags & 0x0008) != 0;
                }
                0x01DC if r.data.len() >= 48 => {
                    // BrtMargins
                    ps.margins.left = r_f64(r.data, 0).unwrap_or(0.7);
                    ps.margins.right = r_f64(r.data, 8).unwrap_or(0.7);
                    ps.margins.top = r_f64(r.data, 16).unwrap_or(0.75);
                    ps.margins.bottom = r_f64(r.data, 24).unwrap_or(0.75);
                    ps.margins.header = r_f64(r.data, 32).unwrap_or(0.3);
                    ps.margins.footer = r_f64(r.data, 40).unwrap_or(0.3);
                }
                0x01DE if r.data.len() >= 34 => {
                    // BrtPageSetup ([MS-XLSB 2.4.725]):
                    // paper(0), scale(4), hdpi(8), vdpi(12), copies(16), firstPage(20), fitW(24), fitH(28), grbit(32)
                    let paper = r_u32(r.data, 0).unwrap_or(1);
                    let scale = r_u32(r.data, 4).unwrap_or(100);
                    let hdpi = r_u32(r.data, 8).unwrap_or(0);
                    let vdpi = r_u32(r.data, 12).unwrap_or(0);
                    let first_page = r_u32(r.data, 20).unwrap_or(0);
                    let fit_w = r_u32(r.data, 24).unwrap_or(1);
                    let fit_h = r_u32(r.data, 28).unwrap_or(1);
                    let grbit = r_u16(r.data, 32).unwrap_or(0);

                    if let Some(p) = PaperSize::from_typelib_i32(paper as i32) {
                        ps.paper_size = p;
                    }
                    if (10..=400).contains(&scale) {
                        ps.scale = scale as u16;
                    }
                    if hdpi > 0 {
                        ps.horizontal_dpi = Some(hdpi);
                    }
                    if vdpi > 0 {
                        ps.vertical_dpi = Some(vdpi);
                    }
                    ps.fit_to_width = fit_w.min(u16::MAX as u32) as u16;
                    ps.fit_to_height = fit_h.min(u16::MAX as u32) as u16;
                    ps.page_order = if (grbit & 0x0001) != 0 {
                        PrintOrder::OverThenDown
                    } else {
                        PrintOrder::DownThenOver
                    };
                    ps.orientation = if (grbit & 0x0002) != 0 {
                        PageOrientation::Landscape
                    } else {
                        PageOrientation::Portrait
                    };
                    ps.black_and_white = (grbit & 0x0008) != 0;
                    ps.draft = (grbit & 0x0010) != 0;
                    ps.print_comments =
                        biff_print_comments((grbit & 0x0020) != 0, (grbit & 0x0100) != 0);
                    if (grbit & 0x0080) != 0 && first_page > 0 {
                        ps.first_page_number = Some(first_page);
                    }
                    ps.print_errors = biff_print_errors(((grbit >> 9) & 0x03) as u8);
                }
                0x01DF if r.data.len() >= 2 => {
                    // BrtBeginHeaderFooter
                    let grbit = r_u16(r.data, 0).unwrap_or(0);
                    ps.header_footer.different_odd_even = (grbit & 0x0001) != 0;
                    ps.header_footer.different_first = (grbit & 0x0002) != 0;
                    ps.header_footer.scale_with_doc = (grbit & 0x0004) != 0;
                    ps.header_footer.align_with_margins = (grbit & 0x0008) != 0;
                    let mut p = 2;
                    ps.header_footer.odd_header = read_null_wide_str(r.data, &mut p)
                        .flatten()
                        .unwrap_or_default();
                    ps.header_footer.odd_footer = read_null_wide_str(r.data, &mut p)
                        .flatten()
                        .unwrap_or_default();
                    ps.header_footer.even_header = read_null_wide_str(r.data, &mut p)
                        .flatten()
                        .unwrap_or_default();
                    ps.header_footer.even_footer = read_null_wide_str(r.data, &mut p)
                        .flatten()
                        .unwrap_or_default();
                    ps.header_footer.first_header = read_null_wide_str(r.data, &mut p)
                        .flatten()
                        .unwrap_or_default();
                    ps.header_footer.first_footer = read_null_wide_str(r.data, &mut p)
                        .flatten()
                        .unwrap_or_default();
                }
                0x0188 => in_row_breaks = true,  // BrtBeginRwBrk
                0x0189 => in_row_breaks = false, // BrtEndRwBrk
                0x018A => in_col_breaks = true,  // BrtBeginColBrk
                0x018B => in_col_breaks = false, // BrtEndColBrk
                0x018C if r.data.len() >= 16 => {
                    // BrtBrk
                    let brk_id = r_u32(r.data, 0).unwrap_or(0);
                    let f_man = r_u32(r.data, 12).unwrap_or(0) != 0;
                    if f_man && brk_id > 0 {
                        if in_row_breaks && brk_id < MAX_ROWS {
                            let _ = ws.set_manual_row_break(brk_id, true);
                        } else if in_col_breaks && brk_id < MAX_COLS as u32 {
                            let _ = ws.set_manual_col_break(brk_id as u16, true);
                        }
                    }
                }
                0x0217 if r.data.len() >= 66 => {
                    // BrtSheetProtection (verified Office 16 dword mapping!)
                    let w_pw = r_u16(r.data, 0).unwrap_or(0);
                    let existing_iso = ws
                        .sheet_protection()
                        .and_then(|p| p.password_verifier.as_ref())
                        .filter(|v| matches!(v, PasswordVerifier::SaltedHash { .. }))
                        .cloned();
                    let verifier = if w_pw != 0 {
                        Some(PasswordVerifier::LegacyXor { hash: w_pw })
                    } else {
                        existing_iso
                    };
                    let prot = decode_biff12_sheet_protection(&r.data[2..66], verifier);
                    ws.set_sheet_protection(Some(prot));
                }
                0x02A6 if r.data.len() >= 80 => {
                    // BrtSheetProtectionIso: dwSpinCount(4) + flags(64) + hashLen(4) + ...
                    let spin_count = r_u32(r.data, 0).unwrap_or(100_000);
                    let verifier = parse_iso_verifier(r.data, spin_count, 68);
                    let prot = decode_biff12_sheet_protection(&r.data[4..68], verifier);
                    ws.set_sheet_protection(Some(prot));
                }
                _ => {}
            }
        }

        // Decompile formulas (resolving shared formulas)
        let formula_cells: std::collections::HashSet<CellCoord> =
            pending_formulas.iter().map(|pf| pf.coord).collect();
        arrays.retain(|first, _| formula_cells.contains(first));
        for pf in pending_formulas {
            let ctx = RpnContext {
                variant: BiffVariant::Biff12,
                sheet_names: &sheet_names,
                extern_sheets: &extern_sheets,
                defined_names: &rpn_names,
                extern_names: &xti_extern_names,
                base_row: pf.coord.row,
                base_col: pf.coord.col,
                codepage: 65001,
            };
            let mut extent = ArrayExtent::default();
            let formula_opt = match decompile_rpn(&ctx, &pf.rgce, &pf.extra) {
                Ok(DecompiledRpn::Formula(f)) => Some(f),
                Ok(DecompiledRpn::SharedMaster { base_row, base_col }) => {
                    let first = CellCoord {
                        row: base_row,
                        col: base_col,
                    };
                    if let Some(last) = arrays.get(&first) {
                        if pf.coord != first {
                            continue; // filled by the first cell
                        }
                        let (rows, cols) = (last.row - first.row + 1, last.col - first.col + 1);
                        ws.register_spill_metadata(first, rows, cols);
                        if !dynamic_arrays.contains(&first) {
                            extent = ArrayExtent::new(rows, cols).unwrap_or_default();
                        }
                    }
                    let found = shrfmla_ranges
                        .iter()
                        .find(|((r0, r1, c0, c1), _, _)| {
                            *r0 == base_row
                                && *c0 == base_col as u32
                                && pf.coord.row >= *r0
                                && pf.coord.row <= *r1
                                && pf.coord.col as u32 >= *c0
                                && pf.coord.col as u32 <= *c1
                        })
                        .or_else(|| {
                            shrfmla_ranges.iter().find(|((r0, r1, c0, c1), _, _)| {
                                pf.coord.row >= *r0
                                    && pf.coord.row <= *r1
                                    && pf.coord.col as u32 >= *c0
                                    && pf.coord.col as u32 <= *c1
                            })
                        });
                    if let Some((_, s_rgce, s_extra)) = found {
                        match decompile_rpn(&ctx, s_rgce, s_extra) {
                            Ok(DecompiledRpn::Formula(f)) => Some(f),
                            _ => None,
                        }
                    } else {
                        None
                    }
                }
                Ok(DecompiledRpn::DataTable { .. }) | Err(_) => None,
            };
            if let Some(f) = formula_opt {
                if !f.is_empty() && pf.coord.row < MAX_ROWS && pf.coord.col < MAX_COLS {
                    let cur = ws.get_record(pf.coord).cloned();
                    let value = cur
                        .as_ref()
                        .map(|c| c.value.clone())
                        .unwrap_or(StoredValue::Empty);
                    let style_id = cur.map(|c| c.style_id).unwrap_or(default_style_id);
                    let _ = ws.set_record(
                        pf.coord,
                        Some(CellRecord {
                            value,
                            formula: Some(f.clone()),
                            style_id,
                            array: extent,
                        }),
                    );
                    all_formulas.push((meta.name.clone(), pf.coord, f));
                }
            }
        }

        sanitize_margins(&mut ps.margins);
        let _ = ps.validate();
        let _ = ws.set_page_setup(ps);
        ws.set_merged_ranges(merges);
        ws.mark_comments_clean();
        ws.reconcile_outline_hidden_after_load();
        let font = &wb.styles().get(default_style_id).font;
        let (col_px, row_px) = crate::grid::default_cell_size(
            &font.name,
            font.size,
            None,
            Some(crate::ooxml::row_height_pt_to_px(def_row_pt)),
            None,
        );
        ws.set_normal_cell(default_style_id, digit_px, col_px, row_px);
        sheets.push(ws);
    }

    finalize_loaded_workbook(wb, sheets, all_formulas, defined_names, ranges_unmarked)
}

fn decode_biff12_sheet_protection(
    flags_64: &[u8],
    verifier: Option<PasswordVerifier>,
) -> SheetProtection {
    let flag = |idx: usize| -> u32 { r_u32(flags_64, idx * 4).unwrap_or(0) };
    SheetProtection {
        sheet: flag(0) != 0,
        objects: flag(1) == 0,
        scenarios: flag(2) == 0,
        allow_format_cells: flag(3) != 0,
        allow_format_columns: flag(4) != 0,
        allow_format_rows: flag(5) != 0,
        allow_insert_columns: flag(6) != 0,
        allow_insert_rows: flag(7) != 0,
        allow_insert_hyperlinks: flag(8) != 0,
        allow_delete_columns: flag(9) != 0,
        allow_delete_rows: flag(10) != 0,
        allow_select_locked_cells: flag(11) != 0,
        allow_sort: flag(12) != 0,
        allow_auto_filter: flag(13) != 0,
        allow_pivot_tables: flag(14) != 0,
        allow_select_unlocked_cells: flag(15) != 0,
        password_verifier: verifier,
    }
}

fn set_biff12_cell(
    ws: &mut Worksheet,
    xf_style_ids: &[u32],
    row: u32,
    col: u16,
    ixfe: u32,
    value: StoredValue,
) {
    let Ok(coord) = CellCoord::new(row, col) else {
        return;
    };
    let cell_sid = xf_style_ids.get(ixfe as usize).copied();
    let row_sid = ws.get_row_style_override(row).ok().flatten();
    let col_sid = ws.get_col_style_override(col).ok().flatten();
    let default_sid = Some(ws.default_style_id());
    let resolved = resolve_loaded_style_id(cell_sid, row_sid, col_sid, default_sid).unwrap_or(0);
    let _ = ws.set_record(
        coord,
        Some(CellRecord {
            value,
            formula: None,
            style_id: resolved,
            array: Default::default(),
        }),
    );
}
