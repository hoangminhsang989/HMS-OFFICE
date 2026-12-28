pub mod biff12;
pub mod biff8;
pub mod formula_rpn;
pub mod writer_biff12;
pub mod writer_biff8;

pub use writer_biff12::{write_xlsb_bytes, write_xlsb_path};
pub use writer_biff8::{write_xls_bytes, write_xls_path};

use std::io::Cursor;
use std::path::Path;

use cfb::CompoundFile;
use zip::ZipArchive;

use crate::crypto::{decrypt_offcrypto_xlsx, is_offcrypto_ole2};
use crate::grid::{
    BorderLineStyle, BorderWeight, CellCoord, CellStyle, DefinedName, FillPattern, GridError,
    PageMarginsSpec, PrintCommentsMode, PrintErrorsMode, Workbook, Worksheet,
};
use crate::ooxml::reader::read_xlsx_bytes_plain;
use crate::ooxml::theme::IndexedPalette;

/// Physical workbook container format detected from magic bytes & top-level entries.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ContainerFormat {
    Xlsx,
    Xlsb,
    OffCrypto,
    Biff8,
    Ods,
}

/// Inspects a workbook buffer and classifies its outer container format without decoding cells.
pub fn sniff_container(bytes: &[u8]) -> Result<ContainerFormat, GridError> {
    if bytes.len() < 4 {
        return Err(GridError::Ooxml(
            "file too short to be an Excel workbook".into(),
        ));
    }
    if bytes.starts_with(b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1") {
        if is_offcrypto_ole2(bytes) {
            return Ok(ContainerFormat::OffCrypto);
        }
        let comp = CompoundFile::open(Cursor::new(bytes))
            .map_err(|e| GridError::Ooxml(format!("invalid OLE2 container: {e}")))?;
        if comp.exists("Workbook") || comp.exists("Book") {
            return Ok(ContainerFormat::Biff8);
        }
        return Err(GridError::Ooxml(
            "OLE2 file does not contain Workbook, Book, or EncryptionInfo streams".into(),
        ));
    }
    if bytes.starts_with(b"PK\x03\x04") || bytes.starts_with(b"PK\x05\x06") {
        let mut archive = ZipArchive::new(Cursor::new(bytes))
            .map_err(|e| GridError::Ooxml(format!("invalid ZIP workbook container: {e}")))?;
        if let Ok(mut mt) = archive.by_name("mimetype") {
            use std::io::Read as _;
            let mut m = String::new();
            let _ = (&mut mt).take(128).read_to_string(&mut m);
            if m.trim() == "application/vnd.oasis.opendocument.spreadsheet" {
                return Ok(ContainerFormat::Ods);
            }
        }
        if archive.by_name("xl/workbook.bin").is_ok() {
            return Ok(ContainerFormat::Xlsb);
        }
        if archive.by_name("xl/workbook.xml").is_ok() {
            return Ok(ContainerFormat::Xlsx);
        }
        if archive.by_name("content.xml").is_ok() && archive.by_name("[Content_Types].xml").is_err()
        {
            return Ok(ContainerFormat::Ods);
        }
        if let Ok(mut rels_file) = archive.by_name("_rels/.rels") {
            use std::io::Read as _;
            let mut buf = Vec::new();
            let _ = rels_file.read_to_end(&mut buf);
            if let Ok(entries) = crate::ooxml::reader::parse_relationships("_rels/.rels", &buf) {
                if let Some(doc) = entries.iter().find(|e| {
                    e.rel_type.ends_with("/officeDocument") || e.rel_type.contains("officeDocument")
                }) {
                    if doc.target.to_ascii_lowercase().ends_with(".bin") {
                        return Ok(ContainerFormat::Xlsb);
                    }
                    return Ok(ContainerFormat::Xlsx);
                }
            }
        }
        return Ok(ContainerFormat::Xlsx);
    }
    Err(GridError::Ooxml(
        "unrecognized Excel container format (expected ZIP/OOXML, BIFF12 .xlsb, OLE2 BIFF8 .xls, or MS-OFFCRYPTO)".into(),
    ))
}

/// Unified workbook loader dispatching `.xlsx`/`.xlsm`, `.xlsb` (BIFF12), `.xls` (BIFF8),
/// and encrypted MS-OFFCRYPTO (wrapping either `.xlsx` or `.xlsb`) or BIFF8 `FILEPASS`.
pub fn load_workbook_from_bytes_with_password(
    bytes: &[u8],
    password: Option<&str>,
) -> Result<Workbook, GridError> {
    match sniff_container(bytes)? {
        ContainerFormat::OffCrypto => {
            let Some(pw) = password.filter(|s| !s.is_empty()) else {
                return Err(GridError::PasswordRequired);
            };
            let decrypted = decrypt_offcrypto_xlsx(bytes, pw)?;
            match sniff_container(&decrypted)? {
                ContainerFormat::Xlsb => biff12::read_xlsb_bytes(&decrypted),
                _ => read_xlsx_bytes_plain(&decrypted),
            }
        }
        ContainerFormat::Xlsb => biff12::read_xlsb_bytes(bytes),
        ContainerFormat::Xlsx => read_xlsx_bytes_plain(bytes),
        ContainerFormat::Biff8 => biff8::read_xls_bytes(bytes, password),
        ContainerFormat::Ods => crate::ooxml::ods::read_ods_bytes(bytes),
    }
}

/// Loads any supported Excel workbook (`.xlsx`, `.xlsm`, `.xlsb`, `.xls`) from disk.
pub fn load_workbook_from_path_with_password(
    path: &Path,
    password: Option<&str>,
) -> Result<Workbook, GridError> {
    let bytes = std::fs::read(path).map_err(|e| GridError::Ooxml(format!("read error: {e}")))?;
    let wb = load_workbook_from_bytes_with_password(&bytes, password)?;
    wb.set_source_path(Some(crate::grid::workbook::normalize_display_source_path(
        path,
    )));
    Ok(wb)
}

/// Decodes a BIFF RK 32-bit packed number into an `f64`.
#[inline]
pub(crate) fn decode_rk(rk: u32) -> f64 {
    let mut val = if (rk & 0x02) != 0 {
        let signed = (rk as i32) >> 2;
        signed as f64
    } else {
        let hi = (rk & 0xFFFF_FFFC) as u64;
        f64::from_bits(hi << 32)
    };
    if (rk & 0x01) != 0 {
        val /= 100.0;
    }
    val
}

/// Resolves a BIFF indexed color against a workbook palette (`64, 65, 0x7FFF, 0xFFFF => None`).
#[inline]
pub(crate) fn resolve_indexed_color(palette: &IndexedPalette, idx: u16) -> Option<u32> {
    if matches!(idx, 64 | 65 | 0x7FFF | 0xFFFF) {
        return None;
    }
    palette.resolve(idx as u32)
}

/// Maps BIFF built-in name index byte (`0x00..=0x0D`) to OOXML `_xlnm.*` canonical name.
pub(crate) fn biff8_builtin_name(code: u8) -> &'static str {
    match code {
        0x00 => "_xlnm.Consolidate_Area",
        0x01 => "_xlnm.Auto_Open",
        0x02 => "_xlnm.Auto_Close",
        0x03 => "_xlnm.Extract",
        0x04 => "_xlnm.Database",
        0x05 => "_xlnm.Criteria",
        0x06 => "_xlnm.Print_Area",
        0x07 => "_xlnm.Print_Titles",
        0x08 => "_xlnm.Recorder",
        0x09 => "_xlnm.Data_Form",
        0x0A => "_xlnm.Auto_Activate",
        0x0B => "_xlnm.Auto_Deactivate",
        0x0C => "_xlnm.Sheet_Title",
        0x0D => "_xlnm._FilterDatabase",
        _ => "_xlnm.Unknown",
    }
}

/// Maps Excel border code `0..=13` into `(BorderLineStyle, BorderWeight)`.
#[inline]
pub(crate) fn biff_border_from_code(code: u8) -> (BorderLineStyle, BorderWeight) {
    match code {
        0 => (BorderLineStyle::None, BorderWeight::Thin),
        1 => (BorderLineStyle::Continuous, BorderWeight::Thin),
        2 => (BorderLineStyle::Continuous, BorderWeight::Medium),
        3 => (BorderLineStyle::Dash, BorderWeight::Thin),
        4 => (BorderLineStyle::Dot, BorderWeight::Thin),
        5 => (BorderLineStyle::Continuous, BorderWeight::Thick),
        6 => (BorderLineStyle::Double, BorderWeight::Thin),
        7 => (BorderLineStyle::Continuous, BorderWeight::Hairline),
        8 => (BorderLineStyle::Dash, BorderWeight::Medium),
        9 => (BorderLineStyle::DashDot, BorderWeight::Thin),
        10 => (BorderLineStyle::DashDot, BorderWeight::Medium),
        11 => (BorderLineStyle::DashDotDot, BorderWeight::Thin),
        12 => (BorderLineStyle::DashDotDot, BorderWeight::Medium),
        13 => (BorderLineStyle::SlantDashDot, BorderWeight::Medium),
        _ => (BorderLineStyle::Continuous, BorderWeight::Thin),
    }
}

/// Maps OOXML `_xlnm.*` canonical name to BIFF built-in name index byte (`0x00..=0x0D`).
pub(crate) fn biff8_builtin_code(name: &str) -> Option<u8> {
    if name.eq_ignore_ascii_case("_xlnm.Consolidate_Area") {
        Some(0x00)
    } else if name.eq_ignore_ascii_case("_xlnm.Auto_Open") {
        Some(0x01)
    } else if name.eq_ignore_ascii_case("_xlnm.Auto_Close") {
        Some(0x02)
    } else if name.eq_ignore_ascii_case("_xlnm.Extract") {
        Some(0x03)
    } else if name.eq_ignore_ascii_case("_xlnm.Database") {
        Some(0x04)
    } else if name.eq_ignore_ascii_case("_xlnm.Criteria") {
        Some(0x05)
    } else if name.eq_ignore_ascii_case("_xlnm.Print_Area") {
        Some(0x06)
    } else if name.eq_ignore_ascii_case("_xlnm.Print_Titles") {
        Some(0x07)
    } else if name.eq_ignore_ascii_case("_xlnm.Recorder") {
        Some(0x08)
    } else if name.eq_ignore_ascii_case("_xlnm.Data_Form") {
        Some(0x09)
    } else if name.eq_ignore_ascii_case("_xlnm.Auto_Activate") {
        Some(0x0A)
    } else if name.eq_ignore_ascii_case("_xlnm.Auto_Deactivate") {
        Some(0x0B)
    } else if name.eq_ignore_ascii_case("_xlnm.Sheet_Title") {
        Some(0x0C)
    } else if name.eq_ignore_ascii_case("_xlnm._FilterDatabase") {
        Some(0x0D)
    } else {
        None
    }
}

/// Maps `(BorderLineStyle, BorderWeight)` into BIFF border code `0..=13`.
#[inline]
pub(crate) fn biff_code_from_border(line: BorderLineStyle, weight: BorderWeight) -> u8 {
    match (line, weight) {
        (BorderLineStyle::None, _) => 0,
        (BorderLineStyle::Continuous, BorderWeight::Hairline) => 7,
        (BorderLineStyle::Continuous, BorderWeight::Thin) => 1,
        (BorderLineStyle::Continuous, BorderWeight::Medium) => 2,
        (BorderLineStyle::Continuous, BorderWeight::Thick) => 5,
        (BorderLineStyle::Dash, BorderWeight::Medium | BorderWeight::Thick) => 8,
        (BorderLineStyle::Dash, _) => 3,
        (BorderLineStyle::Dot, _) => 4,
        (BorderLineStyle::Double, _) => 6,
        (BorderLineStyle::DashDot, BorderWeight::Medium | BorderWeight::Thick) => 10,
        (BorderLineStyle::DashDot, _) => 9,
        (BorderLineStyle::DashDotDot, BorderWeight::Medium | BorderWeight::Thick) => 12,
        (BorderLineStyle::DashDotDot, _) => 11,
        (BorderLineStyle::SlantDashDot, _) => 13,
    }
}

#[inline]
pub(crate) fn biff_code_from_fill_pattern(pat: FillPattern) -> u8 {
    match pat {
        FillPattern::None | FillPattern::Automatic => 0,
        FillPattern::Solid => 1,
        FillPattern::Gray50 => 2,
        FillPattern::Gray75 => 3,
        FillPattern::Gray25 => 4,
        FillPattern::Horizontal => 5,
        FillPattern::Vertical => 6,
        FillPattern::Down => 7,
        FillPattern::Up => 8,
        FillPattern::Grid => 9,
        FillPattern::Checker => 10,
        FillPattern::LightHorizontal => 11,
        FillPattern::LightVertical => 12,
        FillPattern::LightDown => 13,
        FillPattern::LightUp => 14,
        FillPattern::SemiGray75 => 15,
        FillPattern::CrissCross => 16,
        FillPattern::Gray16 => 17,
        FillPattern::Gray8 => 18,
        FillPattern::LinearGradient | FillPattern::RectangularGradient => 1,
    }
}

#[inline]
pub(crate) fn biff_fill_pattern_from_code(code: u8) -> FillPattern {
    match code {
        0 => FillPattern::None,
        1 => FillPattern::Solid,
        2 => FillPattern::Gray50,
        3 => FillPattern::Gray75,
        4 => FillPattern::Gray25,
        5 => FillPattern::Horizontal,
        6 => FillPattern::Vertical,
        7 => FillPattern::Down,
        8 => FillPattern::Up,
        9 => FillPattern::Grid,
        10 => FillPattern::Checker,
        11 => FillPattern::LightHorizontal,
        12 => FillPattern::LightVertical,
        13 => FillPattern::LightDown,
        14 => FillPattern::LightUp,
        15 => FillPattern::SemiGray75,
        16 => FillPattern::CrissCross,
        17 => FillPattern::Gray16,
        18 => FillPattern::Gray8,
        _ => FillPattern::None,
    }
}

#[inline]
pub(crate) fn ensure_valid_cell_style(mut st: CellStyle) -> CellStyle {
    if st.font.name.trim().is_empty() {
        st.font.name = "Calibri".to_string();
    }
    if st.font.size <= 0.0 || !st.font.size.is_finite() {
        st.font.size = 11.0;
    }
    st.canonicalize();
    st
}

#[inline]
pub(crate) fn resolve_loaded_style_id(
    cell_style_id: Option<u32>,
    row_style_id: Option<u32>,
    col_style_id: Option<u32>,
    default_style_id: Option<u32>,
) -> Option<u32> {
    cell_style_id
        .or(row_style_id)
        .or(col_style_id)
        .or(default_style_id)
}

pub(crate) fn sanitize_margins(m: &mut PageMarginsSpec) {
    if !m.left.is_finite() || m.left < 0.0 {
        m.left = 0.7;
    }
    if !m.right.is_finite() || m.right < 0.0 {
        m.right = 0.7;
    }
    if !m.top.is_finite() || m.top < 0.0 {
        m.top = 0.75;
    }
    if !m.bottom.is_finite() || m.bottom < 0.0 {
        m.bottom = 0.75;
    }
    if !m.header.is_finite() || m.header < 0.0 {
        m.header = 0.3;
    }
    if !m.footer.is_finite() || m.footer < 0.0 {
        m.footer = 0.3;
    }
}

#[inline]
pub(crate) fn biff_print_errors(code: u8) -> PrintErrorsMode {
    match code & 0x03 {
        1 => PrintErrorsMode::Blank,
        2 => PrintErrorsMode::Dash,
        3 => PrintErrorsMode::Na,
        _ => PrintErrorsMode::Displayed,
    }
}

#[inline]
pub(crate) fn biff_print_comments(has_comments_bit: bool, end_bit: bool) -> PrintCommentsMode {
    if !has_comments_bit {
        PrintCommentsMode::None
    } else if end_bit {
        PrintCommentsMode::End
    } else {
        PrintCommentsMode::InPlace
    }
}

/// `ranges_unmarked`: written by HMS-ECELL up to 0.1.2, which gave no sign of the formulas that
/// work on whole ranges.
pub(crate) fn finalize_loaded_workbook(
    mut wb: Workbook,
    sheets: Vec<Worksheet>,
    formulas: Vec<(String, CellCoord, String)>,
    defined_names: Vec<DefinedName>,
    ranges_unmarked: bool,
) -> Result<Workbook, GridError> {
    wb.set_loaded_sheets(sheets);
    wb.set_loaded_defined_names(defined_names);
    if !ranges_unmarked {
        crate::formula::array_class::mark_loaded_formulas(&mut wb);
    }
    for (sheet_name, coord, read) in formulas {
        let formula = wb
            .sheet(&sheet_name)
            .ok()
            .and_then(|ws| ws.get_record(coord)?.formula.clone())
            .unwrap_or(read);
        wb.sync_formula_deps_only(&sheet_name, coord, &formula);
        wb.mark_cell_dirty(&sheet_name, coord);
    }
    wb.reconcile_loaded_filter_hidden_rows();
    wb.eval_if_auto();
    Ok(wb)
}
