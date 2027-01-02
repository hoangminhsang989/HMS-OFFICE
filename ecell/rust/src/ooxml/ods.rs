//! ODF 1.3 OpenDocument Spreadsheet (`.ods`) native Rust reader & writer.

use std::collections::{HashMap, HashSet};
use std::fs;
use std::io::{Cursor, Read, Write};
use std::path::Path;

use quick_xml::events::{BytesDecl, BytesEnd, BytesStart, BytesText, Event};
use quick_xml::Writer;
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipArchive, ZipWriter};

use crate::biff::finalize_loaded_workbook;
use crate::format::{date_to_serial, serial_to_date_hms};
use crate::grid::{
    BorderEdge, BorderLineStyle, BorderWeight, CellCoord, CellRecord, CellStyle, ExcelError,
    FillPattern, FillStyle, GridError, HorizontalAlign, SheetVisibility, StoredValue,
    UnderlineStyle, VerticalAlign, Workbook, Worksheet,
};
use crate::{MAX_COLS, MAX_ROWS};

use super::{
    for_each_xml_event, get_attr, push_xml_text_or_ref, row_height_pt_to_px, row_height_px_to_pt,
};

const ODS_MIMETYPE: &str = "application/vnd.oasis.opendocument.spreadsheet";
const MAX_REPEAT_COLUMNS: usize = 512;
const MAX_REPEAT_ROWS: usize = 65_536;

/// Reads an OpenDocument Spreadsheet (`.ods`) byte buffer into a `Workbook`.
pub fn read_ods_bytes(bytes: &[u8]) -> Result<Workbook, GridError> {
    let mut archive = ZipArchive::new(Cursor::new(bytes))
        .map_err(|e| GridError::Ooxml(format!("invalid ODS ZIP archive: {e}")))?;

    let content_bytes = read_zip_part_opt(&mut archive, "content.xml")?
        .ok_or_else(|| GridError::Ooxml("ODS archive is missing content.xml".into()))?;
    let styles_bytes = read_zip_part_opt(&mut archive, "styles.xml")?;

    let mut style_ctx = OdsReadStyleContext::default();
    if let Some(sb) = styles_bytes.as_deref() {
        parse_ods_styles_doc(sb, "styles.xml", &mut style_ctx)?;
    }

    parse_ods_content(&content_bytes, &mut style_ctx)
}

/// Reads an OpenDocument Spreadsheet (`.ods`) from disk into a `Workbook`.
pub fn read_ods_path(path: &Path) -> Result<Workbook, GridError> {
    let bytes = fs::read(path)?;
    read_ods_bytes(&bytes)
}

/// Writes a `Workbook` into an ODF 1.3 OpenDocument Spreadsheet (`.ods`) byte buffer.
pub fn write_ods_bytes(wb: &Workbook) -> Result<Vec<u8>, GridError> {
    let mut buf = Cursor::new(Vec::new());
    {
        let mut zw = ZipWriter::new(&mut buf);
        // Per ODF 1.3 Part 2 §3.3, `mimetype` MUST be the first entry and stored uncompressed.
        let stored = SimpleFileOptions::default().compression_method(CompressionMethod::Stored);
        zw.start_file("mimetype", stored).map_err(zip_err)?;
        zw.write_all(ODS_MIMETYPE.as_bytes())
            .map_err(|e| GridError::Io(e.to_string()))?;

        let deflated = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);

        zw.start_file("META-INF/manifest.xml", deflated)
            .map_err(zip_err)?;
        write_manifest_xml(&mut zw)?;

        zw.start_file("meta.xml", deflated).map_err(zip_err)?;
        write_meta_xml(&mut zw)?;

        zw.start_file("styles.xml", deflated).map_err(zip_err)?;
        write_ods_styles_xml(&mut zw)?;

        zw.start_file("content.xml", deflated).map_err(zip_err)?;
        write_ods_content_xml(&mut zw, wb)?;

        zw.finish().map_err(zip_err)?;
    }
    Ok(buf.into_inner())
}

/// Writes a `Workbook` to disk as an ODF 1.3 OpenDocument Spreadsheet (`.ods`).
pub fn write_ods_path(wb: &Workbook, path: &Path) -> Result<(), GridError> {
    let bytes = write_ods_bytes(wb)?;
    crate::safe_write::write_file(path, &bytes)?;
    Ok(())
}

fn zip_err(err: zip::result::ZipError) -> GridError {
    GridError::Ooxml(format!("ODS ZIP error: {err}"))
}

fn read_zip_part_opt<R: Read + std::io::Seek>(
    archive: &mut ZipArchive<R>,
    target: &str,
) -> Result<Option<Vec<u8>>, GridError> {
    let mut matched_idx = None;
    for i in 0..archive.len() {
        if let Ok(f) = archive.by_index(i) {
            if f.name().eq_ignore_ascii_case(target) {
                matched_idx = Some(i);
                break;
            }
        }
    }
    let Some(idx) = matched_idx else {
        return Ok(None);
    };
    let mut entry = archive.by_index(idx).map_err(zip_err)?;
    let mut data = Vec::with_capacity(entry.size().min(16 * 1024 * 1024) as usize);
    entry
        .read_to_end(&mut data)
        .map_err(|e| GridError::Io(e.to_string()))?;
    Ok(Some(data))
}

// ---------------------------------------------------------------------------
// ODF Style Registry (Reader)
// ---------------------------------------------------------------------------

#[derive(Debug, Default)]
struct OdsReadStyleContext {
    table_visible: HashMap<String, bool>,
    col_widths_px: HashMap<String, f64>,
    row_heights_px: HashMap<String, f64>,
    data_styles: HashMap<String, String>,
    cell_styles: HashMap<String, (CellStyle, Option<String>)>,
}

fn attr_local(e: &BytesStart<'_>, wanted_local: &str) -> Result<Option<String>, GridError> {
    Ok(get_attr(e, wanted_local))
}

fn parse_ods_color(raw: &str) -> Option<u32> {
    let s = raw.trim();
    let hex = s.strip_prefix('#').unwrap_or(s);
    if hex.len() == 6 && hex.bytes().all(|b| b.is_ascii_hexdigit()) {
        u32::from_str_radix(hex, 16).ok()
    } else {
        None
    }
}

fn parse_ods_length_pt(raw: &str) -> Option<f64> {
    let s = raw.trim();
    if let Some(v) = s.strip_suffix("pt") {
        v.trim().parse::<f64>().ok().filter(|n| n.is_finite())
    } else if let Some(v) = s.strip_suffix("in") {
        v.trim()
            .parse::<f64>()
            .ok()
            .filter(|n| n.is_finite())
            .map(|x| x * 72.0)
    } else if let Some(v) = s.strip_suffix("cm") {
        v.trim()
            .parse::<f64>()
            .ok()
            .filter(|n| n.is_finite())
            .map(|x| x * 72.0 / 2.54)
    } else if let Some(v) = s.strip_suffix("mm") {
        v.trim()
            .parse::<f64>()
            .ok()
            .filter(|n| n.is_finite())
            .map(|x| x * 72.0 / 25.4)
    } else if let Some(v) = s.strip_suffix("px") {
        v.trim()
            .parse::<f64>()
            .ok()
            .filter(|n| n.is_finite())
            .map(|x| x * 72.0 / 96.0)
    } else {
        s.parse::<f64>().ok().filter(|n| n.is_finite())
    }
}

fn parse_ods_border_edge(raw: &str) -> BorderEdge {
    let trimmed = raw.trim();
    if trimmed.is_empty() || trimmed.eq_ignore_ascii_case("none") {
        return BorderEdge::default();
    }
    let mut line_style = BorderLineStyle::Continuous;
    let mut weight = BorderWeight::Thin;
    let mut color_rgb = None;
    for tok in trimmed.split_whitespace() {
        if let Some(c) = parse_ods_color(tok) {
            color_rgb = Some(c);
        } else if let Some(pt) = parse_ods_length_pt(tok) {
            weight = if pt >= 2.2 {
                BorderWeight::Thick
            } else if pt >= 1.2 {
                BorderWeight::Medium
            } else if pt <= 0.45 {
                BorderWeight::Hairline
            } else {
                BorderWeight::Thin
            };
        } else {
            line_style = match tok.to_ascii_lowercase().as_str() {
                "none" | "hidden" => BorderLineStyle::None,
                "dashed" => BorderLineStyle::Dash,
                "dotted" => BorderLineStyle::Dot,
                "double" => BorderLineStyle::Double,
                _ => BorderLineStyle::Continuous,
            };
        }
    }
    let mut edge = BorderEdge {
        line_style,
        weight,
        color_rgb,
    };
    edge.canonicalize();
    edge
}

#[derive(Default)]
struct StyleParseState {
    in_style: bool,
    cur_name: String,
    cur_family: String,
    cur_data_style: Option<String>,
    cur_cell_style: CellStyle,
    cur_num_kind: Option<&'static str>,
    cur_num_style_name: String,
    cur_num_format: String,
    cur_num_text: Option<String>,
}

impl StyleParseState {
    fn handle_start(
        &mut self,
        e: &BytesStart<'_>,
        local: &str,
        ctx: &mut OdsReadStyleContext,
    ) -> Result<(), GridError> {
        match local {
            "style" => {
                self.in_style = true;
                self.cur_name = attr_local(e, "name")?.unwrap_or_default();
                self.cur_family = attr_local(e, "family")?.unwrap_or_default();
                self.cur_data_style = attr_local(e, "data-style-name")?;
                self.cur_cell_style = CellStyle::default();
            }
            "table-properties" if self.in_style && self.cur_family == "table" => {
                if let Some(disp) = attr_local(e, "display")? {
                    ctx.table_visible
                        .insert(self.cur_name.clone(), !disp.eq_ignore_ascii_case("false"));
                }
            }
            "table-column-properties" if self.in_style && self.cur_family == "table-column" => {
                if let Some(w) = attr_local(e, "column-width")?
                    .as_deref()
                    .and_then(parse_ods_length_pt)
                {
                    let px = row_height_pt_to_px(w).max(4.0);
                    ctx.col_widths_px.insert(self.cur_name.clone(), px);
                }
            }
            "table-row-properties" if self.in_style && self.cur_family == "table-row" => {
                if let Some(h) = attr_local(e, "row-height")?
                    .as_deref()
                    .and_then(parse_ods_length_pt)
                {
                    let px = row_height_pt_to_px(h).max(1.0);
                    ctx.row_heights_px.insert(self.cur_name.clone(), px);
                }
            }
            "table-cell-properties" if self.in_style && self.cur_family == "table-cell" => {
                if let Some(bg) = attr_local(e, "background-color")? {
                    if !bg.eq_ignore_ascii_case("transparent") {
                        if let Some(rgb) = parse_ods_color(&bg) {
                            self.cur_cell_style.fill = FillStyle {
                                pattern: FillPattern::Solid,
                                fg_rgb: Some(rgb),
                                bg_rgb: None,
                                gradient_degree: 0,
                            };
                        }
                    }
                }
                if let Some(b) = attr_local(e, "border")? {
                    let edge = parse_ods_border_edge(&b);
                    self.cur_cell_style.borders.top = edge;
                    self.cur_cell_style.borders.bottom = edge;
                    self.cur_cell_style.borders.left = edge;
                    self.cur_cell_style.borders.right = edge;
                }
                if let Some(b) = attr_local(e, "border-top")? {
                    self.cur_cell_style.borders.top = parse_ods_border_edge(&b);
                }
                if let Some(b) = attr_local(e, "border-bottom")? {
                    self.cur_cell_style.borders.bottom = parse_ods_border_edge(&b);
                }
                if let Some(b) = attr_local(e, "border-left")? {
                    self.cur_cell_style.borders.left = parse_ods_border_edge(&b);
                }
                if let Some(b) = attr_local(e, "border-right")? {
                    self.cur_cell_style.borders.right = parse_ods_border_edge(&b);
                }
                if let Some(va) = attr_local(e, "vertical-align")? {
                    self.cur_cell_style.alignment.vertical = match va.to_ascii_lowercase().as_str()
                    {
                        "top" => VerticalAlign::Top,
                        "middle" => VerticalAlign::Center,
                        _ => VerticalAlign::Bottom,
                    };
                }
                if let Some(wrap) = attr_local(e, "wrap-option")? {
                    self.cur_cell_style.alignment.wrap_text = wrap.eq_ignore_ascii_case("wrap");
                }
            }
            "paragraph-properties" if self.in_style && self.cur_family == "table-cell" => {
                if let Some(ta) = attr_local(e, "text-align")? {
                    self.cur_cell_style.alignment.horizontal =
                        match ta.to_ascii_lowercase().as_str() {
                            "start" | "left" => HorizontalAlign::Left,
                            "center" => HorizontalAlign::Center,
                            "end" | "right" => HorizontalAlign::Right,
                            "justify" => HorizontalAlign::Justify,
                            _ => HorizontalAlign::General,
                        };
                }
            }
            "text-properties" if self.in_style && self.cur_family == "table-cell" => {
                if let Some(ff) = attr_local(e, "font-family")? {
                    let clean = ff.trim().trim_matches('\'').trim_matches('"');
                    if !clean.is_empty() {
                        self.cur_cell_style.font.name = clean.to_string();
                    }
                }
                if let Some(fs) = attr_local(e, "font-size")?
                    .as_deref()
                    .and_then(parse_ods_length_pt)
                {
                    if fs > 1.0 && fs <= 409.0 {
                        self.cur_cell_style.font.size = fs;
                    }
                }
                if let Some(fw) = attr_local(e, "font-weight")? {
                    self.cur_cell_style.font.bold = fw.eq_ignore_ascii_case("bold")
                        || fw.parse::<u32>().is_ok_and(|w| w >= 600);
                }
                if let Some(fst) = attr_local(e, "font-style")? {
                    self.cur_cell_style.font.italic = fst.eq_ignore_ascii_case("italic");
                }
                if let Some(ul) = attr_local(e, "text-underline-style")? {
                    self.cur_cell_style.font.underline = if ul.eq_ignore_ascii_case("none") {
                        UnderlineStyle::None
                    } else {
                        UnderlineStyle::Single
                    };
                }
                if let Some(lt) = attr_local(e, "text-line-through-style")? {
                    self.cur_cell_style.font.strikethrough = !lt.eq_ignore_ascii_case("none");
                }
                if let Some(c) = attr_local(e, "color")?.as_deref().and_then(parse_ods_color) {
                    self.cur_cell_style.font.color_rgb = Some(c);
                }
            }
            "number-style" | "currency-style" | "percentage-style" | "date-style"
            | "time-style" | "text-style" => {
                self.cur_num_kind = Some(match local {
                    "date-style" => "date",
                    "time-style" => "time",
                    "text-style" => "text",
                    _ => "number",
                });
                self.cur_num_style_name = attr_local(e, "name")?.unwrap_or_default();
                self.cur_num_format.clear();
            }
            _ if self.cur_num_kind.is_some() => {
                let long = attr_local(e, "style")?.is_some_and(|v| v == "long");
                let count = |name: &str| -> Result<Option<usize>, GridError> {
                    Ok(attr_local(e, name)?.and_then(|v| v.parse::<usize>().ok()))
                };
                let pick =
                    |short: &'static str, full: &'static str| if long { full } else { short };
                let piece = match local {
                    "number" | "scientific-number" => {
                        let dec = count("decimal-places")?;
                        let whole = count("min-integer-digits")?.unwrap_or(1);
                        let grouped = attr_local(e, "grouping")?.is_some_and(|v| v == "true");
                        if local == "number" && dec.is_none() && !grouped && whole <= 1 {
                            "General".to_string()
                        } else {
                            let mut f = "0".repeat(whole.min(15));
                            if grouped {
                                while f.len() < 4 {
                                    f.insert(0, '#');
                                }
                                let cut = f.len() - 3;
                                f.insert(cut, ',');
                            } else if f.is_empty() {
                                f.push('#');
                            }
                            let dec = dec.unwrap_or(0).min(10);
                            if dec > 0 {
                                f.push('.');
                                let fixed = count("min-decimal-places")?.unwrap_or(dec).min(dec);
                                f.push_str(&"0".repeat(fixed));
                                f.push_str(&"#".repeat(dec - fixed));
                            }
                            if local == "scientific-number" {
                                let exp = count("min-exponent-digits")?.unwrap_or(2).clamp(1, 4);
                                f.push_str("E+");
                                f.push_str(&"0".repeat(exp));
                            }
                            f
                        }
                    }
                    "fraction" => {
                        let den = count("min-denominator-digits")?.unwrap_or(1).clamp(1, 3);
                        format!("# ?/{}", "?".repeat(den))
                    }
                    "day" => pick("d", "dd").to_string(),
                    "month" => {
                        if attr_local(e, "textual")?.is_some_and(|v| v == "true") {
                            pick("mmm", "mmmm").to_string()
                        } else {
                            pick("m", "mm").to_string()
                        }
                    }
                    "year" => pick("yy", "yyyy").to_string(),
                    "day-of-week" => pick("ddd", "dddd").to_string(),
                    "hours" => pick("h", "hh").to_string(),
                    "minutes" => pick("m", "mm").to_string(),
                    "seconds" => {
                        let mut f = pick("s", "ss").to_string();
                        if let Some(dec) = count("decimal-places")?.filter(|&d| d > 0) {
                            f.push('.');
                            f.push_str(&"0".repeat(dec.min(3)));
                        }
                        f
                    }
                    "am-pm" => "AM/PM".to_string(),
                    "text-content" => "@".to_string(),
                    "text" | "currency-symbol" => {
                        self.cur_num_text = Some(String::new());
                        String::new()
                    }
                    _ => String::new(),
                };
                self.cur_num_format.push_str(&piece);
            }
            _ => {}
        }
        Ok(())
    }

    fn handle_text(&mut self, ev: &Event<'_>) -> Result<(), GridError> {
        match self.cur_num_text.as_mut() {
            Some(text) => push_xml_text_or_ref(text, ev),
            None => Ok(()),
        }
    }

    fn handle_end(&mut self, local: &str, ctx: &mut OdsReadStyleContext) {
        match local {
            "text" | "currency-symbol" if self.cur_num_text.is_some() => {
                let text = self.cur_num_text.take().unwrap_or_default();
                let bare = match self.cur_num_kind {
                    Some("number") => "%-+() $",
                    _ => " /-:.,",
                };
                if text.chars().all(|c| bare.contains(c)) {
                    self.cur_num_format.push_str(&text);
                } else {
                    let text = text.replace('"', "");
                    self.cur_num_format.push_str(&format!("\"{text}\""));
                }
            }
            "style" if self.in_style => {
                if self.cur_family == "table-cell" && !self.cur_name.is_empty() {
                    let mut st = self.cur_cell_style.clone();
                    st.canonicalize();
                    ctx.cell_styles
                        .insert(self.cur_name.clone(), (st, self.cur_data_style.take()));
                }
                self.in_style = false;
                self.cur_name.clear();
                self.cur_family.clear();
            }
            "number-style" | "currency-style" | "percentage-style" | "date-style"
            | "time-style" | "text-style" => {
                if self.cur_num_kind.take().is_some() && !self.cur_num_style_name.is_empty() {
                    let fmt = std::mem::take(&mut self.cur_num_format);
                    if !fmt.is_empty() {
                        ctx.data_styles.insert(self.cur_num_style_name.clone(), fmt);
                    }
                }
                self.cur_num_style_name.clear();
            }
            _ => {}
        }
    }
}

fn parse_ods_styles_doc(
    bytes: &[u8],
    ctx_name: &str,
    ctx: &mut OdsReadStyleContext,
) -> Result<(), GridError> {
    let mut state = StyleParseState::default();
    for_each_xml_event(bytes, ctx_name, |ev| {
        match &ev {
            Event::Start(e) => {
                let ln = e.name().local_name();
                let local = ln.as_ref();
                state.handle_start(e, local, ctx)?;
            }
            Event::Empty(e) => {
                let ln = e.name().local_name();
                let local = ln.as_ref();
                state.handle_start(e, local, ctx)?;
                state.handle_end(local, ctx);
            }
            Event::End(e) => {
                let ln = e.name().local_name();
                let local = ln.as_ref();
                state.handle_end(local, ctx);
            }
            Event::Text(_) | Event::GeneralRef(_) | Event::CData(_) => state.handle_text(&ev)?,
            _ => {}
        }
        Ok(())
    })
}

// ---------------------------------------------------------------------------
// Content XML Parser (ODS -> Workbook)
// ---------------------------------------------------------------------------

#[derive(Debug, Clone)]
struct PendingOdsCell {
    value_type: Option<String>,
    num_value: Option<f64>,
    bool_value: Option<bool>,
    date_value: Option<String>,
    string_value: Option<String>,
    formula: Option<String>,
    style_name: Option<String>,
    repeat_cols: usize,
    col_span: usize,
    row_span: usize,
    paragraphs: Vec<String>,
    cur_p: String,
    in_p: bool,
}

impl PendingOdsCell {
    fn from_elem(e: &BytesStart<'_>) -> Result<Self, GridError> {
        Ok(Self {
            value_type: attr_local(e, "value-type")?,
            num_value: attr_local(e, "value")?.and_then(|s| s.trim().parse::<f64>().ok()),
            bool_value: attr_local(e, "boolean-value")?
                .map(|s| s.trim().eq_ignore_ascii_case("true")),
            date_value: attr_local(e, "date-value")?,
            string_value: attr_local(e, "string-value")?,
            formula: attr_local(e, "formula")?,
            style_name: attr_local(e, "style-name")?,
            repeat_cols: attr_local(e, "number-columns-repeated")?
                .and_then(|s| s.parse::<usize>().ok())
                .unwrap_or(1)
                .max(1),
            col_span: attr_local(e, "number-columns-spanned")?
                .and_then(|s| s.parse::<usize>().ok())
                .unwrap_or(1)
                .max(1),
            row_span: attr_local(e, "number-rows-spanned")?
                .and_then(|s| s.parse::<usize>().ok())
                .unwrap_or(1)
                .max(1),
            paragraphs: Vec::new(),
            cur_p: String::new(),
            in_p: false,
        })
    }

    fn has_meaningful_data(&self) -> bool {
        self.formula.is_some()
            || self.num_value.is_some()
            || self.bool_value.is_some()
            || self.date_value.is_some()
            || self.string_value.is_some()
            || !self.paragraphs.is_empty()
            || self.col_span > 1
            || self.row_span > 1
    }
}

fn parse_ods_iso_date_serial(raw: &str, date_1904: bool) -> Option<f64> {
    let trimmed = raw.trim();
    let (date_part, time_part) = trimmed.split_once('T').unwrap_or((trimmed, ""));
    let mut parts = date_part.split('-');
    let y: i64 = parts.next()?.parse().ok()?;
    let m: i64 = parts.next()?.parse().ok()?;
    let d: i64 = parts.next()?.parse().ok()?;
    let base = date_to_serial(y, m, d, date_1904).ok()? as f64;
    if time_part.is_empty() {
        return Some(base);
    }
    let clean_t = time_part.trim_end_matches('Z');
    let mut tparts = clean_t.split(':');
    let hh: f64 = tparts.next().and_then(|s| s.parse().ok()).unwrap_or(0.0);
    let mm: f64 = tparts.next().and_then(|s| s.parse().ok()).unwrap_or(0.0);
    let ss: f64 = tparts.next().and_then(|s| s.parse().ok()).unwrap_or(0.0);
    Some(base + (hh * 3600.0 + mm * 60.0 + ss) / 86_400.0)
}

fn unwrap_ods_ref_token(inner: &str) -> String {
    // Examples: ".A1:.B5", ".A1", "$Sheet2.$A$1:.B5", "'Sheet 2'.A1:.'Sheet 2'.B5"
    let clean_half = |half: &str| -> (Option<String>, String) {
        let h = half.trim();
        if let Some((sh, cell)) = h.rsplit_once('.') {
            let sh_trim = sh.trim();
            let sh_clean = sh_trim.strip_prefix('$').unwrap_or(sh_trim).trim();
            if sh_clean.is_empty() {
                (None, cell.to_string())
            } else {
                (Some(sh_clean.to_string()), cell.to_string())
            }
        } else {
            (None, h.to_string())
        }
    };
    if let Some((left, right)) = inner.split_once(':') {
        let (lsh, lc) = clean_half(left);
        let (_rsh, rc) = clean_half(right);
        if let Some(sh) = lsh {
            format!("{sh}!{lc}:{rc}")
        } else {
            format!("{lc}:{rc}")
        }
    } else {
        let (sh, c) = clean_half(inner);
        if let Some(s) = sh {
            format!("{s}!{c}")
        } else {
            c
        }
    }
}

/// Converts OpenFormula (`of:=SUM([.A1:.A5];[.B1])`) to Excel syntax (`=SUM(A1:A5,B1)`).
pub fn openformula_to_excel(raw: &str) -> String {
    let stripped = raw
        .trim()
        .strip_prefix("of:")
        .or_else(|| raw.trim().strip_prefix("oooc:"))
        .unwrap_or(raw.trim());
    let body = stripped.trim();
    let with_eq = if body.starts_with('=') {
        body.to_string()
    } else {
        format!("={body}")
    };

    let bytes = with_eq.as_bytes();
    let mut out = String::with_capacity(with_eq.len());
    let mut i = 0usize;
    let mut in_quotes = false;
    let mut brace_depth = 0usize;

    while i < bytes.len() {
        let ch = with_eq[i..].chars().next().unwrap_or('\0');
        let clen = ch.len_utf8();
        if ch == '"' {
            out.push('"');
            i += clen;
            if in_quotes && i < bytes.len() && bytes[i] == b'"' {
                out.push('"');
                i += 1;
            } else {
                in_quotes = !in_quotes;
            }
            continue;
        }
        if in_quotes {
            out.push(ch);
            i += clen;
            continue;
        }
        if ch == '{' {
            brace_depth += 1;
            out.push(ch);
            i += clen;
            continue;
        }
        if ch == '}' {
            brace_depth = brace_depth.saturating_sub(1);
            out.push(ch);
            i += clen;
            continue;
        }
        if ch == ';' && brace_depth == 0 {
            out.push(',');
            i += clen;
            continue;
        }
        if ch == '[' {
            if let Some(rel_end) = with_eq[i + 1..].find(']') {
                let inner = &with_eq[i + 1..i + 1 + rel_end];
                out.push_str(&unwrap_ods_ref_token(inner));
                i = i + 1 + rel_end + 1;
                continue;
            }
        }
        out.push(ch);
        i += clen;
    }
    out
}

/// Converts an Excel formula (`=SUM(A1:A5, Sheet2!B1)`) into OpenFormula (`of:=SUM([.A1:.A5];[Sheet2.B1])`).
pub fn excel_formula_to_openformula(formula: &str) -> String {
    let body = formula.trim();
    let expr = body.strip_prefix('=').unwrap_or(body);
    let mut out = String::from("of:=");
    let bytes = expr.as_bytes();
    let mut i = 0usize;
    let mut in_quotes = false;
    let mut brace_depth = 0usize;

    let parse_a1_ref = |slice: &str| -> Option<(usize, String)> {
        let sb = slice.as_bytes();
        let mut p = 0usize;
        if p < sb.len() && sb[p] == b'$' {
            p += 1;
        }
        let col_start = p;
        while p < sb.len() && sb[p].is_ascii_alphabetic() {
            p += 1;
        }
        let col_len = p - col_start;
        if !(1..=3).contains(&col_len) {
            return None;
        }
        if p < sb.len() && sb[p] == b'$' {
            p += 1;
        }
        let row_start = p;
        while p < sb.len() && sb[p].is_ascii_digit() {
            p += 1;
        }
        if p == row_start {
            return None;
        }
        if p < sb.len() && (sb[p].is_ascii_alphanumeric() || sb[p] == b'_' || sb[p] == b'(') {
            return None;
        }
        Some((p, slice[..p].to_string()))
    };

    while i < bytes.len() {
        let ch = expr[i..].chars().next().unwrap_or('\0');
        let clen = ch.len_utf8();
        if ch == '"' {
            out.push('"');
            i += clen;
            if in_quotes && i < bytes.len() && bytes[i] == b'"' {
                out.push('"');
                i += 1;
            } else {
                in_quotes = !in_quotes;
            }
            continue;
        }
        if in_quotes {
            out.push(ch);
            i += clen;
            continue;
        }
        if ch == '{' {
            brace_depth += 1;
            out.push(ch);
            i += clen;
            continue;
        }
        if ch == '}' {
            brace_depth = brace_depth.saturating_sub(1);
            out.push(ch);
            i += clen;
            continue;
        }
        if ch == ',' && brace_depth == 0 {
            out.push(';');
            i += clen;
            continue;
        }

        let prev_ident = i > 0
            && (bytes[i - 1].is_ascii_alphanumeric()
                || bytes[i - 1] == b'_'
                || bytes[i - 1] == b'$'
                || bytes[i - 1] == b'.');

        if !prev_ident {
            // Optional sheet prefix: 'Sheet Name'! or SheetName!
            let mut ref_pos = i;
            let mut sheet_prefix: Option<String> = None;
            if ch == '\'' {
                let mut q = i + 1;
                while q < bytes.len() {
                    if bytes[q] == b'\'' {
                        if q + 1 < bytes.len() && bytes[q + 1] == b'\'' {
                            q += 2;
                            continue;
                        }
                        if q + 1 < bytes.len() && bytes[q + 1] == b'!' {
                            sheet_prefix = Some(expr[i..=q].to_string());
                            ref_pos = q + 2;
                        }
                        break;
                    }
                    q += 1;
                }
            } else if ch.is_ascii_alphanumeric() || ch == '_' {
                let mut scan = i;
                while scan < bytes.len()
                    && (bytes[scan].is_ascii_alphanumeric() || bytes[scan] == b'_')
                {
                    scan += 1;
                }
                if scan < bytes.len() && bytes[scan] == b'!' {
                    sheet_prefix = Some(expr[i..scan].to_string());
                    ref_pos = scan + 1;
                }
            }

            if let Some((len1, r1)) = parse_a1_ref(&expr[ref_pos..]) {
                let after1 = ref_pos + len1;
                let sh_str = sheet_prefix.as_deref().unwrap_or("");
                if after1 < bytes.len() && bytes[after1] == b':' {
                    if let Some((len2, r2)) = parse_a1_ref(&expr[after1 + 1..]) {
                        out.push_str(&format!("[{sh_str}.{r1}:.{r2}]"));
                        i = after1 + 1 + len2;
                        continue;
                    }
                }
                out.push_str(&format!("[{sh_str}.{r1}]"));
                i = after1;
                continue;
            }
        }

        out.push(ch);
        i += clen;
    }
    out
}

fn resolve_ods_style_id(
    wb: &mut Workbook,
    style_cache: &mut HashMap<String, u32>,
    style_ctx: &OdsReadStyleContext,
    style_name: Option<&str>,
) -> u32 {
    let Some(name) = style_name.filter(|s| !s.is_empty()) else {
        return 0;
    };
    if let Some(&sid) = style_cache.get(name) {
        return sid;
    }
    if let Some((base_st, data_style_name)) = style_ctx.cell_styles.get(name) {
        let mut st = base_st.clone();
        if let Some(ds_name) = data_style_name.as_deref() {
            if let Some(nf) = style_ctx.data_styles.get(ds_name) {
                st.num_format = nf.clone();
            }
        }
        let sid = wb.styles_mut().intern(st);
        style_cache.insert(name.to_string(), sid);
        sid
    } else {
        0
    }
}

fn parse_ods_content(
    content_bytes: &[u8],
    style_ctx: &mut OdsReadStyleContext,
) -> Result<Workbook, GridError> {
    let mut wb = Workbook::new();
    let mut sheets: Vec<Worksheet> = Vec::new();
    let mut all_formulas: Vec<(String, CellCoord, String)> = Vec::new();
    let mut style_cache: HashMap<String, u32> = HashMap::new();

    let mut auto_styles = StyleParseState::default();
    let mut in_auto_styles = false;
    let mut cur_ws: Option<Worksheet> = None;
    let mut cur_merges: Vec<(CellCoord, CellCoord)> = Vec::new();
    let mut col_cursor: usize = 0;
    let mut row_cursor: usize = 0;
    let mut row_repeat: usize = 1;
    let mut cur_row_style: Option<String> = None;
    let mut cur_row_cells: Vec<(usize, PendingOdsCell)> = Vec::new();
    let mut row_cell_col: usize = 0;
    let mut cur_cell: Option<PendingOdsCell> = None;

    for_each_xml_event(content_bytes, "content.xml", |ev| {
        match &ev {
            Event::Start(e) => {
                let ln = e.name().local_name();
                let local = ln.as_ref();
                if in_auto_styles {
                    auto_styles.handle_start(e, local, style_ctx)?;
                    return Ok(());
                }
                match local {
                    "automatic-styles" | "styles" => {
                        in_auto_styles = true;
                    }
                    "table" => {
                        let name = attr_local(e, "name")?
                            .unwrap_or_else(|| format!("Sheet{}", sheets.len() + 1));
                        let mut ws = Worksheet::new(&name);
                        if let Some(tstyle) = attr_local(e, "style-name")? {
                            if style_ctx.table_visible.get(&tstyle) == Some(&false) {
                                ws.set_visibility(SheetVisibility::Hidden);
                            }
                        }
                        if attr_local(e, "display")?
                            .is_some_and(|d| d.eq_ignore_ascii_case("false"))
                        {
                            ws.set_visibility(SheetVisibility::Hidden);
                        }
                        cur_ws = Some(ws);
                        cur_merges.clear();
                        col_cursor = 0;
                        row_cursor = 0;
                    }
                    "table-column" if cur_ws.is_some() => {
                        let rep = attr_local(e, "number-columns-repeated")?
                            .and_then(|s| s.parse::<usize>().ok())
                            .unwrap_or(1)
                            .max(1);
                        let style_name = attr_local(e, "style-name")?;
                        if let Some(ws) = cur_ws.as_mut() {
                            if let Some(w_px) = style_name
                                .as_deref()
                                .and_then(|sn| style_ctx.col_widths_px.get(sn))
                                .copied()
                            {
                                let count = rep.min(MAX_REPEAT_COLUMNS);
                                for offset in 0..count {
                                    let c = col_cursor + offset;
                                    if c < MAX_COLS as usize {
                                        let _ = ws.set_col_width(c as u16, Some(w_px));
                                    }
                                }
                            }
                        }
                        col_cursor = col_cursor.saturating_add(rep).min(MAX_COLS as usize);
                    }
                    "table-row" if cur_ws.is_some() => {
                        row_repeat = attr_local(e, "number-rows-repeated")?
                            .and_then(|s| s.parse::<usize>().ok())
                            .unwrap_or(1)
                            .clamp(1, MAX_REPEAT_ROWS);
                        cur_row_style = attr_local(e, "style-name")?;
                        cur_row_cells.clear();
                        row_cell_col = 0;
                    }
                    "table-cell" if cur_ws.is_some() => {
                        cur_cell = Some(PendingOdsCell::from_elem(e)?);
                    }
                    "covered-table-cell" if cur_ws.is_some() => {
                        let rep = attr_local(e, "number-columns-repeated")?
                            .and_then(|s| s.parse::<usize>().ok())
                            .unwrap_or(1)
                            .max(1);
                        row_cell_col = row_cell_col.saturating_add(rep);
                    }
                    "p" if cur_cell.is_some() => {
                        if let Some(cell) = cur_cell.as_mut() {
                            cell.in_p = true;
                            cell.cur_p.clear();
                        }
                    }
                    _ => {}
                }
            }
            Event::Empty(e) => {
                let ln = e.name().local_name();
                let local = ln.as_ref();
                if in_auto_styles {
                    auto_styles.handle_start(e, local, style_ctx)?;
                    auto_styles.handle_end(local, style_ctx);
                    return Ok(());
                }
                match local {
                    "table-column" if cur_ws.is_some() => {
                        let rep = attr_local(e, "number-columns-repeated")?
                            .and_then(|s| s.parse::<usize>().ok())
                            .unwrap_or(1)
                            .max(1);
                        let style_name = attr_local(e, "style-name")?;
                        if let Some(ws) = cur_ws.as_mut() {
                            if let Some(w_px) = style_name
                                .as_deref()
                                .and_then(|sn| style_ctx.col_widths_px.get(sn))
                                .copied()
                            {
                                let count = rep.min(MAX_REPEAT_COLUMNS);
                                for offset in 0..count {
                                    let c = col_cursor + offset;
                                    if c < MAX_COLS as usize {
                                        let _ = ws.set_col_width(c as u16, Some(w_px));
                                    }
                                }
                            }
                        }
                        col_cursor = col_cursor.saturating_add(rep).min(MAX_COLS as usize);
                    }
                    "table-cell" if cur_ws.is_some() => {
                        let cell = PendingOdsCell::from_elem(e)?;
                        let rep = cell.repeat_cols;
                        if cell.has_meaningful_data() || cell.style_name.is_some() {
                            cur_row_cells.push((row_cell_col, cell));
                        }
                        row_cell_col = row_cell_col.saturating_add(rep);
                    }
                    "covered-table-cell" if cur_ws.is_some() => {
                        let rep = attr_local(e, "number-columns-repeated")?
                            .and_then(|s| s.parse::<usize>().ok())
                            .unwrap_or(1)
                            .max(1);
                        row_cell_col = row_cell_col.saturating_add(rep);
                    }
                    "s" => {
                        if let Some(cell) = cur_cell.as_mut().filter(|c| c.in_p) {
                            let n = attr_local(e, "c")?
                                .and_then(|s| s.parse::<usize>().ok())
                                .unwrap_or(1)
                                .min(256);
                            for _ in 0..n {
                                cell.cur_p.push(' ');
                            }
                        }
                    }
                    "tab" => {
                        if let Some(cell) = cur_cell.as_mut().filter(|c| c.in_p) {
                            cell.cur_p.push('\t');
                        }
                    }
                    _ => {}
                }
            }
            Event::Text(_) | Event::GeneralRef(_) | Event::CData(_) => {
                if in_auto_styles {
                    return auto_styles.handle_text(&ev);
                }
                if let Some(cell) = cur_cell.as_mut().filter(|c| c.in_p) {
                    push_xml_text_or_ref(&mut cell.cur_p, &ev)?;
                }
            }
            Event::End(e) => {
                let ln = e.name().local_name();
                let local = ln.as_ref();
                if in_auto_styles {
                    if local == "automatic-styles" || local == "styles" {
                        in_auto_styles = false;
                    } else {
                        auto_styles.handle_end(local, style_ctx);
                    }
                    return Ok(());
                }
                match local {
                    "p" => {
                        if let Some(cell) = cur_cell.as_mut().filter(|c| c.in_p) {
                            cell.paragraphs.push(std::mem::take(&mut cell.cur_p));
                            cell.in_p = false;
                        }
                    }
                    "table-cell" => {
                        if let Some(cell) = cur_cell.take() {
                            let rep = cell.repeat_cols;
                            if cell.has_meaningful_data() || cell.style_name.is_some() {
                                cur_row_cells.push((row_cell_col, cell));
                            }
                            row_cell_col = row_cell_col.saturating_add(rep);
                        }
                    }
                    "table-row" => {
                        if let Some(ws) = cur_ws.as_mut() {
                            let any_data =
                                cur_row_cells.iter().any(|(_, c)| c.has_meaningful_data());
                            let eff_rep = if any_data {
                                row_repeat.min(MAX_REPEAT_ROWS)
                            } else {
                                // Bound purely empty styled tail rows so empty sheet defaults don't blow up.
                                row_repeat.min(1)
                            };
                            let row_h = cur_row_style
                                .as_deref()
                                .and_then(|sn| style_ctx.row_heights_px.get(sn))
                                .copied();
                            for dr in 0..eff_rep {
                                let r = row_cursor + dr;
                                if r >= MAX_ROWS as usize {
                                    break;
                                }
                                if let Some(h) = row_h {
                                    let _ = ws.set_row_height(r as u32, Some(h));
                                }
                                for (start_col, cell) in &cur_row_cells {
                                    let c_rep = if cell.has_meaningful_data() {
                                        cell.repeat_cols.min(MAX_REPEAT_COLUMNS)
                                    } else {
                                        cell.repeat_cols.min(16)
                                    };
                                    for dc in 0..c_rep {
                                        let c = start_col + dc;
                                        if c >= MAX_COLS as usize {
                                            break;
                                        }
                                        let Ok(coord) = CellCoord::new(r as u32, c as u16) else {
                                            continue;
                                        };
                                        let mut sid = resolve_ods_style_id(
                                            &mut wb,
                                            &mut style_cache,
                                            style_ctx,
                                            cell.style_name.as_deref(),
                                        );
                                        let fmla =
                                            cell.formula.as_deref().map(openformula_to_excel);
                                        let text_joined = if !cell.paragraphs.is_empty() {
                                            Some(cell.paragraphs.join("\n"))
                                        } else {
                                            cell.string_value.clone()
                                        };
                                        let val = match cell.value_type.as_deref() {
                                            Some("float" | "currency" | "percentage") => {
                                                if let Some(n) = cell.num_value {
                                                    StoredValue::Number(n)
                                                } else if let Some(txt) = text_joined
                                                    .as_deref()
                                                    .and_then(ExcelError::parse)
                                                {
                                                    StoredValue::Error(txt)
                                                } else {
                                                    StoredValue::Empty
                                                }
                                            }
                                            Some("boolean") => cell
                                                .bool_value
                                                .map(StoredValue::Bool)
                                                .unwrap_or(StoredValue::Empty),
                                            Some("date") => {
                                                if let Some(serial) =
                                                    cell.date_value.as_deref().and_then(|d| {
                                                        parse_ods_iso_date_serial(d, false)
                                                    })
                                                {
                                                    if wb.styles().get(sid).num_format == "General"
                                                    {
                                                        let mut d_st = wb.styles().get(sid).clone();
                                                        d_st.num_format = "yyyy-mm-dd".to_string();
                                                        sid = wb.styles_mut().intern(d_st);
                                                    }
                                                    StoredValue::Number(serial)
                                                } else if let Some(t) = text_joined {
                                                    StoredValue::SharedText(
                                                        wb.shared_strings_mut().intern(&t),
                                                    )
                                                } else {
                                                    StoredValue::Empty
                                                }
                                            }
                                            Some("string") | None => {
                                                if let Some(t) = text_joined {
                                                    if let Some(err) = ExcelError::parse(&t) {
                                                        StoredValue::Error(err)
                                                    } else if !t.is_empty() {
                                                        StoredValue::SharedText(
                                                            wb.shared_strings_mut().intern(&t),
                                                        )
                                                    } else {
                                                        StoredValue::Empty
                                                    }
                                                } else {
                                                    StoredValue::Empty
                                                }
                                            }
                                            _ => text_joined
                                                .filter(|t| !t.is_empty())
                                                .map(|t| {
                                                    StoredValue::SharedText(
                                                        wb.shared_strings_mut().intern(&t),
                                                    )
                                                })
                                                .unwrap_or(StoredValue::Empty),
                                        };
                                        if let Some(f) = fmla {
                                            let _ = ws.set_record(
                                                coord,
                                                Some(CellRecord {
                                                    value: val,
                                                    formula: Some(f.clone()),
                                                    style_id: sid,
                                                    array: Default::default(),
                                                }),
                                            );
                                            all_formulas.push((ws.name().to_string(), coord, f));
                                        } else if !matches!(val, StoredValue::Empty) || sid != 0 {
                                            let _ = ws.set_record(
                                                coord,
                                                Some(CellRecord {
                                                    value: val,
                                                    formula: None,
                                                    style_id: sid,
                                                    array: Default::default(),
                                                }),
                                            );
                                        }

                                        if dc == 0 && (cell.col_span > 1 || cell.row_span > 1) {
                                            let r1 = (r + cell.row_span - 1)
                                                .min(MAX_ROWS as usize - 1)
                                                as u32;
                                            let c1 = (c + cell.col_span - 1)
                                                .min(MAX_COLS as usize - 1)
                                                as u16;
                                            if let Ok(br) = CellCoord::new(r1, c1) {
                                                cur_merges.push((coord, br));
                                            }
                                        }
                                    }
                                }
                            }
                        }
                        row_cursor = row_cursor.saturating_add(row_repeat);
                        cur_row_cells.clear();
                    }
                    "table" => {
                        if let Some(mut ws) = cur_ws.take() {
                            ws.set_merged_ranges(std::mem::take(&mut cur_merges));
                            sheets.push(ws);
                        }
                    }
                    _ => {}
                }
            }
            _ => {}
        }
        Ok(())
    })?;

    if sheets.is_empty() {
        sheets.push(Worksheet::new("Sheet1"));
    }

    finalize_loaded_workbook(wb, sheets, all_formulas, Vec::new(), true)
}

// ---------------------------------------------------------------------------
// ODS Writer
// ---------------------------------------------------------------------------

fn rgb_hex_hash(rgb: u32) -> String {
    format!("#{:06X}", rgb & 0x00FF_FFFF)
}

fn format_ods_border(edge: &BorderEdge) -> Option<String> {
    if edge.line_style == BorderLineStyle::None {
        return None;
    }
    let pt = match edge.weight {
        BorderWeight::Hairline => "0.25pt",
        BorderWeight::Thin => "0.75pt",
        BorderWeight::Medium => "1.50pt",
        BorderWeight::Thick => "2.50pt",
    };
    let kind = match edge.line_style {
        BorderLineStyle::Dash | BorderLineStyle::DashDot | BorderLineStyle::DashDotDot => "dashed",
        BorderLineStyle::Dot => "dotted",
        BorderLineStyle::Double => "double",
        _ => "solid",
    };
    let col = edge
        .color_rgb
        .map(rgb_hex_hash)
        .unwrap_or_else(|| "#000000".to_string());
    Some(format!("{pt} {kind} {col}"))
}

fn write_manifest_xml<W: Write>(w: &mut W) -> Result<(), GridError> {
    let xml = format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\
<manifest:manifest xmlns:manifest=\"urn:oasis:names:tc:opendocument:xmlns:manifest:1.0\" manifest:version=\"1.3\">\
<manifest:file-entry manifest:full-path=\"/\" manifest:version=\"1.3\" manifest:media-type=\"{ODS_MIMETYPE}\"/>\
<manifest:file-entry manifest:full-path=\"content.xml\" manifest:media-type=\"text/xml\"/>\
<manifest:file-entry manifest:full-path=\"styles.xml\" manifest:media-type=\"text/xml\"/>\
<manifest:file-entry manifest:full-path=\"meta.xml\" manifest:media-type=\"text/xml\"/>\
</manifest:manifest>"
    );
    w.write_all(xml.as_bytes())
        .map_err(|e| GridError::Io(e.to_string()))
}

fn write_meta_xml<W: Write>(w: &mut W) -> Result<(), GridError> {
    let xml = "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\
<office:document-meta xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" \
xmlns:meta=\"urn:oasis:names:tc:opendocument:xmlns:meta:1.0\" office:version=\"1.3\">\
<office:meta><meta:generator>HMS-ECELL/0.1.11</meta:generator></office:meta>\
</office:document-meta>";
    w.write_all(xml.as_bytes())
        .map_err(|e| GridError::Io(e.to_string()))
}

fn write_ods_styles_xml<W: Write>(w: &mut W) -> Result<(), GridError> {
    let xml = "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\
<office:document-styles xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" \
xmlns:style=\"urn:oasis:names:tc:opendocument:xmlns:style:1.0\" \
xmlns:fo=\"urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0\" office:version=\"1.3\">\
<office:styles><style:style style:name=\"Default\" style:family=\"table-cell\">\
<style:text-properties style:font-name=\"Calibri\" fo:font-size=\"11pt\"/>\
</style:style></office:styles>\
<office:automatic-styles><style:page-layout style:name=\"pm1\"><style:page-layout-properties \
fo:page-width=\"8.5in\" fo:page-height=\"11in\"/></style:page-layout></office:automatic-styles>\
<office:master-styles><style:master-page style:name=\"Default\" style:page-layout-name=\"pm1\"/></office:master-styles>\
</office:document-styles>";
    w.write_all(xml.as_bytes())
        .map_err(|e| GridError::Io(e.to_string()))
}

/// One element of an ODF number style: `(element, attributes, text)`.
type OdsFormatPart = (&'static str, Vec<(&'static str, String)>, String);

/// Splits an Excel number format into the kind of ODF style it needs and the style's elements.
/// Only the first section is used: ODF has no direct form for the others.
fn split_ods_numfmt(nf: &str) -> (&'static str, Vec<OdsFormatPart>) {
    let ch: Vec<char> = nf.trim().chars().collect();
    let mut parts: Vec<OdsFormatPart> = Vec::new();
    let mut kind = "float";
    let mut clock = false;
    fn text(parts: &mut Vec<OdsFormatPart>, t: &str) {
        match parts.last_mut() {
            Some(last) if last.0 == "text" => last.2.push_str(t),
            _ => parts.push(("text", Vec::new(), t.to_string())),
        }
    }
    let long = |on: bool| -> Vec<(&'static str, String)> {
        if on {
            vec![("number:style", "long".to_string())]
        } else {
            Vec::new()
        }
    };
    let mut i = 0;
    while i < ch.len() {
        let c = ch[i];
        let low = c.to_ascii_lowercase();
        match low {
            ';' => break,
            '"' => {
                let end = (i + 1..ch.len())
                    .find(|&k| ch[k] == '"')
                    .unwrap_or(ch.len());
                text(&mut parts, &ch[i + 1..end].iter().collect::<String>());
                i = end;
            }
            '\\' => {
                i += 1;
                if let Some(&next) = ch.get(i) {
                    text(&mut parts, &next.to_string());
                }
            }
            '_' => {
                i += 1;
                text(&mut parts, " ");
            }
            '*' => i += 1,
            '[' => {
                let end = (i + 1..ch.len())
                    .find(|&k| ch[k] == ']')
                    .unwrap_or(ch.len());
                let inner: String = ch[i + 1..end].iter().collect();
                if let Some(cur) = inner.strip_prefix('$') {
                    let symbol = cur.split('-').next().unwrap_or("");
                    if !symbol.is_empty() {
                        kind = "currency";
                        parts.push(("currency-symbol", Vec::new(), symbol.to_string()));
                    }
                } else {
                    let unit = match inner.to_ascii_lowercase().chars().next() {
                        Some('h') => "hours",
                        Some('m') if inner.len() <= 2 => "minutes",
                        Some('s') => "seconds",
                        _ => "",
                    };
                    if !unit.is_empty() {
                        if kind == "float" {
                            kind = "time";
                        }
                        clock = true;
                        parts.push((unit, long(inner.len() > 1), String::new()));
                    }
                }
                i = end;
            }
            '$' | '€' | '£' | '₫' => {
                kind = "currency";
                parts.push(("currency-symbol", Vec::new(), c.to_string()));
            }
            '%' => {
                kind = "percentage";
                text(&mut parts, "%");
            }
            '@' => {
                kind = "text";
                parts.push(("text-content", Vec::new(), String::new()));
            }
            '0' | '#' | '?' => {
                let end = (i..ch.len())
                    .find(|&k| !matches!(ch[k], '0' | '#' | '?' | '.' | ','))
                    .unwrap_or(ch.len());
                let run: String = ch[i..end].iter().collect();
                let (whole, dec) = run.split_once('.').unwrap_or((run.as_str(), ""));
                let mut attrs = vec![
                    ("number:decimal-places", dec.len().to_string()),
                    (
                        "number:min-integer-digits",
                        whole.matches('0').count().to_string(),
                    ),
                ];
                let fixed = dec.matches('0').count();
                if fixed < dec.len() {
                    attrs.push(("number:min-decimal-places", fixed.to_string()));
                }
                if whole.trim_end_matches(',').contains(',') {
                    attrs.push(("number:grouping", "true".to_string()));
                }
                let mut name = "number";
                i = end;
                if ch.get(i).is_some_and(|c| c.eq_ignore_ascii_case(&'e')) {
                    let digits = ch[i + 1..].iter().skip_while(|c| matches!(c, '+' | '-'));
                    let n = digits.take_while(|c| **c == '0').count();
                    attrs.push(("number:min-exponent-digits", n.max(1).to_string()));
                    name = "scientific-number";
                    i = (i + 2 + n).min(ch.len());
                }
                parts.push((name, attrs, String::new()));
                continue;
            }
            'g' if nf.trim().to_ascii_lowercase().contains("general") => {
                parts.push((
                    "number",
                    vec![("number:min-integer-digits", "1".into())],
                    String::new(),
                ));
                i += 6;
            }
            'a' if ch[i..]
                .iter()
                .collect::<String>()
                .to_ascii_lowercase()
                .starts_with("am/pm") =>
            {
                parts.push(("am-pm", Vec::new(), String::new()));
                i += 4;
            }
            'y' | 'm' | 'd' | 'h' | 's' => {
                let end = (i..ch.len())
                    .find(|&k| ch[k].to_ascii_lowercase() != low)
                    .unwrap_or(ch.len());
                let n = end - i;
                let seconds_follow = ch[end..]
                    .iter()
                    .find(|c| c.is_ascii_alphabetic())
                    .is_some_and(|c| c.eq_ignore_ascii_case(&'s'));
                let minute = low == 'm' && n <= 2 && (clock || seconds_follow);
                let is_clock = minute || matches!(low, 'h' | 's');
                clock = matches!(low, 'h');
                if !is_clock {
                    kind = "date";
                } else if kind == "float" {
                    kind = "time";
                }
                match low {
                    'y' => parts.push(("year", long(n > 2), String::new())),
                    'd' if n > 2 => parts.push(("day-of-week", long(n > 3), String::new())),
                    'd' => parts.push(("day", long(n > 1), String::new())),
                    'h' => parts.push(("hours", long(n > 1), String::new())),
                    's' => parts.push(("seconds", long(n > 1), String::new())),
                    _ if minute => parts.push(("minutes", long(n > 1), String::new())),
                    _ => {
                        let mut attrs = long(n == 2 || n > 3);
                        if n > 2 {
                            attrs.push(("number:textual", "true".to_string()));
                        }
                        parts.push(("month", attrs, String::new()));
                    }
                }
                i = end;
                continue;
            }
            _ => text(&mut parts, &c.to_string()),
        }
        i += 1;
    }
    (kind, parts)
}

fn write_ods_data_style<W: Write>(
    xml: &mut Writer<W>,
    name: &str,
    nf: &str,
) -> Result<(), GridError> {
    let (kind, parts) = split_ods_numfmt(nf);
    let tag = match kind {
        "percentage" => "number:percentage-style",
        "currency" => "number:currency-style",
        "date" => "number:date-style",
        "time" => "number:time-style",
        "text" => "number:text-style",
        _ => "number:number-style",
    };
    let io = |e: std::io::Error| GridError::Io(e.to_string());
    let mut el = BytesStart::new(tag);
    el.push_attribute(("style:name", name));
    if nf.contains("[h") || nf.contains("[m") || nf.contains("[s") {
        el.push_attribute(("number:truncate-on-overflow", "false"));
    }
    xml.write_event(Event::Start(el)).map_err(io)?;
    for (part, attrs, text) in &parts {
        let part = format!("number:{part}");
        let mut el = BytesStart::new(part.as_str());
        for (k, v) in attrs {
            el.push_attribute((*k, v.as_str()));
        }
        if text.is_empty() {
            xml.write_event(Event::Empty(el)).map_err(io)?;
        } else {
            xml.write_event(Event::Start(el)).map_err(io)?;
            xml.write_event(Event::Text(BytesText::new(text)))
                .map_err(io)?;
            xml.write_event(Event::End(BytesEnd::new(part.as_str())))
                .map_err(io)?;
        }
    }
    xml.write_event(Event::End(BytesEnd::new(tag))).map_err(io)
}

fn write_ods_content_xml<W: Write>(w: &mut W, wb: &Workbook) -> Result<(), GridError> {
    let mut xml = Writer::new(w);
    xml.write_event(Event::Decl(BytesDecl::new("1.0", Some("UTF-8"), None)))
        .map_err(|e| GridError::Io(e.to_string()))?;

    let mut root = BytesStart::new("office:document-content");
    root.push_attribute((
        "xmlns:office",
        "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
    ));
    root.push_attribute((
        "xmlns:style",
        "urn:oasis:names:tc:opendocument:xmlns:style:1.0",
    ));
    root.push_attribute((
        "xmlns:text",
        "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
    ));
    root.push_attribute((
        "xmlns:table",
        "urn:oasis:names:tc:opendocument:xmlns:table:1.0",
    ));
    root.push_attribute((
        "xmlns:fo",
        "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0",
    ));
    root.push_attribute((
        "xmlns:number",
        "urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0",
    ));
    root.push_attribute(("office:version", "1.3"));
    xml.write_event(Event::Start(root))
        .map_err(|e| GridError::Io(e.to_string()))?;

    // Collect automatic styles from all sheets
    let mut col_style_names: HashMap<u64, String> = HashMap::new();
    let mut col_styles_list: Vec<(String, f64)> = Vec::new();
    let mut row_style_names: HashMap<u64, String> = HashMap::new();
    let mut row_styles_list: Vec<(String, f64)> = Vec::new();
    let mut cell_style_names: HashMap<u32, String> = HashMap::new();
    let mut cell_styles_list: Vec<(String, u32)> = Vec::new();

    for ws in wb.sheets() {
        for &w_chars in ws.col_widths().values() {
            let bits = w_chars.to_bits();
            if let std::collections::hash_map::Entry::Vacant(e) = col_style_names.entry(bits) {
                let sname = format!("co{}", col_styles_list.len() + 1);
                e.insert(sname.clone());
                col_styles_list.push((sname, w_chars));
            }
        }
        for &h_pt in ws.row_heights().values() {
            let bits = h_pt.to_bits();
            if let std::collections::hash_map::Entry::Vacant(e) = row_style_names.entry(bits) {
                let sname = format!("ro{}", row_styles_list.len() + 1);
                e.insert(sname.clone());
                row_styles_list.push((sname, h_pt));
            }
        }
        for (_coord, rec) in ws.iter_non_empty() {
            if rec.style_id != 0 {
                if let std::collections::hash_map::Entry::Vacant(e) =
                    cell_style_names.entry(rec.style_id)
                {
                    let sname = format!("ce{}", cell_styles_list.len() + 1);
                    e.insert(sname.clone());
                    cell_styles_list.push((sname, rec.style_id));
                }
            }
        }
    }

    // Write <office:automatic-styles>
    xml.write_event(Event::Start(BytesStart::new("office:automatic-styles")))
        .map_err(|e| GridError::Io(e.to_string()))?;

    for (tname, disp) in [("ta_vis", "true"), ("ta_hid", "false")] {
        let mut st = BytesStart::new("style:style");
        st.push_attribute(("style:name", tname));
        st.push_attribute(("style:family", "table"));
        xml.write_event(Event::Start(st))
            .map_err(|e| GridError::Io(e.to_string()))?;
        let mut tp = BytesStart::new("style:table-properties");
        tp.push_attribute(("table:display", disp));
        xml.write_event(Event::Empty(tp))
            .map_err(|e| GridError::Io(e.to_string()))?;
        xml.write_event(Event::End(BytesEnd::new("style:style")))
            .map_err(|e| GridError::Io(e.to_string()))?;
    }

    for (cname, w_px) in &col_styles_list {
        let px = w_px.max(4.0);
        let inches = format!("{:.4}in", px / 96.0);
        let mut st = BytesStart::new("style:style");
        st.push_attribute(("style:name", cname.as_str()));
        st.push_attribute(("style:family", "table-column"));
        xml.write_event(Event::Start(st))
            .map_err(|e| GridError::Io(e.to_string()))?;
        let mut cp = BytesStart::new("style:table-column-properties");
        cp.push_attribute(("style:column-width", inches.as_str()));
        xml.write_event(Event::Empty(cp))
            .map_err(|e| GridError::Io(e.to_string()))?;
        xml.write_event(Event::End(BytesEnd::new("style:style")))
            .map_err(|e| GridError::Io(e.to_string()))?;
    }

    for (rname, h_px) in &row_styles_list {
        let h_pt = row_height_px_to_pt(*h_px).max(1.0);
        let pt_str = format!("{h_pt:.2}pt");
        let mut st = BytesStart::new("style:style");
        st.push_attribute(("style:name", rname.as_str()));
        st.push_attribute(("style:family", "table-row"));
        xml.write_event(Event::Start(st))
            .map_err(|e| GridError::Io(e.to_string()))?;
        let mut rp = BytesStart::new("style:table-row-properties");
        rp.push_attribute(("style:row-height", pt_str.as_str()));
        xml.write_event(Event::Empty(rp))
            .map_err(|e| GridError::Io(e.to_string()))?;
        xml.write_event(Event::End(BytesEnd::new("style:style")))
            .map_err(|e| GridError::Io(e.to_string()))?;
    }

    // Data styles & cell styles
    let mut data_style_names: HashMap<String, String> = HashMap::new();
    for (sname, sid) in &cell_styles_list {
        let cst = wb.styles().get(*sid);
        let nf = cst.num_format.as_str();
        let ds_name = if nf.is_empty() || nf.eq_ignore_ascii_case("general") {
            None
        } else if let Some(name) = data_style_names.get(nf) {
            Some(name.clone())
        } else {
            let name = format!("N{}", data_style_names.len() + 1);
            write_ods_data_style(&mut xml, &name, nf)?;
            data_style_names.insert(nf.to_string(), name.clone());
            Some(name)
        };

        let mut st = BytesStart::new("style:style");
        st.push_attribute(("style:name", sname.as_str()));
        st.push_attribute(("style:family", "table-cell"));
        if let Some(ds) = ds_name.as_deref() {
            st.push_attribute(("style:data-style-name", ds));
        }
        xml.write_event(Event::Start(st))
            .map_err(|e| GridError::Io(e.to_string()))?;

        // table-cell-properties
        let mut tcp = BytesStart::new("style:table-cell-properties");
        if cst.fill.pattern == FillPattern::Solid {
            if let Some(rgb) = cst.fill.fg_rgb {
                let hex = rgb_hex_hash(rgb);
                tcp.push_attribute(("fo:background-color", hex.as_str()));
            }
        }
        if let Some(bt) = format_ods_border(&cst.borders.top) {
            tcp.push_attribute(("fo:border-top", bt.as_str()));
        }
        if let Some(bb) = format_ods_border(&cst.borders.bottom) {
            tcp.push_attribute(("fo:border-bottom", bb.as_str()));
        }
        if let Some(bl) = format_ods_border(&cst.borders.left) {
            tcp.push_attribute(("fo:border-left", bl.as_str()));
        }
        if let Some(br) = format_ods_border(&cst.borders.right) {
            tcp.push_attribute(("fo:border-right", br.as_str()));
        }
        if cst.alignment.wrap_text {
            tcp.push_attribute(("fo:wrap-option", "wrap"));
        }
        let va = match cst.alignment.vertical {
            VerticalAlign::Top => Some("top"),
            VerticalAlign::Center => Some("middle"),
            VerticalAlign::Bottom => None,
            _ => Some("middle"),
        };
        if let Some(va_s) = va {
            tcp.push_attribute(("style:vertical-align", va_s));
        }
        xml.write_event(Event::Empty(tcp))
            .map_err(|e| GridError::Io(e.to_string()))?;

        // paragraph-properties
        let ha = match cst.alignment.horizontal {
            HorizontalAlign::Left => Some("start"),
            HorizontalAlign::Center => Some("center"),
            HorizontalAlign::Right => Some("end"),
            HorizontalAlign::Justify => Some("justify"),
            _ => None,
        };
        if let Some(ha_s) = ha {
            let mut pp = BytesStart::new("style:paragraph-properties");
            pp.push_attribute(("fo:text-align", ha_s));
            xml.write_event(Event::Empty(pp))
                .map_err(|e| GridError::Io(e.to_string()))?;
        }

        // text-properties
        let mut tx = BytesStart::new("style:text-properties");
        tx.push_attribute(("style:font-name", cst.font.name.as_str()));
        tx.push_attribute(("fo:font-family", cst.font.name.as_str()));
        let fsz = format!("{:.1}pt", cst.font.size);
        tx.push_attribute(("fo:font-size", fsz.as_str()));
        if cst.font.bold {
            tx.push_attribute(("fo:font-weight", "bold"));
        }
        if cst.font.italic {
            tx.push_attribute(("fo:font-style", "italic"));
        }
        if cst.font.underline != UnderlineStyle::None {
            tx.push_attribute(("style:text-underline-style", "solid"));
        }
        if cst.font.strikethrough {
            tx.push_attribute(("style:text-line-through-style", "solid"));
        }
        if let Some(rgb) = cst.font.color_rgb {
            let hex = rgb_hex_hash(rgb);
            tx.push_attribute(("fo:color", hex.as_str()));
        }
        xml.write_event(Event::Empty(tx))
            .map_err(|e| GridError::Io(e.to_string()))?;

        xml.write_event(Event::End(BytesEnd::new("style:style")))
            .map_err(|e| GridError::Io(e.to_string()))?;
    }

    xml.write_event(Event::End(BytesEnd::new("office:automatic-styles")))
        .map_err(|e| GridError::Io(e.to_string()))?;

    // Write <office:body><office:spreadsheet>
    xml.write_event(Event::Start(BytesStart::new("office:body")))
        .map_err(|e| GridError::Io(e.to_string()))?;
    xml.write_event(Event::Start(BytesStart::new("office:spreadsheet")))
        .map_err(|e| GridError::Io(e.to_string()))?;

    let date_1904 = wb.options().date_1904;
    for ws in wb.sheets() {
        let mut tbl = BytesStart::new("table:table");
        tbl.push_attribute(("table:name", ws.name()));
        let tstyle = if ws.visibility() == SheetVisibility::Visible {
            "ta_vis"
        } else {
            "ta_hid"
        };
        tbl.push_attribute(("table:style-name", tstyle));
        xml.write_event(Event::Start(tbl))
            .map_err(|e| GridError::Io(e.to_string()))?;

        let mut merge_roots: HashMap<(u32, u16), (usize, usize)> = HashMap::new();
        let mut covered_cells: HashSet<(u32, u16)> = HashSet::new();
        let mut max_r = 0u32;
        let mut max_c = 0u16;
        let mut has_any_bounds = false;

        for &(tl, br) in ws.merged_ranges() {
            let cs = (br.col as usize).saturating_sub(tl.col as usize) + 1;
            let rs = (br.row as usize).saturating_sub(tl.row as usize) + 1;
            merge_roots.insert((tl.row, tl.col), (cs, rs));
            for rr in tl.row..=br.row {
                for cc in tl.col..=br.col {
                    if rr != tl.row || cc != tl.col {
                        covered_cells.insert((rr, cc));
                    }
                }
            }
            max_r = max_r.max(br.row);
            max_c = max_c.max(br.col);
            has_any_bounds = true;
        }

        let mut rows_map: HashMap<u32, Vec<(u16, CellRecord)>> = HashMap::new();
        for (coord, rec) in ws.iter_non_empty() {
            rows_map
                .entry(coord.row)
                .or_default()
                .push((coord.col, rec.clone()));
            max_r = max_r.max(coord.row);
            max_c = max_c.max(coord.col);
            has_any_bounds = true;
        }
        for &r_idx in ws.row_heights().keys() {
            rows_map.entry(r_idx).or_default();
            max_r = max_r.max(r_idx);
            has_any_bounds = true;
        }
        for &(tl_r, _) in merge_roots.keys() {
            rows_map.entry(tl_r).or_default();
        }
        for &(cov_r, _) in &covered_cells {
            rows_map.entry(cov_r).or_default();
        }
        for &c_idx in ws.col_widths().keys() {
            max_c = max_c.max(c_idx);
            has_any_bounds = true;
        }

        // Columns
        let col_end = if has_any_bounds { max_c as usize } else { 0 };
        let mut c = 0usize;
        while c <= col_end {
            let cur_w = ws.col_widths().get(&(c as u16)).copied();
            let mut run = 1usize;
            while c + run <= col_end && ws.col_widths().get(&((c + run) as u16)).copied() == cur_w {
                run += 1;
            }
            let mut col_el = BytesStart::new("table:table-column");
            if let Some(w_chars) = cur_w {
                if let Some(cname) = col_style_names.get(&w_chars.to_bits()) {
                    col_el.push_attribute(("table:style-name", cname.as_str()));
                }
            }
            if run > 1 {
                let rs = run.to_string();
                col_el.push_attribute(("table:number-columns-repeated", rs.as_str()));
            }
            xml.write_event(Event::Empty(col_el))
                .map_err(|e| GridError::Io(e.to_string()))?;
            c += run;
        }

        if has_any_bounds {
            let mut sorted_rows: Vec<u32> = rows_map.keys().copied().collect();
            sorted_rows.sort_unstable();
            let mut prev_r = 0u32;
            for r_idx in sorted_rows {
                if r_idx > prev_r {
                    let gap = r_idx - prev_r;
                    let mut erow = BytesStart::new("table:table-row");
                    if gap > 1 {
                        let gs = gap.to_string();
                        erow.push_attribute(("table:number-rows-repeated", gs.as_str()));
                    }
                    xml.write_event(Event::Start(erow))
                        .map_err(|e| GridError::Io(e.to_string()))?;
                    xml.write_event(Event::Empty(BytesStart::new("table:table-cell")))
                        .map_err(|e| GridError::Io(e.to_string()))?;
                    xml.write_event(Event::End(BytesEnd::new("table:table-row")))
                        .map_err(|e| GridError::Io(e.to_string()))?;
                }

                let mut row_el = BytesStart::new("table:table-row");
                if let Some(&h_pt) = ws.row_heights().get(&r_idx) {
                    if let Some(rname) = row_style_names.get(&h_pt.to_bits()) {
                        row_el.push_attribute(("table:style-name", rname.as_str()));
                    }
                }
                xml.write_event(Event::Start(row_el))
                    .map_err(|e| GridError::Io(e.to_string()))?;

                let mut row_cols: HashMap<u16, CellRecord> = HashMap::new();
                if let Some(items) = rows_map.get(&r_idx) {
                    for (col, rec) in items {
                        row_cols.insert(*col, rec.clone());
                    }
                }
                let mut interesting_cols: Vec<u16> = row_cols.keys().copied().collect();
                for &(mr, mc) in merge_roots.keys() {
                    if mr == r_idx && !row_cols.contains_key(&mc) {
                        interesting_cols.push(mc);
                    }
                }
                for &(cr, cc) in &covered_cells {
                    if cr == r_idx && !row_cols.contains_key(&cc) {
                        interesting_cols.push(cc);
                    }
                }
                interesting_cols.sort_unstable();
                interesting_cols.dedup();

                let mut cur_c = 0u16;
                for col in interesting_cols {
                    if col > cur_c {
                        let cgap = col - cur_c;
                        let mut ec = BytesStart::new("table:table-cell");
                        if cgap > 1 {
                            let gs = cgap.to_string();
                            ec.push_attribute(("table:number-columns-repeated", gs.as_str()));
                        }
                        xml.write_event(Event::Empty(ec))
                            .map_err(|e| GridError::Io(e.to_string()))?;
                    }
                    if covered_cells.contains(&(r_idx, col)) {
                        xml.write_event(Event::Empty(BytesStart::new("table:covered-table-cell")))
                            .map_err(|e| GridError::Io(e.to_string()))?;
                        cur_c = col + 1;
                        continue;
                    }

                    let rec = row_cols
                        .get(&col)
                        .cloned()
                        .unwrap_or_else(|| CellRecord::empty_with_style(0));
                    let mut cel = BytesStart::new("table:table-cell");
                    if rec.style_id != 0 {
                        if let Some(sname) = cell_style_names.get(&rec.style_id) {
                            cel.push_attribute(("table:style-name", sname.as_str()));
                        }
                    }
                    if let Some(&(cs, rs)) = merge_roots.get(&(r_idx, col)) {
                        if cs > 1 {
                            let s = cs.to_string();
                            cel.push_attribute(("table:number-columns-spanned", s.as_str()));
                        }
                        if rs > 1 {
                            let s = rs.to_string();
                            cel.push_attribute(("table:number-rows-spanned", s.as_str()));
                        }
                    }
                    let fmla_odf = rec.formula.as_deref().map(excel_formula_to_openformula);
                    if let Some(ref f_str) = fmla_odf {
                        cel.push_attribute(("table:formula", f_str.as_str()));
                    }

                    let cst = wb.styles().get(rec.style_id);
                    let (fmt_kind, _) = split_ods_numfmt(&cst.num_format);
                    let mut p_text: Option<String> = None;

                    match &rec.value {
                        StoredValue::Number(n) => {
                            if fmt_kind == "date" && n.is_finite() && *n >= 0.0 {
                                if let Ok((yy, mm, dd, hh, mi, ss)) =
                                    serial_to_date_hms(*n, date_1904)
                                {
                                    let dv = if hh == 0 && mi == 0 && ss == 0 {
                                        format!("{yy:04}-{mm:02}-{dd:02}")
                                    } else {
                                        format!("{yy:04}-{mm:02}-{dd:02}T{hh:02}:{mi:02}:{ss:02}")
                                    };
                                    cel.push_attribute(("office:value-type", "date"));
                                    cel.push_attribute(("office:date-value", dv.as_str()));
                                    p_text = Some(format!("{yy:04}-{mm:02}-{dd:02}"));
                                } else {
                                    let ns = n.to_string();
                                    cel.push_attribute(("office:value-type", "float"));
                                    cel.push_attribute(("office:value", ns.as_str()));
                                    p_text = Some(ns);
                                }
                            } else {
                                let vtype = match fmt_kind {
                                    "percentage" => "percentage",
                                    "currency" => "currency",
                                    _ => "float",
                                };
                                let ns = n.to_string();
                                cel.push_attribute(("office:value-type", vtype));
                                cel.push_attribute(("office:value", ns.as_str()));
                                p_text = Some(ns);
                            }
                        }
                        StoredValue::Bool(b) => {
                            let bv = if *b { "true" } else { "false" };
                            cel.push_attribute(("office:value-type", "boolean"));
                            cel.push_attribute(("office:boolean-value", bv));
                            p_text = Some(if *b { "TRUE" } else { "FALSE" }.to_string());
                        }
                        StoredValue::SharedText(sid) => {
                            let txt = wb.shared_strings().get(*sid).unwrap_or("").to_string();
                            cel.push_attribute(("office:value-type", "string"));
                            cel.push_attribute(("office:string-value", txt.as_str()));
                            p_text = Some(txt);
                        }
                        StoredValue::InlineText(s) => {
                            cel.push_attribute(("office:value-type", "string"));
                            cel.push_attribute(("office:string-value", s.as_str()));
                            p_text = Some(s.clone());
                        }
                        StoredValue::Error(e) => {
                            cel.push_attribute(("office:value-type", "string"));
                            cel.push_attribute(("office:string-value", e.as_str()));
                            p_text = Some(e.as_str().to_string());
                        }
                        StoredValue::Empty => {}
                    }

                    if let Some(txt) = p_text {
                        xml.write_event(Event::Start(cel))
                            .map_err(|e| GridError::Io(e.to_string()))?;
                        for line in txt.split('\n') {
                            xml.write_event(Event::Start(BytesStart::new("text:p")))
                                .map_err(|e| GridError::Io(e.to_string()))?;
                            xml.write_event(Event::Text(BytesText::new(line)))
                                .map_err(|e| GridError::Io(e.to_string()))?;
                            xml.write_event(Event::End(BytesEnd::new("text:p")))
                                .map_err(|e| GridError::Io(e.to_string()))?;
                        }
                        xml.write_event(Event::End(BytesEnd::new("table:table-cell")))
                            .map_err(|e| GridError::Io(e.to_string()))?;
                    } else {
                        xml.write_event(Event::Empty(cel))
                            .map_err(|e| GridError::Io(e.to_string()))?;
                    }
                    cur_c = col + 1;
                }

                xml.write_event(Event::End(BytesEnd::new("table:table-row")))
                    .map_err(|e| GridError::Io(e.to_string()))?;
                prev_r = r_idx + 1;
            }
        } else {
            xml.write_event(Event::Start(BytesStart::new("table:table-row")))
                .map_err(|e| GridError::Io(e.to_string()))?;
            xml.write_event(Event::Empty(BytesStart::new("table:table-cell")))
                .map_err(|e| GridError::Io(e.to_string()))?;
            xml.write_event(Event::End(BytesEnd::new("table:table-row")))
                .map_err(|e| GridError::Io(e.to_string()))?;
        }

        xml.write_event(Event::End(BytesEnd::new("table:table")))
            .map_err(|e| GridError::Io(e.to_string()))?;
    }

    xml.write_event(Event::End(BytesEnd::new("office:spreadsheet")))
        .map_err(|e| GridError::Io(e.to_string()))?;
    xml.write_event(Event::End(BytesEnd::new("office:body")))
        .map_err(|e| GridError::Io(e.to_string()))?;
    xml.write_event(Event::End(BytesEnd::new("office:document-content")))
        .map_err(|e| GridError::Io(e.to_string()))?;
    Ok(())
}
