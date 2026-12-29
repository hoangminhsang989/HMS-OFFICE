mod chart_look;
pub(crate) mod chartex_xml;
mod charts_xml;
mod drawing_source;
pub(crate) use drawing_source::lies_on_side;
pub(crate) use drawings_xml::REL_IMAGE;
pub mod csv;
pub(crate) mod drawings_xml;
pub mod ods;
pub(crate) mod pivot_xml;
pub mod reader;
pub mod styles_xml;
pub mod theme;
pub mod writer;

use std::collections::{HashMap, HashSet};
use std::io::Cursor;
use std::path::Path;

use quick_xml::encoding::DecodingReader;
use quick_xml::escape::resolve_predefined_entity;
use quick_xml::events::{BytesStart, Event};
use quick_xml::reader::Reader;
use quick_xml::XmlVersion;

use crate::grid::{GridError, SheetVisibility, Workbook};

pub use ods::{read_ods_bytes, read_ods_path, write_ods_bytes, write_ods_path};
pub use reader::{
    read_xlsx_bytes, read_xlsx_bytes_with_password, read_xlsx_path, read_xlsx_path_with_password,
};
use theme::{IndexedPalette, ThemePalette};
pub(crate) use writer::write_default_theme_xml;
pub use writer::{
    write_xlsx_bytes, write_xlsx_bytes_with_password, write_xlsx_path,
    write_xlsx_path_with_password,
};

/// Standard Calibri 11 column width (character units) -> pixel width conversion.
#[inline]
pub fn col_width_chars_to_px(width_chars: f64) -> f64 {
    if !width_chars.is_finite() || width_chars <= 0.0 {
        return 0.0;
    }
    if width_chars >= 1.0 {
        width_chars * 7.0 + 5.0
    } else {
        width_chars * 12.0
    }
}

/// Inverse pixel width -> Excel character width conversion (`col_width_chars_to_px`).
#[inline]
pub fn col_width_px_to_chars(px: f64) -> f64 {
    if !px.is_finite() || px <= 0.0 {
        return 0.0;
    }
    if px >= 12.0 {
        (px - 5.0) / 7.0
    } else {
        px / 12.0
    }
}

/// ECMA-376 §18.3.1.13 OOXML `<col width>` (already includes the padding) -> pixel width.
/// `digit_px` is the digit of the Normal font, [`crate::grid::Worksheet::digit_px`].
#[inline]
pub fn ooxml_col_width_to_px(width: f64, digit_px: f64) -> f64 {
    if !width.is_finite() || width <= 0.0 {
        return 0.0;
    }
    (width * digit_px + 0.5).floor()
}

/// Pixel width -> ECMA-376 §18.3.1.13 OOXML `<col width>` quantized to 1/256th char units.
#[inline]
pub fn px_to_ooxml_col_width(px: f64, digit_px: f64) -> f64 {
    if !px.is_finite() || px <= 0.0 {
        return 0.0;
    }
    ((px / digit_px) * 256.0).floor() / 256.0
}

/// Converts OOXML row height in points (`1 pt = 1/72 in`) to 96-DPI pixels.
#[inline]
pub fn row_height_pt_to_px(pt: f64) -> f64 {
    if !pt.is_finite() || pt <= 0.0 {
        return 0.0;
    }
    pt * 96.0 / 72.0
}

/// Converts 96-DPI pixel row height back to OOXML points (`pt`).
#[inline]
pub fn row_height_px_to_pt(px: f64) -> f64 {
    if !px.is_finite() || px <= 0.0 {
        return 0.0;
    }
    px * 72.0 / 96.0
}

/// Maps ECMA-376 built-in `numFmtId` (`0..=49`) to a `format::format_cell_value`-compatible pattern.
pub fn builtin_num_fmt(id: u32) -> &'static str {
    match id {
        0 => "General",
        1 => "0",
        2 => "0.00",
        3 => "#,##0",
        4 => "#,##0.00",
        5 => "\"$\"#,##0_);(\"$\"#,##0)",
        6 => "\"$\"#,##0_);[Red](\"$\"#,##0)",
        7 => "\"$\"#,##0.00_);(\"$\"#,##0.00)",
        8 => "\"$\"#,##0.00_);[Red](\"$\"#,##0.00)",
        9 => "0%",
        10 => "0.00%",
        11 => "0.00E+00",
        12 => "# ?/?",
        13 => "# ??/??",
        14 => "mm-dd-yy",
        15 => "d-mmm-yy",
        16 => "d-mmm",
        17 => "mmm-yy",
        18 => "h:mm AM/PM",
        19 => "h:mm:ss AM/PM",
        20 => "h:mm",
        21 => "h:mm:ss",
        22 => "m/d/yy h:mm",
        23..=36 => "General",
        37 => "#,##0_);(#,##0)",
        38 => "#,##0_);[Red](#,##0)",
        39 => "#,##0.00_);(#,##0.00)",
        40 => "#,##0.00_);[Red](#,##0.00)",
        41 => "_(* #,##0_);_(* \\(#,##0\\);_(* \"-\"_);_(@_)",
        42 => "_(\"$\"* #,##0_);_(\"$\"* \\(#,##0\\);_(\"$\"* \"-\"_);_(@_)",
        43 => "_(* #,##0.00_);_(* \\(#,##0.00\\);_(* \"-\"??_);_(@_)",
        44 => "_(\"$\"* #,##0.00_);_(\"$\"* \\(#,##0.00\\);_(\"$\"* \"-\"??_);_(@_)",
        45 => "mm:ss",
        46 => "[h]:mm:ss",
        47 => "mmss.0",
        48 => "##0.0E+0",
        49 => "@",
        _ => "General",
    }
}

pub(crate) fn reverse_builtin_num_fmt(fmt: &str) -> Option<u32> {
    if fmt.is_empty() || fmt.eq_ignore_ascii_case("general") {
        return Some(0);
    }
    for id in 0..=49u32 {
        if (23..=36).contains(&id) {
            continue;
        }
        if builtin_num_fmt(id) == fmt {
            return Some(id);
        }
    }
    None
}

/// Parsed `[Content_Types].xml` registry preserved for lossless OOXML round-trip.
#[derive(Debug, Clone, Default)]
pub struct ContentTypesIndex {
    pub defaults: Vec<(String, String)>,
    pub overrides: Vec<(String, String)>,
}

/// Per-sheet archive provenance stored inside `OoxmlArchiveCache`.
#[derive(Debug, Clone)]
pub struct OoxmlSheetMeta {
    pub name: String,
    pub sheet_id: u32,
    pub rid: String,
    pub state: SheetVisibility,
    pub part_path: String,
    pub rels_path: Option<String>,
    pub comments_path: Option<String>,
    pub threaded_comments_targets: Vec<String>,
    pub drawing_targets: Vec<String>,
    pub legacy_drawing_targets: Vec<String>,
    pub table_targets: Vec<String>,
    pub pivot_table_targets: Vec<String>,
    pub slicer_targets: Vec<String>,
    pub timeline_targets: Vec<String>,
    pub default_row_height_pt: Option<f64>,
    pub default_col_width_chars: Option<f64>,
    pub show_grid_lines: Option<bool>,
}

/// Raw OOXML archive entries and metadata preserved on `Workbook` for lossless round-trip writing.
#[derive(Debug, Clone)]
pub struct OoxmlArchiveCache {
    part_order: Vec<String>,
    parts: HashMap<String, Vec<u8>>,
    lower_lookup: HashMap<String, String>,
    pub content_types: ContentTypesIndex,
    pub workbook_path: String,
    pub workbook_rels_path: String,
    pub styles_path: Option<String>,
    pub theme_path: Option<String>,
    pub shared_strings_path: Option<String>,
    pub sheet_metas: Vec<OoxmlSheetMeta>,
    pub active_tab: Option<u32>,
    pub calc_id: Option<String>,
    pub full_calc_on_load: Option<bool>,
    pub theme_palette: ThemePalette,
    pub indexed_palette: IndexedPalette,
    pub managed_drawing_paths: HashSet<String>,
    pub managed_media_paths: HashSet<String>,
    pub managed_chart_paths: HashSet<String>,
    pub managed_pivot_cache_paths: HashSet<String>,
    pub managed_pivot_table_paths: HashSet<String>,
    pub managed_slicer_paths: HashSet<String>,
    pub managed_timeline_paths: HashSet<String>,
    pub managed_person_path: Option<String>,
    pub managed_threaded_comment_paths: HashSet<String>,
    pub unmanaged_chart_targets: HashMap<u32, String>,
}

impl OoxmlArchiveCache {
    pub fn new(
        part_order: Vec<String>,
        parts: HashMap<String, Vec<u8>>,
        workbook_path: String,
        workbook_rels_path: String,
    ) -> Self {
        let mut lower_lookup = HashMap::with_capacity(part_order.len());
        for p in &part_order {
            lower_lookup.insert(p.to_ascii_lowercase(), p.clone());
        }
        Self {
            part_order,
            parts,
            lower_lookup,
            content_types: ContentTypesIndex::default(),
            workbook_path,
            workbook_rels_path,
            styles_path: None,
            theme_path: None,
            shared_strings_path: None,
            sheet_metas: Vec::new(),
            active_tab: None,
            calc_id: None,
            full_calc_on_load: None,
            theme_palette: ThemePalette::default_office(),
            indexed_palette: IndexedPalette::default_ecmascript(),
            managed_drawing_paths: HashSet::new(),
            managed_media_paths: HashSet::new(),
            managed_chart_paths: HashSet::new(),
            managed_pivot_cache_paths: HashSet::new(),
            managed_pivot_table_paths: HashSet::new(),
            managed_slicer_paths: HashSet::new(),
            managed_timeline_paths: HashSet::new(),
            managed_person_path: None,
            managed_threaded_comment_paths: HashSet::new(),
            unmanaged_chart_targets: HashMap::new(),
        }
    }

    pub fn part_names(&self) -> impl Iterator<Item = &str> {
        self.part_order.iter().map(String::as_str)
    }

    /// `true` for a file of HMS-ECELL up to 0.1.2, which is then named as one of this version:
    /// the part goes unchanged into the next file saved.
    pub(crate) fn name_newer_program(&mut self) -> bool {
        const OLD: &str = "<AppVersion>16.0300</AppVersion>";
        let Some(name) = self.lower_lookup.get("docprops/app.xml") else {
            return false;
        };
        let Some(part) = self.parts.get_mut(name) else {
            return false;
        };
        let Ok(text) = std::str::from_utf8(part) else {
            return false;
        };
        if !text.contains("<Application>HMS-ECELL</Application>") || !text.contains(OLD) {
            return false;
        }
        *part = text
            .replace(OLD, "<AppVersion>16.0301</AppVersion>")
            .into_bytes();
        true
    }

    pub fn get_part(&self, path: &str) -> Option<&[u8]> {
        let norm = normalize_zip_path(path);
        if let Some(bytes) = self.parts.get(&norm) {
            return Some(bytes.as_slice());
        }
        let canonical = self.lower_lookup.get(&norm.to_ascii_lowercase())?;
        self.parts.get(canonical).map(Vec::as_slice)
    }

    pub fn parts_map(&self) -> &HashMap<String, Vec<u8>> {
        &self.parts
    }

    pub fn default_empty() -> Self {
        Self::new(
            Vec::new(),
            HashMap::new(),
            "xl/workbook.xml".to_string(),
            "xl/_rels/workbook.xml.rels".to_string(),
        )
    }

    pub fn validate_custom_part_path(&self, raw_path: &str) -> Result<String, GridError> {
        if raw_path.chars().any(char::is_control) {
            return Err(GridError::Ooxml(format!(
                "invalid custom part path (control character): {raw_path:?}"
            )));
        }
        if raw_path.split(['/', '\\']).any(|s| s == "..") {
            return Err(GridError::Ooxml(format!(
                "invalid custom part path (parent traversal): {raw_path:?}"
            )));
        }
        let norm = normalize_zip_path(raw_path);
        if norm.is_empty() {
            return Err(GridError::Ooxml("custom part path cannot be empty".into()));
        }
        let low = norm.to_ascii_lowercase();
        let wb_dir = self
            .workbook_path
            .rsplit_once('/')
            .map(|(d, _)| d.to_ascii_lowercase())
            .unwrap_or_else(|| "xl".to_string());
        let reserved_exact = [
            "[content_types].xml",
            "_rels/.rels",
            "xl/workbook.xml",
            "xl/workbook.bin",
            "xl/_rels/workbook.xml.rels",
            "xl/styles.xml",
            "xl/styles.bin",
            "xl/sharedstrings.xml",
            "xl/sharedstrings.bin",
            "xl/calcchain.xml",
            "xl/calcchain.bin",
            "customxml/hmsdatamodel.xml",
            "customxml/hmsvbamodules.xml",
            "customxml/hmsinkannotations.xml",
            "customxml/hmstrackchanges.xml",
        ];
        if reserved_exact.contains(&low.as_str())
            || low == self.workbook_path.to_ascii_lowercase()
            || low == self.workbook_rels_path.to_ascii_lowercase()
            || low == format!("{wb_dir}/vbaproject.bin")
            || low.starts_with(&format!("{wb_dir}/worksheets/"))
            || low.starts_with(&format!("{wb_dir}/tables/"))
            || low.starts_with(&format!("{wb_dir}/charts/"))
            || low.starts_with(&format!("{wb_dir}/drawings/"))
            || low.starts_with(&format!("{wb_dir}/theme/"))
            || low.starts_with(&format!("{wb_dir}/media/"))
            || low.starts_with(&format!("{wb_dir}/comments"))
            || low.starts_with(&format!("{wb_dir}/persons/"))
            || low.starts_with(&format!("{wb_dir}/threadedcomments/"))
            || low.starts_with(&format!("{wb_dir}/pivotcache/"))
            || low.starts_with(&format!("{wb_dir}/pivottables/"))
            || low.starts_with(&format!("{wb_dir}/slicercaches/"))
            || low.starts_with(&format!("{wb_dir}/slicers/"))
        {
            return Err(GridError::Ooxml(format!(
                "cannot overwrite core structural OOXML part '{norm}' via custom part API"
            )));
        }
        Ok(norm)
    }

    pub fn capture_custom_part_snapshot(
        &self,
        raw_path: &str,
    ) -> Result<CustomPartUndoSnapshot, GridError> {
        let norm = self.validate_custom_part_path(raw_path)?;
        let low = norm.to_ascii_lowercase();
        let canonical_key = self.lower_lookup.get(&low).cloned();
        let prev_bytes = canonical_key
            .as_ref()
            .and_then(|k| self.parts.get(k).cloned());
        Ok(CustomPartUndoSnapshot {
            norm,
            canonical_key,
            prev_bytes,
            prev_part_order: self.part_order.clone(),
            prev_overrides: self.content_types.overrides.clone(),
            prev_rels_bytes: self.parts.get(&self.workbook_rels_path).cloned(),
            had_rels_key: self
                .lower_lookup
                .contains_key(&self.workbook_rels_path.to_ascii_lowercase()),
        })
    }

    pub fn restore_custom_part_snapshot(&mut self, snap: &CustomPartUndoSnapshot) {
        let low = snap.norm.to_ascii_lowercase();
        if let Some(prev_key) = self.lower_lookup.remove(&low) {
            self.parts.remove(&prev_key);
        }
        if let (Some(key), Some(bytes)) = (&snap.canonical_key, &snap.prev_bytes) {
            self.lower_lookup.insert(low, key.clone());
            self.parts.insert(key.clone(), bytes.clone());
        }
        self.part_order = snap.prev_part_order.clone();
        self.content_types.overrides = snap.prev_overrides.clone();
        let rels_low = self.workbook_rels_path.to_ascii_lowercase();
        if let Some(prev_rels) = &snap.prev_rels_bytes {
            self.parts
                .insert(self.workbook_rels_path.clone(), prev_rels.clone());
        } else {
            self.parts.remove(&self.workbook_rels_path);
        }
        if snap.had_rels_key {
            self.lower_lookup
                .entry(rels_low)
                .or_insert_with(|| self.workbook_rels_path.clone());
        } else {
            self.lower_lookup.remove(&rels_low);
        }
    }

    pub fn upsert_part(
        &mut self,
        raw_path: &str,
        data: Vec<u8>,
        content_type: Option<&str>,
    ) -> Result<String, GridError> {
        let norm = self.validate_custom_part_path(raw_path)?;
        let low = norm.to_ascii_lowercase();
        let key = if let Some(existing) = self.lower_lookup.get(&low).cloned() {
            existing
        } else {
            self.part_order.push(norm.clone());
            self.lower_lookup.insert(low.clone(), norm.clone());
            norm.clone()
        };
        self.parts.insert(key.clone(), data);
        if let Some(ct) = content_type {
            self.content_types
                .overrides
                .retain(|(p, _)| !normalize_zip_path(p).eq_ignore_ascii_case(&norm));
            self.content_types
                .overrides
                .push((format!("/{norm}"), ct.to_string()));
        }
        Ok(key)
    }

    pub fn upsert_workbook_relationship(
        &mut self,
        rel_type: &str,
        target_part: &str,
    ) -> Result<(), GridError> {
        let target_norm = normalize_zip_path(target_part);
        let mut rels = match self.get_part(&self.workbook_rels_path) {
            Some(raw) => reader::parse_relationships(&self.workbook_path, raw)?,
            None => Vec::new(),
        };
        let already = rels.iter().any(|r| {
            !r.is_external
                && r.rel_type == rel_type
                && normalize_zip_path(&r.target).eq_ignore_ascii_case(&target_norm)
        });
        if !already {
            let max_num = rels
                .iter()
                .filter_map(|r| r.id.strip_prefix("rId")?.parse::<u32>().ok())
                .max()
                .unwrap_or(0);
            rels.push(reader::RelationshipEntry {
                id: format!("rId{}", max_num + 1),
                rel_type: rel_type.to_string(),
                target: target_norm.clone(),
                is_external: false,
            });
        }
        let xml = encode_relationships_xml(&self.workbook_path, &rels)?;
        let rels_key = self.workbook_rels_path.clone();
        let low = rels_key.to_ascii_lowercase();
        self.lower_lookup
            .entry(low)
            .or_insert_with(|| rels_key.clone());
        self.parts.insert(rels_key, xml);
        Ok(())
    }

    pub fn remove_part(&mut self, raw_path: &str) -> Result<bool, GridError> {
        let norm = self.validate_custom_part_path(raw_path)?;
        let low = norm.to_ascii_lowercase();
        let key = self
            .lower_lookup
            .remove(&low)
            .unwrap_or_else(|| norm.clone());
        let removed = self.parts.remove(&key).is_some();
        self.part_order
            .retain(|p| !normalize_zip_path(p).eq_ignore_ascii_case(&norm));
        self.content_types
            .overrides
            .retain(|(p, _)| !normalize_zip_path(p).eq_ignore_ascii_case(&norm));
        if let Some(raw) = self.get_part(&self.workbook_rels_path) {
            let mut rels = reader::parse_relationships(&self.workbook_path, raw)?;
            let before = rels.len();
            rels.retain(|r| {
                r.is_external || !normalize_zip_path(&r.target).eq_ignore_ascii_case(&norm)
            });
            if rels.len() != before {
                let xml = encode_relationships_xml(&self.workbook_path, &rels)?;
                self.parts.insert(self.workbook_rels_path.clone(), xml);
            }
        }
        Ok(removed)
    }

    pub fn upsert_root_relationship(
        &mut self,
        rel_type: &str,
        target_part: &str,
    ) -> Result<(), GridError> {
        let target_norm = normalize_zip_path(target_part);
        let mut rels = match self.get_part("_rels/.rels") {
            Some(raw) => reader::parse_relationships("", raw)?,
            None => Vec::new(),
        };
        let already = rels.iter().any(|r| {
            !r.is_external
                && r.rel_type == rel_type
                && normalize_zip_path(&r.target).eq_ignore_ascii_case(&target_norm)
        });
        if !already {
            let max_num = rels
                .iter()
                .filter_map(|r| r.id.strip_prefix("rId")?.parse::<u32>().ok())
                .max()
                .unwrap_or(0);
            rels.push(reader::RelationshipEntry {
                id: format!("rId{}", max_num + 1),
                rel_type: rel_type.to_string(),
                target: target_norm,
                is_external: false,
            });
            let xml = encode_relationships_xml("", &rels)?;
            let key = "_rels/.rels".to_string();
            let low = key.to_ascii_lowercase();
            if !self.lower_lookup.contains_key(&low) {
                self.part_order.push(key.clone());
                self.lower_lookup.insert(low, key.clone());
            }
            self.parts.insert(key, xml);
        }
        Ok(())
    }

    pub fn remove_parts_with_prefix(&mut self, prefix_lower: &str) -> Result<usize, GridError> {
        let matching: Vec<String> = self
            .part_order
            .iter()
            .filter(|p| {
                normalize_zip_path(p)
                    .to_ascii_lowercase()
                    .starts_with(prefix_lower)
            })
            .cloned()
            .collect();
        let count = matching.len();
        if count == 0 {
            return Ok(0);
        }
        for raw_key in &matching {
            let norm = normalize_zip_path(raw_key);
            let low = norm.to_ascii_lowercase();
            if let Some(canon) = self.lower_lookup.remove(&low) {
                self.parts.remove(&canon);
            }
            self.parts.remove(raw_key);
        }
        self.part_order.retain(|p| {
            !normalize_zip_path(p)
                .to_ascii_lowercase()
                .starts_with(prefix_lower)
        });
        self.content_types.overrides.retain(|(p, _)| {
            !normalize_zip_path(p)
                .to_ascii_lowercase()
                .starts_with(prefix_lower)
        });
        if let Some(raw_root) = self.get_part("_rels/.rels") {
            let mut rels = reader::parse_relationships("", raw_root)?;
            let before = rels.len();
            rels.retain(|r| {
                r.is_external
                    || !normalize_zip_path(&r.target)
                        .to_ascii_lowercase()
                        .starts_with(prefix_lower)
            });
            if rels.len() != before {
                let xml = encode_relationships_xml("", &rels)?;
                self.parts.insert("_rels/.rels".to_string(), xml);
            }
        }
        if let Some(raw_wb) = self.get_part(&self.workbook_rels_path) {
            let mut rels = reader::parse_relationships(&self.workbook_path, raw_wb)?;
            let before = rels.len();
            rels.retain(|r| {
                r.is_external
                    || !normalize_zip_path(&r.target)
                        .to_ascii_lowercase()
                        .starts_with(prefix_lower)
            });
            if rels.len() != before {
                let xml = encode_relationships_xml(&self.workbook_path, &rels)?;
                self.parts.insert(self.workbook_rels_path.clone(), xml);
            }
        }
        Ok(count)
    }

    pub fn remove_user_custom_xml_parts(&mut self) -> Result<usize, GridError> {
        let managed_custom = [
            "customxml/hmsdatamodel.xml",
            "customxml/hmsvbamodules.xml",
            "customxml/hmsinkannotations.xml",
            "customxml/hmstrackchanges.xml",
        ];
        let to_remove: Vec<String> = self
            .part_order
            .iter()
            .filter(|p| {
                let low = normalize_zip_path(p).to_ascii_lowercase();
                low.starts_with("customxml/") && !managed_custom.contains(&low.as_str())
            })
            .cloned()
            .collect();
        let count = to_remove.len();
        for p in to_remove {
            let _ = self.remove_part(&p)?;
        }
        Ok(count)
    }
}

/// Undo/redo state snapshot for an individual auxiliary OOXML archive part.
#[derive(Debug, Clone)]
pub struct CustomPartUndoSnapshot {
    norm: String,
    canonical_key: Option<String>,
    prev_bytes: Option<Vec<u8>>,
    prev_part_order: Vec<String>,
    prev_overrides: Vec<(String, String)>,
    prev_rels_bytes: Option<Vec<u8>>,
    had_rels_key: bool,
}

fn encode_relationships_xml(
    owner_part: &str,
    rels: &[reader::RelationshipEntry],
) -> Result<Vec<u8>, GridError> {
    use quick_xml::events::{BytesDecl, Event};
    use quick_xml::Writer;

    let mut buf = Vec::with_capacity(256);
    {
        let mut w = Writer::new(&mut buf);
        w.write_event(Event::Decl(BytesDecl::new(
            "1.0",
            Some("UTF-8"),
            Some("yes"),
        )))
        .map_err(|e| GridError::Ooxml(format!("XML write rels: {e}")))?;
        w.create_element("Relationships")
            .with_attribute((
                "xmlns",
                "http://schemas.openxmlformats.org/package/2006/relationships",
            ))
            .write_inner_content(|w| {
                for r in rels {
                    let tgt = if r.is_external {
                        r.target.clone()
                    } else {
                        relative_rel_target(owner_part, &r.target)
                    };
                    let mut el = w
                        .create_element("Relationship")
                        .with_attribute(("Id", r.id.as_str()))
                        .with_attribute(("Type", r.rel_type.as_str()))
                        .with_attribute(("Target", tgt.as_str()));
                    if r.is_external {
                        el = el.with_attribute(("TargetMode", "External"));
                    }
                    el.write_empty()?;
                }
                Ok(())
            })
            .map_err(|e| GridError::Ooxml(format!("XML write rels: {e}")))?;
    }
    Ok(buf)
}

/// Reads a workbook (`.xlsx`, `.xlsm`, `.xlsb`, `.xls`) from an in-memory byte slice.
pub fn load_workbook_from_bytes(bytes: &[u8]) -> Result<Workbook, GridError> {
    crate::biff::load_workbook_from_bytes_with_password(bytes, None)
}

/// Reads a workbook (`.xlsx`, `.xlsm`, `.xlsb`, `.xls`) from memory with an optional password.
pub fn load_workbook_from_bytes_with_password(
    bytes: &[u8],
    password: Option<&str>,
) -> Result<Workbook, GridError> {
    crate::biff::load_workbook_from_bytes_with_password(bytes, password)
}

/// Reads a workbook (`.xlsx`, `.xlsm`, `.xlsb`, `.xls`) from disk.
pub fn load_workbook_from_path(path: &Path) -> Result<Workbook, GridError> {
    crate::biff::load_workbook_from_path_with_password(path, None)
}

/// Reads a workbook (`.xlsx`, `.xlsm`, `.xlsb`, `.xls`) from disk with an optional password.
pub fn load_workbook_from_path_with_password(
    path: &Path,
    password: Option<&str>,
) -> Result<Workbook, GridError> {
    crate::biff::load_workbook_from_path_with_password(path, password)
}

pub(crate) fn for_each_xml_event<F>(
    bytes: &[u8],
    context: &str,
    mut handler: F,
) -> Result<(), GridError>
where
    F: FnMut(Event<'_>) -> Result<(), GridError>,
{
    let mut reader = Reader::from_reader(DecodingReader::new(Cursor::new(bytes)));
    reader.config_mut().trim_text(false);
    let mut buf = Vec::with_capacity(4096);

    loop {
        buf.clear();
        match reader.read_event_into(&mut buf) {
            Ok(Event::Decl(e)) => {
                if reader.buffer_position() <= 64
                    && reader.get_ref().encoding() == encoding_rs::UTF_8
                {
                    if let Some(enc) = e.encoder() {
                        if enc != encoding_rs::UTF_8 {
                            reader.get_mut().set_encoding(enc);
                        }
                    }
                }
            }
            Ok(Event::Eof) => break,
            Ok(ev) => handler(ev)?,
            Err(e) => {
                return Err(GridError::Ooxml(format!(
                    "XML parse error in {context}: {e}"
                )));
            }
        }
    }

    Ok(())
}

pub(crate) fn push_xml_text_or_ref(target: &mut String, ev: &Event<'_>) -> Result<(), GridError> {
    match ev {
        Event::Text(t) => target.push_str(&t.xml10_content()),
        Event::CData(c) => target.push_str(&c.xml10_content()),
        Event::GeneralRef(r) => {
            if let Some(ch) = r
                .resolve_char_ref()
                .map_err(|e| GridError::Ooxml(format!("invalid XML char ref: {e}")))?
            {
                target.push(ch);
            } else if let Some(resolved) = resolve_predefined_entity(r.as_ref()) {
                target.push_str(resolved);
            }
        }
        _ => {}
    }
    Ok(())
}

pub(crate) fn get_attr(e: &BytesStart<'_>, local_name: &str) -> Option<String> {
    for attr in e.attributes().flatten() {
        if attr.key.local_name().as_ref() == local_name {
            if let Ok(val) = attr.normalized_value(XmlVersion::Explicit1_0) {
                return Some(val.into_owned());
            }
        }
    }
    None
}

pub(crate) fn get_attr_bool(e: &BytesStart<'_>, local_name: &str) -> Option<bool> {
    let raw = get_attr(e, local_name)?;
    match raw.trim() {
        "1" | "true" | "TRUE" => Some(true),
        "0" | "false" | "FALSE" => Some(false),
        _ => None,
    }
}

pub(crate) fn get_attr_u32(e: &BytesStart<'_>, local_name: &str) -> Option<u32> {
    get_attr(e, local_name).and_then(|v| v.trim().parse::<u32>().ok())
}

pub(crate) fn get_attr_f64(e: &BytesStart<'_>, local_name: &str) -> Option<f64> {
    get_attr(e, local_name).and_then(|v| {
        let n = v.trim().parse::<f64>().ok()?;
        n.is_finite().then_some(n)
    })
}

/// Decodes OOXML `ST_Xstring` `_xHHHH_` escapes (including UTF-16 surrogate pairs).
pub(crate) fn unescape_ooxml_text(s: &str) -> String {
    if !s.contains("_x") {
        return s.to_owned();
    }
    let bytes = s.as_bytes();
    let mut out = String::with_capacity(s.len());
    let mut i = 0usize;
    while i < bytes.len() {
        if i + 7 <= bytes.len()
            && bytes[i] == b'_'
            && bytes[i + 1] == b'x'
            && bytes[i + 6] == b'_'
            && bytes[i + 2..i + 6].iter().all(u8::is_ascii_hexdigit)
        {
            if let Ok(code1) = u16::from_str_radix(&s[i + 2..i + 6], 16) {
                if (0xD800..=0xDBFF).contains(&code1)
                    && i + 14 <= bytes.len()
                    && bytes[i + 7] == b'_'
                    && bytes[i + 8] == b'x'
                    && bytes[i + 13] == b'_'
                    && bytes[i + 9..i + 13].iter().all(u8::is_ascii_hexdigit)
                {
                    if let Ok(code2) = u16::from_str_radix(&s[i + 9..i + 13], 16) {
                        if (0xDC00..=0xDFFF).contains(&code2) {
                            let cp = 0x10000
                                + ((((code1 as u32) - 0xD800) << 10) | ((code2 as u32) - 0xDC00));
                            if let Some(ch) = char::from_u32(cp) {
                                out.push(ch);
                                i += 14;
                                continue;
                            }
                        }
                    }
                }
                if let Some(ch) = char::from_u32(code1 as u32) {
                    out.push(ch);
                    i += 7;
                    continue;
                }
            }
        }
        let ch = s[i..].chars().next().expect("valid utf8 boundary");
        out.push(ch);
        i += ch.len_utf8();
    }
    out
}

/// Encodes control characters (`0x00..=0x08`, `0x0B..=0x1F`, including `\r`) and literal `_xHHHH_`
/// sequences into OOXML `ST_Xstring` `_xHHHH_` escapes while preserving `\t` and `\n`.
pub(crate) fn escape_ooxml_text(s: &str) -> String {
    let bytes = s.as_bytes();
    let mut out = String::with_capacity(s.len());
    let mut i = 0usize;
    while i < bytes.len() {
        if i + 7 <= bytes.len()
            && bytes[i] == b'_'
            && bytes[i + 1] == b'x'
            && bytes[i + 6] == b'_'
            && bytes[i + 2..i + 6].iter().all(u8::is_ascii_hexdigit)
        {
            out.push_str("_x005F_");
            i += 1;
            continue;
        }
        let ch = s[i..].chars().next().expect("valid utf8 boundary");
        let code = ch as u32;
        if code < 0x20 && ch != '\t' && ch != '\n' {
            use std::fmt::Write;
            let _ = write!(out, "_x{code:04X}_");
        } else {
            out.push(ch);
        }
        i += ch.len_utf8();
    }
    out
}

/// Returns `true` when XML text requires `xml:space="preserve"` so leading/trailing/repeated
/// whitespace or line breaks survive XML consumers intact.
pub(crate) fn needs_xml_space_preserve(s: &str) -> bool {
    s.chars().next().is_some_and(char::is_whitespace)
        || s.chars().last().is_some_and(char::is_whitespace)
        || s.contains('\n')
        || s.contains('\t')
        || s.contains("  ")
}

/// Normalizes an archive ZIP entry path to forward-slash form without leading `/`.
pub(crate) fn normalize_zip_path(path: &str) -> String {
    let replaced = path.replace('\\', "/");
    let mut segments: Vec<&str> = Vec::new();
    for seg in replaced.split('/') {
        match seg {
            "" | "." => {}
            ".." => {
                segments.pop();
            }
            other => segments.push(other),
        }
    }
    segments.join("/")
}

/// Resolves an OPC relationship `Target` relative to its owning part (e.g. `xl/workbook.xml`).
pub(crate) fn resolve_rel_target(owner_part: &str, target: &str) -> String {
    let clean = target.replace('\\', "/");
    if clean.starts_with('/') {
        return normalize_zip_path(&clean);
    }
    let owner_norm = normalize_zip_path(owner_part);
    let base_dir = match owner_norm.rfind('/') {
        Some(idx) => &owner_norm[..idx],
        None => "",
    };
    if base_dir.is_empty() {
        normalize_zip_path(&clean)
    } else {
        normalize_zip_path(&format!("{base_dir}/{clean}"))
    }
}

/// Computes an OPC relative `Target` path from `owner_part` to `target_part`.
pub(crate) fn relative_rel_target(owner_part: &str, target_part: &str) -> String {
    let owner_norm = normalize_zip_path(owner_part);
    let target_norm = normalize_zip_path(target_part);
    if owner_norm.is_empty() {
        return target_norm;
    }
    let owner_dir: Vec<&str> = match owner_norm.rfind('/') {
        Some(idx) => owner_norm[..idx].split('/').collect(),
        None => Vec::new(),
    };
    let target_segs: Vec<&str> = target_norm.split('/').collect();
    if target_segs.is_empty() {
        return String::new();
    }
    let target_dir = &target_segs[..target_segs.len() - 1];
    let common = owner_dir
        .iter()
        .zip(target_dir.iter())
        .take_while(|(a, b)| a == b)
        .count();

    let mut out = vec![".."; owner_dir.len() - common];
    for seg in &target_segs[common..] {
        out.push(*seg);
    }
    out.join("/")
}

/// Computes the OPC `.rels` path for a given part (e.g. `xl/workbook.xml` -> `xl/_rels/workbook.xml.rels`).
pub(crate) fn rels_path_for_part(part_path: &str) -> String {
    let norm = normalize_zip_path(part_path);
    match norm.rfind('/') {
        Some(idx) => format!("{}/_rels/{}.rels", &norm[..idx], &norm[idx + 1..]),
        None => format!("_rels/{norm}.rels"),
    }
}

/// Decodes an XML byte slice to UTF-8 honoring any encoding declared in its XML header.
pub(crate) fn decode_xml_to_utf8(bytes: &[u8]) -> Option<String> {
    use std::io::Read;
    let mut enc = None;
    {
        let mut sniff = Reader::from_reader(DecodingReader::new(Cursor::new(bytes)));
        sniff.config_mut().trim_text(false);
        sniff.config_mut().check_end_names = false;
        let mut buf = Vec::with_capacity(512);
        if let Ok(Event::Decl(d)) = sniff.read_event_into(&mut buf) {
            if sniff.buffer_position() <= 64 {
                enc = d.encoder();
            }
        }
    }
    let mut dec = DecodingReader::new(Cursor::new(bytes));
    if let Some(e) = enc {
        if e != encoding_rs::UTF_8 {
            dec.set_encoding(e);
        }
    }
    let mut out = String::new();
    dec.read_to_string(&mut out).ok()?;
    Some(out)
}

/// Escapes special characters for raw VML/XML attribute or text emission.
pub(crate) fn escape_xml_text(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    for ch in s.chars() {
        match ch {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            '\'' => out.push_str("&apos;"),
            c => out.push(c),
        }
    }
    out
}
