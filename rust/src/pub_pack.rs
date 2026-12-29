//! Rust .hpub DTP publication package, text-flow & SVG exporter for HMS-PUBLI.

use serde::{Deserialize, Serialize};
use std::collections::HashMap;
use std::fs;
use std::io::{Cursor, Read, Write};
use std::path::Path;
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipArchive, ZipWriter};

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct PubFrame {
    pub id: String,
    /// "text", "rect", "ellipse", "image", "line", "table"
    pub kind: String,
    pub x_mm: f64,
    pub y_mm: f64,
    pub w_mm: f64,
    pub h_mm: f64,
    #[serde(default)]
    pub text: String,
    #[serde(default = "default_font")]
    pub font_family: String,
    #[serde(default = "default_font_pt")]
    pub font_size_pt: f64,
    #[serde(default)]
    pub bold: bool,
    #[serde(default)]
    pub italic: bool,
    #[serde(default)]
    pub underline: bool,
    /// Strikethrough text decoration (SVG text-decoration="line-through")
    #[serde(default)]
    pub strike: bool,
    /// Display text in uppercase without mutating source text
    #[serde(default)]
    pub all_caps: bool,
    /// Letter spacing / tracking in points (0.0 = normal)
    #[serde(default)]
    pub letter_spacing_pt: f64,
    #[serde(default = "default_align")]
    pub align: String,
    /// Vertical text alignment: "", "top", "middle", "bottom"
    #[serde(default)]
    pub vertical_align: String,
    /// Inner frame text padding in mm (default 1.5)
    #[serde(default = "default_padding_mm")]
    pub padding_mm: f64,
    /// Line height multiplier (e.g. 1.0, 1.35, 1.5, 2.0)
    #[serde(default = "default_line_height")]
    pub line_height: f64,
    #[serde(default)]
    pub rotation_deg: f64,
    /// Horizontal mirror flip for graphics/shapes (keeps inner text readable)
    #[serde(default)]
    pub flip_h: bool,
    /// Vertical mirror flip for graphics/shapes (keeps inner text readable)
    #[serde(default)]
    pub flip_v: bool,
    #[serde(default = "default_fg")]
    pub text_color: String,
    #[serde(default)]
    pub fill_color: String,
    /// Optional gradient end hex color for shape/textbox background fill
    #[serde(default)]
    pub fill_gradient_end: String,
    /// Linear gradient angle in degrees (0=left->right, 90=top->bottom, 45/135=diagonal)
    #[serde(default = "default_grad_angle")]
    pub fill_gradient_angle_deg: f64,
    /// Publisher 16 Drop Cap lines (0 = off, 2..=4 = enlarged initial character spanning N lines)
    #[serde(default)]
    pub drop_cap_lines: u8,
    /// Multi-column text frame count (1..=3)
    #[serde(default = "default_frame_text_cols")]
    pub text_columns: u8,
    /// Gutter width in mm between text frame columns (default 4.0)
    #[serde(default = "default_frame_text_gutter")]
    pub text_gutter_mm: f64,
    /// Optional structured table rows when kind == "table"
    #[serde(default)]
    pub table_rows: Vec<Vec<String>>,
    #[serde(default)]
    pub stroke_color: String,
    #[serde(default = "default_stroke_mm")]
    pub stroke_width_mm: f64,
    /// Outline dash style: "", "dash", or "dot"
    #[serde(default)]
    pub stroke_dash: String,
    #[serde(default)]
    pub corner_radius_mm: f64,
    #[serde(default = "default_opacity")]
    pub opacity: f64,
    #[serde(default)]
    pub shadow: bool,
    /// Effects and picture colours by the names the slides use (`glow_color`, `img_blur_pt`, ...)
    #[serde(default, skip_serializing_if = "serde_json::Map::is_empty")]
    pub look: serde_json::Map<String, serde_json::Value>,
    #[serde(default)]
    pub locked: bool,
    #[serde(default)]
    pub hidden: bool,
    #[serde(default)]
    pub linked_next_id: String,
    #[serde(default)]
    pub image_name: String,
    #[serde(default)]
    pub on_master: bool,
    /// Text wrap mode around this frame when it overlaps a text frame: "", "square", "top_bottom"
    #[serde(default)]
    pub text_wrap: String,
    /// Optional QR payload string when kind == "qrcode"
    #[serde(default)]
    pub qr_data: String,
    /// Optional Code-39 barcode payload string when kind == "barcode"
    #[serde(default)]
    pub barcode_data: String,
    /// Number of vertices (3..=12) when kind == "polygon"
    #[serde(default)]
    pub sides: u8,
    /// Inner radius ratio (0.0 = regular polygon, 0.2..=0.85 = star burst) when kind == "polygon"
    #[serde(default)]
    pub star_inner_ratio: f64,
    /// Optional DTP text outline stroke hex color (e.g. "#0F172A" -> SVG stroke + paint-order="stroke fill")
    #[serde(default)]
    pub text_stroke_color: String,
    /// Optional DTP text outline stroke width in mm (0.0 = off)
    #[serde(default)]
    pub text_stroke_width_mm: f64,
    /// Named text style sheet applied to this frame (for live style cascade)
    #[serde(default)]
    pub style_name: String,
    /// Non-destructive normalized image crop box insets (0.0..0.45)
    #[serde(default)]
    pub crop_left: f64,
    #[serde(default)]
    pub crop_top: f64,
    #[serde(default)]
    pub crop_right: f64,
    #[serde(default)]
    pub crop_bottom: f64,
    /// Text-wrap runaround standoff margin in mm (Round 28)
    #[serde(default)]
    pub wrap_offset_mm: f64,
}

fn default_font() -> String {
    "Segoe UI".to_string()
}
fn default_font_pt() -> f64 {
    12.0
}
fn default_fg() -> String {
    "#1F1F1F".to_string()
}
fn default_align() -> String {
    "left".to_string()
}
fn default_stroke_mm() -> f64 {
    0.4
}
fn default_opacity() -> f64 {
    1.0
}
fn default_line_height() -> f64 {
    1.35
}
fn default_padding_mm() -> f64 {
    1.5
}
fn default_page_bg() -> String {
    "#FFFFFF".to_string()
}
fn default_grad_angle() -> f64 {
    90.0
}
fn default_frame_text_cols() -> u8 {
    1
}
fn default_frame_text_gutter() -> f64 {
    4.0
}

impl Default for PubFrame {
    fn default() -> Self {
        Self {
            id: "f1".into(),
            kind: "text".into(),
            x_mm: 20.0,
            y_mm: 20.0,
            w_mm: 100.0,
            h_mm: 40.0,
            text: String::new(),
            font_family: default_font(),
            font_size_pt: default_font_pt(),
            bold: false,
            italic: false,
            underline: false,
            strike: false,
            all_caps: false,
            letter_spacing_pt: 0.0,
            align: default_align(),
            vertical_align: String::new(),
            padding_mm: default_padding_mm(),
            line_height: default_line_height(),
            rotation_deg: 0.0,
            flip_h: false,
            flip_v: false,
            text_color: default_fg(),
            fill_color: String::new(),
            fill_gradient_end: String::new(),
            fill_gradient_angle_deg: default_grad_angle(),
            drop_cap_lines: 0,
            text_columns: default_frame_text_cols(),
            text_gutter_mm: default_frame_text_gutter(),
            table_rows: Vec::new(),
            stroke_color: "#CBD5E1".into(),
            stroke_width_mm: default_stroke_mm(),
            stroke_dash: String::new(),
            corner_radius_mm: 0.0,
            opacity: default_opacity(),
            shadow: false,
            look: serde_json::Map::new(),
            locked: false,
            hidden: false,
            linked_next_id: String::new(),
            image_name: String::new(),
            on_master: false,
            text_wrap: String::new(),
            qr_data: String::new(),
            barcode_data: String::new(),
            sides: 0,
            star_inner_ratio: 0.0,
            text_stroke_color: String::new(),
            text_stroke_width_mm: 0.0,
            style_name: String::new(),
            crop_left: 0.0,
            crop_top: 0.0,
            crop_right: 0.0,
            crop_bottom: 0.0,
            wrap_offset_mm: 0.0,
        }
    }
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct PubPage {
    pub id: String,
    pub name: String,
    #[serde(default = "default_page_bg")]
    pub bg_color: String,
    #[serde(default)]
    pub frames: Vec<PubFrame>,
    /// Assigned named Master Page ID (Publisher 16 Multi-Master Page support)
    #[serde(default)]
    pub master_page_id: String,
    /// Master frame IDs locally overridden/detached on this page (Round 28)
    #[serde(default)]
    pub overridden_master_ids: Vec<String>,
}

impl Default for PubPage {
    fn default() -> Self {
        Self {
            id: String::new(),
            name: String::new(),
            bg_color: default_page_bg(),
            frames: Vec::new(),
            master_page_id: String::new(),
            overridden_master_ids: Vec::new(),
        }
    }
}

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct PubMasterPage {
    pub id: String,
    pub name: String,
    #[serde(default)]
    pub frames: Vec<PubFrame>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct PubTextStyle {
    pub name: String,
    #[serde(default = "default_font")]
    pub font_family: String,
    #[serde(default = "default_font_pt")]
    pub font_size_pt: f64,
    #[serde(default = "default_fg")]
    pub color: String,
    #[serde(default)]
    pub bold: bool,
    #[serde(default)]
    pub italic: bool,
    #[serde(default = "default_line_height")]
    pub line_height: f64,
}

impl Default for PubTextStyle {
    fn default() -> Self {
        Self {
            name: "Body".into(),
            font_family: default_font(),
            font_size_pt: default_font_pt(),
            color: default_fg(),
            bold: false,
            italic: false,
            line_height: default_line_height(),
        }
    }
}

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct SpotSwatch {
    pub name: String,
    pub hex: String,
    #[serde(default)]
    pub spot_code: String,
}

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct PubBuildingBlock {
    pub id: String,
    pub name: String,
    #[serde(default)]
    pub category: String,
    #[serde(default)]
    pub frames: Vec<PubFrame>,
}

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct PubMergeSchema {
    #[serde(default)]
    pub data_source_name: String,
    #[serde(default)]
    pub fields: Vec<String>,
    #[serde(default)]
    pub records: Vec<HashMap<String, String>>,
}

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct PubTocEntry {
    pub title: String,
    pub page_number: u32,
    #[serde(default = "default_toc_level")]
    pub level: u8,
}

fn default_toc_level() -> u8 {
    1
}

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct PubIndexEntry {
    pub term: String,
    #[serde(default)]
    pub subterm: String,
    #[serde(default)]
    pub page_numbers: Vec<u32>,
}

/// Dynamic Cross-Reference anchor persisted in publication (Round 28)
#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct PubCrossRef {
    pub id: String,
    #[serde(default)]
    pub source_frame_id: String,
    #[serde(default)]
    pub target_frame_id: String,
    #[serde(default)]
    pub label: String,
    #[serde(default)]
    pub format_template: String,
    #[serde(default)]
    pub last_resolved_page: u32,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct PubDocModel {
    pub title: String,
    #[serde(default = "default_pw")]
    pub width_mm: f64,
    #[serde(default = "default_ph")]
    pub height_mm: f64,
    #[serde(default = "default_margin")]
    pub margin_mm: f64,
    #[serde(default = "default_bleed")]
    pub bleed_mm: f64,
    #[serde(default = "default_true")]
    pub crop_marks: bool,
    /// Layout column guides count (1..=4)
    #[serde(default = "default_cols")]
    pub columns: u32,
    /// Column gutter width in mm
    #[serde(default = "default_gutter")]
    pub gutter_mm: f64,
    #[serde(default)]
    pub master_frames: Vec<PubFrame>,
    #[serde(default)]
    pub pages: Vec<PubPage>,
    /// Persisted custom vertical ruler guide positions in mm
    #[serde(default)]
    pub guides_x_mm: Vec<f64>,
    /// Persisted custom horizontal ruler guide positions in mm
    #[serde(default)]
    pub guides_y_mm: Vec<f64>,
    /// Typographic baseline grid interval in points (e.g. 12.0; 0 = off)
    #[serde(default)]
    pub baseline_grid_pt: f64,
    /// Show typographic baseline grid overlay
    #[serde(default)]
    pub show_baseline_grid: bool,
    /// Emit CMYK press registration crosshairs & color calibration strip in bleed margin
    #[serde(default)]
    pub registration_marks: bool,
    /// Press slug margin outside bleed area in mm (0 = off, >0 emits job-info slug bar)
    #[serde(default)]
    pub slug_mm: f64,
    /// Publisher 16 Facing Pages book/magazine spreads with mirrored inside/outside margins
    #[serde(default)]
    pub facing_pages: bool,
    /// Inside (spine/gutter) margin in mm when facing_pages is true
    #[serde(default)]
    pub inside_margin_mm: f64,
    /// Outside (fore-edge) margin in mm when facing_pages is true
    #[serde(default)]
    pub outside_margin_mm: f64,
    /// Named Spot / Pantone Color Swatch Palette persisted with publication
    #[serde(default)]
    pub spot_swatches: Vec<SpotSwatch>,
    /// Multiple named Master Pages (A-Master, B-Master, etc.)
    #[serde(default)]
    pub master_pages: Vec<PubMasterPage>,
    /// Named Paragraph/Character Style Sheets for document-wide cascade
    #[serde(default)]
    pub text_styles: Vec<PubTextStyle>,
    /// Publisher 16 Reusable Building Blocks / Page Parts library
    #[serde(default)]
    pub building_blocks: Vec<PubBuildingBlock>,
    /// Publisher 16 Catalog Mail-Merge bound data source schema & records
    #[serde(default)]
    pub merge_schema: Option<PubMergeSchema>,
    /// Publisher 16 Optical Margin Alignment (hung punctuation at frame edges)
    #[serde(default)]
    pub optical_margin_alignment: bool,
    /// Generated Table of Contents entries persisted with publication
    #[serde(default)]
    pub toc_entries: Vec<PubTocEntry>,
    /// Back-of-book alphabetical Index entries persisted with publication
    #[serde(default)]
    pub index_entries: Vec<PubIndexEntry>,
    /// Dynamic live Cross-Reference anchors (Round 28)
    #[serde(default)]
    pub cross_refs: Vec<PubCrossRef>,
    #[serde(default)]
    pub media: HashMap<String, String>,
}

fn default_pw() -> f64 {
    210.0
}
fn default_ph() -> f64 {
    297.0
}
fn default_margin() -> f64 {
    12.7
}
fn default_bleed() -> f64 {
    3.0
}
fn default_true() -> bool {
    true
}
fn default_cols() -> u32 {
    1
}
fn default_gutter() -> f64 {
    6.0
}

impl Default for PubDocModel {
    fn default() -> Self {
        Self {
            title: "Publication1".into(),
            width_mm: default_pw(),
            height_mm: default_ph(),
            margin_mm: default_margin(),
            bleed_mm: default_bleed(),
            crop_marks: true,
            columns: default_cols(),
            gutter_mm: default_gutter(),
            master_frames: Vec::new(),
            pages: vec![PubPage {
                id: "pg1".into(),
                name: "Trang 1".into(),
                bg_color: default_page_bg(),
                frames: Vec::new(),
                master_page_id: String::new(),
                overridden_master_ids: Vec::new(),
            }],
            guides_x_mm: Vec::new(),
            guides_y_mm: Vec::new(),
            baseline_grid_pt: 0.0,
            show_baseline_grid: false,
            registration_marks: false,
            slug_mm: 0.0,
            facing_pages: false,
            inside_margin_mm: 0.0,
            outside_margin_mm: 0.0,
            spot_swatches: Vec::new(),
            master_pages: Vec::new(),
            text_styles: Vec::new(),
            building_blocks: Vec::new(),
            merge_schema: None,
            optical_margin_alignment: false,
            toc_entries: Vec::new(),
            index_entries: Vec::new(),
            cross_refs: Vec::new(),
            media: HashMap::new(),
        }
    }
}

pub fn write_hpub_bytes(pub_doc: &PubDocModel) -> Result<Vec<u8>, String> {
    let mut buf = Vec::new();
    {
        let mut zip = ZipWriter::new(Cursor::new(&mut buf));
        let opts = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
        let json_str = serde_json::to_string_pretty(pub_doc).map_err(|e| e.to_string())?;
        zip.start_file("publication.json", opts)
            .map_err(|e| e.to_string())?;
        zip.write_all(json_str.as_bytes())
            .map_err(|e| e.to_string())?;
        zip.finish().map_err(|e| e.to_string())?;
    }
    Ok(buf)
}

pub fn read_hpub_bytes(bytes: &[u8]) -> Result<PubDocModel, String> {
    let mut archive =
        ZipArchive::new(Cursor::new(bytes)).map_err(|e| format!("Invalid .hpub: {e}"))?;
    let mut f = archive
        .by_name("publication.json")
        .map_err(|_| "Missing publication.json".to_string())?;
    let mut s = String::new();
    f.read_to_string(&mut s).map_err(|e| e.to_string())?;
    serde_json::from_str(&s).map_err(|e| format!("Invalid publication.json: {e}"))
}

pub fn read_hpub_file(path: &Path) -> Result<PubDocModel, String> {
    let bytes = fs::read(path).map_err(|e| format!("Read .hpub failed: {e}"))?;
    read_hpub_bytes(&bytes)
}

pub fn write_hpub_file(pub_doc: &PubDocModel, path: &Path) -> Result<(), String> {
    let bytes = write_hpub_bytes(pub_doc)?;
    if let Some(p) = path.parent() {
        fs::create_dir_all(p).map_err(|e| e.to_string())?;
    }
    crate::safe_write::write_file(path, &bytes).map_err(|e| format!("Write .hpub failed: {e}"))
}

fn svg_escape(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    for c in s.chars() {
        match c {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            '\'' => out.push_str("&apos;"),
            _ => out.push(c),
        }
    }
    out
}

fn estimate_frame_text_capacity(f: &PubFrame) -> usize {
    let fs_mm = f.font_size_pt.max(6.0) * 0.352778;
    let cpl = ((f.w_mm - 4.0).max(fs_mm) / (fs_mm * 0.56))
        .floor()
        .max(6.0) as usize;
    let lines = ((f.h_mm - 3.0).max(fs_mm) / (fs_mm * 1.32))
        .floor()
        .max(1.0) as usize;
    (cpl * lines).max(8)
}

fn split_text_for_capacity(text: &str, cap: usize) -> (String, String) {
    let chars: Vec<char> = text.chars().collect();
    if chars.len() <= cap {
        return (text.to_string(), String::new());
    }
    let mut cut = cap;
    while cut > 0 && !chars[cut - 1].is_whitespace() && cut > cap / 2 {
        cut -= 1;
    }
    if cut == 0 {
        cut = cap;
    }
    let head: String = chars[..cut].iter().collect();
    let tail: String = chars[cut..].iter().collect();
    (head.trim_end().to_string(), tail.trim_start().to_string())
}

fn resolve_linked_text_overflow(frames: &[PubFrame]) -> HashMap<String, String> {
    let mut by_id: HashMap<&str, &PubFrame> = HashMap::new();
    let mut incoming: std::collections::HashSet<&str> = std::collections::HashSet::new();
    for f in frames {
        by_id.insert(f.id.as_str(), f);
    }
    for f in frames {
        let nxt = f.linked_next_id.trim();
        if !nxt.is_empty() && by_id.contains_key(nxt) {
            incoming.insert(nxt);
        }
    }
    let mut out: HashMap<String, String> = HashMap::new();
    for f in frames {
        if f.kind != "text" || incoming.contains(f.id.as_str()) {
            continue;
        }
        let nxt = f.linked_next_id.trim();
        if nxt.is_empty() || !by_id.contains_key(nxt) {
            continue;
        }
        let mut chain: Vec<&PubFrame> = Vec::new();
        let mut seen: std::collections::HashSet<&str> = std::collections::HashSet::new();
        let mut cur: Option<&PubFrame> = Some(f);
        while let Some(node) = cur {
            if !seen.insert(node.id.as_str()) {
                break;
            }
            chain.push(node);
            let next_id = node.linked_next_id.trim();
            cur = if next_id.is_empty() {
                None
            } else {
                by_id.get(next_id).copied()
            };
        }
        let mut remaining = f.text.clone();
        for (idx, node) in chain.iter().enumerate() {
            if idx + 1 == chain.len() {
                out.insert(node.id.clone(), remaining);
                remaining = String::new();
            } else {
                let cap = estimate_frame_text_capacity(node);
                let (head, tail) = split_text_for_capacity(&remaining, cap);
                out.insert(node.id.clone(), head);
                remaining = tail;
            }
        }
    }
    out
}

pub fn page_to_svg(pub_doc: &PubDocModel, page_idx: usize) -> String {
    let Some(page) = pub_doc.pages.get(page_idx) else {
        return "<svg xmlns=\"http://www.w3.org/2000/svg\"/>".to_string();
    };
    let flow_texts = resolve_linked_text_overflow(&page.frames);
    let any_shadow = pub_doc
        .master_frames
        .iter()
        .chain(page.frames.iter())
        .any(|f| !f.hidden && f.shadow);
    let mut grad_defs = String::new();
    let mut grad_ids: HashMap<String, String> = HashMap::new();
    for (gi, f) in pub_doc
        .master_frames
        .iter()
        .chain(page.frames.iter())
        .enumerate()
    {
        if f.hidden {
            continue;
        }
        let g_end = f.fill_gradient_end.trim();
        let g_start = f.fill_color.trim();
        if !g_start.is_empty() && !g_end.is_empty() && !g_start.eq_ignore_ascii_case(g_end) {
            let gid = format!("hmsGrad{gi}");
            let rad = f.fill_gradient_angle_deg.to_radians();
            let dx = rad.cos() * 50.0;
            let dy = rad.sin() * 50.0;
            let x1 = (50.0 - dx).clamp(0.0, 100.0);
            let y1 = (50.0 - dy).clamp(0.0, 100.0);
            let x2 = (50.0 + dx).clamp(0.0, 100.0);
            let y2 = (50.0 + dy).clamp(0.0, 100.0);
            grad_defs.push_str(&format!(
                r#"<linearGradient id="{gid}" x1="{x1:.1}%" y1="{y1:.1}%" x2="{x2:.1}%" y2="{y2:.1}%"><stop offset="0%" stop-color="{}"/><stop offset="100%" stop-color="{}"/></linearGradient>"#,
                svg_escape(g_start),
                svg_escape(g_end)
            ));
            grad_ids.insert(f.id.clone(), gid);
        }
    }
    let draw_marks = (pub_doc.crop_marks && pub_doc.bleed_mm > 0.0)
        || pub_doc.registration_marks
        || pub_doc.slug_mm > 0.0;
    let mark_pad = if draw_marks {
        pub_doc.bleed_mm.max(3.0) + 6.0 + pub_doc.slug_mm.clamp(0.0, 25.0)
    } else {
        0.0
    };
    let vb_w = pub_doc.width_mm + mark_pad * 2.0;
    let vb_h = pub_doc.height_mm + mark_pad * 2.0;
    let crop_attr = if draw_marks {
        r#" data-crop-marks="true""#
    } else {
        ""
    };
    let mut arch_defs = String::new();
    for (ai, f) in pub_doc
        .master_frames
        .iter()
        .chain(page.frames.iter())
        .enumerate()
    {
        if !f.hidden && f.kind == "arch_banner" {
            let x0 = f.x_mm + 2.0;
            let x1 = (f.x_mm + f.w_mm - 2.0).max(x0 + 4.0);
            let xm = (x0 + x1) * 0.5;
            let y_base = f.y_mm + f.h_mm * 0.78;
            let y_ctrl = f.y_mm + f.h_mm * 0.10;
            arch_defs.push_str(&format!(
                r#"<path id="hmsArch{ai}" d="M {x0:.2},{y_base:.2} Q {xm:.2},{y_ctrl:.2} {x1:.2},{y_base:.2}" fill="none"/>"#
            ));
        }
    }
    let mut svg = format!(
        r#"<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {vb_w} {vb_h}"{crop_attr}>"#
    );
    if any_shadow || !grad_defs.is_empty() || !arch_defs.is_empty() {
        svg.push_str("<defs>");
        if any_shadow {
            svg.push_str(
                r##"<filter id="hmsDropShadow" x="-15%" y="-15%" width="140%" height="140%"><feDropShadow dx="1.2" dy="1.4" stdDeviation="1.1" flood-color="#0F172A" flood-opacity="0.28"/></filter>"##,
            );
        }
        svg.push_str(&grad_defs);
        svg.push_str(&arch_defs);
        svg.push_str("</defs>");
    }
    if draw_marks {
        svg.push_str(&format!(
            r#"<g transform="translate({mark_pad:.2} {mark_pad:.2})">"#
        ));
        let b = pub_doc.bleed_mm;
        let pw = pub_doc.width_mm;
        let ph = pub_doc.height_mm;
        let ml = 4.5_f64;
        let gap = b + 1.0;
        svg.push_str(&format!(
            r##"<rect x="{:.2}" y="{:.2}" width="{:.2}" height="{:.2}" fill="none" stroke="#94A3B8" stroke-width="0.25" stroke-dasharray="1.5,1.5"/>"##,
            -b, -b, pw + b * 2.0, ph + b * 2.0
        ));
        // 8 offset print crop marks at all 4 page trim corners
        let marks = [
            (-gap - ml, 0.0, -gap, 0.0),
            (0.0, -gap - ml, 0.0, -gap),
            (pw + gap, 0.0, pw + gap + ml, 0.0),
            (pw, -gap - ml, pw, -gap),
            (-gap - ml, ph, -gap, ph),
            (0.0, ph + gap, 0.0, ph + gap + ml),
            (pw + gap, ph, pw + gap + ml, ph),
            (pw, ph + gap, pw, ph + gap + ml),
        ];
        for (x1, y1, x2, y2) in marks {
            svg.push_str(&format!(
                r##"<line x1="{x1:.2}" y1="{y1:.2}" x2="{x2:.2}" y2="{y2:.2}" stroke="#1E293B" stroke-width="0.25"/>"##
            ));
        }
        if pub_doc.registration_marks {
            let reg_off = b.max(3.0) + 3.2;
            let targets = [
                (pw * 0.5, -reg_off),
                (pw * 0.5, ph + reg_off),
                (-reg_off, ph * 0.5),
                (pw + reg_off, ph * 0.5),
            ];
            svg.push_str(r#"<g data-registration-marks="true">"#);
            for (rx, ry) in targets {
                svg.push_str(&format!(
                    r##"<circle cx="{rx:.2}" cy="{ry:.2}" r="1.5" fill="none" stroke="#0F172A" stroke-width="0.22"/><line x1="{:.2}" y1="{ry:.2}" x2="{:.2}" y2="{ry:.2}" stroke="#0F172A" stroke-width="0.22"/><line x1="{rx:.2}" y1="{:.2}" x2="{rx:.2}" y2="{:.2}" stroke="#0F172A" stroke-width="0.22"/>"##,
                    rx - 2.4, rx + 2.4, ry - 2.4, ry + 2.4
                ));
            }
            let swatches = ["#00AEEF", "#EC008C", "#FFF200", "#111827", "#64748B"];
            let sw_w = 5.0_f64;
            let sw_x0 = pw * 0.5 + 10.0;
            let sw_y = ph + b.max(3.0) + 1.6;
            for (si, scol) in swatches.iter().enumerate() {
                let sx = sw_x0 + (si as f64) * (sw_w + 0.6);
                svg.push_str(&format!(
                    r##"<rect x="{sx:.2}" y="{sw_y:.2}" width="{sw_w:.2}" height="3.2" fill="{scol}" stroke="#1E293B" stroke-width="0.15"/>"##
                ));
            }
            svg.push_str("</g>");
        }
        if pub_doc.slug_mm > 0.0 {
            let slug = pub_doc.slug_mm.clamp(2.0, 25.0);
            let sb = b + slug;
            let slug_y = ph + b + 4.8;
            let slug_title = if pub_doc.title.trim().is_empty() {
                "HMS-EPRINT Job"
            } else {
                pub_doc.title.trim()
            };
            let slug_label = format!(
                "{} | Page {}/{} | Trim {:.0}x{:.0}mm | Bleed {:.1}mm | Slug {:.1}mm",
                slug_title,
                page_idx + 1,
                pub_doc.pages.len().max(1),
                pw,
                ph,
                b,
                slug
            );
            svg.push_str(&format!(
                r##"<g data-slug-area="true"><rect x="{:.2}" y="{:.2}" width="{:.2}" height="{:.2}" fill="none" stroke="#0EA5E9" stroke-width="0.22" stroke-dasharray="2.0,1.2"/><text x="0" y="{slug_y:.2}" font-family="Segoe UI, Arial" font-size="2.4" fill="#0369A1">{}</text></g>"##,
                -sb,
                -sb,
                pw + sb * 2.0,
                ph + sb * 2.0,
                svg_escape(&slug_label)
            ));
        }
    }
    let page_bg = if page.bg_color.trim().is_empty() {
        "white"
    } else {
        page.bg_color.trim()
    };
    svg.push_str(&format!(
        r##"<rect x="0" y="0" width="{}" height="{}" fill="{}" stroke="#077568" stroke-width="0.3"/>"##,
        pub_doc.width_mm,
        pub_doc.height_mm,
        svg_escape(page_bg)
    ));
    if pub_doc.facing_pages {
        let inside = if pub_doc.inside_margin_mm > 0.0 {
            pub_doc.inside_margin_mm
        } else {
            pub_doc.margin_mm * 1.4
        };
        let outside = if pub_doc.outside_margin_mm > 0.0 {
            pub_doc.outside_margin_mm
        } else {
            pub_doc.margin_mm
        };
        let is_recto = page_idx.is_multiple_of(2);
        let (ml, mr, side_tag) = if is_recto {
            (inside, outside, "recto")
        } else {
            (outside, inside, "verso")
        };
        let mt = pub_doc.margin_mm.max(0.0);
        let box_w = (pub_doc.width_mm - ml - mr).max(10.0);
        let box_h = (pub_doc.height_mm - mt * 2.0).max(10.0);
        svg.push_str(&format!(
            r##"<g data-facing-page="{side_tag}"><rect x="{ml:.2}" y="{mt:.2}" width="{box_w:.2}" height="{box_h:.2}" fill="none" stroke="#9333EA" stroke-opacity="0.45" stroke-width="0.22" stroke-dasharray="1.8,1.2"/></g>"##
        ));
    }
    if pub_doc.show_baseline_grid && pub_doc.baseline_grid_pt >= 4.0 {
        let step_mm = pub_doc.baseline_grid_pt * 0.352778;
        let m = pub_doc.margin_mm.max(0.0);
        let x1 = m;
        let x2 = (pub_doc.width_mm - m).max(x1 + 5.0);
        let mut y = m + step_mm;
        svg.push_str(r#"<g data-baseline-grid="true">"#);
        while y < pub_doc.height_mm - m {
            svg.push_str(&format!(
                r##"<line x1="{x1:.2}" y1="{y:.2}" x2="{x2:.2}" y2="{y:.2}" stroke="#38BDF8" stroke-opacity="0.35" stroke-width="0.18"/>"##
            ));
            y += step_mm;
        }
        svg.push_str("</g>");
    }
    let wrap_obstacles: Vec<&PubFrame> = pub_doc
        .master_frames
        .iter()
        .chain(page.frames.iter())
        .filter(|fr| !fr.hidden && matches!(fr.text_wrap.trim(), "square" | "top_bottom"))
        .collect();
    for (fi, f) in pub_doc
        .master_frames
        .iter()
        .chain(page.frames.iter())
        .enumerate()
    {
        if f.hidden {
            continue;
        }
        let fill_owned: String = if let Some(gid) = grad_ids.get(&f.id) {
            format!("url(#{gid})")
        } else if f.fill_color.is_empty() {
            "none".to_string()
        } else {
            f.fill_color.clone()
        };
        let fill = fill_owned.as_str();
        let stroke = if f.stroke_color.is_empty() {
            "none"
        } else {
            f.stroke_color.as_str()
        };
        let sw_mm = f.stroke_width_mm.max(0.1);
        let cx = f.x_mm + f.w_mm * 0.5;
        let cy = f.y_mm + f.h_mm * 0.5;
        let rot = if f.rotation_deg.abs() > 0.01 {
            format!(r#" transform="rotate({} {cx} {cy})""#, f.rotation_deg)
        } else {
            String::new()
        };
        let geom_tf = if f.flip_h || f.flip_v {
            let sx = if f.flip_h { -1 } else { 1 };
            let sy = if f.flip_v { -1 } else { 1 };
            if f.rotation_deg.abs() > 0.01 {
                format!(
                    r#" transform="rotate({} {cx} {cy}) translate({cx} {cy}) scale({sx} {sy}) translate(-{cx} -{cy})""#,
                    f.rotation_deg
                )
            } else {
                format!(
                    r#" transform="translate({cx} {cy}) scale({sx} {sy}) translate(-{cx} -{cy})""#
                )
            }
        } else {
            rot.clone()
        };
        let op = f.opacity.clamp(0.05, 1.0);
        let need_group = (op - 1.0).abs() > 0.01 || f.shadow;
        if need_group {
            let op_attr = if (op - 1.0).abs() > 0.01 {
                format!(r#" opacity="{op:.2}""#)
            } else {
                String::new()
            };
            let sh_attr = if f.shadow {
                r#" filter="url(#hmsDropShadow)""#
            } else {
                ""
            };
            svg.push_str(&format!("<g{op_attr}{sh_attr}>"));
        }
        let dash_attr = match f.stroke_dash.trim() {
            "dash" => r#" stroke-dasharray="3.2,1.8""#,
            "dot" => r#" stroke-dasharray="0.9,1.2""#,
            _ => "",
        };
        if f.kind == "image" && !f.image_name.is_empty() {
            if let Some(b64) = pub_doc.media.get(&f.image_name) {
                let mime = if f.image_name.to_lowercase().ends_with(".jpg")
                    || f.image_name.to_lowercase().ends_with(".jpeg")
                {
                    "image/jpeg"
                } else {
                    "image/png"
                };
                svg.push_str(&format!(
                    r#"<image x="{}" y="{}" width="{}" height="{}" href="data:{mime};base64,{}" preserveAspectRatio="none"{geom_tf}/>"#,
                    f.x_mm, f.y_mm, f.w_mm, f.h_mm, b64
                ));
            }
        } else if f.kind == "qrcode" {
            let payload = if !f.qr_data.trim().is_empty() {
                f.qr_data.trim()
            } else {
                f.text.trim()
            };
            let matrix = build_qr_matrix_21(payload);
            let side = f.w_mm.min(f.h_mm).max(8.0);
            let ox = f.x_mm + (f.w_mm - side) * 0.5;
            let oy = f.y_mm + (f.h_mm - side) * 0.5;
            let quiet = 1.0_f64;
            let cell = (side - quiet * 2.0).max(4.0) / 21.0;
            let fg = if f.text_color.is_empty() {
                "#111827"
            } else {
                f.text_color.as_str()
            };
            let bg = if fill == "none" { "#FFFFFF" } else { fill };
            svg.push_str(&format!(
                r#"<g data-qr-frame="true"{geom_tf}><rect x="{ox:.2}" y="{oy:.2}" width="{side:.2}" height="{side:.2}" fill="{bg}" stroke="{stroke}" stroke-width="{sw_mm:.2}"/>"#
            ));
            for (r, row) in matrix.iter().enumerate() {
                for (c, &dark) in row.iter().enumerate() {
                    if dark {
                        let mx = ox + quiet + (c as f64) * cell;
                        let my = oy + quiet + (r as f64) * cell;
                        svg.push_str(&format!(
                            r#"<rect x="{mx:.2}" y="{my:.2}" width="{:.2}" height="{:.2}" fill="{}"/>"#,
                            cell + 0.03,
                            cell + 0.03,
                            svg_escape(fg)
                        ));
                    }
                }
            }
            svg.push_str("</g>");
        } else if f.kind == "barcode" {
            let payload = if !f.barcode_data.trim().is_empty() {
                f.barcode_data.trim()
            } else {
                f.text.trim()
            };
            let bars = build_code39_bars(payload);
            let fg = if f.text_color.is_empty() {
                "#111827"
            } else {
                f.text_color.as_str()
            };
            let bg = if fill == "none" { "#FFFFFF" } else { fill };
            let quiet_x = 2.0_f64;
            let bar_area_w = (f.w_mm - quiet_x * 2.0).max(6.0);
            let label_h = (f.h_mm * 0.22).clamp(3.0, 6.0);
            let bar_h = (f.h_mm - label_h - 2.0).max(4.0);
            let mod_w = bar_area_w / (bars.len().max(1) as f64);
            svg.push_str(&format!(
                r#"<g data-barcode-frame="true"{geom_tf}><rect x="{:.2}" y="{:.2}" width="{:.2}" height="{:.2}" fill="{bg}" stroke="{stroke}" stroke-width="{sw_mm:.2}"/>"#,
                f.x_mm, f.y_mm, f.w_mm, f.h_mm
            ));
            let mut i = 0usize;
            while i < bars.len() {
                if bars[i] {
                    let start = i;
                    while i < bars.len() && bars[i] {
                        i += 1;
                    }
                    let bx = f.x_mm + quiet_x + (start as f64) * mod_w;
                    let bw = ((i - start) as f64) * mod_w;
                    svg.push_str(&format!(
                        r#"<rect x="{bx:.2}" y="{:.2}" width="{bw:.2}" height="{bar_h:.2}" fill="{}"/>"#,
                        f.y_mm + 1.2,
                        svg_escape(fg)
                    ));
                } else {
                    i += 1;
                }
            }
            svg.push_str(&format!(
                r#"<text x="{:.2}" y="{:.2}" text-anchor="middle" font-family="Consolas, monospace" font-size="{:.2}" fill="{}">{}</text></g>"#,
                f.x_mm + f.w_mm * 0.5,
                f.y_mm + f.h_mm - 1.2,
                (label_h * 0.72).clamp(2.2, 4.5),
                svg_escape(fg),
                svg_escape(payload)
            ));
        } else if f.kind == "callout" {
            let body_h = (f.h_mm * 0.78).max(4.0);
            let r = f
                .corner_radius_mm
                .max(2.5)
                .min(f.w_mm * 0.25)
                .min(body_h * 0.4);
            let x0 = f.x_mm;
            let y0 = f.y_mm;
            let x1 = f.x_mm + f.w_mm;
            let y1 = f.y_mm + body_h;
            let tail_l = x0 + (f.w_mm * 0.16).max(r + 1.0);
            let tail_r = x0 + (f.w_mm * 0.34).min(f.w_mm - r - 1.0).max(tail_l + 3.0);
            let tail_tip_x = x0 + f.w_mm * 0.14;
            let tail_tip_y = f.y_mm + f.h_mm;
            let d = format!(
                "M {:.2},{:.2} L {:.2},{:.2} Q {:.2},{:.2} {:.2},{:.2} L {:.2},{:.2} Q {:.2},{:.2} {:.2},{:.2} L {:.2},{:.2} L {:.2},{:.2} L {:.2},{:.2} L {:.2},{:.2} Q {:.2},{:.2} {:.2},{:.2} L {:.2},{:.2} Q {:.2},{:.2} {:.2},{:.2} Z",
                x0 + r, y0,
                x1 - r, y0,
                x1, y0, x1, y0 + r,
                x1, y1 - r,
                x1, y1, x1 - r, y1,
                tail_r, y1,
                tail_tip_x, tail_tip_y,
                tail_l, y1,
                x0 + r, y1,
                x0, y1, x0, y1 - r,
                x0, y0 + r,
                x0, y0, x0 + r, y0
            );
            svg.push_str(&format!(
                r#"<path data-callout-frame="true" d="{d}" fill="{fill}" stroke="{stroke}" stroke-width="{sw_mm:.2}"{dash_attr}{geom_tf}/>"#
            ));
        } else if f.kind == "arch_banner" {
            let x0 = f.x_mm;
            let y0 = f.y_mm;
            let x1 = f.x_mm + f.w_mm;
            let y1 = f.y_mm + f.h_mm;
            let xm = (x0 + x1) * 0.5;
            let top_y = y0 + f.h_mm * 0.36;
            let bot_y = y1;
            let arch_d = format!(
                "M {x0:.2},{top_y:.2} Q {xm:.2},{y0:.2} {x1:.2},{top_y:.2} L {x1:.2},{bot_y:.2} Q {xm:.2},{:.2} {x0:.2},{bot_y:.2} Z",
                y1 - f.h_mm * 0.32
            );
            svg.push_str(&format!(
                r#"<path data-arch-banner="true" d="{arch_d}" fill="{fill}" stroke="{stroke}" stroke-width="{sw_mm:.2}"{dash_attr}{geom_tf}/>"#
            ));
        } else if f.kind == "ribbon_banner" {
            let notch = (f.w_mm * 0.08).clamp(3.0, 12.0);
            let x0 = f.x_mm;
            let y0 = f.y_mm;
            let x1 = f.x_mm + f.w_mm;
            let y1 = f.y_mm + f.h_mm;
            let ym = y0 + f.h_mm * 0.5;
            let pts = format!(
                "{x0:.2},{y0:.2} {x1:.2},{y0:.2} {:.2},{ym:.2} {x1:.2},{y1:.2} {x0:.2},{y1:.2} {:.2},{ym:.2}",
                x1 - notch,
                x0 + notch
            );
            svg.push_str(&format!(
                r#"<polygon data-ribbon-banner="true" points="{pts}" fill="{fill}" stroke="{stroke}" stroke-width="{sw_mm:.2}"{dash_attr}{geom_tf}/>"#
            ));
        } else if f.kind == "polygon" {
            let n = (f.sides as usize).clamp(3, 12);
            let rx = (f.w_mm * 0.5).max(1.0);
            let ry = (f.h_mm * 0.5).max(1.0);
            let is_star = f.star_inner_ratio >= 0.15 && f.star_inner_ratio <= 0.85;
            let total_v = if is_star { n * 2 } else { n };
            let mut pts = Vec::with_capacity(total_v);
            for k in 0..total_v {
                let ang = -std::f64::consts::FRAC_PI_2
                    + (k as f64) * std::f64::consts::TAU / (total_v as f64);
                let scale = if is_star && k % 2 == 1 {
                    f.star_inner_ratio
                } else {
                    1.0
                };
                let px = cx + rx * scale * ang.cos();
                let py = cy + ry * scale * ang.sin();
                pts.push(format!("{px:.2},{py:.2}"));
            }
            svg.push_str(&format!(
                r#"<polygon data-polygon-frame="true" points="{}" fill="{fill}" stroke="{stroke}" stroke-width="{sw_mm:.2}"{dash_attr}{geom_tf}/>"#,
                pts.join(" ")
            ));
        } else if f.kind == "ellipse" {
            svg.push_str(&format!(
                r#"<ellipse cx="{cx}" cy="{cy}" rx="{}" ry="{}" fill="{fill}" stroke="{stroke}" stroke-width="{sw_mm:.2}"{dash_attr}{geom_tf}/>"#,
                f.w_mm * 0.5,
                f.h_mm * 0.5
            ));
        } else if f.kind == "line" {
            let line_stroke = if stroke == "none" { "#077568" } else { stroke };
            let line_w = sw_mm.max(0.4);
            svg.push_str(&format!(
                r#"<line x1="{}" y1="{cy}" x2="{}" y2="{cy}" stroke="{line_stroke}" stroke-width="{line_w:.2}"{dash_attr}{geom_tf}/>"#,
                f.x_mm,
                f.x_mm + f.w_mm
            ));
        } else if f.kind == "table" && !f.table_rows.is_empty() {
            let nrows = f.table_rows.len().max(1);
            let ncols = f
                .table_rows
                .iter()
                .map(|r| r.len())
                .max()
                .unwrap_or(1)
                .max(1);
            let cw = f.w_mm / (ncols as f64);
            let rh = f.h_mm / (nrows as f64);
            let tstroke = if stroke == "none" { "#94A3B8" } else { stroke };
            let tcol = if f.text_color.is_empty() {
                "#1F1F1F"
            } else {
                f.text_color.as_str()
            };
            let fs_mm = (f.font_size_pt.max(6.0)) * 0.352778;
            svg.push_str(&format!("<g{geom_tf}>"));
            for (ri, row) in f.table_rows.iter().enumerate() {
                let ry = f.y_mm + (ri as f64) * rh;
                for ci in 0..ncols {
                    let rx = f.x_mm + (ci as f64) * cw;
                    let cfill = if ri == 0 {
                        if fill == "none" {
                            "#E4F4F2"
                        } else {
                            fill
                        }
                    } else if ri % 2 == 1 {
                        "#FFFFFF"
                    } else {
                        "#F8FAFC"
                    };
                    svg.push_str(&format!(
                        r#"<rect x="{rx:.2}" y="{ry:.2}" width="{cw:.2}" height="{rh:.2}" fill="{cfill}" stroke="{tstroke}" stroke-width="{sw_mm:.2}"/>"#
                    ));
                    let cell_txt = row.get(ci).map(String::as_str).unwrap_or("");
                    if !cell_txt.is_empty() {
                        let fw = if ri == 0 || f.bold { "700" } else { "400" };
                        let tx = rx + 1.4;
                        let ty = ry + (rh + fs_mm) * 0.5 - 0.5;
                        svg.push_str(&format!(
                            r#"<text x="{tx:.2}" y="{ty:.2}" font-family="{}" font-size="{fs_mm:.2}" font-weight="{fw}" fill="{}">{}</text>"#,
                            svg_escape(&f.font_family),
                            svg_escape(tcol),
                            svg_escape(cell_txt)
                        ));
                    }
                }
            }
            svg.push_str("</g>");
        } else {
            let cr = f
                .corner_radius_mm
                .max(0.0)
                .min(f.w_mm * 0.5)
                .min(f.h_mm * 0.5);
            let rx_attr = if cr > 0.01 {
                format!(r#" rx="{cr:.2}" ry="{cr:.2}""#)
            } else {
                String::new()
            };
            svg.push_str(&format!(
                r#"<rect x="{}" y="{}" width="{}" height="{}"{rx_attr} fill="{fill}" stroke="{stroke}" stroke-width="{sw_mm:.2}"{dash_attr}{geom_tf}/>"#,
                f.x_mm, f.y_mm, f.w_mm, f.h_mm
            ));
        }
        let raw_render_text = flow_texts
            .get(&f.id)
            .map(String::as_str)
            .unwrap_or(f.text.as_str());
        let page_num_str = (page_idx + 1).to_string();
        let total_pages_str = pub_doc.pages.len().max(1).to_string();
        let resolved_tokens = raw_render_text
            .replace("{{PAGE}}", &page_num_str)
            .replace("{{TOTAL_PAGES}}", &total_pages_str);
        let render_text = resolved_tokens.as_str();
        let text_stroke_attr =
            if !f.text_stroke_color.trim().is_empty() && f.text_stroke_width_mm > 0.01 {
                format!(
                    r#" stroke="{}" stroke-width="{:.2}" paint-order="stroke fill""#,
                    svg_escape(f.text_stroke_color.trim()),
                    f.text_stroke_width_mm.clamp(0.05, 5.0)
                )
            } else {
                String::new()
            };
        if f.kind == "arch_banner" && !render_text.trim().is_empty() {
            let fs_mm = (f.font_size_pt.max(6.0)) * 0.352778;
            let fw = if f.bold { "700" } else { "600" };
            let tc = if f.text_color.is_empty() {
                "#FFFFFF"
            } else {
                f.text_color.as_str()
            };
            svg.push_str(&format!(
                r##"<text font-family="{}" font-size="{fs_mm:.2}" font-weight="{fw}" fill="{}"{text_stroke_attr}{geom_tf}><textPath href="#hmsArch{fi}" startOffset="50%" text-anchor="middle">{}</textPath></text>"##,
                svg_escape(&f.font_family),
                svg_escape(tc),
                svg_escape(render_text.trim())
            ));
        } else if !render_text.trim().is_empty() {
            let fs_mm = (f.font_size_pt.max(6.0)) * 0.352778;
            let lh_mult = if f.line_height > 0.5 {
                f.line_height.clamp(0.8, 3.0)
            } else {
                1.35
            };
            let line_h = fs_mm * lh_mult;
            let pad = f.padding_mm.clamp(0.0, 20.0);
            let (tx, anchor) = match f.align.as_str() {
                "center" => (f.x_mm + f.w_mm * 0.5, "middle"),
                "right" => (f.x_mm + f.w_mm - pad, "end"),
                _ => (f.x_mm + pad, "start"),
            };
            let n_lines = render_text.split('\n').count().max(1);
            let block_h = fs_mm + ((n_lines - 1) as f64) * line_h;
            let ty = match f.vertical_align.as_str() {
                "middle" => f.y_mm + ((f.h_mm - block_h) * 0.5).max(pad) + fs_mm,
                "bottom" => (f.y_mm + f.h_mm - pad - ((n_lines - 1) as f64) * line_h)
                    .max(f.y_mm + pad + fs_mm),
                _ => f.y_mm + pad + fs_mm,
            };
            let fw = if f.bold { "700" } else { "400" };
            let fst = if f.italic { "italic" } else { "normal" };
            let deco_attr = match (f.underline, f.strike) {
                (true, true) => r#" text-decoration="underline line-through""#,
                (true, false) => r#" text-decoration="underline""#,
                (false, true) => r#" text-decoration="line-through""#,
                (false, false) => "",
            };
            let ls_attr = if f.letter_spacing_pt.abs() > 0.05 {
                format!(r#" letter-spacing="{:.2}""#, f.letter_spacing_pt * 0.352778)
            } else {
                String::new()
            };
            let display_owned = if f.all_caps {
                render_text.to_uppercase()
            } else {
                render_text.to_string()
            };
            let tcol = if f.text_color.is_empty() {
                "#1F1F1F"
            } else {
                f.text_color.as_str()
            };
            if f.drop_cap_lines >= 2 && f.align == "left" {
                let mut chs = display_owned.chars();
                if let Some(first_ch) = chs.next() {
                    let rest: String = chs.collect();
                    let dc_lines = f.drop_cap_lines.clamp(2, 4) as f64;
                    let dc_fs = fs_mm * dc_lines * 0.92;
                    let dc_x = f.x_mm + pad;
                    let dc_y = f.y_mm + pad + dc_fs * 0.88;
                    let dc_w = dc_fs * 0.72 + 1.2;
                    svg.push_str(&format!(
                        r#"<text x="{dc_x:.2}" y="{dc_y:.2}" font-family="{}" font-size="{dc_fs:.2}" font-weight="700" fill="{}"{rot}>{}</text>"#,
                        svg_escape(&f.font_family),
                        svg_escape(tcol),
                        svg_escape(&first_ch.to_string())
                    ));
                    let body_x = dc_x + dc_w;
                    svg.push_str(&format!(
                        r#"<text x="{body_x:.2}" y="{ty:.2}" font-family="{}" font-size="{fs_mm:.2}" font-weight="{fw}" font-style="{fst}"{deco_attr}{ls_attr} fill="{}" text-anchor="start"{rot}>"#,
                        svg_escape(&f.font_family),
                        svg_escape(tcol)
                    ));
                    for (li, line) in rest.split('\n').enumerate() {
                        let lx = if (li as f64) < dc_lines { body_x } else { dc_x };
                        let dy = if li == 0 { 0.0 } else { line_h };
                        svg.push_str(&format!(
                            r#"<tspan x="{lx:.2}" dy="{dy:.2}">{}</tspan>"#,
                            svg_escape(line)
                        ));
                    }
                    svg.push_str("</text>");
                }
            } else if f.text_columns > 1 {
                let cols = f.text_columns.clamp(1, 3) as usize;
                let gut = f.text_gutter_mm.clamp(1.0, 20.0);
                let inner_w = (f.w_mm - pad * 2.0).max(8.0);
                let col_w = ((inner_w - gut * ((cols - 1) as f64)) / (cols as f64)).max(4.0);
                let all_lines: Vec<&str> = display_owned.split('\n').collect();
                let per_col = all_lines.len().div_ceil(cols).max(1);
                for ci in 0..cols {
                    let start = ci * per_col;
                    if start >= all_lines.len() {
                        break;
                    }
                    let end = ((ci + 1) * per_col).min(all_lines.len());
                    let cx_left = f.x_mm + pad + (ci as f64) * (col_w + gut);
                    let col_tx = match f.align.as_str() {
                        "center" => cx_left + col_w * 0.5,
                        "right" => cx_left + col_w,
                        _ => cx_left,
                    };
                    svg.push_str(&format!(
                        r#"<text x="{col_tx:.2}" y="{ty:.2}" font-family="{}" font-size="{fs_mm:.2}" font-weight="{fw}" font-style="{fst}"{deco_attr}{ls_attr} fill="{}" text-anchor="{anchor}"{rot}>"#,
                        svg_escape(&f.font_family),
                        svg_escape(tcol)
                    ));
                    for (li, line) in all_lines[start..end].iter().enumerate() {
                        let dy = if li == 0 { 0.0 } else { line_h };
                        svg.push_str(&format!(
                            r#"<tspan x="{col_tx:.2}" dy="{dy:.2}">{}</tspan>"#,
                            svg_escape(line)
                        ));
                    }
                    svg.push_str("</text>");
                }
            } else {
                let mut cur_y = ty;
                let mut used_wrap = false;
                let mut tspans = String::new();
                for line in display_owned.split('\n') {
                    let mut lx = tx;
                    let mut ly = cur_y;
                    if f.kind == "text" && f.align == "left" {
                        for obs in &wrap_obstacles {
                            if obs.id == f.id {
                                continue;
                            }
                            let h_overlap =
                                obs.x_mm < (f.x_mm + f.w_mm) && (obs.x_mm + obs.w_mm) > f.x_mm;
                            let v_overlap = ly >= (obs.y_mm - 0.5)
                                && (ly - fs_mm) <= (obs.y_mm + obs.h_mm + 1.0);
                            if h_overlap && v_overlap {
                                used_wrap = true;
                                if obs.text_wrap.trim() == "top_bottom" {
                                    ly = (obs.y_mm + obs.h_mm + fs_mm + 1.5).max(ly);
                                } else if (obs.x_mm + obs.w_mm * 0.5) <= (f.x_mm + f.w_mm * 0.5) {
                                    lx = (obs.x_mm + obs.w_mm + 2.0).max(lx);
                                }
                            }
                        }
                    }
                    tspans.push_str(&format!(
                        r#"<tspan x="{lx:.2}" y="{ly:.2}">{}</tspan>"#,
                        svg_escape(line)
                    ));
                    cur_y = ly + line_h;
                }
                let wrap_attr = if used_wrap {
                    r#" data-text-wrap="true""#
                } else {
                    ""
                };
                svg.push_str(&format!(
                    r#"<text x="{tx:.2}" y="{ty:.2}" font-family="{}" font-size="{fs_mm:.2}" font-weight="{fw}" font-style="{fst}"{deco_attr}{ls_attr} fill="{}"{text_stroke_attr} text-anchor="{anchor}"{wrap_attr}{rot}>{tspans}</text>"#,
                    svg_escape(&f.font_family),
                    svg_escape(tcol)
                ));
            }
        }
        if need_group {
            svg.push_str("</g>");
        }
    }
    if draw_marks {
        svg.push_str("</g>");
    }
    svg.push_str("</svg>");
    svg
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct PubInkCoverage {
    pub page_index: usize,
    pub cyan_pct: f64,
    pub magenta_pct: f64,
    pub yellow_pct: f64,
    pub black_pct: f64,
    pub total_area_coverage_pct: f64,
    pub exceeds_tac_limit: bool,
}

fn hex_to_cmyk(hex: &str) -> Option<(f64, f64, f64, f64)> {
    let clean = hex.trim().trim_start_matches('#');
    if clean.len() != 6 {
        return None;
    }
    let r = u8::from_str_radix(&clean[0..2], 16).ok()? as f64 / 255.0;
    let g = u8::from_str_radix(&clean[2..4], 16).ok()? as f64 / 255.0;
    let b = u8::from_str_radix(&clean[4..6], 16).ok()? as f64 / 255.0;
    let k = 1.0 - r.max(g).max(b);
    if k >= 0.999 {
        return Some((0.0, 0.0, 0.0, 1.0));
    }
    let c = (1.0 - r - k) / (1.0 - k);
    let m = (1.0 - g - k) / (1.0 - k);
    let y = (1.0 - b - k) / (1.0 - k);
    Some((c, m, y, k))
}

/// Estimate per-page CMYK ink coverage and Total Area Coverage (TAC) for prepress checks (300% limit).
pub fn estimate_ink_coverage(doc: &PubDocModel) -> Vec<PubInkCoverage> {
    let page_area = (doc.width_mm.max(1.0) * doc.height_mm.max(1.0)).max(1.0);
    let mut out = Vec::new();
    for (pi, page) in doc.pages.iter().enumerate() {
        let mut c_sum = 0.0;
        let mut m_sum = 0.0;
        let mut y_sum = 0.0;
        let mut k_sum = 0.0;
        if let Some((c, m, y, k)) = hex_to_cmyk(&page.bg_color) {
            c_sum += c * page_area;
            m_sum += m * page_area;
            y_sum += y * page_area;
            k_sum += k * page_area;
        }
        let mut max_tac_local = 0.0_f64;
        for f in doc.master_frames.iter().chain(page.frames.iter()) {
            if f.hidden {
                continue;
            }
            let f_area = (f.w_mm.max(0.0) * f.h_mm.max(0.0)).min(page_area);
            let op = f.opacity.clamp(0.05, 1.0);
            if let Some((c, m, y, k)) = hex_to_cmyk(&f.fill_color) {
                c_sum += c * f_area * op;
                m_sum += m * f_area * op;
                y_sum += y * f_area * op;
                k_sum += k * f_area * op;
                max_tac_local = max_tac_local.max((c + m + y + k) * 100.0 * op);
            }
            if !f.text.trim().is_empty() {
                if let Some((c, m, y, k)) = hex_to_cmyk(&f.text_color) {
                    let t_area = f_area * 0.18 * op;
                    c_sum += c * t_area;
                    m_sum += m * t_area;
                    y_sum += y * t_area;
                    k_sum += k * t_area;
                }
            }
        }
        let cp = ((c_sum / page_area) * 100.0).clamp(0.0, 100.0);
        let mp = ((m_sum / page_area) * 100.0).clamp(0.0, 100.0);
        let yp = ((y_sum / page_area) * 100.0).clamp(0.0, 100.0);
        let kp = ((k_sum / page_area) * 100.0).clamp(0.0, 100.0);
        let tac = (cp + mp + yp + kp).max(max_tac_local);
        out.push(PubInkCoverage {
            page_index: pi,
            cyan_pct: (cp * 10.0).round() / 10.0,
            magenta_pct: (mp * 10.0).round() / 10.0,
            yellow_pct: (yp * 10.0).round() / 10.0,
            black_pct: (kp * 10.0).round() / 10.0,
            total_area_coverage_pct: (tac * 10.0).round() / 10.0,
            exceeds_tac_limit: tac > 300.0,
        });
    }
    out
}

/// Deterministic 21x21 QR-like vector matrix with 3 standard 7x7 finder patterns + timing lines + data payload bits.
pub fn build_qr_matrix_21(payload: &str) -> [[bool; 21]; 21] {
    let mut m = [[false; 21]; 21];
    let mut reserved = [[false; 21]; 21];
    let draw_finder =
        |m: &mut [[bool; 21]; 21], res: &mut [[bool; 21]; 21], r0: usize, c0: usize| {
            for dr in 0..7 {
                for dc in 0..7 {
                    let border = dr == 0 || dr == 6 || dc == 0 || dc == 6;
                    let core = (2..=4).contains(&dr) && (2..=4).contains(&dc);
                    m[r0 + dr][c0 + dc] = border || core;
                    res[r0 + dr][c0 + dc] = true;
                }
            }
            // Quiet separator around finder
            let r_start = r0.saturating_sub(1);
            let r_end = (r0 + 8).min(21);
            let c_start = c0.saturating_sub(1);
            let c_end = (c0 + 8).min(21);
            for row in &mut res[r_start..r_end] {
                for cell in &mut row[c_start..c_end] {
                    *cell = true;
                }
            }
        };
    draw_finder(&mut m, &mut reserved, 0, 0);
    draw_finder(&mut m, &mut reserved, 0, 14);
    draw_finder(&mut m, &mut reserved, 14, 0);
    // Timing patterns
    for i in 8..13 {
        m[6][i] = i % 2 == 0;
        m[i][6] = i % 2 == 0;
        reserved[6][i] = true;
        reserved[i][6] = true;
    }
    // Hash payload via SHA-256 + raw bytes for deterministic module distribution
    use sha2::{Digest, Sha256};
    let mut hasher = Sha256::new();
    hasher.update(payload.as_bytes());
    let digest = hasher.finalize();
    let mut bits: Vec<bool> = Vec::with_capacity(512);
    for &b in payload.as_bytes().iter().chain(digest.iter()) {
        for sh in (0..8).rev() {
            bits.push(((b >> sh) & 1) == 1);
        }
    }
    if bits.is_empty() {
        bits.push(true);
    }
    let mut bi = 0usize;
    for r in 0..21 {
        for c in 0..21 {
            if !reserved[r][c] {
                let bit = bits[bi % bits.len()];
                // Apply checkerboard mask (r + c) % 2 == 0 for even visual density
                m[r][c] = bit ^ ((r + c) % 2 == 0);
                bi += 1;
            }
        }
    }
    m
}

/// Encode payload into a standards-compliant Code-39 monochrome module strip (narrow=1, wide=2).
pub fn build_code39_bars(payload: &str) -> Vec<bool> {
    fn pattern(ch: char) -> &'static str {
        match ch {
            '0' => "nnnwwnwnn",
            '1' => "wnnwnnnnw",
            '2' => "nnwwnnnnw",
            '3' => "wnwwnnnnn",
            '4' => "nnnwwnnnw",
            '5' => "wnnwwnnnn",
            '6' => "nnwwwnnnn",
            '7' => "nnnwnnwnw",
            '8' => "wnnwnnwnn",
            '9' => "nnwwnnwnn",
            'A' => "wnnnnwnnw",
            'B' => "nnwnnwnnw",
            'C' => "wnwnnwnnn",
            'D' => "nnnnwwnnw",
            'E' => "wnnnwwnnn",
            'F' => "nnwnwwnnn",
            'G' => "nnnnnwwnw",
            'H' => "wnnnnwwnn",
            'I' => "nnwnnwwnn",
            'J' => "nnnnwwwnn",
            'K' => "wnnnnnnww",
            'L' => "nnwnnnnww",
            'M' => "wnwnnnnwn",
            'N' => "nnnnwnnww",
            'O' => "wnnnwnnwn",
            'P' => "nnwnwnnwn",
            'Q' => "nnnnnnwww",
            'R' => "wnnnnnwwn",
            'S' => "nnwnnnwwn",
            'T' => "nnnnwnwwn",
            'U' => "wwnnnnnnw",
            'V' => "nwwnnnnnw",
            'W' => "wwwnnnnnn",
            'X' => "nwnnwnnnw",
            'Y' => "wwnnwnnnn",
            'Z' => "nwwnwnnnn",
            '-' => "nwnnnnwnw",
            '.' => "wwnnnnwnn",
            ' ' => "nwwnnnwnn",
            '$' => "nwnwnwnnn",
            '/' => "nwnwnnnwn",
            '+' => "nwnnnwnwn",
            '%' => "nnnwnwnwn",
            _ => "nwnnwnwnn", // '*' start/stop & fallback
        }
    }
    let clean: String = payload
        .trim()
        .to_ascii_uppercase()
        .chars()
        .filter(|c| c.is_ascii_alphanumeric() || "-. $/+%".contains(*c))
        .collect();
    let seq = if clean.is_empty() {
        "*HMS*".to_string()
    } else {
        format!("*{clean}*")
    };
    let mut modules = Vec::with_capacity(seq.len() * 14);
    for (ci, ch) in seq.chars().enumerate() {
        if ci > 0 {
            modules.push(false); // inter-character narrow gap
        }
        let pat = pattern(ch);
        for (ei, m) in pat.chars().enumerate() {
            let is_bar = ei % 2 == 0;
            let count = if m == 'w' { 2 } else { 1 };
            for _ in 0..count {
                modules.push(is_bar);
            }
        }
    }
    modules
}

/// Microsoft Publisher 16 Saddle-Stitch Booklet Imposition page-pair order.
/// Returns 1-based `(left_page, right_page)` pairs per sheet side (0 denotes blank padding page).
pub fn build_booklet_imposition_order(page_count: usize) -> Vec<(usize, usize)> {
    if page_count == 0 {
        return Vec::new();
    }
    let total = page_count.div_ceil(4) * 4;
    let map_pg = |p: usize| if p <= page_count { p } else { 0 };
    let mut pairs = Vec::with_capacity(total / 2);
    for side in 0..(total / 2) {
        let low = side + 1;
        let high = total - side;
        if side % 2 == 0 {
            pairs.push((map_pg(high), map_pg(low)));
        } else {
            pairs.push((map_pg(low), map_pg(high)));
        }
    }
    pairs
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct PubPreflightIssue {
    pub severity: String, // "error" | "warning"
    pub page_index: usize,
    pub frame_id: String,
    pub code: String,
    pub message: String,
}

/// Publisher 16 Design Checker / Preflight audit across all pages and frames.
pub fn preflight_check(doc: &PubDocModel) -> Vec<PubPreflightIssue> {
    let mut issues = Vec::new();
    let bleed = doc.bleed_mm.max(0.0);
    let min_x = -bleed - 0.1;
    let min_y = -bleed - 0.1;
    let max_x = doc.width_mm + bleed + 0.1;
    let max_y = doc.height_mm + bleed + 0.1;
    for (pidx, page) in doc.pages.iter().enumerate() {
        for f in &page.frames {
            if f.hidden {
                continue;
            }
            if f.kind == "image" {
                let key = f.image_name.trim();
                if key.is_empty() || !doc.media.contains_key(key) {
                    issues.push(PubPreflightIssue {
                        severity: "error".into(),
                        page_index: pidx,
                        frame_id: f.id.clone(),
                        code: "MISSING_MEDIA".into(),
                        message: format!("Khung ảnh '{}' thiếu dữ liệu ảnh '{}'", f.id, key),
                    });
                }
            }
            if f.kind == "qrcode" && f.qr_data.trim().is_empty() && f.text.trim().is_empty() {
                issues.push(PubPreflightIssue {
                    severity: "warning".into(),
                    page_index: pidx,
                    frame_id: f.id.clone(),
                    code: "EMPTY_QR".into(),
                    message: format!("Khung mã QR '{}' chưa có dữ liệu nội dung", f.id),
                });
            }
            if f.kind == "barcode" && f.barcode_data.trim().is_empty() && f.text.trim().is_empty() {
                issues.push(PubPreflightIssue {
                    severity: "warning".into(),
                    page_index: pidx,
                    frame_id: f.id.clone(),
                    code: "EMPTY_BARCODE".into(),
                    message: format!("Khung mã vạch '{}' chưa có dữ liệu nội dung", f.id),
                });
            }
            if f.x_mm < min_x
                || f.y_mm < min_y
                || (f.x_mm + f.w_mm) > max_x
                || (f.y_mm + f.h_mm) > max_y
            {
                issues.push(PubPreflightIssue {
                    severity: "warning".into(),
                    page_index: pidx,
                    frame_id: f.id.clone(),
                    code: "OUT_OF_BLEED".into(),
                    message: format!(
                        "Khung '{}' vượt ngoài vùng cắt/bleed của trang {}",
                        f.id,
                        pidx + 1
                    ),
                });
            }
            if f.kind == "text" {
                let txt = f.text.trim();
                if txt.is_empty() {
                    issues.push(PubPreflightIssue {
                        severity: "warning".into(),
                        page_index: pidx,
                        frame_id: f.id.clone(),
                        code: "EMPTY_TEXT".into(),
                        message: format!("Khung chữ '{}' đang rỗng trên trang {}", f.id, pidx + 1),
                    });
                } else if f.linked_next_id.trim().is_empty() {
                    let fs_mm = f.font_size_pt.max(6.0) * 0.352778;
                    let pad = f.padding_mm.clamp(0.0, 12.0);
                    let cols = f.text_columns.clamp(1, 3) as f64;
                    let gutter = f.text_gutter_mm.clamp(1.0, 20.0);
                    let usable_w = ((f.w_mm - pad * 2.0 - gutter * (cols - 1.0)) / cols).max(6.0);
                    let cpl = ((usable_w / (fs_mm * 0.56)).floor() as usize).max(4);
                    let mut total_lines = 0usize;
                    for raw_line in txt.split('\n') {
                        let chars = raw_line.chars().count();
                        total_lines += chars.div_ceil(cpl).max(1);
                    }
                    let line_h = fs_mm * f.line_height.clamp(0.85, 3.0);
                    let lines_per_col = total_lines.div_ceil(cols as usize);
                    let needed_h = (lines_per_col as f64) * line_h + pad * 2.0;
                    if needed_h > f.h_mm * 1.15 {
                        issues.push(PubPreflightIssue {
                            severity: "error".into(),
                            page_index: pidx,
                            frame_id: f.id.clone(),
                            code: "TEXT_OVERFLOW".into(),
                            message: format!(
                                "Khung chữ '{}' tràn nội dung ({:.1}mm > {:.1}mm)",
                                f.id, needed_h, f.h_mm
                            ),
                        });
                    }
                }
            }
        }
    }
    issues
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn hpub_roundtrip_and_svg_export() {
        let doc = PubDocModel {
            title: "Danh thiếp".into(),
            width_mm: 90.0,
            height_mm: 54.0,
            bleed_mm: 3.0,
            columns: 3,
            gutter_mm: 5.0,
            guides_x_mm: vec![30.0, 60.0],
            guides_y_mm: vec![27.0],
            pages: vec![PubPage {
                id: "p1".into(),
                name: "Mặt trước".into(),
                bg_color: "#FDF8F0".into(),
                master_page_id: String::new(),
                overridden_master_ids: Vec::new(),
                frames: vec![
                    PubFrame {
                        id: "f1".into(),
                        kind: "rect".into(),
                        x_mm: 5.0,
                        y_mm: 5.0,
                        w_mm: 80.0,
                        h_mm: 44.0,
                        fill_color: "#E4F4F2".into(),
                        fill_gradient_end: "#BAE6FD".into(),
                        fill_gradient_angle_deg: 45.0,
                        text: "HMS Studio\nDTP".into(),
                        italic: true,
                        underline: true,
                        strike: true,
                        all_caps: true,
                        letter_spacing_pt: 2.0,
                        align: "center".into(),
                        vertical_align: "middle".into(),
                        padding_mm: 4.0,
                        line_height: 1.6,
                        rotation_deg: 15.0,
                        flip_h: true,
                        flip_v: true,
                        stroke_width_mm: 1.2,
                        stroke_dash: "dash".into(),
                        corner_radius_mm: 3.5,
                        opacity: 0.75,
                        shadow: true,
                        locked: true,
                        ..Default::default()
                    },
                    PubFrame {
                        id: "hid1".into(),
                        kind: "text".into(),
                        x_mm: 5.0,
                        y_mm: 5.0,
                        w_mm: 30.0,
                        h_mm: 10.0,
                        text: "HiddenSecretFrame".into(),
                        hidden: true,
                        ..Default::default()
                    },
                    PubFrame {
                        id: "f2".into(),
                        kind: "line".into(),
                        x_mm: 10.0,
                        y_mm: 25.0,
                        w_mm: 70.0,
                        h_mm: 2.0,
                        stroke_color: "#077568".into(),
                        ..Default::default()
                    },
                    PubFrame {
                        id: "tf1".into(),
                        kind: "text".into(),
                        x_mm: 5.0,
                        y_mm: 30.0,
                        w_mm: 24.0,
                        h_mm: 10.0,
                        font_size_pt: 12.0,
                        text: "Doan van ban dai de tran sang khung thu hai OverflowTailToken"
                            .into(),
                        linked_next_id: "tf2".into(),
                        ..Default::default()
                    },
                    PubFrame {
                        id: "tf2".into(),
                        kind: "text".into(),
                        x_mm: 35.0,
                        y_mm: 30.0,
                        w_mm: 45.0,
                        h_mm: 15.0,
                        font_size_pt: 12.0,
                        ..Default::default()
                    },
                    PubFrame {
                        id: "dc1".into(),
                        kind: "text".into(),
                        x_mm: 5.0,
                        y_mm: 42.0,
                        w_mm: 40.0,
                        h_mm: 10.0,
                        text: "DropCapIntro\nLine 2".into(),
                        drop_cap_lines: 3,
                        ..Default::default()
                    },
                    PubFrame {
                        id: "tbl1".into(),
                        kind: "table".into(),
                        x_mm: 48.0,
                        y_mm: 42.0,
                        w_mm: 36.0,
                        h_mm: 10.0,
                        table_rows: vec![
                            vec!["Gói".into(), "Giá".into()],
                            vec!["Pro".into(), "99k".into()],
                        ],
                        ..Default::default()
                    },
                    PubFrame {
                        id: "mc1".into(),
                        kind: "text".into(),
                        x_mm: 5.0,
                        y_mm: 18.0,
                        w_mm: 80.0,
                        h_mm: 12.0,
                        text: "CotMot\nCotHai".into(),
                        text_columns: 2,
                        text_gutter_mm: 5.0,
                        ..Default::default()
                    },
                ],
            }],
            ..Default::default()
        };
        let bytes = write_hpub_bytes(&doc).unwrap();
        let back = read_hpub_bytes(&bytes).unwrap();
        assert_eq!(back.title, "Danh thiếp");
        assert_eq!(back.pages[0].frames[0].w_mm, 80.0);
        assert!(back.pages[0].frames[0].italic);
        assert!(back.pages[0].frames[0].underline);
        assert!(back.pages[0].frames[0].strike);
        assert!(back.pages[0].frames[0].all_caps);
        assert!((back.pages[0].frames[0].letter_spacing_pt - 2.0).abs() < 0.01);
        assert!(back.pages[0].frames[0].flip_h);
        assert!(back.pages[0].frames[0].flip_v);
        assert_eq!(
            back.pages[0].frames[0].fill_gradient_end.to_uppercase(),
            "#BAE6FD"
        );
        assert_eq!(back.pages[0].frames[0].align, "center");
        assert!((back.pages[0].frames[0].rotation_deg - 15.0).abs() < 0.01);
        assert!((back.pages[0].frames[0].stroke_width_mm - 1.2).abs() < 0.01);
        assert!((back.pages[0].frames[0].corner_radius_mm - 3.5).abs() < 0.01);
        assert!((back.pages[0].frames[0].opacity - 0.75).abs() < 0.01);
        assert!(back.pages[0].frames[0].shadow);
        assert!(back.pages[0].frames[0].locked);
        assert_eq!(back.pages[0].frames[0].stroke_dash, "dash");
        assert!((back.pages[0].frames[0].line_height - 1.6).abs() < 0.01);
        assert_eq!(back.columns, 3);
        assert!((back.gutter_mm - 5.0).abs() < 0.01);
        assert_eq!(back.pages[0].bg_color.to_uppercase(), "#FDF8F0");
        assert_eq!(back.pages[0].frames[0].vertical_align, "middle");
        assert!((back.pages[0].frames[0].padding_mm - 4.0).abs() < 0.01);
        assert!(back.pages[0].frames[1].hidden);
        let svg = page_to_svg(&back, 0);
        assert!(svg.contains(r##"fill="#FDF8F0""##));
        assert!(!svg.contains("HiddenSecretFrame"));
        assert!(svg.contains("<rect"));
        assert!(svg.contains(r#"rx="3.50""#));
        assert!(svg.contains(r#"stroke-width="1.20""#));
        assert!(svg.contains(r#"stroke-dasharray="3.2,1.8""#));
        assert!(svg.contains(r#"opacity="0.75""#));
        assert!(svg.contains("hmsDropShadow"));
        assert!(svg.contains("OverflowTailToken"));
        assert!(svg.contains("<text "));
        assert!(svg.contains(r#"text-decoration="underline line-through""#));
        assert!(svg.contains("letter-spacing="));
        assert!(svg.contains("scale(-1 -1)"));
        assert!(svg.contains("<linearGradient"));
        assert!(svg.contains("HMS STUDIO"));
        assert!(svg.contains("<tspan "));
        assert!(svg.contains("rotate(15"));
        assert!(svg.contains("<line"));
        assert_eq!(back.guides_x_mm, vec![30.0, 60.0]);
        assert_eq!(back.guides_y_mm, vec![27.0]);
        assert!((back.pages[0].frames[0].fill_gradient_angle_deg - 45.0).abs() < 0.01);
        assert_eq!(back.pages[0].frames[5].drop_cap_lines, 3);
        assert_eq!(back.pages[0].frames[6].table_rows[1][0], "Pro");
        assert!(svg.contains("ropCapIntro"));
        assert!(svg.contains("99k"));
        assert!(svg.contains(r#"data-crop-marks="true""#));
        assert!(svg.contains("CotMot"));
        assert!(svg.contains("CotHai"));
        assert_eq!(back.pages[0].frames[7].text_columns, 2);
        assert!((back.pages[0].frames[7].text_gutter_mm - 5.0).abs() < 0.01);
    }

    #[test]
    fn hpub_text_wrap_square_and_top_bottom_roundtrip_and_svg() {
        let doc = PubDocModel {
            title: "TextWrap R17".into(),
            pages: vec![PubPage {
                id: "p1".into(),
                name: "Page 1".into(),
                bg_color: "#FFFFFF".into(),
                master_page_id: String::new(),
                overridden_master_ids: Vec::new(),
                frames: vec![
                    PubFrame {
                        id: "txt1".into(),
                        kind: "text".into(),
                        x_mm: 10.0,
                        y_mm: 10.0,
                        w_mm: 120.0,
                        h_mm: 60.0,
                        text: "Line 1 wraps right\nLine 2 wraps right\nLine 3 below".into(),
                        ..Default::default()
                    },
                    PubFrame {
                        id: "obs1".into(),
                        kind: "rect".into(),
                        x_mm: 12.0,
                        y_mm: 11.0,
                        w_mm: 30.0,
                        h_mm: 14.0,
                        fill_color: "#077568".into(),
                        text_wrap: "square".into(),
                        ..Default::default()
                    },
                ],
            }],
            ..Default::default()
        };
        let bytes = write_hpub_bytes(&doc).unwrap();
        let back = read_hpub_bytes(&bytes).unwrap();
        assert_eq!(back.pages[0].frames[1].text_wrap, "square");
        let svg = page_to_svg(&back, 0);
        assert!(svg.contains(r#"data-text-wrap="true""#));
        assert!(svg.contains(r#"x="44.00""#));
    }

    #[test]
    fn hpub_qr_frame_svg_and_preflight_checker() {
        let doc = PubDocModel {
            title: "Preflight R18".into(),
            width_mm: 210.0,
            height_mm: 297.0,
            bleed_mm: 3.0,
            pages: vec![PubPage {
                id: "p1".into(),
                name: "Trang 1".into(),
                bg_color: "#FFFFFF".into(),
                master_page_id: String::new(),
                overridden_master_ids: Vec::new(),
                frames: vec![
                    PubFrame {
                        id: "qr1".into(),
                        kind: "qrcode".into(),
                        x_mm: 20.0,
                        y_mm: 20.0,
                        w_mm: 35.0,
                        h_mm: 35.0,
                        qr_data: "https://hms.pro.vn/verify".into(),
                        ..Default::default()
                    },
                    PubFrame {
                        id: "img_missing".into(),
                        kind: "image".into(),
                        x_mm: 190.0,
                        y_mm: 20.0,
                        w_mm: 40.0,
                        h_mm: 30.0,
                        image_name: "missing.png".into(),
                        ..Default::default()
                    },
                    PubFrame {
                        id: "txt_overflow".into(),
                        kind: "text".into(),
                        x_mm: 20.0,
                        y_mm: 80.0,
                        w_mm: 40.0,
                        h_mm: 10.0,
                        font_size_pt: 14.0,
                        text: "Đoạn văn bản rất dài vượt quá chiều cao cho phép của khung chữ nhỏ bé này để kiểm tra preflight".into(),
                        ..Default::default()
                    },
                ],
            }],
            ..Default::default()
        };
        let bytes = write_hpub_bytes(&doc).unwrap();
        let back = read_hpub_bytes(&bytes).unwrap();
        assert_eq!(back.pages[0].frames[0].qr_data, "https://hms.pro.vn/verify");
        let svg = page_to_svg(&back, 0);
        assert!(svg.contains(r#"data-qr-frame="true""#));
        let issues = preflight_check(&back);
        let codes: Vec<&str> = issues.iter().map(|i| i.code.as_str()).collect();
        assert!(codes.contains(&"MISSING_MEDIA"));
        assert!(codes.contains(&"OUT_OF_BLEED"));
        assert!(codes.contains(&"TEXT_OVERFLOW"));
    }

    #[test]
    fn r19_barcode_svg_and_booklet_imposition_order() {
        assert_eq!(build_booklet_imposition_order(0), vec![]);
        assert_eq!(build_booklet_imposition_order(4), vec![(4, 1), (2, 3)]);
        assert_eq!(
            build_booklet_imposition_order(6),
            vec![(0, 1), (2, 0), (6, 3), (4, 5)]
        );
        let doc = PubDocModel {
            title: "Booklet R19".into(),
            pages: vec![PubPage {
                id: "p1".into(),
                name: "Trang 1".into(),
                bg_color: "#FFFFFF".into(),
                master_page_id: String::new(),
                overridden_master_ids: Vec::new(),
                frames: vec![PubFrame {
                    id: "bc1".into(),
                    kind: "barcode".into(),
                    x_mm: 20.0,
                    y_mm: 20.0,
                    w_mm: 70.0,
                    h_mm: 22.0,
                    barcode_data: "HMS-2026-R19".into(),
                    ..Default::default()
                }],
            }],
            ..Default::default()
        };
        let bytes = write_hpub_bytes(&doc).unwrap();
        let back = read_hpub_bytes(&bytes).unwrap();
        assert_eq!(back.pages[0].frames[0].barcode_data, "HMS-2026-R19");
        let svg = page_to_svg(&back, 0);
        assert!(svg.contains(r#"data-barcode-frame="true""#));
        assert!(svg.contains("HMS-2026-R19"));
    }

    #[test]
    fn r20_polygon_and_star_frame_svg_roundtrip() {
        let doc = PubDocModel {
            title: "Polygon R20".into(),
            pages: vec![PubPage {
                id: "p1".into(),
                name: "Trang 1".into(),
                bg_color: "#FFFFFF".into(),
                master_page_id: String::new(),
                overridden_master_ids: Vec::new(),
                frames: vec![PubFrame {
                    id: "st1".into(),
                    kind: "polygon".into(),
                    x_mm: 20.0,
                    y_mm: 20.0,
                    w_mm: 40.0,
                    h_mm: 40.0,
                    sides: 5,
                    star_inner_ratio: 0.45,
                    fill_color: "#F59E0B".into(),
                    stroke_color: "#B45309".into(),
                    ..Default::default()
                }],
            }],
            ..Default::default()
        };
        let bytes = write_hpub_bytes(&doc).unwrap();
        let back = read_hpub_bytes(&bytes).unwrap();
        assert_eq!(back.pages[0].frames[0].sides, 5);
        assert!((back.pages[0].frames[0].star_inner_ratio - 0.45).abs() < 0.01);
        let svg = page_to_svg(&back, 0);
        assert!(svg.contains(r#"data-polygon-frame="true""#));
        assert!(svg.contains("<polygon "));
    }

    #[test]
    fn r21_callout_ribbon_banner_and_page_tokens_svg() {
        let doc = PubDocModel {
            title: "CalloutBanner R21".into(),
            master_frames: vec![PubFrame {
                id: "mf_pg".into(),
                kind: "text".into(),
                x_mm: 20.0,
                y_mm: 280.0,
                w_mm: 170.0,
                h_mm: 10.0,
                text: "Trang {{PAGE}} / {{TOTAL_PAGES}}".into(),
                align: "right".into(),
                on_master: true,
                ..Default::default()
            }],
            pages: vec![
                PubPage {
                    id: "p1".into(),
                    name: "Trang 1".into(),
                    bg_color: "#FFFFFF".into(),
                    master_page_id: String::new(),
                    overridden_master_ids: Vec::new(),
                    frames: vec![
                        PubFrame {
                            id: "co1".into(),
                            kind: "callout".into(),
                            x_mm: 20.0,
                            y_mm: 20.0,
                            w_mm: 80.0,
                            h_mm: 32.0,
                            text: "Ghi chú nổi bật!".into(),
                            fill_color: "#FEF3C7".into(),
                            stroke_color: "#D97706".into(),
                            ..Default::default()
                        },
                        PubFrame {
                            id: "rb1".into(),
                            kind: "ribbon_banner".into(),
                            x_mm: 20.0,
                            y_mm: 64.0,
                            w_mm: 140.0,
                            h_mm: 20.0,
                            text: "BẢN PHÁT HÀNH VÒNG 21".into(),
                            fill_color: "#077568".into(),
                            text_color: "#FFFFFF".into(),
                            align: "center".into(),
                            ..Default::default()
                        },
                    ],
                },
                PubPage {
                    id: "p2".into(),
                    name: "Trang 2".into(),
                    bg_color: "#FFFFFF".into(),
                    master_page_id: String::new(),
                    overridden_master_ids: Vec::new(),
                    frames: vec![],
                },
            ],
            ..Default::default()
        };
        let svg1 = page_to_svg(&doc, 0);
        assert!(svg1.contains(r#"data-callout-frame="true""#));
        assert!(svg1.contains(r#"data-ribbon-banner="true""#));
        assert!(svg1.contains("Trang 1 / 2"));
        let svg2 = page_to_svg(&doc, 1);
        assert!(svg2.contains("Trang 2 / 2"));
    }

    #[test]
    fn r22_baseline_grid_registration_marks_and_arch_banner_svg() {
        let doc = PubDocModel {
            title: "R22 Press".into(),
            baseline_grid_pt: 12.0,
            show_baseline_grid: true,
            registration_marks: true,
            pages: vec![PubPage {
                id: "p1".into(),
                name: "Trang 1".into(),
                bg_color: "#FFFFFF".into(),
                master_page_id: String::new(),
                overridden_master_ids: Vec::new(),
                frames: vec![PubFrame {
                    id: "ab1".into(),
                    kind: "arch_banner".into(),
                    x_mm: 20.0,
                    y_mm: 20.0,
                    w_mm: 160.0,
                    h_mm: 36.0,
                    text: "HMS WORDART ARCH".into(),
                    fill_color: "#077568".into(),
                    text_color: "#FFFFFF".into(),
                    bold: true,
                    ..Default::default()
                }],
            }],
            ..Default::default()
        };
        let bytes = write_hpub_bytes(&doc).unwrap();
        let back = read_hpub_bytes(&bytes).unwrap();
        assert!(back.show_baseline_grid);
        assert!((back.baseline_grid_pt - 12.0).abs() < 0.01);
        assert!(back.registration_marks);
        let svg = page_to_svg(&back, 0);
        assert!(svg.contains(r#"data-registration-marks="true""#));
        assert!(svg.contains(r#"data-baseline-grid="true""#));
        assert!(svg.contains(r#"data-arch-banner="true""#));
        assert!(svg.contains("<textPath href=\"#hmsArch0\""));
        assert!(svg.contains("HMS WORDART ARCH"));
    }

    #[test]
    fn r23_slug_area_text_stroke_and_cmyk_ink_coverage() {
        let doc = PubDocModel {
            title: "Catalog R23".into(),
            bleed_mm: 3.0,
            slug_mm: 8.0,
            crop_marks: true,
            pages: vec![PubPage {
                id: "p1".into(),
                name: "Cover".into(),
                bg_color: "#FFFFFF".into(),
                master_page_id: String::new(),
                overridden_master_ids: Vec::new(),
                frames: vec![PubFrame {
                    id: "t1".into(),
                    kind: "text".into(),
                    x_mm: 10.0,
                    y_mm: 10.0,
                    w_mm: 190.0,
                    h_mm: 80.0,
                    text: "HMS PREPRESS".into(),
                    fill_color: "#00AEEF".into(),
                    text_color: "#FFFFFF".into(),
                    text_stroke_color: "#0F172A".into(),
                    text_stroke_width_mm: 0.6,
                    bold: true,
                    ..Default::default()
                }],
            }],
            ..Default::default()
        };
        let bytes = write_hpub_bytes(&doc).unwrap();
        let back = read_hpub_bytes(&bytes).unwrap();
        assert!((back.slug_mm - 8.0).abs() < 0.01);
        assert_eq!(back.pages[0].frames[0].text_stroke_color, "#0F172A");
        assert!((back.pages[0].frames[0].text_stroke_width_mm - 0.6).abs() < 0.01);
        let svg = page_to_svg(&back, 0);
        assert!(svg.contains(r#"data-slug-area="true""#));
        assert!(svg.contains("Catalog R23 | Page 1/1"));
        assert!(svg.contains(r#"paint-order="stroke fill""#));
        let cov = estimate_ink_coverage(&back);
        assert_eq!(cov.len(), 1);
        assert!(cov[0].cyan_pct > 20.0);
        assert!(!cov[0].exceeds_tac_limit);
    }

    #[test]
    fn r24_facing_pages_margins_and_spot_swatches_roundtrip() {
        let doc = PubDocModel {
            title: "Book R24".into(),
            facing_pages: true,
            inside_margin_mm: 22.0,
            outside_margin_mm: 12.0,
            spot_swatches: vec![SpotSwatch {
                name: "HMS Teal".into(),
                hex: "#077568".into(),
                spot_code: "PMS 3288 C".into(),
            }],
            pages: vec![
                PubPage {
                    id: "p1".into(),
                    name: "Page 1".into(),
                    bg_color: "#FFFFFF".into(),
                    frames: vec![],
                    ..Default::default()
                },
                PubPage {
                    id: "p2".into(),
                    name: "Page 2".into(),
                    bg_color: "#FFFFFF".into(),
                    frames: vec![],
                    ..Default::default()
                },
            ],
            ..Default::default()
        };
        let bytes = write_hpub_bytes(&doc).unwrap();
        let back = read_hpub_bytes(&bytes).unwrap();
        assert!(back.facing_pages);
        assert!((back.inside_margin_mm - 22.0).abs() < 0.01);
        assert!((back.outside_margin_mm - 12.0).abs() < 0.01);
        assert_eq!(back.spot_swatches.len(), 1);
        assert_eq!(back.spot_swatches[0].spot_code, "PMS 3288 C");
        let svg1 = page_to_svg(&back, 0);
        let svg2 = page_to_svg(&back, 1);
        assert!(svg1.contains(r#"data-facing-page="recto""#) && svg1.contains(r#"x="22.00""#));
        assert!(svg2.contains(r#"data-facing-page="verso""#) && svg2.contains(r#"x="12.00""#));
    }

    #[test]
    fn r25_master_pages_text_styles_and_image_crop_roundtrip() {
        let doc = PubDocModel {
            title: "Magazine R25".into(),
            master_pages: vec![PubMasterPage {
                id: "master_a".into(),
                name: "A-Chapter Master".into(),
                frames: vec![PubFrame {
                    id: "mf_hdr".into(),
                    kind: "text".into(),
                    text: "HMS Quarterly".into(),
                    on_master: true,
                    ..Default::default()
                }],
            }],
            text_styles: vec![PubTextStyle {
                name: "Lead Heading".into(),
                font_family: "Georgia".into(),
                font_size_pt: 22.0,
                color: "#0F172A".into(),
                bold: true,
                italic: false,
                line_height: 1.2,
            }],
            pages: vec![PubPage {
                id: "p1".into(),
                name: "Page 1".into(),
                master_page_id: "master_a".into(),
                overridden_master_ids: Vec::new(),
                frames: vec![PubFrame {
                    id: "f_img".into(),
                    kind: "image".into(),
                    style_name: "Lead Heading".into(),
                    crop_left: 0.1,
                    crop_top: 0.05,
                    crop_right: 0.15,
                    crop_bottom: 0.1,
                    ..Default::default()
                }],
                ..Default::default()
            }],
            ..Default::default()
        };
        let bytes = write_hpub_bytes(&doc).unwrap();
        let back = read_hpub_bytes(&bytes).unwrap();
        assert_eq!(back.master_pages.len(), 1);
        assert_eq!(back.master_pages[0].name, "A-Chapter Master");
        assert_eq!(back.text_styles.len(), 1);
        assert_eq!(back.text_styles[0].font_family, "Georgia");
        assert_eq!(back.pages[0].master_page_id, "master_a");
        assert_eq!(back.pages[0].frames[0].style_name, "Lead Heading");
        assert!((back.pages[0].frames[0].crop_left - 0.1).abs() < 1e-6);
        assert!((back.pages[0].frames[0].crop_right - 0.15).abs() < 1e-6);
    }

    #[test]
    fn r26_building_blocks_and_catalog_merge_schema_roundtrip() {
        let mut rec1 = HashMap::new();
        rec1.insert("SKU".into(), "HMS-01".into());
        rec1.insert("PRICE".into(), "$199".into());
        let doc = PubDocModel {
            title: "Catalog R26".into(),
            building_blocks: vec![PubBuildingBlock {
                id: "bb_promo".into(),
                name: "Promo Badge".into(),
                category: "Callouts".into(),
                frames: vec![PubFrame {
                    id: "bf1".into(),
                    kind: "rect".into(),
                    text: "SALE 20%".into(),
                    fill_color: "#077568".into(),
                    ..Default::default()
                }],
            }],
            merge_schema: Some(PubMergeSchema {
                data_source_name: "products_q4".into(),
                fields: vec!["SKU".into(), "PRICE".into()],
                records: vec![rec1],
            }),
            ..Default::default()
        };
        let bytes = write_hpub_bytes(&doc).unwrap();
        let back = read_hpub_bytes(&bytes).unwrap();
        assert_eq!(back.building_blocks.len(), 1);
        assert_eq!(back.building_blocks[0].name, "Promo Badge");
        let ms = back.merge_schema.as_ref().expect("merge schema");
        assert_eq!(ms.data_source_name, "products_q4");
        assert_eq!(ms.records[0].get("SKU").map(String::as_str), Some("HMS-01"));
    }

    #[test]
    fn r27_toc_index_and_optical_margin_roundtrip() {
        let doc = PubDocModel {
            title: "Book R27".into(),
            optical_margin_alignment: true,
            toc_entries: vec![
                PubTocEntry {
                    title: "Chapter 1: Intro".into(),
                    page_number: 1,
                    level: 1,
                },
                PubTocEntry {
                    title: "1.1 Scope".into(),
                    page_number: 3,
                    level: 2,
                },
            ],
            index_entries: vec![PubIndexEntry {
                term: "Bleed".into(),
                subterm: "Prepress".into(),
                page_numbers: vec![2, 7],
            }],
            ..Default::default()
        };
        let bytes = write_hpub_bytes(&doc).unwrap();
        let back = read_hpub_bytes(&bytes).unwrap();
        assert!(back.optical_margin_alignment);
        assert_eq!(back.toc_entries.len(), 2);
        assert_eq!(back.toc_entries[1].page_number, 3);
        assert_eq!(back.index_entries.len(), 1);
        assert_eq!(back.index_entries[0].page_numbers, vec![2, 7]);
    }
}
