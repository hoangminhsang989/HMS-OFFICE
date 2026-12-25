//! Rust .hnote hierarchical notebook package + parallel rayon search for HMS-ONOTE.

use rayon::prelude::*;
use serde::{Deserialize, Serialize};
use std::collections::HashMap;
use std::fs;
use std::io::{Cursor, Read, Write};
use std::path::Path;
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipArchive, ZipWriter};

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct NoteBlock {
    pub id: String,
    pub x: f64,
    pub y: f64,
    pub w: f64,
    #[serde(default)]
    pub title: String,
    #[serde(default)]
    pub body: String,
    #[serde(default)]
    pub tag: String, // "", "todo", "todo_done", "important", "question", "star"
    #[serde(default)]
    pub image_name: String,
    /// Optional structured table rows for interactive OneNote table containers
    #[serde(default)]
    pub table_rows: Vec<Vec<String>>,
    /// Optional clickable hyperlink URL associated with the note container
    #[serde(default)]
    pub link_url: String,
    /// Optional container background hex color (e.g. "#FEF9C3")
    #[serde(default)]
    pub bg_color: String,
    /// Optional attached file key stored in NotebookModel.media (OneNote 16 File Attachment card)
    #[serde(default)]
    pub attachment_name: String,
    /// Original byte size of the attached file
    #[serde(default)]
    pub attachment_size: u64,
    /// SHA-256 prefix hash of embedded attachment bytes
    #[serde(default)]
    pub attachment_sha256: String,
    /// Byte length alias for embedded file attachment cards
    #[serde(default)]
    pub attachment_bytes: u64,
    /// Optional attached voice/audio note filename key in NotebookModel.media (OneNote 16 Record Audio card)
    #[serde(default)]
    pub audio_name: String,
    /// Duration of attached audio note in seconds
    #[serde(default)]
    pub audio_duration_sec: u32,
}

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct NotePageVersion {
    pub id: String,
    #[serde(default)]
    pub saved_at: String,
    #[serde(default)]
    pub author: String,
    #[serde(default)]
    pub title: String,
    #[serde(default)]
    pub blocks: Vec<NoteBlock>,
}

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct NoteInkStroke {
    pub color: String,
    pub width: f64,
    pub points: Vec<[f64; 2]>,
}

/// OneNote 16 Draw -> Shapes vector shape on ink overlay ("line", "rect", "ellipse", "arrow")
#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct NoteShape {
    pub kind: String,
    pub x1: f64,
    pub y1: f64,
    pub x2: f64,
    pub y2: f64,
    #[serde(default = "default_shape_color")]
    pub color: String,
    #[serde(default = "default_shape_width")]
    pub width: f64,
}

fn default_shape_color() -> String {
    "#7719AA".to_string()
}
fn default_shape_width() -> f64 {
    2.5
}

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct NoteAudioBookmark {
    pub id: String,
    pub label: String,
    #[serde(default)]
    pub timestamp_sec: f64,
    #[serde(default)]
    pub transcript: String,
    #[serde(default)]
    pub audio_path: String,
}

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct NoteLinkedSource {
    pub id: String,
    #[serde(default)]
    pub url: String,
    #[serde(default)]
    pub app_name: String,
    #[serde(default)]
    pub title: String,
    #[serde(default)]
    pub excerpt: String,
    #[serde(default)]
    pub captured_at: String,
}

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct QuickNoteItem {
    pub id: String,
    pub title: String,
    #[serde(default)]
    pub body: String,
    #[serde(default)]
    pub color: String,
    #[serde(default)]
    pub pinned: bool,
    #[serde(default)]
    pub created_at: String,
}

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct NoteMathBlock {
    pub id: String,
    pub expression: String,
    #[serde(default)]
    pub latex: String,
    #[serde(default)]
    pub evaluated_result: String,
    #[serde(default)]
    pub steps: Vec<String>,
    #[serde(default)]
    pub variables: HashMap<String, f64>,
}

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct NoteTagDef {
    pub key: String,
    pub label: String,
    #[serde(default)]
    pub icon: String,
    #[serde(default)]
    pub color: String,
    #[serde(default)]
    pub priority: u8,
}

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct NoteMeetingEntry {
    pub id: String,
    #[serde(default)]
    pub timestamp_mmss: String,
    #[serde(default)]
    pub speaker: String,
    #[serde(default)]
    pub text: String,
    #[serde(default)]
    pub owner: String,
    #[serde(default)]
    pub is_action_item: bool,
    #[serde(default)]
    pub done: bool,
}

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct NotePage {
    pub id: String,
    pub title: String,
    #[serde(default)]
    pub created_at: String,
    #[serde(default)]
    pub updated_at: String,
    /// Page author display name (OneNote 16 Find by Author / History tab)
    #[serde(default)]
    pub author: String,
    /// ISO-8601 last modified timestamp (OneNote 16 Recent Edits timeline)
    #[serde(default)]
    pub modified_at: String,
    #[serde(default)]
    pub level: u8, // 0 = page, 1 = subpage
    #[serde(default)]
    pub pinned: bool,
    /// When true, page is locked read-only to prevent accidental edits
    #[serde(default)]
    pub locked: bool,
    /// Optional page background tint hex (OneNote View -> Page Color, e.g. "#FEF9C3")
    #[serde(default)]
    pub bg_color: String,
    /// Optional OneNote Rule/Grid Lines style: "", "none", "narrow", "college", "wide", "grid_sm", "grid_lg"
    #[serde(default)]
    pub rule_lines: String,
    #[serde(default)]
    pub blocks: Vec<NoteBlock>,
    #[serde(default)]
    pub ink_strokes: Vec<NoteInkStroke>,
    /// OneNote 16 Draw -> Shapes vector primitives persisted on this page
    #[serde(default)]
    pub shapes: Vec<NoteShape>,
    /// OneNote 16 Page Versions history snapshots
    #[serde(default)]
    pub versions: Vec<NotePageVersion>,
    /// Extended JSON page version snapshots (with strokes & shapes)
    #[serde(default)]
    pub version_history: Vec<serde_json::Value>,
    /// Optional page-level labels/keywords for cross-section tagging & search
    #[serde(default)]
    pub tags_meta: Vec<String>,
    /// OneNote 16 Timestamped Audio / Voice Note Bookmarks
    #[serde(default)]
    pub audio_bookmarks: Vec<NoteAudioBookmark>,
    /// OneNote 16 Docked Linked Note Citations / Source Anchors
    #[serde(default)]
    pub linked_sources: Vec<NoteLinkedSource>,
    /// OneNote 16 Math Assistant structured equation blocks with step-by-step solutions
    #[serde(default)]
    pub math_blocks: Vec<NoteMathBlock>,
    /// Page review workflow status ("draft", "in_review", "approved") & reviewer
    #[serde(default)]
    pub review_status: String,
    #[serde(default)]
    pub reviewed_by: String,
    /// Structured timestamped meeting notes & action items (OneNote Meeting Details parity)
    #[serde(default)]
    pub meeting_notes: Vec<NoteMeetingEntry>,
    /// Structured layout kind: "", "cornell", "kanban" (Round 28)
    #[serde(default)]
    pub layout_kind: String,
}

/// Spaced-repetition study flashcard extracted from notebook pages (Round 28)
#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct NoteFlashcard {
    pub id: String,
    #[serde(default)]
    pub page_id: String,
    #[serde(default)]
    pub front: String,
    #[serde(default)]
    pub back: String,
    #[serde(default = "default_ease")]
    pub ease_factor: f64,
    #[serde(default)]
    pub interval_days: u32,
    #[serde(default)]
    pub repetitions: u32,
    #[serde(default)]
    pub next_review_date: String,
}

fn default_ease() -> f64 {
    2.5
}

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct NotePageTemplate {
    pub id: String,
    pub name: String,
    #[serde(default)]
    pub description: String,
    #[serde(default)]
    pub bg_color: String,
    #[serde(default)]
    pub rule_lines: String,
    #[serde(default)]
    pub blocks: Vec<NoteBlock>,
}

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct DeletedNotePage {
    #[serde(default)]
    pub origin_section_id: String,
    #[serde(default)]
    pub origin_section_title: String,
    #[serde(default)]
    pub deleted_at: String,
    pub page: NotePage,
}

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct NoteSection {
    pub id: String,
    pub title: String,
    #[serde(default = "default_sec_color")]
    pub color: String,
    /// Optional salted SHA-256 hash protecting section access (OneNote 16 Section Password)
    #[serde(default)]
    pub password_hash: String,
    /// AES-256-GCM encrypted section lock state & ciphertext payload (Round 23)
    #[serde(default)]
    pub locked: bool,
    #[serde(default)]
    pub lock_salt_b64: String,
    #[serde(default)]
    pub lock_nonce_b64: String,
    /// Rounds of PBKDF2 used for the key; 0 in older files, which used 120 000
    #[serde(default)]
    pub lock_iterations: u32,
    /// Pages, pictures, deleted pages and study cards of the section; `pages` alone in older files
    #[serde(default)]
    pub encrypted_pages_b64: String,
    /// Optional OneNote 16 Section Group name for hierarchical grouping
    #[serde(default)]
    pub section_group: String,
    /// Optional default Page Template ID automatically applied to new pages in this section
    #[serde(default)]
    pub default_template_id: String,
    #[serde(default)]
    pub pages: Vec<NotePage>,
}

fn default_sec_color() -> String {
    "#7719AA".to_string()
}

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct NotebookModel {
    pub title: String,
    #[serde(default)]
    pub sections: Vec<NoteSection>,
    #[serde(default)]
    pub media: HashMap<String, String>,
    /// OneNote 16 Notebook Recycle Bin (soft-deleted pages eligible for restore)
    #[serde(default)]
    pub deleted_pages: Vec<DeletedNotePage>,
    /// OneNote 16 Custom Page Templates persisted in .hnote
    #[serde(default)]
    pub templates: Vec<NotePageTemplate>,
    /// OneNote 16 Quick Notes / Sticky Scratchpad items
    #[serde(default)]
    pub quick_notes: Vec<QuickNoteItem>,
    /// OneNote 16 Custom Tag Definitions (key, label, icon, color, priority)
    #[serde(default)]
    pub custom_tags: Vec<NoteTagDef>,
    /// Spaced-repetition study flashcards persisted with notebook (Round 28)
    #[serde(default)]
    pub flashcards: Vec<NoteFlashcard>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct NoteSearchHit {
    pub section_id: String,
    pub section_title: String,
    pub page_id: String,
    pub page_title: String,
    pub snippet: String,
}

pub fn write_hnote_bytes(nb: &NotebookModel) -> Result<Vec<u8>, String> {
    let mut buf = Vec::new();
    {
        let mut zip = ZipWriter::new(Cursor::new(&mut buf));
        let opts = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
        let json_str = serde_json::to_string_pretty(nb).map_err(|e| e.to_string())?;
        zip.start_file("notebook.json", opts)
            .map_err(|e| e.to_string())?;
        zip.write_all(json_str.as_bytes())
            .map_err(|e| e.to_string())?;
        zip.finish().map_err(|e| e.to_string())?;
    }
    Ok(buf)
}

pub fn read_hnote_bytes(bytes: &[u8]) -> Result<NotebookModel, String> {
    let mut archive =
        ZipArchive::new(Cursor::new(bytes)).map_err(|e| format!("Invalid .hnote: {e}"))?;
    let mut f = archive
        .by_name("notebook.json")
        .map_err(|_| "Missing notebook.json".to_string())?;
    let mut s = String::new();
    f.read_to_string(&mut s).map_err(|e| e.to_string())?;
    serde_json::from_str(&s).map_err(|e| format!("Invalid notebook.json: {e}"))
}

pub fn read_hnote_file(path: &Path) -> Result<NotebookModel, String> {
    let bytes = fs::read(path).map_err(|e| format!("Read .hnote failed: {e}"))?;
    read_hnote_bytes(&bytes)
}

pub fn write_hnote_file(nb: &NotebookModel, path: &Path) -> Result<(), String> {
    let bytes = write_hnote_bytes(nb)?;
    if let Some(p) = path.parent() {
        fs::create_dir_all(p).map_err(|e| e.to_string())?;
    }
    crate::safe_write::write_file(path, &bytes).map_err(|e| format!("Write .hnote failed: {e}"))
}

fn fold_vietnamese_ascii(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    for ch in s.chars() {
        for lc in ch.to_lowercase() {
            let mapped = match lc {
                'á' | 'à' | 'ả' | 'ã' | 'ạ' | 'ă' | 'ắ' | 'ằ' | 'ẳ' | 'ẵ' | 'ặ' | 'â' | 'ấ'
                | 'ầ' | 'ẩ' | 'ẫ' | 'ậ' => 'a',
                'é' | 'è' | 'ẻ' | 'ẽ' | 'ẹ' | 'ê' | 'ế' | 'ề' | 'ể' | 'ễ' | 'ệ' => {
                    'e'
                }
                'í' | 'ì' | 'ỉ' | 'ĩ' | 'ị' => 'i',
                'ó' | 'ò' | 'ỏ' | 'õ' | 'ọ' | 'ô' | 'ố' | 'ồ' | 'ổ' | 'ỗ' | 'ộ' | 'ơ' | 'ớ'
                | 'ờ' | 'ở' | 'ỡ' | 'ợ' => 'o',
                'ú' | 'ù' | 'ủ' | 'ũ' | 'ụ' | 'ư' | 'ứ' | 'ừ' | 'ử' | 'ữ' | 'ự' => {
                    'u'
                }
                'ý' | 'ỳ' | 'ỷ' | 'ỹ' | 'ỵ' => 'y',
                'đ' => 'd',
                other => other,
            };
            out.push(mapped);
        }
    }
    out
}

pub fn search_notebook(nb: &NotebookModel, query: &str) -> Vec<NoteSearchHit> {
    let q = query.trim().to_lowercase();
    let q_folded = fold_vietnamese_ascii(query.trim());
    if q.is_empty() {
        return Vec::new();
    }
    let flat: Vec<(&NoteSection, &NotePage)> = nb
        .sections
        .iter()
        .flat_map(|s| s.pages.iter().map(move |p| (s, p)))
        .collect();
    flat.par_iter()
        .filter_map(|(sec, page)| {
            let mut hay = format!(
                "{} {} {}",
                page.title,
                sec.section_group,
                page.tags_meta.join(" ")
            )
            .to_lowercase();
            let mut hay_folded = fold_vietnamese_ascii(&format!(
                "{} {} {}",
                page.title,
                sec.section_group,
                page.tags_meta.join(" ")
            ));
            let mut preview = String::new();
            for blk in &page.blocks {
                let mut btxt = format!(
                    "{} {} {} {}",
                    blk.title, blk.body, blk.attachment_name, blk.audio_name
                );
                for row in &blk.table_rows {
                    for cell in row {
                        btxt.push(' ');
                        btxt.push_str(cell);
                    }
                }
                let b_low = btxt.to_lowercase();
                let b_fold = fold_vietnamese_ascii(&btxt);
                if (b_low.contains(&q) || b_fold.contains(&q_folded)) && preview.is_empty() {
                    preview = btxt.chars().take(120).collect();
                }
                hay.push(' ');
                hay.push_str(&b_low);
                hay_folded.push(' ');
                hay_folded.push_str(&b_fold);
            }
            if hay.contains(&q) || hay_folded.contains(&q_folded) {
                if preview.is_empty() {
                    preview = page.title.clone();
                }
                Some(NoteSearchHit {
                    section_id: sec.id.clone(),
                    section_title: sec.title.clone(),
                    page_id: page.id.clone(),
                    page_title: page.title.clone(),
                    snippet: preview,
                })
            } else {
                None
            }
        })
        .collect()
}

/// Find all pages in the notebook linking to `target_page_id` via `[[Page Title]]` wiki links or `hms-note://` URIs.
pub fn find_backlinks(nb: &NotebookModel, target_page_id: &str) -> Vec<NoteSearchHit> {
    let tid = target_page_id.trim();
    if tid.is_empty() {
        return Vec::new();
    }
    let mut target_title = String::new();
    for sec in &nb.sections {
        for pg in &sec.pages {
            if pg.id == tid {
                target_title = pg.title.trim().to_lowercase();
                break;
            }
        }
    }
    let wiki_token = if target_title.is_empty() {
        String::new()
    } else {
        format!("[[{target_title}]]")
    };
    let uri_suffix = format!("/{tid}");
    let mut hits = Vec::new();
    for sec in &nb.sections {
        for pg in &sec.pages {
            if pg.id == tid {
                continue;
            }
            let mut matched_snippet = String::new();
            for blk in &pg.blocks {
                let combined_low = format!("{} {}", blk.title, blk.body).to_lowercase();
                let uri_match = blk.link_url.trim().starts_with("hms-note://")
                    && blk.link_url.trim().ends_with(&uri_suffix);
                let wiki_match = !wiki_token.is_empty() && combined_low.contains(&wiki_token);
                if uri_match || wiki_match {
                    matched_snippet = if !blk.body.trim().is_empty() {
                        blk.body.trim().chars().take(120).collect()
                    } else {
                        blk.title.clone()
                    };
                    break;
                }
            }
            if !matched_snippet.is_empty() {
                hits.push(NoteSearchHit {
                    section_id: sec.id.clone(),
                    section_title: sec.title.clone(),
                    page_id: pg.id.clone(),
                    page_title: pg.title.clone(),
                    snippet: matched_snippet,
                });
            }
        }
    }
    hits
}

pub fn page_to_markdown(page: &NotePage) -> String {
    let mut out = format!("# {}\n\n", page.title);
    if !page.tags_meta.is_empty() {
        out.push_str(&format!("Tags: {}\n\n", page.tags_meta.join(", ")));
    }
    for blk in &page.blocks {
        let prefix = match blk.tag.as_str() {
            "todo" => "- [ ] ",
            "todo_done" => "- [x] ",
            "important" => "**[Quan trọng]** ",
            "question" => "**[Hỏi]** ",
            "star" => "⭐ ",
            _ => "",
        };
        if !blk.title.is_empty() {
            out.push_str(&format!("## {prefix}{}\n", blk.title));
        } else if !prefix.is_empty() {
            out.push_str(prefix);
        }
        if !blk.body.is_empty() {
            out.push_str(&blk.body);
            out.push_str("\n\n");
        }
        if !blk.link_url.trim().is_empty() {
            let u = blk.link_url.trim();
            out.push_str(&format!("[{u}]({u})\n\n"));
        }
        if !blk.attachment_name.trim().is_empty() {
            let kb = (blk.attachment_size as f64) / 1024.0;
            out.push_str(&format!(
                "📎 **{}** ({kb:.1} KB)\n\n",
                blk.attachment_name.trim()
            ));
        }
        if !blk.audio_name.trim().is_empty() {
            out.push_str(&format!(
                "🎙️ **{}** ({}s)\n\n",
                blk.audio_name.trim(),
                blk.audio_duration_sec
            ));
        }
        if !blk.table_rows.is_empty() {
            let ncols = blk
                .table_rows
                .iter()
                .map(|r| r.len())
                .max()
                .unwrap_or(1)
                .max(1);
            for (ri, row) in blk.table_rows.iter().enumerate() {
                out.push('|');
                for ci in 0..ncols {
                    let v = row.get(ci).map(String::as_str).unwrap_or("");
                    out.push(' ');
                    out.push_str(&v.replace('|', "\\|"));
                    out.push_str(" |");
                }
                out.push('\n');
                if ri == 0 {
                    out.push('|');
                    for _ in 0..ncols {
                        out.push_str(" --- |");
                    }
                    out.push('\n');
                }
            }
            out.push('\n');
        }
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn hnote_roundtrip_and_parallel_search() {
        let nb = NotebookModel {
            title: "Sổ tay Dự án".into(),
            sections: vec![NoteSection {
                id: "s1".into(),
                title: "Công việc".into(),
                color: "#7719AA".into(),
                password_hash: "salt1:abcdef".into(),
                section_group: "Dự án Q4".into(),
                pages: vec![NotePage {
                    id: "p1".into(),
                    title: "Họp triển khai LAN".into(),
                    pinned: true,
                    locked: true,
                    bg_color: "#FEF9C3".into(),
                    rule_lines: "college".into(),
                    tags_meta: vec!["Triển khai".into(), "Ưu tiên".into()],
                    blocks: vec![NoteBlock {
                        id: "b1".into(),
                        x: 40.0,
                        y: 40.0,
                        w: 320.0,
                        title: "Việc cần làm".into(),
                        body: "Kiểm tra tường lửa port 45872".into(),
                        tag: "todo".into(),
                        link_url: "https://hms.pro.vn/".into(),
                        bg_color: "#FEF9C3".into(),
                        attachment_name: "spec_r16.pdf".into(),
                        attachment_size: 4096,
                        audio_name: "meeting_memo.wav".into(),
                        audio_duration_sec: 42,
                        table_rows: vec![
                            vec!["Hạng mục".into(), "Trạng thái".into()],
                            vec!["Máy chủ chính".into(), "Hoạt động".into()],
                        ],
                        ..Default::default()
                    }],
                    versions: vec![NotePageVersion {
                        id: "v1".into(),
                        saved_at: "2026-12-04 22:00".into(),
                        author: "HMS".into(),
                        title: "Bản nháp v1".into(),
                        blocks: vec![],
                    }],
                    shapes: vec![NoteShape {
                        kind: "arrow".into(),
                        x1: 20.0,
                        y1: 30.0,
                        x2: 180.0,
                        y2: 90.0,
                        color: "#7719AA".into(),
                        width: 2.5,
                    }],
                    ..Default::default()
                }],
                ..Default::default()
            }],
            deleted_pages: vec![DeletedNotePage {
                origin_section_id: "s1".into(),
                origin_section_title: "Công việc".into(),
                deleted_at: "2026-12-04 20:00".into(),
                page: NotePage {
                    id: "p_del".into(),
                    title: "Trang nháp đã xóa".into(),
                    ..Default::default()
                },
            }],
            ..Default::default()
        };
        let bytes = write_hnote_bytes(&nb).unwrap();
        let back = read_hnote_bytes(&bytes).unwrap();
        assert_eq!(back.title, "Sổ tay Dự án");
        assert_eq!(
            back.sections[0].pages[0].blocks[0].table_rows[1][0],
            "Máy chủ chính"
        );
        assert_eq!(
            back.sections[0].pages[0].blocks[0].link_url,
            "https://hms.pro.vn/"
        );
        assert_eq!(back.sections[0].pages[0].blocks[0].bg_color, "#FEF9C3");
        assert_eq!(back.sections[0].pages[0].bg_color, "#FEF9C3");
        assert_eq!(back.sections[0].pages[0].rule_lines, "college");
        assert_eq!(back.deleted_pages.len(), 1);
        assert_eq!(back.deleted_pages[0].page.title, "Trang nháp đã xóa");
        assert!(back.sections[0].pages[0].pinned);
        assert!(back.sections[0].pages[0].locked);
        let hits = search_notebook(&back, "tường lửa");
        assert_eq!(hits.len(), 1);
        assert_eq!(hits[0].page_title, "Họp triển khai LAN");
        let hits_folded = search_notebook(&back, "tuong lua");
        assert_eq!(hits_folded.len(), 1);
        assert_eq!(hits_folded[0].page_id, "p1");
        let hits_tbl = search_notebook(&back, "may chu chinh");
        assert_eq!(hits_tbl.len(), 1);
        let md = page_to_markdown(&back.sections[0].pages[0]);
        assert!(md.contains("| Hạng mục | Trạng thái |"));
        assert!(md.contains("spec_r16.pdf"));
        assert_eq!(back.sections[0].password_hash, "salt1:abcdef");
        assert_eq!(back.sections[0].pages[0].versions.len(), 1);
        assert_eq!(back.sections[0].pages[0].versions[0].title, "Bản nháp v1");
        assert_eq!(back.sections[0].pages[0].blocks[0].attachment_size, 4096);
        let hits_att = search_notebook(&back, "spec_r16");
        assert_eq!(hits_att.len(), 1);
        assert_eq!(back.sections[0].pages[0].shapes.len(), 1);
        assert_eq!(back.sections[0].pages[0].shapes[0].kind, "arrow");
        assert_eq!(
            back.sections[0].pages[0].blocks[0].audio_name,
            "meeting_memo.wav"
        );
        assert_eq!(back.sections[0].pages[0].blocks[0].audio_duration_sec, 42);
        assert!(md.contains("meeting_memo.wav"));
        assert_eq!(search_notebook(&back, "meeting_memo").len(), 1);
        assert_eq!(back.sections[0].section_group, "Dự án Q4");
        assert_eq!(
            back.sections[0].pages[0].tags_meta,
            vec!["Triển khai", "Ưu tiên"]
        );
        assert!(md.contains("Tags: Triển khai, Ưu tiên"));
        assert_eq!(search_notebook(&back, "du an q4").len(), 1);
        assert_eq!(search_notebook(&back, "uu tien").len(), 1);
    }

    #[test]
    fn r20_find_backlinks_via_wiki_and_internal_uri() {
        let nb = NotebookModel {
            title: "Wiki R20".into(),
            sections: vec![NoteSection {
                id: "s1".into(),
                title: "Kiến trúc".into(),
                pages: vec![
                    NotePage {
                        id: "p_arch".into(),
                        title: "Thiết kế Lõi Rust".into(),
                        ..Default::default()
                    },
                    NotePage {
                        id: "p_wiki".into(),
                        title: "Ghi chú Sprint 20".into(),
                        blocks: vec![NoteBlock {
                            id: "b1".into(),
                            body: "Xem chi tiết tại [[Thiết kế Lõi Rust]] trước khi đóng gói."
                                .into(),
                            ..Default::default()
                        }],
                        ..Default::default()
                    },
                    NotePage {
                        id: "p_uri".into(),
                        title: "Checklist QA".into(),
                        blocks: vec![NoteBlock {
                            id: "b2".into(),
                            title: "Tham chiếu trực tiếp".into(),
                            link_url: "hms-note://s1/p_arch".into(),
                            ..Default::default()
                        }],
                        ..Default::default()
                    },
                ],
                ..Default::default()
            }],
            ..Default::default()
        };
        let bl = find_backlinks(&nb, "p_arch");
        assert_eq!(bl.len(), 2);
        let ids: Vec<&str> = bl.iter().map(|h| h.page_id.as_str()).collect();
        assert!(ids.contains(&"p_wiki"));
        assert!(ids.contains(&"p_uri"));
    }

    #[test]
    fn r23_encrypted_section_and_version_history_roundtrip() {
        let nb = NotebookModel {
            title: "Vault R23".into(),
            sections: vec![NoteSection {
                id: "s_sec".into(),
                title: "Confidential".into(),
                locked: true,
                lock_salt_b64: "c2FsdA==".into(),
                lock_nonce_b64: "bm9uY2U=".into(),
                lock_iterations: 600_000,
                encrypted_pages_b64: "Y2lwaGVydGV4dA==".into(),
                pages: vec![NotePage {
                    id: "p_locked".into(),
                    title: "Locked".into(),
                    version_history: vec![
                        serde_json::json!({"version_id": "v_1", "label": "Init"}),
                    ],
                    blocks: vec![NoteBlock {
                        id: "b1".into(),
                        attachment_name: "spec.txt".into(),
                        attachment_sha256: "deadbeef12345678".into(),
                        attachment_bytes: 512,
                        ..Default::default()
                    }],
                    ..Default::default()
                }],
                ..Default::default()
            }],
            ..Default::default()
        };
        let bytes = write_hnote_bytes(&nb).unwrap();
        let back = read_hnote_bytes(&bytes).unwrap();
        assert!(back.sections[0].locked);
        assert_eq!(back.sections[0].encrypted_pages_b64, "Y2lwaGVydGV4dA==");
        assert_eq!(back.sections[0].lock_iterations, 600_000);
        assert_eq!(back.sections[0].pages[0].version_history.len(), 1);
        assert_eq!(
            back.sections[0].pages[0].blocks[0].attachment_sha256,
            "deadbeef12345678"
        );
        assert_eq!(back.sections[0].pages[0].blocks[0].attachment_bytes, 512);
    }

    #[test]
    fn r24_page_templates_and_author_modified_roundtrip() {
        let nb = NotebookModel {
            title: "Templates R24".into(),
            templates: vec![NotePageTemplate {
                id: "tpl_standup".into(),
                name: "Daily Standup".into(),
                description: "Agile check-in".into(),
                bg_color: "#FEFCE8".into(),
                rule_lines: "college".into(),
                blocks: vec![NoteBlock {
                    id: "tb1".into(),
                    x: 36.0,
                    y: 40.0,
                    w: 420.0,
                    title: "Yesterday / Today / Blockers".into(),
                    body: "☐ Sync".into(),
                    ..Default::default()
                }],
            }],
            sections: vec![NoteSection {
                id: "s1".into(),
                title: "Sprint".into(),
                default_template_id: "tpl_standup".into(),
                pages: vec![NotePage {
                    id: "p1".into(),
                    title: "Day 1".into(),
                    author: "Nguyen Van A".into(),
                    modified_at: "2026-12-05T09:30:00".into(),
                    ..Default::default()
                }],
                ..Default::default()
            }],
            ..Default::default()
        };
        let bytes = write_hnote_bytes(&nb).unwrap();
        let back = read_hnote_bytes(&bytes).unwrap();
        assert_eq!(back.templates.len(), 1);
        assert_eq!(back.templates[0].name, "Daily Standup");
        assert_eq!(back.sections[0].default_template_id, "tpl_standup");
        assert_eq!(back.sections[0].pages[0].author, "Nguyen Van A");
        assert_eq!(back.sections[0].pages[0].modified_at, "2026-12-05T09:30:00");
    }

    #[test]
    fn r25_audio_bookmarks_linked_sources_and_quick_notes_roundtrip() {
        let nb = NotebookModel {
            title: "OneNote R25".into(),
            quick_notes: vec![QuickNoteItem {
                id: "qn1".into(),
                title: "Call supplier".into(),
                body: "Confirm Q4 delivery schedule".into(),
                color: "#FEF3C7".into(),
                pinned: true,
                created_at: "2026-12-05T06:00:00".into(),
            }],
            sections: vec![NoteSection {
                id: "s1".into(),
                title: "Meetings".into(),
                pages: vec![NotePage {
                    id: "p1".into(),
                    title: "Architecture Review".into(),
                    audio_bookmarks: vec![NoteAudioBookmark {
                        id: "ab1".into(),
                        label: "Action Items".into(),
                        timestamp_sec: 145.5,
                        transcript: "Finalize OOXML embedded chart workbook".into(),
                        audio_path: "meeting_r25.wav".into(),
                    }],
                    linked_sources: vec![NoteLinkedSource {
                        id: "ls1".into(),
                        url: "https://hms.pro.vn/spec/r25".into(),
                        app_name: "HMS-EDOC".into(),
                        title: "R25 Technical Spec".into(),
                        excerpt: "Section 3.2 Embedded XLSX".into(),
                        captured_at: "2026-12-05T06:05:00".into(),
                    }],
                    ..Default::default()
                }],
                ..Default::default()
            }],
            ..Default::default()
        };
        let bytes = write_hnote_bytes(&nb).unwrap();
        let back = read_hnote_bytes(&bytes).unwrap();
        assert_eq!(back.quick_notes.len(), 1);
        assert!(back.quick_notes[0].pinned);
        assert_eq!(back.sections[0].pages[0].audio_bookmarks.len(), 1);
        assert!((back.sections[0].pages[0].audio_bookmarks[0].timestamp_sec - 145.5).abs() < 0.01);
        assert_eq!(back.sections[0].pages[0].linked_sources.len(), 1);
        assert_eq!(
            back.sections[0].pages[0].linked_sources[0].app_name,
            "HMS-EDOC"
        );
    }

    #[test]
    fn r26_math_blocks_custom_tags_and_review_status_roundtrip() {
        let mut vars = HashMap::new();
        vars.insert("x".into(), 4.0);
        let nb = NotebookModel {
            title: "OneNote R26".into(),
            custom_tags: vec![NoteTagDef {
                key: "blocker".into(),
                label: "Release Blocker".into(),
                icon: "alert".into(),
                color: "#DC2626".into(),
                priority: 1,
            }],
            sections: vec![NoteSection {
                id: "s1".into(),
                title: "Engineering".into(),
                pages: vec![NotePage {
                    id: "p1".into(),
                    title: "Thermal Calc".into(),
                    review_status: "approved".into(),
                    reviewed_by: "Lead QA".into(),
                    math_blocks: vec![NoteMathBlock {
                        id: "mb1".into(),
                        expression: "2*x + 5 = 13".into(),
                        latex: "2x + 5 = 13".into(),
                        evaluated_result: "x = 4".into(),
                        steps: vec!["2*x = 8".into(), "x = 4".into()],
                        variables: vars,
                    }],
                    ..Default::default()
                }],
                ..Default::default()
            }],
            ..Default::default()
        };
        let bytes = write_hnote_bytes(&nb).unwrap();
        let back = read_hnote_bytes(&bytes).unwrap();
        assert_eq!(back.custom_tags.len(), 1);
        assert_eq!(back.custom_tags[0].priority, 1);
        let p = &back.sections[0].pages[0];
        assert_eq!(p.review_status, "approved");
        assert_eq!(p.reviewed_by, "Lead QA");
        assert_eq!(p.math_blocks.len(), 1);
        assert_eq!(p.math_blocks[0].evaluated_result, "x = 4");
        assert_eq!(p.math_blocks[0].variables.get("x"), Some(&4.0));
    }

    #[test]
    fn r27_meeting_notes_and_page_templates_roundtrip() {
        let nb = NotebookModel {
            title: "OneNote R27".into(),
            templates: vec![NotePageTemplate {
                id: "tpl_meeting".into(),
                name: "Sprint Sync".into(),
                description: "Weekly engineering sync".into(),
                bg_color: "#FEFCE8".into(),
                rule_lines: "college".into(),
                blocks: vec![NoteBlock {
                    id: "b1".into(),
                    title: "Agenda".into(),
                    body: "Review Round 27 milestones".into(),
                    ..Default::default()
                }],
            }],
            sections: vec![NoteSection {
                id: "s1".into(),
                title: "Meetings".into(),
                default_template_id: "tpl_meeting".into(),
                pages: vec![NotePage {
                    id: "p1".into(),
                    title: "2026-12-05 Sync".into(),
                    meeting_notes: vec![NoteMeetingEntry {
                        id: "mn1".into(),
                        timestamp_mmss: "04:30".into(),
                        speaker: "Lead".into(),
                        text: "Ship Round 27 build".into(),
                        owner: "QA".into(),
                        is_action_item: true,
                        done: false,
                    }],
                    ..Default::default()
                }],
                ..Default::default()
            }],
            ..Default::default()
        };
        let bytes = write_hnote_bytes(&nb).unwrap();
        let back = read_hnote_bytes(&bytes).unwrap();
        assert_eq!(back.templates.len(), 1);
        assert_eq!(back.sections[0].default_template_id, "tpl_meeting");
        let mn = &back.sections[0].pages[0].meeting_notes;
        assert_eq!(mn.len(), 1);
        assert_eq!(mn[0].timestamp_mmss, "04:30");
        assert_eq!(mn[0].owner, "QA");
        assert!(mn[0].is_action_item);
    }
}
