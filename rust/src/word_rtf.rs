//! Reading and writing RTF.

use std::collections::{BTreeSet, HashMap};

use base64::{engine::general_purpose::STANDARD, Engine as _};
use encoding_rs::Encoding;

use crate::word_ooxml::{
    WordBlock, WordDocumentModel, WordEndnote, WordFootnote, WordParagraph, WordRun, WordTable,
    WordTableCell,
};

// ---------------------------------------------------------------------------------------------
// Reading

/// What the text of a group is for.
#[derive(Clone, Copy, PartialEq, Debug)]
enum Dest {
    Text,
    Skip,
    Fonts,
    Colors,
    Styles,
    Header,
    Field,
    Pict,
    Note,
    ListText,
    ListName,
    LevelText,
}

/// Format of the text; a group ends with the format it began with.
#[derive(Clone)]
struct State {
    dest: Dest,
    run: WordRun,
    font: i32,
    /// Bytes to skip after `\u`
    uc: usize,
    color: usize,
    back: usize,
}

#[derive(Clone, Default)]
struct RowDef {
    /// Right edge and format of each cell
    cells: Vec<(i32, WordTableCell)>,
    next: WordTableCell,
    left: i32,
    lines: bool,
    header: bool,
    align: String,
}

struct Row {
    def: RowDef,
    cells: Vec<Vec<WordBlock>>,
}

#[derive(Default)]
struct Level {
    kind: i32,
    start: u32,
    /// Its length, then the text; characters 0 to 8 stand for the number of a level
    text: Vec<char>,
}

#[derive(Default)]
struct Picture {
    kind: &'static str,
    hex: Vec<u8>,
    width: i32,
    height: i32,
    goal_width: i32,
    goal_height: i32,
    scale_x: i32,
    scale_y: i32,
}

/// Text being collected: the body, a header or a note.
#[derive(Default)]
struct Flow {
    blocks: Vec<WordBlock>,
    para: WordParagraph,
    /// Cells of the row so far
    cells: Vec<Vec<WordBlock>>,
    cell: Vec<WordBlock>,
    rows: Vec<Row>,
    row: RowDef,
    in_table: bool,
    /// Number of the list and the level
    para_list: (i32, u8),
    /// Kind of the list in files from before Word 97
    old_list: String,
    page_break: bool,
    line_spacing: (i32, bool),
}

struct Reader<'a> {
    data: &'a [u8],
    at: usize,
    state: State,
    stack: Vec<State>,
    /// Bytes that are not decoded yet
    bytes: Vec<u8>,
    text: String,
    skip: usize,
    code_page: &'static Encoding,
    fonts: HashMap<i32, (String, &'static Encoding)>,
    font_name: String,
    colors: Vec<String>,
    color: [i32; 3],
    styles: HashMap<i32, String>,
    style_no: i32,
    style_name: String,
    lists: HashMap<i32, Vec<Level>>,
    list_now: Vec<Level>,
    overrides: HashMap<i32, i32>,
    list_id: i32,
    picture: Picture,
    instruction: String,
    /// The instruction, the link and the depth of the group for each open field
    fields: Vec<(usize, String, bool)>,
    flows: Vec<(Flow, usize, String)>,
    flow: Flow,
    doc: WordDocumentModel,
}

/// Read an RTF file. Its bytes can be of any code page.
pub fn read(data: &[u8]) -> Result<WordDocumentModel, String> {
    let start = data.iter().position(|b| *b == b'{').unwrap_or(0);
    if !data[start..].starts_with(b"{\\rtf") {
        return Err("not an RTF file".into());
    }
    let mut r = Reader {
        data,
        at: start,
        state: State {
            dest: Dest::Text,
            run: WordRun::default(),
            font: 0,
            uc: 1,
            color: 0,
            back: 0,
        },
        stack: Vec::new(),
        bytes: Vec::new(),
        text: String::new(),
        skip: 0,
        code_page: encoding_rs::WINDOWS_1252,
        fonts: HashMap::new(),
        font_name: String::new(),
        colors: Vec::new(),
        color: [-1; 3],
        styles: HashMap::new(),
        style_no: 0,
        style_name: String::new(),
        lists: HashMap::new(),
        list_now: Vec::new(),
        overrides: HashMap::new(),
        list_id: 0,
        picture: Picture::default(),
        instruction: String::new(),
        fields: Vec::new(),
        flows: Vec::new(),
        flow: Flow::default(),
        doc: WordDocumentModel::default(),
    };
    r.state.run.font_size_pt = 12.0;
    r.run();
    Ok(r.finish())
}

fn encoding_of(code_page: i32) -> Option<&'static Encoding> {
    let label = match code_page {
        932 => "shift_jis".to_string(),
        936 => "gbk".to_string(),
        949 => "euc-kr".to_string(),
        950 => "big5".to_string(),
        65001 => "utf-8".to_string(),
        n => format!("windows-{n}"),
    };
    Encoding::for_label(label.as_bytes())
}

/// The code page for `\fcharset`. 0 and 1 mean the one of the file.
fn charset(n: i32) -> Option<i32> {
    Some(match n {
        128 => 932,
        129 => 949,
        134 => 936,
        136 => 950,
        161 => 1253,
        162 => 1254,
        163 => 1258,
        177 => 1255,
        178 => 1256,
        186 => 1257,
        204 => 1251,
        222 => 874,
        238 => 1250,
        _ => return None,
    })
}

/// Code page 1258 has the tones of Vietnamese letters as characters of their own.
fn join_tones(text: &str) -> String {
    const LETTERS: &str = "aăâeêioôơuưyAĂÂEÊIOÔƠUƯY";
    const TONES: [(char, &str); 5] = [
        ('\u{300}', "àằầèềìòồờùừỳÀẰẦÈỀÌÒỒỜÙỪỲ"),
        ('\u{301}', "áắấéếíóốớúứýÁẮẤÉẾÍÓỐỚÚỨÝ"),
        ('\u{303}', "ãẵẫẽễĩõỗỡũữỹÃẴẪẼỄĨÕỖỠŨỮỸ"),
        ('\u{309}', "ảẳẩẻểỉỏổởủửỷẢẲẨẺỂỈỎỔỞỦỬỶ"),
        ('\u{323}', "ạặậẹệịọộợụựỵẠẶẬẸỆỊỌỘỢỤỰỴ"),
    ];
    let mut out = String::with_capacity(text.len());
    for c in text.chars() {
        let joined = TONES
            .iter()
            .find(|(tone, _)| *tone == c)
            .and_then(|(_, all)| {
                let last = out.chars().last()?;
                all.chars().nth(LETTERS.chars().position(|l| l == last)?)
            });
        if let Some(j) = joined {
            out.pop();
            out.push(j);
        } else {
            out.push(c);
        }
    }
    out
}

fn twips(n: i32) -> u32 {
    n.max(0) as u32
}

impl Reader<'_> {
    fn run(&mut self) {
        while let Some(&b) = self.data.get(self.at) {
            self.at += 1;
            match b {
                b'{' => {
                    self.flush_bytes();
                    self.skip = 0;
                    self.stack.push(self.state.clone());
                }
                b'}' => {
                    self.skip = 0;
                    self.end_group();
                    if self.stack.is_empty() {
                        break;
                    }
                }
                b'\\' => self.control(),
                b'\r' | b'\n' => {}
                _ if self.skip > 0 => self.skip -= 1,
                _ => self.byte(b),
            }
        }
    }

    fn byte(&mut self, b: u8) {
        match self.state.dest {
            Dest::Skip | Dest::ListText | Dest::ListName => {}
            Dest::Pict => self.picture.hex.push(b),
            Dest::LevelText => {
                let byte = [b];
                let c = self.code_page.decode_without_bom_handling(&byte).0;
                if let Some(l) = self.list_now.last_mut() {
                    l.text.extend(c.chars());
                }
            }
            _ => self.bytes.push(b),
        }
    }

    fn control(&mut self) {
        let Some(&c) = self.data.get(self.at) else {
            return;
        };
        if !c.is_ascii_alphabetic() {
            self.at += 1;
            if c == b'\'' {
                let hex = self.data.get(self.at..self.at + 2);
                let value = hex
                    .and_then(|h| std::str::from_utf8(h).ok())
                    .and_then(|h| u8::from_str_radix(h, 16).ok());
                self.at += 2;
                match value {
                    _ if self.skip > 0 => self.skip -= 1,
                    Some(v) => self.byte(v),
                    None => {}
                }
                return;
            }
            if self.skip > 0 {
                self.skip -= 1;
                return;
            }
            match c {
                b'~' => self.push('\u{a0}'),
                b'-' => self.push('\u{ad}'),
                b'_' => self.push('\u{2011}'),
                b'\r' | b'\n' => self.end_paragraph(),
                b'*' => {
                    // A group that a program may skip if it does not know it
                    let rest = &self.data[self.at..];
                    let known: [&[u8]; 7] = [
                        b"\\shppict",
                        b"\\fldinst",
                        b"\\listtable",
                        b"\\listoverridetable",
                        b"\\pn",
                        b"\\cs",
                        b"\\footnote",
                    ];
                    if !known.iter().any(|k| rest.starts_with(k)) || rest.starts_with(b"\\pnseclvl")
                    {
                        self.state.dest = Dest::Skip;
                    }
                }
                b'\\' | b'{' | b'}' => self.byte(c),
                _ => {}
            }
            return;
        }
        let start = self.at;
        while self.data.get(self.at).is_some_and(u8::is_ascii_alphabetic) {
            self.at += 1;
        }
        let word = String::from_utf8_lossy(&self.data[start..self.at]).into_owned();
        let digits = self.at;
        if self.data.get(self.at) == Some(&b'-') {
            self.at += 1;
        }
        while self.data.get(self.at).is_some_and(u8::is_ascii_digit) {
            self.at += 1;
        }
        let number = std::str::from_utf8(&self.data[digits..self.at])
            .ok()
            .and_then(|s| s.parse::<i32>().ok());
        if self.data.get(self.at) == Some(&b' ') {
            self.at += 1;
        }
        if word == "bin" {
            let len = twips(number.unwrap_or(0)) as usize;
            let end = (self.at + len).min(self.data.len());
            if self.state.dest == Dest::Pict {
                let hex = self.data[self.at..end].iter().map(|b| format!("{b:02x}"));
                self.picture.hex.extend(hex.collect::<String>().bytes());
            }
            self.at = end;
        } else if self.skip > 0 {
            self.skip -= 1;
        } else {
            self.word(&word, number);
        }
    }

    fn push(&mut self, c: char) {
        self.flush_bytes();
        match self.state.dest {
            Dest::Text | Dest::Note | Dest::Header => self.text.push(c),
            Dest::Field => self.instruction.push(c),
            Dest::Styles => self.style_name.push(c),
            Dest::Fonts => self.font_name.push(c),
            _ => {}
        }
    }

    fn flush_bytes(&mut self) {
        if self.bytes.is_empty() {
            return;
        }
        let bytes = std::mem::take(&mut self.bytes);
        let own = self.fonts.get(&self.state.font).map(|f| f.1);
        let code_page = own.unwrap_or(self.code_page);
        let mut text = code_page.decode_without_bom_handling(&bytes).0.into_owned();
        if code_page == encoding_rs::WINDOWS_1258 {
            text = join_tones(&text);
        }
        match self.state.dest {
            Dest::Fonts => self.font_name.push_str(&text),
            Dest::Colors => {
                for _ in text.matches(';') {
                    let [r, g, b] = std::mem::replace(&mut self.color, [-1; 3]);
                    self.colors.push(if r < 0 && g < 0 && b < 0 {
                        String::new()
                    } else {
                        format!("#{:02X}{:02X}{:02X}", r.max(0), g.max(0), b.max(0))
                    });
                }
            }
            Dest::Styles => self.style_name.push_str(&text),
            Dest::Field => self.instruction.push_str(&text),
            Dest::Text | Dest::Note | Dest::Header => self.text.push_str(&text),
            _ => {}
        }
    }

    /// End the run, because its format changes.
    fn flush(&mut self) {
        self.flush_bytes();
        if self.text.is_empty() {
            return;
        }
        let mut run = self.state.run.clone();
        run.text = std::mem::take(&mut self.text);
        if let Some((_, link, _)) = self.fields.iter().rev().find(|f| !f.1.is_empty()) {
            run.hyperlink = link.clone();
        }
        // Word splits text at each change of the code page
        let same = |last: &WordRun| {
            let text = last.text.clone();
            last.image_name.is_empty()
                && last.footnote_ref + last.endnote_ref == 0
                && *last
                    == WordRun {
                        text,
                        ..run.clone()
                    }
        };
        match self.flow.para.runs.last_mut() {
            Some(last) if same(last) => last.text.push_str(&run.text),
            _ => self.flow.para.runs.push(run),
        }
    }

    fn end_paragraph(&mut self) {
        self.flush();
        let format = WordParagraph {
            runs: Vec::new(),
            ..self.flow.para.clone()
        };
        let mut p = std::mem::replace(&mut self.flow.para, format);
        p.page_break_before |= std::mem::take(&mut self.flow.page_break);
        if p.runs.is_empty() {
            p.runs.push(WordRun {
                font_family: self.state.run.font_family.clone(),
                font_size_pt: self.state.run.font_size_pt,
                ..Default::default()
            });
        }
        self.number(&mut p);
        if self.flow.in_table {
            self.flow.cell.push(WordBlock::Paragraph(p));
        } else {
            self.end_table();
            self.flow.blocks.push(WordBlock::Paragraph(p));
        }
    }

    fn number(&self, p: &mut WordParagraph) {
        let (ls, level) = self.flow.para_list;
        if ls == 0 {
            if !self.flow.old_list.is_empty() {
                p.list_kind = self.flow.old_list.clone();
                p.list_id = if self.flow.old_list == "bullet" {
                    90_001
                } else {
                    90_002
                };
            }
            return;
        }
        let list = self.overrides.get(&ls).and_then(|id| self.lists.get(id));
        let found = list.and_then(|l| l.get(usize::from(level)));
        p.list_id = ls as u32;
        p.list_level = level.min(3);
        p.list_kind = "numbered".into();
        let Some(found) = found else {
            return;
        };
        const FORMATS: [&str; 5] = [
            "decimal",
            "upperRoman",
            "lowerRoman",
            "upperLetter",
            "lowerLetter",
        ];
        const USUAL: [(&str, &str); 4] = [
            ("decimal", "%1."),
            ("lowerLetter", "%2."),
            ("lowerRoman", "%3."),
            ("decimal", "(%4)"),
        ];
        match found.kind {
            23 => {
                p.list_kind = "bullet".into();
                return;
            }
            255 => {
                p.list_kind.clear();
                p.list_id = 0;
                return;
            }
            n => {
                let format = FORMATS.get(n.max(0) as usize).copied().unwrap_or("decimal");
                if format != USUAL[usize::from(p.list_level)].0 {
                    p.list_fmt = format.into();
                }
            }
        }
        let mut text = String::new();
        for c in found.text.iter().skip(1) {
            match u32::from(*c) {
                n @ 0..=8 => text.push_str(&format!("%{}", n + 1)),
                _ => text.push(*c),
            }
        }
        let text = text.trim_end_matches(';');
        if !text.is_empty() && text != USUAL[usize::from(p.list_level)].1 {
            p.list_text = text.into();
        }
        if found.start > 1 {
            p.list_start = found.start;
        }
    }

    /// Make a table of the rows so far.
    fn end_table(&mut self) {
        if !self.flow.cells.is_empty() || !self.flow.cell.is_empty() {
            self.end_row();
        }
        let rows = std::mem::take(&mut self.flow.rows);
        if rows.is_empty() {
            return;
        }
        // All edges of all rows make the columns
        let mut edges = BTreeSet::new();
        for row in &rows {
            edges.insert(row.def.left);
            edges.extend(row.def.cells.iter().map(|c| c.0));
        }
        let edges: Vec<i32> = edges.into_iter().collect();
        let column = |x: i32| edges.iter().position(|e| *e == x).unwrap_or(0);
        let mut table = WordTable {
            col_widths_twips: edges.windows(2).map(|w| twips(w[1] - w[0])).collect(),
            no_borders: !rows.iter().any(|r| r.def.lines),
            header_row: rows[0].def.header,
            align: rows[0].def.align.clone(),
            ..Default::default()
        };
        for row in rows {
            let mut cells = Vec::new();
            let mut from = column(row.def.left);
            let mut content = row.cells.into_iter();
            for (edge, format) in row.def.cells {
                let to = column(edge).max(from + 1);
                let blocks = content.next().unwrap_or_default();
                let span = to - from;
                from = to;
                if format.v_align == "merged" {
                    // Merged with the cell to the left
                    if let Some(last) = cells.last_mut() {
                        let last: &mut WordTableCell = last;
                        last.col_span = last.col_span.max(1) + span as u32;
                        continue;
                    }
                }
                cells.push(WordTableCell {
                    text: crate::word_ooxml::blocks_text(&blocks),
                    blocks,
                    col_span: if span > 1 { span as u32 } else { 0 },
                    ..format
                });
            }
            for blocks in content {
                cells.push(WordTableCell {
                    text: crate::word_ooxml::blocks_text(&blocks),
                    blocks,
                    ..Default::default()
                });
            }
            table.rows.push(cells);
        }
        self.flow.blocks.push(WordBlock::Table(table));
    }

    fn end_cell(&mut self) {
        self.end_paragraph_in_cell();
        let cell = std::mem::take(&mut self.flow.cell);
        self.flow.cells.push(cell);
    }

    fn end_paragraph_in_cell(&mut self) {
        let was = std::mem::replace(&mut self.flow.in_table, true);
        self.end_paragraph();
        self.flow.in_table = was;
    }

    fn end_row(&mut self) {
        if !self.flow.cell.is_empty() {
            let cell = std::mem::take(&mut self.flow.cell);
            self.flow.cells.push(cell);
        }
        let cells = std::mem::take(&mut self.flow.cells);
        if !cells.is_empty() {
            self.flow.rows.push(Row {
                def: self.flow.row.clone(),
                cells,
            });
        }
    }

    fn end_group(&mut self) {
        let Some(outer) = self.stack.pop() else {
            return;
        };
        let depth = self.stack.len();
        self.flush_bytes();
        let ended = self.state.dest != outer.dest;
        match self.state.dest {
            Dest::Fonts if !self.font_name.is_empty() => {
                let name = std::mem::take(&mut self.font_name);
                let entry = self.fonts.entry(self.state.font);
                let entry = entry.or_insert((String::new(), self.code_page));
                // "Arial CE" and the like are the same font with another code page
                let mut name = name.trim_end_matches(';').trim();
                for end in [
                    " CE",
                    " Cyr",
                    " Greek",
                    " Tur",
                    " (Hebrew)",
                    " (Arabic)",
                    " Baltic",
                    " (Vietnamese)",
                    " (Thai)",
                ] {
                    name = name.strip_suffix(end).unwrap_or(name);
                }
                entry.0 = name.to_string();
            }
            Dest::Styles if !self.style_name.is_empty() => {
                let name = std::mem::take(&mut self.style_name);
                let name = name.trim_end_matches(';').trim();
                let id = match name.to_lowercase().as_str() {
                    "normal" => String::new(),
                    "title" => "Title".into(),
                    "subtitle" => "Subtitle".into(),
                    "quote" => "Quote".into(),
                    n => match n.strip_prefix("heading ") {
                        Some(level) => format!("Heading{level}"),
                        None => String::new(),
                    },
                };
                if !id.is_empty() {
                    self.styles.insert(self.style_no, id);
                }
            }
            Dest::Pict if ended => self.end_picture(),
            Dest::ListName if ended => {}
            Dest::Text | Dest::Note | Dest::Header => self.flush(),
            _ => {}
        }
        if self.fields.last().is_some_and(|f| f.0 > depth) {
            self.fields.pop();
        }
        if self.flows.last().is_some_and(|f| f.1 > depth) {
            self.end_flow();
        }
        self.state = outer;
        if ended && self.state.dest != Dest::Field && !self.instruction.is_empty() {
            self.field();
        }
    }

    /// A field instruction ended.
    fn field(&mut self) {
        let instruction = std::mem::take(&mut self.instruction);
        let mut words = instruction.split_whitespace();
        let kind = words.next().unwrap_or("").to_uppercase();
        let in_header = self.state.dest == Dest::Header;
        if let Some(field) = self.fields.last_mut() {
            if kind == "HYPERLINK" {
                let quoted = |s: &str| s.split('"').nth(1).map(String::from);
                let place = instruction.split("\\l").nth(1).and_then(quoted);
                let url = instruction.split("\\l").next().and_then(quoted);
                field.1 = match (url, place) {
                    (Some(u), Some(p)) => format!("{u}#{p}"),
                    (Some(u), None) => u,
                    (None, Some(p)) => format!("#{p}"),
                    (None, None) => String::new(),
                };
            } else if in_header && matches!(kind.as_str(), "PAGE" | "NUMPAGES") {
                field.2 = true;
                self.text.push_str(&format!("{{{kind}}}"));
            }
        }
    }

    fn begin_flow(&mut self, kind: &str, dest: Dest) {
        self.flush();
        let outer = std::mem::take(&mut self.flow);
        self.flows.push((outer, self.stack.len(), kind.to_string()));
        self.state.dest = dest;
    }

    fn end_flow(&mut self) {
        self.flush();
        if !self.flow.para.runs.is_empty() || !self.flow.cell.is_empty() {
            self.end_paragraph();
        }
        self.end_table();
        let Some((outer, _, kind)) = self.flows.pop() else {
            return;
        };
        let inner = std::mem::replace(&mut self.flow, outer);
        let text = crate::word_ooxml::blocks_text(&inner.blocks);
        let text = text.trim_matches('\n').to_string();
        for block in crate::word_ooxml::all_paragraphs(&inner.blocks) {
            // Pictures of a header cannot be kept there
            for name in block.runs.iter().map(|r| &r.image_name) {
                self.doc.media.remove(name);
            }
        }
        let slot = match kind.as_str() {
            "footnote" => {
                let id = self.doc.footnotes.len() as u32 + 1;
                self.doc.footnotes.push(WordFootnote {
                    id,
                    text: text.trim().into(),
                    ..Default::default()
                });
                self.flow.para.runs.push(WordRun {
                    footnote_ref: id,
                    ..Default::default()
                });
                return;
            }
            "endnote" => {
                let id = self.doc.endnotes.len() as u32 + 1;
                self.doc.endnotes.push(WordEndnote {
                    id,
                    text: text.trim().into(),
                    ..Default::default()
                });
                self.flow.para.runs.push(WordRun {
                    endnote_ref: id,
                    ..Default::default()
                });
                return;
            }
            "header" | "headerr" => &mut self.doc.header_text,
            "footer" | "footerr" => &mut self.doc.footer_text,
            "headerf" => &mut self.doc.first_header_text,
            "footerf" => &mut self.doc.first_footer_text,
            "headerl" => &mut self.doc.even_header_text,
            _ => &mut self.doc.even_footer_text,
        };
        if slot.is_empty() {
            *slot = text;
        }
    }

    fn end_picture(&mut self) {
        let pic = std::mem::take(&mut self.picture);
        let digits: Vec<u8> = pic
            .hex
            .iter()
            .filter_map(|b| (*b as char).to_digit(16))
            .map(|d| d as u8)
            .collect();
        let mut data: Vec<u8> = digits
            .as_chunks::<2>()
            .0
            .iter()
            .map(|d| d[0] * 16 + d[1])
            .collect();
        if data.is_empty() || pic.kind.is_empty() {
            return;
        }
        // Without a wanted size, the size is in units of 0.01 mm for metafiles and in pixels for others
        let vector = matches!(pic.kind, "wmf" | "emf");
        let size = |goal: i32, own: i32, scale: i32| {
            let px = match (goal, vector) {
                (g, _) if g > 0 => f64::from(g) / 15.0,
                (_, true) => f64::from(own) / 26.458,
                _ => f64::from(own),
            };
            (px * f64::from(if scale > 0 { scale } else { 100 }) / 100.0).round() as i32
        };
        let width = size(pic.goal_width, pic.width, pic.scale_x);
        let height = size(pic.goal_height, pic.height, pic.scale_y);
        if pic.kind == "wmf" && !data.starts_with(&[0xD7, 0xCD, 0xC6, 0x9A]) {
            // As a file it needs its size in front
            let (w, h) = (width.max(1) as u16, height.max(1) as u16);
            let mut words = vec![0xCDD7u16, 0x9AC6, 0, 0, 0, w, h, 96, 0, 0];
            words.push(words.iter().fold(0, |a, b| a ^ b));
            let mut file: Vec<u8> = words.iter().flat_map(|w| w.to_le_bytes()).collect();
            file.append(&mut data);
            data = file;
        }
        let name = format!("image{}.{}", self.doc.media.len() + 1, pic.kind);
        self.doc.media.insert(name.clone(), STANDARD.encode(&data));
        self.flow.para.runs.push(WordRun {
            image_name: name,
            image_width_px: twips(width).max(1),
            image_height_px: twips(height).max(1),
            ..Default::default()
        });
    }

    fn word(&mut self, word: &str, number: Option<i32>) {
        let n = number.unwrap_or(0);
        let on = number != Some(0);
        if self.state.dest == Dest::Skip {
            return;
        }
        if self.state.dest == Dest::Colors {
            // The colour before this one ends here
            self.flush_bytes();
        }
        // Destinations
        let dest = match word {
            "fonttbl" => Some(Dest::Fonts),
            "colortbl" => Some(Dest::Colors),
            "stylesheet" => Some(Dest::Styles),
            "fldinst" => {
                self.flush();
                Some(Dest::Field)
            }
            "listtext" | "pntext" => {
                self.flush();
                Some(Dest::ListText)
            }
            "leveltext" => Some(Dest::LevelText),
            "listname" | "listtable" | "listoverridetable" | "pn" => Some(Dest::ListName),
            "pict" => {
                self.flush();
                self.picture = Picture::default();
                Some(Dest::Pict)
            }
            "info" | "nonshppict" | "generator" | "levelnumbers" | "object" | "sp" | "shpinst"
            | "do" | "xe" | "tc" | "bkmkstart" | "bkmkend" | "filetbl" | "revtbl" | "rsidtbl"
            | "pntxta" | "pntxtb" | "falt" | "panose" | "fontemb" | "xmlnstbl" | "themedata"
            | "ftnsep" | "ftnsepc" | "aftnsep" | "aftnsepc" | "ftncn" | "aftncn" | "background"
            | "template" => Some(Dest::Skip),
            _ => None,
        };
        // What a drawn object looks like for programs that do not know it
        if word == "result" || word == "shptxt" {
            self.state.dest = Dest::Text;
            return;
        }
        if word == "object" {
            return;
        }
        if let Some(dest) = dest {
            self.flush_bytes();
            self.state.dest = dest;
            return;
        }
        match word {
            "header" | "headerl" | "headerr" | "headerf" | "footer" | "footerl" | "footerr"
            | "footerf" => return self.begin_flow(word, Dest::Header),
            "footnote" => {
                let end = self.data[self.at..].starts_with(b"\\ftnalt");
                return self.begin_flow(if end { "endnote" } else { "footnote" }, Dest::Note);
            }
            "field" => {
                self.flush();
                self.fields.push((self.stack.len(), String::new(), false));
                return;
            }
            "fldrslt" => {
                if self.fields.last().is_some_and(|f| f.2) {
                    self.state.dest = Dest::Skip;
                }
                return;
            }
            _ => {}
        }
        match self.state.dest {
            Dest::Fonts => match word {
                "f" => {
                    self.state.font = n;
                    self.fonts.insert(n, (String::new(), self.code_page));
                }
                "fcharset" => {
                    if let Some(enc) = charset(n).and_then(encoding_of) {
                        self.fonts.insert(self.state.font, (String::new(), enc));
                    }
                }
                _ => {}
            },
            Dest::Colors => match word {
                "red" => self.color[0] = n,
                "green" => self.color[1] = n,
                "blue" => self.color[2] = n,
                _ => {}
            },
            Dest::Styles => match word {
                "s" => self.style_no = n,
                "cs" | "ds" | "ts" => self.style_no = -1 - n,
                "u" => self.unicode(n),
                _ => {}
            },
            Dest::Pict => match word {
                "pngblip" => self.picture.kind = "png",
                "jpegblip" => self.picture.kind = "jpg",
                "emfblip" => self.picture.kind = "emf",
                "wmetafile" => self.picture.kind = "wmf",
                "picw" => self.picture.width = n,
                "pich" => self.picture.height = n,
                "picwgoal" => self.picture.goal_width = n,
                "pichgoal" => self.picture.goal_height = n,
                "picscalex" => self.picture.scale_x = n,
                "picscaley" => self.picture.scale_y = n,
                _ => {}
            },
            Dest::ListName => match word {
                "list" => self.list_now.clear(),
                "listlevel" => self.list_now.push(Level::default()),
                "levelnfc" | "levelnfcn" => {
                    if let Some(l) = self.list_now.last_mut() {
                        l.kind = n;
                    }
                }
                "levelstartat" => {
                    if let Some(l) = self.list_now.last_mut() {
                        l.start = twips(n);
                    }
                }
                "listid" => {
                    self.list_id = n;
                    if !self.list_now.is_empty() {
                        let levels = std::mem::take(&mut self.list_now);
                        self.lists.insert(n, levels);
                    }
                }
                "ls" => {
                    self.overrides.insert(n, self.list_id);
                }
                "pnlvlblt" => self.flow.old_list = "bullet".into(),
                "pnlvlbody" | "pnlvl" => self.flow.old_list = "numbered".into(),
                _ => {}
            },
            Dest::LevelText if word == "u" => {
                let c = char::from_u32((n & 0xFFFF) as u32).unwrap_or(' ');
                if let Some(l) = self.list_now.last_mut() {
                    l.text.push(c);
                }
                self.skip = self.state.uc;
            }
            Dest::Field if word == "u" => self.unicode(n),
            Dest::Text | Dest::Note | Dest::Header => self.text_word(word, n, on),
            _ => {}
        }
        if word == "uc" {
            self.state.uc = twips(n) as usize;
        }
    }

    fn unicode(&mut self, n: i32) {
        self.flush_bytes();
        // Letters beyond 16 bits come as two halves
        let unit = (n & 0xFFFF) as u16;
        self.skip = self.state.uc;
        if (0xD800..0xDC00).contains(&unit) {
            let rest = &self.data[self.at..];
            let at = rest.windows(2).take(12).position(|w| w == b"\\u");
            let low = at.and_then(|at| {
                let digits: String = rest[at + 2..]
                    .iter()
                    .take_while(|b| b.is_ascii_digit() || **b == b'-')
                    .map(|b| *b as char)
                    .collect();
                let low = (digits.parse::<i32>().ok()? & 0xFFFF) as u16;
                let c = char::decode_utf16([unit, low]).next()?.ok()?;
                Some((at + 2 + digits.len(), c))
            });
            if let Some((len, c)) = low {
                self.at += len;
                if self.data.get(self.at) == Some(&b' ') {
                    self.at += 1;
                }
                self.push(c);
            }
        } else if let Some(c) = char::from_u32(u32::from(unit)) {
            self.push(c);
        }
    }

    fn color_of(&self, n: usize) -> String {
        self.colors.get(n).cloned().unwrap_or_default()
    }

    fn text_word(&mut self, word: &str, n: i32, on: bool) {
        match word {
            "ansicpg" => {
                if let Some(enc) = encoding_of(n) {
                    self.code_page = enc;
                }
            }
            "u" => self.unicode(n),
            "par" => self.end_paragraph(),
            "line" => self.push('\n'),
            "tab" => self.push('\t'),
            "emdash" => self.push('—'),
            "endash" => self.push('–'),
            "emspace" => self.push('\u{2003}'),
            "enspace" => self.push('\u{2002}'),
            "bullet" => self.push('•'),
            "lquote" => self.push('‘'),
            "rquote" => self.push('’'),
            "ldblquote" => self.push('“'),
            "rdblquote" => self.push('”'),
            "chpgn" => {
                self.flush_bytes();
                self.text.push_str("{PAGE}");
            }
            "page" | "sect" => {
                self.flush();
                if !self.flow.para.runs.is_empty() {
                    self.end_paragraph();
                }
                self.flow.page_break = true;
            }
            "sbknone" => self.flow.page_break = false,
            "cell" | "nestcell" => {
                if word == "cell" {
                    self.end_cell();
                } else {
                    self.end_paragraph_in_cell();
                }
            }
            "row" => self.end_row(),
            "intbl" => self.flow.in_table = true,
            "trowd" => {
                self.flow.row = RowDef::default();
                self.flow.in_table = true;
            }
            "trleft" => self.flow.row.left = n,
            "trhdr" => self.flow.row.header = true,
            "trqc" => self.flow.row.align = "center".into(),
            "trqr" => self.flow.row.align = "right".into(),
            "brdrs" | "brdrth" | "brdrdb" | "brdrdot" | "brdrdash" => {
                if self.flow.in_table {
                    self.flow.row.lines = true;
                }
            }
            "clmrg" => self.flow.row.next.v_align = "merged".into(),
            "clvmgf" => self.flow.row.next.v_merge = "restart".into(),
            "clvmrg" => self.flow.row.next.v_merge = "continue".into(),
            "clvertalc" => self.flow.row.next.v_align = "center".into(),
            "clvertalb" => self.flow.row.next.v_align = "bottom".into(),
            "clcbpat" => self.flow.row.next.shading = self.color_of(twips(n) as usize),
            "cellx" => {
                let cell = std::mem::take(&mut self.flow.row.next);
                self.flow.row.cells.push((n, cell));
            }
            "pard" => {
                self.flush();
                let runs = std::mem::take(&mut self.flow.para.runs);
                self.flow.para = WordParagraph {
                    runs,
                    ..Default::default()
                };
                self.flow.in_table = false;
                self.flow.para_list = (0, 0);
                self.flow.old_list.clear();
                self.flow.line_spacing = (0, false);
            }
            "ls" => self.flow.para_list.0 = n,
            "ilvl" => self.flow.para_list.1 = n.clamp(0, 8) as u8,
            "paperw" => self.doc.page_setup.width_twips = twips(n),
            "paperh" => self.doc.page_setup.height_twips = twips(n),
            "margl" => self.doc.page_setup.margin_left_twips = twips(n),
            "margr" => self.doc.page_setup.margin_right_twips = twips(n),
            "margt" => self.doc.page_setup.margin_top_twips = twips(n),
            "margb" => self.doc.page_setup.margin_bottom_twips = twips(n),
            "landscape" => self.doc.page_setup.landscape = true,
            "titlepg" => self.doc.different_first_page = true,
            "facingp" => self.doc.different_odd_even = true,
            _ => {
                if !self.paragraph_word(word, n, on) {
                    self.flush();
                    self.run_word(word, n, on);
                }
            }
        }
    }

    fn paragraph_word(&mut self, word: &str, n: i32, on: bool) -> bool {
        let style = self.styles.get(&n).cloned().unwrap_or_default();
        let shading = self.color_of(twips(n) as usize);
        let p = &mut self.flow.para;
        match word {
            "ql" => p.align = "left".into(),
            "qc" => p.align = "center".into(),
            "qr" => p.align = "right".into(),
            "qj" => p.align = "both".into(),
            "s" => p.style_id = style,
            "li" => p.indent_twips = twips(n),
            "ri" => p.right_indent_twips = twips(n),
            "fi" => {
                p.first_line_twips = twips(n);
                p.hanging_twips = twips(-n);
            }
            "sb" => p.space_before_twips = twips(n),
            "sa" => p.space_after_twips = twips(n),
            "cbpat" => p.shading = shading,
            "keepn" => p.keep_with_next = on,
            "keep" => p.keep_lines_together = on,
            "pagebb" => p.page_break_before = on,
            "sl" | "slmult" => {
                if word == "sl" {
                    self.flow.line_spacing.0 = n;
                } else {
                    self.flow.line_spacing.1 = n == 1;
                }
                let (value, multiple) = self.flow.line_spacing;
                p.line_spacing_pct = if multiple {
                    twips(value * 100 / 240)
                } else {
                    0
                };
                let fixed = if multiple { 0 } else { value };
                p.line_spacing_at_least_twips = twips(fixed);
                p.line_spacing_exact_twips = twips(-fixed);
            }
            _ => return false,
        }
        true
    }

    fn run_word(&mut self, word: &str, n: i32, on: bool) {
        let color = self.color_of(twips(n) as usize);
        let font = self.fonts.get(&n).map(|f| f.0.clone()).unwrap_or_default();
        let r = &mut self.state.run;
        match word {
            "plain" => {
                *r = WordRun {
                    font_size_pt: 12.0,
                    ..Default::default()
                };
            }
            "b" => r.bold = on,
            "i" => r.italic = on,
            "ul" => r.underline = on,
            "ulnone" => r.underline = false,
            "ulw" | "uldb" | "uld" | "uldash" | "ulth" | "ulwave" => r.underline = on,
            "strike" => r.strike = on,
            "striked" => r.double_strike = on,
            "super" => r.superscript = on,
            "sub" => r.subscript = on,
            "nosupersub" => (r.superscript, r.subscript) = (false, false),
            "caps" => r.all_caps = on,
            "scaps" => r.small_caps = on,
            "v" => r.hidden = on,
            "fs" => r.font_size_pt = f64::from(n) / 2.0,
            "f" => {
                r.font_family = font;
                self.state.font = n;
            }
            "cf" => {
                r.color = color;
                self.state.color = n as usize;
            }
            "highlight" | "chcbpat" | "cb" => {
                r.shading = color;
                self.state.back = n as usize;
            }
            "revised" => r.revision = if on { "ins".into() } else { String::new() },
            "deleted" => r.revision = if on { "del".into() } else { String::new() },
            _ => {}
        }
    }

    fn finish(mut self) -> WordDocumentModel {
        self.flush();
        while !self.flows.is_empty() {
            self.end_flow();
        }
        if !self.flow.para.runs.is_empty() || !self.flow.cell.is_empty() {
            self.end_paragraph();
        }
        self.end_table();
        self.doc.blocks = std::mem::take(&mut self.flow.blocks);
        if self.doc.blocks.is_empty() {
            self.doc
                .blocks
                .push(WordBlock::Paragraph(WordParagraph::default()));
        }
        let ps = &mut self.doc.page_setup;
        if ps.landscape && ps.width_twips < ps.height_twips {
            std::mem::swap(&mut ps.width_twips, &mut ps.height_twips);
        }
        self.doc
    }
}

// ---------------------------------------------------------------------------------------------
// Writing

struct Writer<'a> {
    doc: &'a WordDocumentModel,
    fonts: Vec<String>,
    colors: Vec<String>,
    /// List of the model -> its number in the file
    lists: HashMap<u32, usize>,
    out: String,
}

fn escape(out: &mut String, text: &str) {
    for c in text.chars() {
        match c {
            '\\' | '{' | '}' => {
                out.push('\\');
                out.push(c);
            }
            '\n' => out.push_str("\\line "),
            '\t' => out.push_str("\\tab "),
            '\u{a0}' => out.push_str("\\~"),
            '\u{ad}' => out.push_str("\\-"),
            '\u{2011}' => out.push_str("\\_"),
            ' '..='~' => out.push(c),
            _ => {
                for unit in c.encode_utf16(&mut [0; 2]) {
                    out.push_str(&format!("\\u{}?", *unit as i16));
                }
            }
        }
    }
}

fn index_in(all: &mut Vec<String>, value: &str) -> usize {
    all.iter().position(|v| v == value).unwrap_or_else(|| {
        all.push(value.to_string());
        all.len() - 1
    })
}

/// Write a document as RTF.
pub fn write(doc: &WordDocumentModel) -> String {
    let mut w = Writer {
        doc,
        fonts: vec!["Calibri".into()],
        colors: Vec::new(),
        lists: HashMap::new(),
        out: String::new(),
    };
    let list_tables = w.list_tables();
    let ps = &doc.page_setup;
    w.out.push_str(&format!(
        "\\paperw{}\\paperh{}\\margl{}\\margr{}\\margt{}\\margb{}",
        ps.width_twips,
        ps.height_twips,
        ps.margin_left_twips,
        ps.margin_right_twips,
        ps.margin_top_twips,
        ps.margin_bottom_twips
    ));
    if ps.landscape {
        w.out.push_str("\\landscape");
    }
    if doc.different_odd_even {
        w.out.push_str("\\facingp");
    }
    // Footnotes at the bottom of the page, endnotes at the end of the document
    w.out.push_str("\\fet2\\ftnbj\\aenddoc\\sectd\\ftnbj");
    if ps.landscape {
        w.out.push_str("\\lndscpsxn");
    }
    if doc.different_first_page {
        w.out.push_str("\\titlepg");
    }
    w.out.push('\n');
    let both = if doc.different_odd_even { "r" } else { "" };
    for (name, text, used) in [
        (format!("header{both}"), &doc.header_text, true),
        (format!("footer{both}"), &doc.footer_text, true),
        (
            "headerf".into(),
            &doc.first_header_text,
            doc.different_first_page,
        ),
        (
            "footerf".into(),
            &doc.first_footer_text,
            doc.different_first_page,
        ),
        (
            "headerl".into(),
            &doc.even_header_text,
            doc.different_odd_even,
        ),
        (
            "footerl".into(),
            &doc.even_footer_text,
            doc.different_odd_even,
        ),
    ] {
        if used && !text.is_empty() {
            w.header(&name, text);
        }
    }
    w.blocks(&doc.blocks, false);
    let mut head = String::from("{\\rtf1\\ansi\\ansicpg1252\\uc1\\deff0{\\fonttbl");
    for (i, font) in w.fonts.iter().enumerate() {
        head.push_str(&format!("{{\\f{i}\\fnil "));
        escape(&mut head, font);
        head.push_str(";}");
    }
    head.push_str("}\n{\\colortbl;");
    for color in &w.colors {
        let part = |i: usize| {
            let hex = color.trim_start_matches('#').get(i..i + 2);
            hex.and_then(|h| u8::from_str_radix(h, 16).ok())
                .unwrap_or(0)
        };
        head.push_str(&format!(
            "\\red{}\\green{}\\blue{};",
            part(0),
            part(2),
            part(4)
        ));
    }
    head.push_str("}\n{\\stylesheet{\\s0 Normal;}{\\s1 heading 1;}{\\s2 heading 2;}{\\s3 heading 3;}{\\s4 Title;}{\\s5 Subtitle;}{\\s6 Quote;}}\n");
    head.push_str(&list_tables);
    head + &w.out + "}"
}

impl Writer<'_> {
    fn list_tables(&mut self) -> String {
        const FORMATS: [&str; 5] = [
            "decimal",
            "upperRoman",
            "lowerRoman",
            "upperLetter",
            "lowerLetter",
        ];
        const USUAL: [(usize, &str); 4] = [(0, "%1."), (4, "%2."), (2, "%3."), (0, "(%4)")];
        let paragraphs = crate::word_ooxml::all_paragraphs(&self.doc.blocks);
        let listed = paragraphs.iter().filter(|p| !p.list_kind.is_empty());
        let mut levels: Vec<HashMap<u8, &WordParagraph>> = Vec::new();
        for p in listed {
            let key = list_key(p);
            let next = self.lists.len() + 1;
            let no = *self.lists.entry(key).or_insert(next);
            if levels.len() < no {
                levels.push(HashMap::new());
            }
            levels[no - 1].entry(p.list_level.min(3)).or_insert(p);
        }
        if levels.is_empty() {
            return String::new();
        }
        let mut table = String::from("{\\*\\listtable");
        let mut overrides = String::from("{\\*\\listoverridetable");
        for (i, list) in levels.iter().enumerate() {
            let no = i + 1;
            table.push_str(&format!("{{\\list\\listtemplateid{no}"));
            let bullets = list.values().any(|p| p.list_kind == "bullet");
            for level in 0..9u8 {
                let usual = USUAL[usize::from(level.min(3))];
                let own = list.get(&level);
                let kind = own
                    .and_then(|p| FORMATS.iter().position(|f| *f == p.list_fmt))
                    .unwrap_or(usual.0);
                let kind = if bullets { 23 } else { kind };
                let text = own.map(|p| p.list_text.as_str()).filter(|t| !t.is_empty());
                let mut chars: Vec<char> = Vec::new();
                let (mut shown, mut numbers) = (String::new(), String::new());
                let mut rest = if bullets {
                    "•"
                } else {
                    text.unwrap_or(usual.1)
                };
                while let Some(c) = rest.chars().next() {
                    rest = &rest[c.len_utf8()..];
                    chars.push(c);
                    let digit = rest.chars().next().and_then(|d| d.to_digit(10));
                    match digit.filter(|d| c == '%' && *d > 0) {
                        Some(d) => {
                            rest = &rest[1..];
                            shown.push_str(&format!("\\'{:02x}", d - 1));
                            numbers.push_str(&format!("\\'{:02x}", chars.len()));
                        }
                        None => escape(&mut shown, &c.to_string()),
                    }
                }
                let start = own.map_or(1, |p| p.list_start.max(1));
                let left = 720 * (i32::from(level) + 1);
                table.push_str(&format!(
                    "{{\\listlevel\\levelnfc{kind}\\levelnfcn{kind}\\leveljc0\\levelfollow0\\levelstartat{start}{{\\leveltext\\'{:02x}{shown};}}{{\\levelnumbers{numbers};}}\\fi-360\\li{left}}}",
                    chars.len()
                ));
            }
            table.push_str(&format!("\\listid{no}}}"));
            overrides.push_str(&format!(
                "{{\\listoverride\\listid{no}\\listoverridecount0\\ls{no}}}"
            ));
        }
        format!("{table}}}\n{overrides}}}\n")
    }

    fn color(&mut self, color: &str) -> usize {
        index_in(&mut self.colors, color) + 1
    }

    fn header(&mut self, name: &str, text: &str) {
        self.out.push_str(&format!("{{\\{name} \\pard\\plain "));
        for (i, line) in text.split('\n').enumerate() {
            if i > 0 {
                self.out.push_str("\\par ");
            }
            let mut rest = line;
            while let Some((at, field)) = ["{PAGE}", "{NUMPAGES}"]
                .iter()
                .filter_map(|f| Some((rest.find(f)?, *f)))
                .min()
            {
                escape(&mut self.out, &rest[..at]);
                let kind = field.trim_matches(['{', '}']);
                self.out.push_str(&format!(
                    "{{\\field{{\\*\\fldinst {kind}}}{{\\fldrslt 1}}}}"
                ));
                rest = &rest[at + field.len()..];
            }
            escape(&mut self.out, rest);
        }
        self.out.push_str("\\par}\n");
    }

    fn blocks(&mut self, blocks: &[WordBlock], in_cell: bool) {
        for (i, block) in blocks.iter().enumerate() {
            match block {
                WordBlock::Paragraph(p) => {
                    self.paragraph(p, in_cell);
                    if !in_cell || i + 1 < blocks.len() {
                        self.out.push_str("\\par\n");
                    }
                }
                WordBlock::Table(t) if in_cell => {
                    // The text of an inner table, a line for each row
                    for row in &t.rows {
                        self.out.push_str("\\pard\\plain\\intbl ");
                        for (c, cell) in row.iter().enumerate() {
                            if c > 0 {
                                self.out.push_str("\\tab ");
                            }
                            escape(&mut self.out, &cell.text);
                        }
                        self.out.push_str("\\par\n");
                    }
                }
                WordBlock::Table(t) => self.table(t),
            }
        }
    }

    fn table(&mut self, t: &WordTable) {
        let columns = t
            .rows
            .iter()
            .map(|r| r.iter().map(|c| c.col_span.max(1)).sum::<u32>());
        let columns = columns.max().unwrap_or(1).max(1) as usize;
        let ps = &self.doc.page_setup;
        let room = ps
            .width_twips
            .saturating_sub(ps.margin_left_twips + ps.margin_right_twips);
        let usual = (room / columns as u32).max(300);
        let width = |c: usize| t.col_widths_twips.get(c).copied().unwrap_or(usual);
        for (r, row) in t.rows.iter().enumerate() {
            let mut def = String::from("\\trowd\\trgaph108");
            match t.align.as_str() {
                "center" => def.push_str("\\trqc"),
                "right" => def.push_str("\\trqr"),
                _ => {}
            }
            if t.header_row && r == 0 {
                def.push_str("\\trhdr");
            }
            let (mut column, mut edge) = (0, 0);
            for cell in row {
                for _ in 0..cell.col_span.max(1) {
                    edge += width(column);
                    column += 1;
                }
                match cell.v_merge.as_str() {
                    "restart" => def.push_str("\\clvmgf"),
                    "continue" => def.push_str("\\clvmrg"),
                    _ => {}
                }
                match cell.v_align.as_str() {
                    "center" => def.push_str("\\clvertalc"),
                    "bottom" => def.push_str("\\clvertalb"),
                    _ => {}
                }
                if !t.no_borders {
                    for side in ["t", "l", "b", "r"] {
                        def.push_str(&format!("\\clbrdr{side}\\brdrs\\brdrw10"));
                    }
                }
                if !cell.shading.is_empty() {
                    let color = self.color(&cell.shading);
                    def.push_str(&format!("\\clcbpat{color}"));
                }
                def.push_str(&format!("\\cellx{edge}"));
            }
            self.out.push_str(&def);
            self.out.push('\n');
            for cell in row {
                if !cell.blocks.is_empty()
                    && crate::word_ooxml::blocks_text(&cell.blocks) == cell.text
                {
                    self.blocks(&cell.blocks, true);
                } else {
                    let p = WordParagraph {
                        align: cell.align.clone(),
                        runs: vec![WordRun {
                            text: cell.text.clone(),
                            bold: cell.bold,
                            italic: cell.italic,
                            font_family: cell.font_family.clone(),
                            font_size_pt: cell.font_size_pt,
                            color: cell.color.clone(),
                            ..Default::default()
                        }],
                        ..Default::default()
                    };
                    self.paragraph(&p, true);
                }
                self.out.push_str("\\cell\n");
            }
            self.out.push_str("\\row\n");
        }
        self.out.push_str("\\pard\\plain ");
    }

    fn paragraph(&mut self, p: &WordParagraph, in_cell: bool) {
        self.out.push_str("\\pard\\plain");
        if in_cell {
            self.out.push_str("\\intbl");
        }
        if p.page_break_before {
            self.out.push_str("\\pagebb");
        }
        let style = match p.style_id.as_str() {
            "Heading1" => 1,
            "Heading2" => 2,
            "Heading3" => 3,
            "Title" => 4,
            "Subtitle" => 5,
            "Quote" => 6,
            _ => 0,
        };
        if style > 0 {
            self.out.push_str(&format!("\\s{style}"));
        }
        if !p.list_kind.is_empty() {
            let no = self.lists[&list_key(p)];
            let level = p.list_level.min(3);
            self.out.push_str(&format!("\\ls{no}\\ilvl{level}"));
            if p.indent_twips == 0 {
                let left = 720 * (u32::from(level) + 1);
                self.out.push_str(&format!("\\fi-360\\li{left}"));
            }
        }
        self.out.push_str(match p.align.as_str() {
            "center" => "\\qc",
            "right" => "\\qr",
            "both" | "justify" => "\\qj",
            _ => "\\ql",
        });
        let first = p.first_line_twips as i32 - p.hanging_twips as i32;
        for (word, value) in [
            ("li", p.indent_twips as i32),
            ("ri", p.right_indent_twips as i32),
            ("fi", first),
            ("sb", p.space_before_twips as i32),
            ("sa", p.space_after_twips as i32),
        ] {
            if value != 0 {
                self.out.push_str(&format!("\\{word}{value}"));
            }
        }
        if p.line_spacing_exact_twips > 0 {
            self.out
                .push_str(&format!("\\sl-{}\\slmult0", p.line_spacing_exact_twips));
        } else if p.line_spacing_at_least_twips > 0 {
            self.out
                .push_str(&format!("\\sl{}\\slmult0", p.line_spacing_at_least_twips));
        } else if p.line_spacing_pct > 0 {
            self.out
                .push_str(&format!("\\sl{}\\slmult1", p.line_spacing_pct * 240 / 100));
        }
        if p.keep_with_next {
            self.out.push_str("\\keepn");
        }
        if p.keep_lines_together {
            self.out.push_str("\\keep");
        }
        if !p.shading.is_empty() {
            let color = self.color(&p.shading);
            self.out.push_str(&format!("\\cbpat{color}"));
        }
        self.out.push(' ');
        for run in &p.runs {
            self.run(run);
        }
    }

    fn run(&mut self, r: &WordRun) {
        if !r.image_name.is_empty() {
            self.picture(r);
            return;
        }
        let note = |id: u32, text: Option<&String>, end: &str| {
            let mut out = String::new();
            if let (true, Some(text)) = (id > 0, text) {
                out.push_str(&format!(
                    "{{\\super\\chftn {{\\footnote{end}\\pard\\plain\\fs20 {{\\super\\chftn}} "
                ));
                escape(&mut out, text);
                out.push_str("}}");
            }
            out
        };
        if r.footnote_ref + r.endnote_ref > 0 {
            let foot = self.doc.footnotes.iter().find(|n| n.id == r.footnote_ref);
            let end = self.doc.endnotes.iter().find(|n| n.id == r.endnote_ref);
            let text = note(r.footnote_ref, foot.map(|n| &n.text), "")
                + &note(r.endnote_ref, end.map(|n| &n.text), "\\ftnalt");
            self.out.push_str(&text);
            return;
        }
        if r.text.is_empty() {
            return;
        }
        let link = !r.hyperlink.is_empty();
        if link {
            self.out.push_str("{\\field{\\*\\fldinst HYPERLINK ");
            let place = r.hyperlink.strip_prefix('#');
            self.out
                .push_str(if place.is_some() { "\\\\l \"" } else { "\"" });
            escape(&mut self.out, place.unwrap_or(&r.hyperlink));
            self.out.push_str("\"}{\\fldrslt ");
        }
        let font = if r.font_family.is_empty() {
            0
        } else {
            index_in(&mut self.fonts, &r.font_family)
        };
        let size = if r.font_size_pt > 0.0 {
            r.font_size_pt
        } else {
            11.0
        };
        let mut format = format!("{{\\f{font}\\fs{}", (size * 2.0).round() as u32);
        for (on, word) in [
            (r.bold, "\\b"),
            (r.italic, "\\i"),
            (r.underline, "\\ul"),
            (r.strike, "\\strike"),
            (r.double_strike, "\\striked1"),
            (r.superscript, "\\super"),
            (r.subscript, "\\sub"),
            (r.all_caps, "\\caps"),
            (r.small_caps, "\\scaps"),
            (r.hidden, "\\v"),
            (r.revision == "ins", "\\revised"),
            (r.revision == "del", "\\deleted"),
        ] {
            if on {
                format.push_str(word);
            }
        }
        if !r.color.is_empty() {
            format.push_str(&format!("\\cf{}", self.color(&r.color)));
        }
        let back = match r.highlight.as_str() {
            "" => r.shading.clone(),
            "yellow" => "#FFFF00".into(),
            "green" => "#00FF00".into(),
            "cyan" => "#00FFFF".into(),
            "magenta" => "#FF00FF".into(),
            "red" => "#FF0000".into(),
            "lightgray" | "lightGray" => "#C0C0C0".into(),
            other => other.to_string(),
        };
        if !back.is_empty() {
            let n = self.color(&back);
            format.push_str(&format!("\\chcbpat{n}\\cb{n}"));
        }
        self.out.push_str(&format);
        self.out.push(' ');
        escape(&mut self.out, &r.text);
        self.out.push('}');
        if link {
            self.out.push_str("}}");
        }
    }

    fn picture(&mut self, r: &WordRun) {
        let Some(data) = self.doc.media.get(&r.image_name) else {
            return;
        };
        let Ok(data) = STANDARD.decode(data) else {
            return;
        };
        let kind = match data.as_slice() {
            [0x89, b'P', b'N', b'G', ..] => "pngblip",
            [0xFF, 0xD8, ..] => "jpegblip",
            [1, 0, 0, 0, ..] => "emfblip",
            [0xD7, 0xCD, 0xC6, 0x9A, ..] => "wmetafile8",
            _ => return,
        };
        let data = if kind == "wmetafile8" {
            &data[22.min(data.len())..]
        } else {
            &data[..]
        };
        let (w, h) = (r.image_width_px.max(1), r.image_height_px.max(1));
        self.out.push_str(&format!(
            "{{\\*\\shppict{{\\pict\\{kind}\\picw{}\\pich{}\\picwgoal{}\\pichgoal{}\n",
            w * 26,
            h * 26,
            w * 15,
            h * 15
        ));
        for line in data.chunks(64) {
            let hex: String = line.iter().map(|b| format!("{b:02x}")).collect();
            self.out.push_str(&hex);
            self.out.push('\n');
        }
        self.out.push_str("}}");
    }
}

/// Paragraphs of the same list have the same key.
fn list_key(p: &WordParagraph) -> u32 {
    match (p.list_id, p.list_kind.as_str()) {
        (0, "bullet") => u32::MAX,
        (0, _) => u32::MAX - 1,
        (id, _) => id,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn texts(doc: &WordDocumentModel) -> Vec<String> {
        let all = crate::word_ooxml::all_paragraphs(&doc.blocks);
        all.iter()
            .map(|p| p.runs.iter().map(|r| r.text.as_str()).collect())
            .collect()
    }

    #[test]
    fn reads_what_word_writes() {
        let rtf = b"{\\rtf1\\ansi\\ansicpg1258\\uc2{\\fonttbl{\\f0\\fcharset0 Arial;}{\\f1\\fcharset163 Arial (Vietnamese);}}{\\colortbl;\\red255\\green0\\blue0;}{\\info{\\title secret}}{\\header head {\\field{\\*\\fldinst PAGE}{\\fldrslt 7}}\\par}\\pard\\qc\\f1\\b\\fs28 Ti\\'ea\\'ecng\\b0  \\u7879\\'65\\'f2 x\\par{\\*\\shppict{\\pict\\pngblip\\picwgoal1500\\pichgoal750 89504e47}}{\\nonshppict{\\pict\\wmetafile8 0102}}\\par\\trowd\\clbrdrt\\brdrs\\cellx1000\\cellx3000\\pard\\intbl \\cf1 A\\cell B\\par C\\cell\\row\\pard end\\par}";
        let doc = read(rtf).unwrap();
        assert_eq!(doc.header_text, "head {PAGE}");
        assert_eq!(texts(&doc), ["Tiếng ệ x", "", "A", "B", "C", "end"]);
        let WordBlock::Paragraph(p) = &doc.blocks[0] else {
            panic!()
        };
        assert_eq!(
            (p.align.as_str(), p.runs[0].bold, p.runs[0].font_size_pt),
            ("center", true, 14.0)
        );
        assert_eq!(doc.media.len(), 1);
        let WordBlock::Table(t) = &doc.blocks[2] else {
            panic!()
        };
        assert_eq!(t.col_widths_twips, [1000, 2000]);
        assert!(!t.no_borders);
    }

    #[test]
    fn writing_keeps_format_tables_lists_and_pictures() {
        let run = |text: &str| WordRun {
            text: text.into(),
            font_family: "Times New Roman".into(),
            font_size_pt: 13.0,
            color: "#C00000".into(),
            bold: true,
            ..Default::default()
        };
        let item = |text: &str| {
            WordBlock::Paragraph(WordParagraph {
                list_kind: "numbered".into(),
                list_id: 7,
                list_text: "Điều %1.".into(),
                runs: vec![run(text)],
                ..Default::default()
            })
        };
        let picture = WordRun {
            image_name: "a.png".into(),
            image_width_px: 100,
            image_height_px: 50,
            ..Default::default()
        };
        let inner = vec![WordBlock::Paragraph(WordParagraph {
            align: "center".into(),
            runs: vec![run("ô"), picture],
            ..Default::default()
        })];
        let doc = WordDocumentModel {
            header_text: "Trang {PAGE}/{NUMPAGES}".into(),
            footnotes: vec![WordFootnote {
                id: 1,
                text: "ghi chú".into(),
                ..Default::default()
            }],
            media: HashMap::from([(
                "a.png".to_string(),
                STANDARD.encode([0x89, b'P', b'N', b'G', 1]),
            )]),
            blocks: vec![
                item("một 😀"),
                item("hai"),
                WordBlock::Table(WordTable {
                    no_borders: true,
                    rows: vec![vec![WordTableCell {
                        text: "ô".into(),
                        blocks: inner,
                        ..Default::default()
                    }]],
                    ..Default::default()
                }),
                WordBlock::Paragraph(WordParagraph {
                    runs: vec![
                        run("x"),
                        WordRun {
                            footnote_ref: 1,
                            ..Default::default()
                        },
                    ],
                    ..Default::default()
                }),
            ],
            ..Default::default()
        };
        let again = read(write(&doc).as_bytes()).unwrap();
        assert_eq!(texts(&again), ["một 😀", "hai", "ô", "x"]);
        assert_eq!(again.header_text, doc.header_text);
        assert_eq!(again.footnotes[0].text, "ghi chú");
        assert_eq!(again.media.len(), 1);
        let all = crate::word_ooxml::all_paragraphs(&again.blocks);
        assert_eq!(
            (all[0].list_text.as_str(), all[1].list_id),
            ("Điều %1.", all[0].list_id)
        );
        let r = &all[0].runs[0];
        assert_eq!(
            (r.color.as_str(), r.font_family.as_str(), r.bold),
            ("#C00000", "Times New Roman", true)
        );
        assert_eq!(
            (all[2].align.as_str(), all[2].runs[1].image_width_px),
            ("center", 100)
        );
        let WordBlock::Table(t) = &again.blocks[2] else {
            panic!()
        };
        assert!(t.no_borders);
    }
}
