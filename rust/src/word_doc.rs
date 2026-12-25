//! Reading the old Word format (.doc, Word 97 to 2003). It is never written.

use std::io::Read;
use std::path::Path;

use crate::word_ooxml::{
    WordBlock, WordDocumentModel, WordEndnote, WordFootnote, WordParagraph, WordRun, WordTable,
    WordTableCell,
};

fn u16_at(data: &[u8], at: usize) -> Option<u16> {
    Some(u16::from_le_bytes(data.get(at..at + 2)?.try_into().ok()?))
}

fn u32_at(data: &[u8], at: usize) -> Option<u32> {
    Some(u32::from_le_bytes(data.get(at..at + 4)?.try_into().ok()?))
}

/// The format changes of a paragraph or of characters: number and value.
fn changes(mut data: &[u8]) -> Vec<(u16, u32)> {
    let mut out = Vec::new();
    while let Some(id) = u16_at(data, 0) {
        data = &data[2..];
        let len = match id >> 13 {
            0 | 1 => 1,
            2 | 4 | 5 => 2,
            3 => 4,
            7 => 3,
            _ if id == 0xD608 => u16_at(data, 0).map_or(0, |n| usize::from(n) + 1),
            _ => data.first().map_or(0, |n| usize::from(*n) + 1),
        };
        let Some(value) = data.get(..len) else {
            break;
        };
        let mut four = [0; 4];
        four[..len.min(4)].copy_from_slice(&value[..len.min(4)]);
        out.push((id, u32::from_le_bytes(four)));
        data = &data[len..];
    }
    out
}

#[derive(Clone, Default)]
struct Style {
    kind: u16,
    base: u16,
    number: u16,
    paragraph: Vec<(u16, u32)>,
    run: Vec<(u16, u32)>,
}

/// Format changes: code and value
type Sprms = Vec<(u16, u32)>;

struct File {
    main: Vec<u8>,
    table: Vec<u8>,
    /// First character, last character, place in `main`, one byte per character
    pieces: Vec<(usize, usize, usize, bool)>,
    text: Vec<char>,
    fonts: Vec<String>,
    styles: Vec<Style>,
    default_font: usize,
    /// Start, end and format of paragraphs and characters by the place in `main`
    paragraphs: Vec<(usize, usize, u16, Sprms)>,
    runs: Vec<(usize, usize, Sprms)>,
}

impl File {
    /// A part of the table stream that is given at `at` in the header.
    fn part(&self, at: usize) -> &[u8] {
        let place = u32_at(&self.main, at).zip(u32_at(&self.main, at + 4));
        place
            .and_then(|(start, len)| {
                self.table
                    .get(start as usize..(start as usize).checked_add(len as usize)?)
            })
            .unwrap_or(&[])
    }

    fn read_pieces(&mut self) -> Option<()> {
        let clx = self.part(0x01A2).to_vec();
        let mut at = 0;
        while clx.get(at) == Some(&1) {
            at += 3 + usize::from(u16_at(&clx, at + 1)?);
        }
        let len = u32_at(&clx, at + 1)? as usize;
        let plc = clx.get(at + 5..at + 5 + len)?;
        let count = (len - 4) / 12;
        for i in 0..count {
            let from = u32_at(plc, i * 4)? as usize;
            let to = u32_at(plc, i * 4 + 4)? as usize;
            let place = u32_at(plc, (count + 1) * 4 + i * 8 + 2)?;
            let small = place & 0x4000_0000 != 0;
            let place = (place & 0x3FFF_FFFF) as usize;
            let place = if small { place / 2 } else { place };
            let size = if small { 1 } else { 2 };
            let bytes = self.main.get(place..place + to.checked_sub(from)? * size)?;
            if small {
                let text = encoding_rs::WINDOWS_1252
                    .decode_without_bom_handling(bytes)
                    .0;
                self.text.extend(text.chars());
            } else {
                // One unit for one position, so that the numbers of the file stay right
                let units = bytes
                    .as_chunks::<2>()
                    .0
                    .iter()
                    .map(|b| u16::from_le_bytes([b[0], b[1]]));
                self.text
                    .extend(units.map(|u| char::from_u32(u32::from(u)).unwrap_or('\u{fffd}')));
            }
            self.pieces.push((from, to, place, small));
        }
        Some(())
    }

    fn read_fonts(&mut self) {
        let data = self.part(0x0112).to_vec();
        let mut at = 4;
        while let Some(len) = data.get(at) {
            let end = at + 1 + usize::from(*len);
            let name = data.get(at + 40..end).unwrap_or(&[]);
            let units = name
                .as_chunks::<2>()
                .0
                .iter()
                .map(|b| u16::from_le_bytes([b[0], b[1]]));
            let units: Vec<u16> = units.take_while(|u| *u != 0).collect();
            self.fonts.push(String::from_utf16_lossy(&units));
            at = end;
        }
    }

    fn read_styles(&mut self) -> Option<()> {
        let data = self.part(0x00A2).to_vec();
        let head = usize::from(u16_at(&data, 0)?);
        let base_len = usize::from(u16_at(&data, 4)?);
        self.default_font = usize::from(u16_at(&data, 14)?);
        let mut at = 2 + head;
        while let Some(len) = u16_at(&data, at) {
            let std = data.get(at + 2..at + 2 + usize::from(len)).unwrap_or(&[]);
            at += 2 + usize::from(len);
            self.styles
                .push(Self::style(std, base_len).unwrap_or_default());
        }
        Some(())
    }

    fn style(std: &[u8], base_len: usize) -> Option<Style> {
        let second = u16_at(std, 2)?;
        let mut style = Style {
            number: u16_at(std, 0)? & 0x0FFF,
            kind: second & 0xF,
            base: second >> 4,
            ..Default::default()
        };
        let mut at = base_len + 2 + usize::from(u16_at(std, base_len)?) * 2 + 2;
        for i in 0..2 {
            let len = usize::from(u16_at(std, at)?);
            let part = std.get(at + 2..at + 2 + len)?;
            match (style.kind, i) {
                (1, 0) => style.paragraph = changes(part.get(2..)?),
                (1, 1) | (2, 0) => style.run = changes(part),
                _ => {}
            }
            at += 2 + len + len % 2;
        }
        Some(style)
    }

    /// Read the pages with formats. `extra` is the length of an entry.
    fn read_formats(&self, at: usize, extra: usize) -> Vec<(usize, usize, usize)> {
        let plc = self.part(at);
        let count = plc.len().saturating_sub(4) / 8;
        let mut out = Vec::new();
        for i in 0..count {
            let Some(page) = u32_at(plc, (count + 1) * 4 + i * 4) else {
                break;
            };
            let start = (page & 0x3F_FFFF) as usize * 512;
            let Some(page) = self.main.get(start..start + 512) else {
                break;
            };
            let runs = usize::from(page[511]);
            for r in 0..runs {
                let (Some(from), Some(to)) = (u32_at(page, r * 4), u32_at(page, r * 4 + 4)) else {
                    break;
                };
                let word = page.get((runs + 1) * 4 + r * extra).copied().unwrap_or(0);
                let place = if word == 0 {
                    0
                } else {
                    start + usize::from(word) * 2
                };
                out.push((from as usize, to as usize, place));
            }
        }
        out
    }

    fn read_all_formats(&mut self) {
        for (from, to, at) in self.read_formats(0x0102, 13) {
            let mut len = usize::from(self.main.get(at).copied().unwrap_or(0)) * 2;
            let mut start = at + 1;
            if len == 0 {
                len = usize::from(self.main.get(at + 1).copied().unwrap_or(0)) * 2 + 1;
                start += 1;
            }
            let data = self.main.get(start..start + len.saturating_sub(1));
            let data = data.filter(|_| at > 0).unwrap_or(&[]);
            let style = u16_at(data, 0).unwrap_or(0);
            let format = changes(data.get(2..).unwrap_or(&[]));
            self.paragraphs.push((from, to, style, format));
        }
        for (from, to, at) in self.read_formats(0x00FA, 1) {
            let len = usize::from(self.main.get(at).copied().unwrap_or(0));
            let data = self.main.get(at + 1..at + 1 + len).filter(|_| at > 0);
            self.runs.push((from, to, changes(data.unwrap_or(&[]))));
        }
        self.paragraphs.sort_by_key(|p| p.0);
        self.runs.sort_by_key(|r| r.0);
    }

    fn place(&self, cp: usize) -> usize {
        let piece = self.pieces.iter().find(|p| (p.0..p.1).contains(&cp));
        piece.map_or(0, |p| p.2 + (cp - p.0) * if p.3 { 1 } else { 2 })
    }

    /// The style and the format of the paragraph whose last character is `cp`.
    fn paragraph_at(&self, cp: usize) -> (u16, Vec<(u16, u32)>) {
        let place = self.place(cp);
        let i = self.paragraphs.partition_point(|p| p.0 <= place);
        match i.checked_sub(1).map(|i| &self.paragraphs[i]) {
            Some(p) if place < p.1 => {
                let mut all = Vec::new();
                for style in self.style_chain(p.2) {
                    all.extend(style.paragraph.iter().copied());
                }
                all.extend(p.3.iter().copied());
                (p.2, all)
            }
            _ => (0, Vec::new()),
        }
    }

    /// The style and those it is based on, the most general first.
    fn style_chain(&self, id: u16) -> Vec<&Style> {
        let mut out = Vec::new();
        let mut next = id;
        while let Some(style) = self
            .styles
            .get(usize::from(next))
            .filter(|_| out.len() < 12)
        {
            out.push(style);
            next = style.base;
        }
        out.reverse();
        out
    }

    fn run_at(&self, cp: usize, style: u16) -> WordRun {
        const COLORS: [&str; 17] = [
            "", "#000000", "#0000FF", "#00FFFF", "#00FF00", "#FF00FF", "#FF0000", "#FFFF00",
            "#FFFFFF", "#000080", "#008080", "#008000", "#800080", "#800000", "#808000", "#808080",
            "#C0C0C0",
        ];
        let place = self.place(cp);
        let i = self.runs.partition_point(|r| r.0 <= place);
        let own = i.checked_sub(1).map(|i| &self.runs[i]);
        let own = own.filter(|r| place < r.1).map_or(&[][..], |r| &r.2);
        let mut run = WordRun {
            font_family: self
                .fonts
                .get(self.default_font)
                .cloned()
                .unwrap_or_default(),
            font_size_pt: 10.0,
            ..Default::default()
        };
        let mut all: Vec<(u16, u32)> = Vec::new();
        for s in self.style_chain(style) {
            all.extend(s.run.iter().copied());
        }
        // A character style
        if let Some((_, id)) = own.iter().find(|c| c.0 == 0x4A30) {
            for s in self.style_chain(*id as u16) {
                all.extend(s.run.iter().copied());
            }
        }
        let from_styles = all.len();
        all.extend(own.iter().copied());
        let mut in_style = (false, false);
        for (i, (id, value)) in all.into_iter().enumerate() {
            if i == from_styles {
                in_style = (run.bold, run.italic);
            }
            // 128 is "as in the style", 129 the opposite
            let on = |style: bool| match value & 0xFF {
                0 => false,
                128 => style,
                129 => !style,
                _ => true,
            };
            match id {
                0x0835 => run.bold = on(in_style.0),
                0x0836 => run.italic = on(in_style.1),
                0x0837 => run.strike = on(false),
                0x083A => run.small_caps = on(false),
                0x083B => run.all_caps = on(false),
                0x083C => run.hidden = on(false),
                0x0800 => {
                    run.revision = if on(false) {
                        "del".into()
                    } else {
                        String::new()
                    }
                }
                0x0801 => {
                    run.revision = if on(false) {
                        "ins".into()
                    } else {
                        String::new()
                    }
                }
                0x2A3E => run.underline = value & 0xFF != 0,
                0x2A48 => (run.superscript, run.subscript) = (value & 0xFF == 1, value & 0xFF == 2),
                0x4A43 => run.font_size_pt = f64::from(value & 0xFFFF) / 2.0,
                0x4A4F => {
                    if let Some(name) = self.fonts.get((value & 0xFFFF) as usize) {
                        run.font_family = name.clone();
                    }
                }
                0x2A42 => {
                    run.color = COLORS
                        .get((value & 0xFF) as usize)
                        .copied()
                        .unwrap_or("")
                        .into()
                }
                0x6870 => {
                    let [r, g, b, auto] = value.to_le_bytes();
                    run.color = if auto == 0 {
                        format!("#{r:02X}{g:02X}{b:02X}")
                    } else {
                        String::new()
                    };
                }
                _ => {}
            }
        }
        run
    }

    fn paragraph_format(&self, style: u16, format: &[(u16, u32)]) -> WordParagraph {
        let mut p = WordParagraph::default();
        let number = self.styles.get(usize::from(style)).map_or(0, |s| s.number);
        if (1..=9).contains(&number) {
            p.style_id = format!("Heading{number}");
        }
        for (id, value) in format {
            let twips = i32::from(*value as u16 as i16);
            let positive = twips.max(0) as u32;
            match id {
                0x2403 | 0x2461 => {
                    let names = ["left", "center", "right", "both", "both"];
                    p.align = names
                        .get((value & 0xFF) as usize)
                        .copied()
                        .unwrap_or("left")
                        .into();
                }
                0x2407 => p.page_break_before = value & 0xFF != 0,
                0x2406 => p.keep_with_next = value & 0xFF != 0,
                0x840F | 0x845E => p.indent_twips = positive,
                0x840E | 0x845D => p.right_indent_twips = positive,
                0x8411 | 0x8460 => {
                    p.first_line_twips = positive;
                    p.hanging_twips = (-twips).max(0) as u32;
                }
                0xA413 => p.space_before_twips = positive,
                0xA414 => p.space_after_twips = positive,
                0x6412 => {
                    let multiple = value >> 16 != 0;
                    p.line_spacing_pct = if multiple { positive * 100 / 240 } else { 0 };
                    p.line_spacing_at_least_twips = if multiple { 0 } else { positive };
                    p.line_spacing_exact_twips = if multiple { 0 } else { (-twips).max(0) as u32 };
                }
                _ => {}
            }
        }
        p
    }

    /// The numbers at the start of a table of positions.
    fn positions(&self, at: usize, entry: usize) -> Vec<usize> {
        let plc = self.part(at);
        let count = plc.len().saturating_sub(4) / (4 + entry) + 1;
        (0..count)
            .filter_map(|i| u32_at(plc, i * 4))
            .map(|n| n as usize)
            .collect()
    }

    /// The text of a header or note.
    fn plain(&self, from: usize, to: usize, in_header: bool) -> String {
        let mut out = String::new();
        let mut fields: Vec<(String, bool)> = Vec::new();
        for c in self.text.get(from..to.min(self.text.len())).unwrap_or(&[]) {
            match c {
                '\u{13}' => fields.push((String::new(), false)),
                '\u{14}' => {
                    if let Some(f) = fields.last_mut() {
                        f.1 = true;
                        let kind = f.0.split_whitespace().next().unwrap_or("").to_uppercase();
                        if in_header && matches!(kind.as_str(), "PAGE" | "NUMPAGES") {
                            out.push_str(&format!("{{{kind}}}"));
                            f.1 = false;
                        }
                    }
                }
                '\u{15}' => {
                    fields.pop();
                }
                _ if fields.iter().any(|f| !f.1) => {
                    if let Some(f) = fields.last_mut() {
                        f.0.push(*c);
                    }
                }
                '\r' | '\u{7}' | '\u{b}' => out.push('\n'),
                '\t' => out.push('\t'),
                c if *c < ' ' => {}
                c => out.push(*c),
            }
        }
        out.trim_matches(['\n', ' ']).to_string()
    }
}

/// Read a .doc file.
pub fn read(path: &Path) -> Result<WordDocumentModel, String> {
    let f = std::fs::File::open(path).map_err(|e| format!("Cannot open .doc: {e}"))?;
    let mut comp = cfb::CompoundFile::open(f).map_err(|e| format!("Invalid CFB .doc: {e}"))?;
    let mut stream = |name: &str| -> Result<Vec<u8>, String> {
        let mut data = Vec::new();
        let mut s = comp
            .open_stream(name)
            .map_err(|e| format!("Missing {name}: {e}"))?;
        s.read_to_end(&mut data).map_err(|e| e.to_string())?;
        Ok(data)
    };
    let main = stream("WordDocument")?;
    let flags = u16_at(&main, 0x0A).unwrap_or(0);
    if u16_at(&main, 0) != Some(0xA5EC) || u16_at(&main, 2).unwrap_or(0) < 0xC1 {
        return Err("This .doc file is from a version before Word 97".into());
    }
    if flags & 0x0100 != 0 {
        return Err("This .doc file has a password".into());
    }
    let table = stream(if flags & 0x0200 != 0 {
        "1Table"
    } else {
        "0Table"
    })?;
    let mut file = File {
        main,
        table,
        pieces: Vec::new(),
        text: Vec::new(),
        fonts: Vec::new(),
        styles: Vec::new(),
        default_font: 0,
        paragraphs: Vec::new(),
        runs: Vec::new(),
    };
    file.read_pieces().ok_or("The .doc file is damaged")?;
    file.read_fonts();
    let _ = file.read_styles();
    file.read_all_formats();
    Ok(convert(&file))
}

/// The table being read.
#[derive(Default)]
struct Rows {
    rows: Vec<Vec<WordTableCell>>,
    cells: Vec<WordTableCell>,
    blocks: Vec<WordBlock>,
}

fn convert(file: &File) -> WordDocumentModel {
    let mut doc = WordDocumentModel::default();
    let length = |at: usize| u32_at(&file.main, at).unwrap_or(0) as usize;
    let (body, notes, heads) = (length(0x4C), length(0x50), length(0x54));
    let (comments, ends) = (length(0x5C), length(0x60));
    let foot_marks = file.positions(0x00AA, 2);
    let end_marks = file.positions(0x020A, 2);

    let mut table = Rows::default();
    let mut runs: Vec<WordRun> = Vec::new();
    let mut fields: Vec<(String, bool, String)> = Vec::new();
    let mut start = 0;
    let mut page_break = false;
    let end = body.min(file.text.len());
    for cp in 0..end {
        let c = file.text[cp];
        if !matches!(c, '\r' | '\u{7}' | '\u{c}') && cp + 1 < end {
            continue;
        }
        let (style, format) = file.paragraph_at(cp);
        let flag = |id: u16| {
            format
                .iter()
                .rev()
                .find(|c| c.0 == id)
                .is_some_and(|c| c.1 & 0xFF != 0)
        };
        let mut p = file.paragraph_format(style, &format);
        let mut high = None;
        for i in start..=cp {
            let c = file.text[i];
            let shown = !fields.iter().any(|f| !f.1);
            let c = match c {
                '\u{13}' => {
                    fields.push((String::new(), false, String::new()));
                    continue;
                }
                '\u{14}' => {
                    if let Some(f) = fields.last_mut() {
                        f.1 = true;
                        let mut quoted = f.0.split('"');
                        if f.0.trim_start().to_uppercase().starts_with("HYPERLINK") {
                            let place = if f.0.contains("\\l") { "#" } else { "" };
                            f.2 = quoted
                                .nth(1)
                                .map_or(String::new(), |url| format!("{place}{url}"));
                        }
                    }
                    continue;
                }
                '\u{15}' => {
                    fields.pop();
                    continue;
                }
                _ if !shown => {
                    if let Some(f) = fields.last_mut() {
                        f.0.push(c);
                    }
                    continue;
                }
                '\u{2}' => {
                    let foot = foot_marks.iter().position(|m| *m == i);
                    let end = end_marks.iter().position(|m| *m == i);
                    runs.push(WordRun {
                        footnote_ref: foot.map_or(0, |n| n as u32 + 1),
                        endnote_ref: end.map_or(0, |n| n as u32 + 1),
                        ..Default::default()
                    });
                    high = None;
                    continue;
                }
                '\u{b}' => '\n',
                '\u{1e}' => '\u{2011}',
                '\u{1f}' => '\u{ad}',
                '\t' => '\t',
                c if c < ' ' => continue,
                c => c,
            };
            if c == '\u{fffd}' {
                // Half of a letter beyond 16 bits
                let at = file.place(i);
                let half = u16_at(&file.main, at).unwrap_or(0);
                match high.take() {
                    None => high = Some(half),
                    Some(h) => {
                        let full = char::decode_utf16([h, half]).next().and_then(Result::ok);
                        if let (Some(full), Some(run)) = (full, runs.last_mut()) {
                            run.text.push(full);
                        }
                    }
                }
                continue;
            }
            let mut run = file.run_at(i, style);
            run.hyperlink = fields.last().map(|f| f.2.clone()).unwrap_or_default();
            match runs.last_mut() {
                Some(last) if is_same(last, &run) => last.text.push(c),
                _ => {
                    run.text.push(c);
                    runs.push(run);
                }
            }
        }
        start = cp + 1;
        p.runs = std::mem::take(&mut runs);
        if p.runs.is_empty() {
            p.runs.push(file.run_at(cp, style));
        }
        p.page_break_before |= std::mem::take(&mut page_break);
        page_break = c == '\u{c}';
        if flag(0x2416) || c == '\u{7}' {
            if flag(0x2417) {
                let mut cells = std::mem::take(&mut table.cells);
                if cells.is_empty() {
                    cells.push(WordTableCell::default());
                }
                table.rows.push(cells);
                continue;
            }
            table.blocks.push(WordBlock::Paragraph(p));
            if c == '\u{7}' {
                let blocks = std::mem::take(&mut table.blocks);
                table.cells.push(WordTableCell {
                    text: crate::word_ooxml::blocks_text(&blocks),
                    blocks,
                    ..Default::default()
                });
            }
            continue;
        }
        end_table(&mut table, &mut doc);
        doc.blocks.push(WordBlock::Paragraph(p));
    }
    end_table(&mut table, &mut doc);

    let foot_text = file.positions(0x00B2, 0);
    for (i, w) in foot_text
        .windows(2)
        .take(foot_marks.len().saturating_sub(1))
        .enumerate()
    {
        doc.footnotes.push(WordFootnote {
            id: i as u32 + 1,
            text: file.plain(body + w[0], body + w[1], false),
            ..Default::default()
        });
    }
    let end_text = file.positions(0x0212, 0);
    let first = body + notes + heads + length(0x58) + comments;
    if ends > 0 {
        for (i, w) in end_text
            .windows(2)
            .take(end_marks.len().saturating_sub(1))
            .enumerate()
        {
            doc.endnotes.push(WordEndnote {
                id: i as u32 + 1,
                text: file.plain(first + w[0], first + w[1], false),
                ..Default::default()
            });
        }
    }
    // Six texts for each section, after six for the notes
    let stories = file.positions(0x00F2, 0);
    let story = |n: usize| match (stories.get(n), stories.get(n + 1)) {
        (Some(a), Some(b)) => file.plain(body + notes + a, body + notes + b, true),
        _ => String::new(),
    };
    (doc.even_header_text, doc.header_text) = (story(6), story(7));
    (doc.even_footer_text, doc.footer_text) = (story(8), story(9));
    (doc.first_header_text, doc.first_footer_text) = (story(10), story(11));
    doc.different_first_page =
        !(doc.first_header_text.is_empty() && doc.first_footer_text.is_empty());
    if doc.blocks.is_empty() {
        doc.blocks
            .push(WordBlock::Paragraph(WordParagraph::default()));
    }
    doc
}

fn is_same(a: &WordRun, b: &WordRun) -> bool {
    let bare = |r: &WordRun| WordRun {
        text: String::new(),
        ..r.clone()
    };
    bare(a) == bare(b)
}

fn end_table(table: &mut Rows, doc: &mut WordDocumentModel) {
    if !table.blocks.is_empty() {
        // Text without the end of its cell, in a damaged file
        doc.blocks.append(&mut table.blocks);
    }
    if !table.cells.is_empty() {
        let cells = std::mem::take(&mut table.cells);
        table.rows.push(cells);
    }
    if !table.rows.is_empty() {
        doc.blocks.push(WordBlock::Table(WordTable {
            rows: std::mem::take(&mut table.rows),
            ..Default::default()
        }));
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::Write;

    #[test]
    fn short_cells_stay_and_field_codes_do_not_show() {
        let text = "Xem \u{13} HYPERLINK \"https://x.vn\" \u{14}đây\u{15}\r12\u{7}Mực\u{7}";
        let units: Vec<u16> = text.encode_utf16().collect();
        let mut main = vec![0u8; 1024];
        main[..2].copy_from_slice(&0xA5ECu16.to_le_bytes());
        main[2..4].copy_from_slice(&0xC1u16.to_le_bytes());
        main[0x4C..0x50].copy_from_slice(&(units.len() as u32).to_le_bytes());
        main.extend(units.iter().flat_map(|u| u.to_le_bytes()));
        // One piece: characters 0 to the end, 16 bits each, at 1024
        let mut table = vec![2, 16, 0, 0, 0];
        table.extend(0u32.to_le_bytes());
        table.extend((units.len() as u32).to_le_bytes());
        table.extend([0, 0]);
        table.extend(1024u32.to_le_bytes());
        table.extend([0, 0]);
        main[0x01A6..0x01AA].copy_from_slice(&(table.len() as u32).to_le_bytes());

        let path = std::env::temp_dir().join(format!("hms_word_doc_{}.doc", std::process::id()));
        let mut file = cfb::create(&path).unwrap();
        for (name, data) in [("WordDocument", &main), ("0Table", &table)] {
            file.create_stream(name).unwrap().write_all(data).unwrap();
        }
        drop(file);
        let doc = read(&path);
        let _ = std::fs::remove_file(&path);
        let doc = doc.unwrap();
        let WordBlock::Paragraph(p) = &doc.blocks[0] else {
            panic!()
        };
        assert_eq!(crate::word_ooxml::blocks_text(&doc.blocks[..1]), "Xem đây");
        assert_eq!(p.runs[1].hyperlink, "https://x.vn");
        let WordBlock::Table(t) = &doc.blocks[1] else {
            panic!()
        };
        let cells: Vec<&str> = t.rows[0].iter().map(|c| c.text.as_str()).collect();
        assert_eq!(cells, ["12", "Mực"]);
    }
}
