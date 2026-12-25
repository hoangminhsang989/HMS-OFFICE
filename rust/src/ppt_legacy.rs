//! Text of PowerPoint 97-2003 files (`.ppt`): the slides in their order, with the text of each
//! shape in its place and the notes. Pictures, tables and the design are not read.

use std::collections::HashMap;
use std::io::{Read, Seek};

use crate::ppt_inherit::clean;
use crate::ppt_ooxml::{PptDeckModel, PptElement, PptSlide};

const DOCUMENT: u16 = 1000;
const DOCUMENT_ATOM: u16 = 1001;
const NOTES: u16 = 1008;
const NOTES_ATOM: u16 = 1009;
const SLIDE: u16 = 1006;
const SLIDE_PERSIST: u16 = 1011;
const OUTLINE_REF: u16 = 3998;
const TEXT_HEADER: u16 = 3999;
const TEXT_CHARS: u16 = 4000;
const TEXT_BYTES: u16 = 4008;
const TEXT_LIST: u16 = 4080;
const USER_EDIT: u16 = 4085;
const PERSIST_DIRECTORY: u16 = 6002;
const GROUP: u16 = 0xF003;
const SHAPE: u16 = 0xF004;
const GROUP_AREA: u16 = 0xF009;
const CLIENT_TEXT: u16 = 0xF00D;
const CHILD_ANCHOR: u16 = 0xF00F;
const CLIENT_ANCHOR: u16 = 0xF010;

const NOTES_TEXT: u32 = 2;
/// Groups in groups; only damaged files have more
const MAX_DEPTH: usize = 64;
/// Position units for one point
const UNITS: f64 = 8.0;

struct Record<'a> {
    instance: u16,
    kind: u16,
    container: bool,
    data: &'a [u8],
}

fn u16_at(data: &[u8], at: usize) -> Option<u16> {
    Some(u16::from_le_bytes(
        data.get(at..at.checked_add(2)?)?.try_into().ok()?,
    ))
}

fn u32_at(data: &[u8], at: usize) -> Option<u32> {
    Some(u32::from_le_bytes(
        data.get(at..at.checked_add(4)?)?.try_into().ok()?,
    ))
}

fn record(data: &[u8], at: usize) -> Option<Record<'_>> {
    let head = u16_at(data, at)?;
    let len = u32_at(data, at.checked_add(4)?)? as usize;
    let start = at.checked_add(8)?;
    Some(Record {
        instance: head >> 4,
        kind: u16_at(data, at + 2)?,
        container: head & 0xF == 0xF,
        data: data.get(start..start.checked_add(len)?)?,
    })
}

fn records(data: &[u8]) -> Vec<Record<'_>> {
    let mut out = Vec::new();
    let mut at = 0;
    while let Some(r) = record(data, at) {
        at += 8 + r.data.len();
        out.push(r);
    }
    out
}

fn text_of(r: &Record) -> Option<String> {
    let text: String = match r.kind {
        TEXT_CHARS => {
            let units: Vec<u16> = r
                .data
                .as_chunks::<2>()
                .0
                .iter()
                .map(|c| u16::from_le_bytes([c[0], c[1]]))
                .collect();
            String::from_utf16_lossy(&units)
        }
        TEXT_BYTES => r.data.iter().map(|b| *b as char).collect(),
        _ => return None,
    };
    Some(clean(&text.replace('\r', "\n")))
}

/// Kind and text of each text in a list of records.
fn texts(all: &[Record]) -> Vec<(u32, String)> {
    let mut out: Vec<(u32, String)> = Vec::new();
    for r in all {
        if r.kind == TEXT_HEADER {
            out.push((u32_at(r.data, 0).unwrap_or(4), String::new()));
        } else if let (Some(text), Some(last)) = (text_of(r), out.last_mut()) {
            last.1 = text;
        }
    }
    out
}

/// One slide or notes page in the lists of the document.
struct Page {
    persist: u32,
    id: u32,
    texts: Vec<(u32, String)>,
}

fn pages(document: &[u8], instance: u16) -> Vec<Page> {
    let mut out = Vec::new();
    for list in records(document) {
        if list.kind != TEXT_LIST || list.instance != instance {
            continue;
        }
        let all = records(list.data);
        let starts: Vec<usize> = (0..all.len())
            .filter(|i| all[*i].kind == SLIDE_PERSIST)
            .collect();
        for (n, from) in starts.iter().enumerate() {
            let to = starts.get(n + 1).copied().unwrap_or(all.len());
            out.push(Page {
                persist: u32_at(all[*from].data, 0).unwrap_or(0),
                id: u32_at(all[*from].data, 12).unwrap_or(0),
                texts: texts(&all[from + 1..to]),
            });
        }
    }
    out
}

struct Shape {
    kind: u32,
    text: String,
    /// Left, top, width and height in points
    place: Option<[f64; 4]>,
}

type Rect = [f64; 4];

/// The shapes with text in the order of the file. `group` has the area that a group uses for its
/// shapes and the place of that area on the slide.
fn shapes(
    data: &[u8],
    outline: &[(u32, String)],
    group: Option<(Rect, Rect)>,
    depth: usize,
) -> Vec<Shape> {
    let mut out = Vec::new();
    if depth > MAX_DEPTH {
        return out;
    }
    for r in records(data) {
        if r.kind == SHAPE {
            out.extend(shape(r.data, outline, group));
        } else if r.kind == GROUP {
            let first = records(r.data);
            let first = first.first().map_or(&[][..], |first| first.data);
            let own = records(first);
            let area = own.iter().find(|r| r.kind == GROUP_AREA);
            let area = area.and_then(|r| numbers(r.data, [0, 4, 8, 12]));
            out.extend(shapes(
                r.data,
                outline,
                area.zip(place(&own, group)),
                depth + 1,
            ));
        } else if r.container {
            out.extend(shapes(r.data, outline, group, depth + 1));
        }
    }
    out
}

fn shape(data: &[u8], outline: &[(u32, String)], group: Option<(Rect, Rect)>) -> Option<Shape> {
    let parts = records(data);
    let inside = records(parts.iter().find(|r| r.kind == CLIENT_TEXT)?.data);
    let linked = inside.iter().find(|r| r.kind == OUTLINE_REF);
    let linked = linked.and_then(|r| outline.get(u32_at(r.data, 0)? as usize).cloned());
    let (kind, text) = linked.or_else(|| texts(&inside).into_iter().next())?;
    let place = place(&parts, group);
    let place = place.map(|[left, top, right, bottom]| {
        [left, top, right - left, bottom - top].map(|v| v / UNITS)
    });
    Some(Shape { kind, text, place })
}

/// Left, top, right and bottom from numbers at these offsets.
fn numbers(data: &[u8], at: [usize; 4]) -> Option<Rect> {
    let [a, b, c, d] = at.map(|at| u32_at(data, at).map(|v| f64::from(v as i32)));
    Some([a?, b?, c?, d?])
}

fn place(shape: &[Record], group: Option<(Rect, Rect)>) -> Option<Rect> {
    let find = |kind| shape.iter().find(|r| r.kind == kind).map(|r| r.data);
    let found = if let Some(data) = find(CLIENT_ANCHOR) {
        if data.len() >= 16 {
            numbers(data, [4, 0, 8, 12])?
        } else {
            let [a, b, c, d] = [2, 0, 4, 6].map(|at| u16_at(data, at).map(|v| f64::from(v as i16)));
            [a?, b?, c?, d?]
        }
    } else {
        let [left, top, right, bottom] = numbers(find(CHILD_ANCHOR)?, [0, 4, 8, 12])?;
        let (area, on) = group?;
        let x = |v: f64| on[0] + (v - area[0]) / (area[2] - area[0]) * (on[2] - on[0]);
        let y = |v: f64| on[1] + (v - area[1]) / (area[3] - area[1]) * (on[3] - on[1]);
        [x(left), y(top), x(right), y(bottom)]
    };
    let good = found.iter().all(|v| v.is_finite()) && found[2] > found[0] && found[3] > found[1];
    good.then_some(found)
}

/// Where each part of the presentation is. Later savings are at the end and count first.
fn directory(stream: &[u8], edit: usize) -> Option<(HashMap<u32, usize>, u32)> {
    let mut places = HashMap::new();
    let mut document = None;
    let mut at = edit;
    for _ in 0..10_000 {
        let edit = record(stream, at).filter(|r| r.kind == USER_EDIT)?;
        let list = u32_at(edit.data, 12)? as usize;
        document = document.or(u32_at(edit.data, 16));
        let list = record(stream, list).filter(|r| r.kind == PERSIST_DIRECTORY)?;
        let mut pos = 0;
        while let Some(head) = u32_at(list.data, pos) {
            pos += 4;
            for i in 0..head >> 20 {
                let offset = u32_at(list.data, pos)? as usize;
                pos += 4;
                places.entry((head & 0xF_FFFF) + i).or_insert(offset);
            }
        }
        at = u32_at(edit.data, 8)? as usize;
        if at == 0 {
            break;
        }
    }
    Some((places, document?))
}

fn read_stream<F: Read + Seek>(file: &mut cfb::CompoundFile<F>, name: &str) -> Option<Vec<u8>> {
    let mut data = Vec::new();
    let mut stream = file.open_stream(format!("/{name}")).ok()?;
    stream.read_to_end(&mut data).ok()?;
    Some(data)
}

pub fn read<F: Read + Seek>(file: F) -> Result<PptDeckModel, String> {
    let mut file = cfb::CompoundFile::open(file).map_err(|e| format!("Invalid CFB .ppt: {e}"))?;
    let stream = read_stream(&mut file, "PowerPoint Document")
        .ok_or("Missing PowerPoint Document stream")?;
    let user = read_stream(&mut file, "Current User").ok_or("Missing Current User stream")?;
    if u32_at(&user, 12) == Some(0xF3D1_C4DF) {
        return Err("The .ppt file has a password".into());
    }
    let damaged = "The .ppt file is damaged";
    let edit = u32_at(&user, 16).ok_or(damaged)? as usize;
    let (places, document) = directory(&stream, edit).ok_or(damaged)?;
    let part = |id: u32, kind: u16| {
        let part = record(&stream, *places.get(&id)?)?;
        (part.kind == kind).then_some(part.data)
    };
    let document = part(document, DOCUMENT).ok_or(damaged)?;

    let mut deck = PptDeckModel {
        slides: Vec::new(),
        slide_width_pt: 720.0,
        slide_height_pt: 540.0,
        ..Default::default()
    };
    let head = records(document);
    if let Some(head) = head.iter().find(|r| r.kind == DOCUMENT_ATOM) {
        let size = |at| u32_at(head.data, at).map_or(0.0, |v| f64::from(v) / UNITS);
        if size(0) > 50.0 && size(4) > 50.0 {
            (deck.slide_width_pt, deck.slide_height_pt) = (size(0), size(4));
        }
    }

    let mut notes: HashMap<u32, String> = HashMap::new();
    for page in pages(document, 2) {
        let Some(data) = part(page.persist, NOTES) else {
            continue;
        };
        let own = records(data);
        let slide = own.iter().find(|r| r.kind == NOTES_ATOM);
        if let Some(slide) = slide.and_then(|r| u32_at(r.data, 0)) {
            let text = shapes(data, &page.texts, None, 0);
            let text = text.into_iter().find(|s| s.kind == NOTES_TEXT);
            notes.insert(slide, text.map_or_else(String::new, |s| s.text));
        }
    }
    for page in pages(document, 0) {
        let found =
            part(page.persist, SLIDE).map_or_else(Vec::new, |d| shapes(d, &page.texts, None, 0));
        let mut slide = PptSlide {
            layout_type: "blank".into(),
            notes: notes.remove(&page.id).unwrap_or_default(),
            ..Default::default()
        };
        let mut below = 20.0;
        for shape in found {
            // A star stands for the date or the number of the slide
            if matches!(shape.text.trim(), "" | "*") {
                continue;
            }
            let title = matches!(shape.kind, 0 | 6);
            let lines = shape.text.split('\n').count() as f64;
            let width = deck.slide_width_pt - 80.0;
            let place = shape.place.unwrap_or([40.0, below, width, 30.0 * lines]);
            below = place[1] + place[3] + 10.0;
            slide.elements.push(PptElement {
                id: format!("el_{}_{}", deck.slides.len() + 1, slide.elements.len() + 1),
                kind: "textbox".into(),
                text: shape.text,
                x_pt: place[0],
                y_pt: place[1],
                w_pt: place[2],
                h_pt: place[3],
                font_size_pt: size(title, lines, place[3]),
                bold: title,
                align: if title { "center" } else { "left" }.into(),
                fill_color: String::new(),
                stroke_color: String::new(),
                ..Default::default()
            });
        }
        deck.slides.push(slide);
    }
    if deck.slides.is_empty() {
        return Err("The .ppt file has no slides".into());
    }
    Ok(deck)
}

/// A font size with which the lines fit into the height.
fn size(title: bool, lines: f64, height: f64) -> f64 {
    let wanted = if title { 32.0 } else { 20.0 };
    (height / lines / 1.25).clamp(10.0, wanted).round()
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::{Cursor, Write};

    fn atom(instance: u16, kind: u16, data: &[u8]) -> Vec<u8> {
        put(instance << 4, kind, data)
    }

    fn list(instance: u16, kind: u16, parts: &[Vec<u8>]) -> Vec<u8> {
        put(instance << 4 | 0xF, kind, &parts.concat())
    }

    fn put(head: u16, kind: u16, data: &[u8]) -> Vec<u8> {
        let mut out = head.to_le_bytes().to_vec();
        out.extend(kind.to_le_bytes());
        out.extend((data.len() as u32).to_le_bytes());
        out.extend(data);
        out
    }

    fn words(all: &[u32]) -> Vec<u8> {
        all.iter().flat_map(|n| n.to_le_bytes()).collect()
    }

    fn chars(text: &str) -> Vec<u8> {
        let data: Vec<u8> = text.encode_utf16().flat_map(u16::to_le_bytes).collect();
        atom(0, TEXT_CHARS, &data)
    }

    fn text_shape(place: [i16; 4], inside: &[Vec<u8>]) -> Vec<u8> {
        let place: Vec<u8> = place.iter().flat_map(|v| v.to_le_bytes()).collect();
        let text = list(0, CLIENT_TEXT, inside);
        list(0, SHAPE, &[atom(0, CLIENT_ANCHOR, &place), text])
    }

    #[test]
    fn slides_have_their_own_text_and_notes() {
        let header = |kind| atom(0, TEXT_HEADER, &words(&[kind]));
        let persist = |part, id| atom(0, SLIDE_PERSIST, &words(&[part, 0, 0, id, 0]));
        let slides = list(
            0,
            TEXT_LIST,
            &[
                persist(2, 256),
                header(0),
                chars("Kế hoa\u{323}ch 你好\u{b}2027"),
                persist(3, 257),
            ],
        );
        let pages = list(2, TEXT_LIST, &[persist(4, 256)]);
        let size = atom(0, DOCUMENT_ATOM, &words(&[7680, 4320]));
        let document = list(0, DOCUMENT, &[size, slides, pages]);
        let linked = atom(0, OUTLINE_REF, &words(&[0]));
        let first = text_shape([80, 160, 1760, 480], &[linked]);
        let bytes = atom(0, TEXT_BYTES, b"Caf\xe9\rhai");
        let second = text_shape([0, 0, 800, 800], &[header(4), bytes]);
        // A cell of a table: the group is twice as large on the slide as in its own numbers
        let frame: Vec<u8> = [800i16, 800, 1600, 1600]
            .iter()
            .flat_map(|v| v.to_le_bytes())
            .collect();
        let area = list(
            0,
            SHAPE,
            &[
                atom(0, GROUP_AREA, &words(&[0, 0, 400, 400])),
                atom(0, CLIENT_ANCHOR, &frame),
            ],
        );
        let text = list(0, CLIENT_TEXT, &[header(4), chars("Ô")]);
        let cell = atom(0, CHILD_ANCHOR, &words(&[200, 0, 400, 100]));
        let table = list(0, GROUP, &[area, list(0, SHAPE, &[cell, text])]);
        let number = text_shape([0, 0, 80, 80], &[header(4), chars("*")]);
        let note = text_shape([0, 0, 800, 800], &[header(2), chars("Nói chậm")]);
        let parts = [
            document,
            list(0, SLIDE, &[first, number]),
            list(0, SLIDE, &[second, table]),
            list(0, NOTES, &[atom(0, NOTES_ATOM, &words(&[256])), note]),
        ];
        // An old text that is no longer used
        let mut stream = chars("Old text of the master");
        let mut entry = vec![1 | 4 << 20];
        for part in &parts {
            entry.push(stream.len() as u32);
            stream.extend(part);
        }
        let directory = stream.len() as u32;
        stream.extend(atom(0, PERSIST_DIRECTORY, &words(&entry)));
        let edit = stream.len() as u32;
        let last = words(&[0, 0, 0, directory, 1, 0, 0]);
        stream.extend(atom(0, USER_EDIT, &last));

        let mut file = cfb::CompoundFile::create(Cursor::new(Vec::new())).unwrap();
        let mut put = |name: &str, data: &[u8]| {
            file.create_stream(name).unwrap().write_all(data).unwrap();
        };
        put("/PowerPoint Document", &stream);
        put("/Current User", &words(&[0, 0, 20, 0xE391_C05F, edit]));
        file.flush().unwrap();
        let mut data = file.into_inner();
        data.set_position(0);

        let deck = read(data).unwrap();
        assert_eq!((deck.slide_width_pt, deck.slide_height_pt), (960.0, 540.0));
        assert_eq!(deck.slides.len(), 2);
        let first = &deck.slides[0].elements;
        assert_eq!(first.len(), 1);
        assert_eq!(first[0].text, "Kế hoa\u{323}ch 你好\n2027");
        assert_eq!((first[0].x_pt, first[0].y_pt), (20.0, 10.0));
        assert_eq!(deck.slides[0].notes, "Nói chậm");
        let second = &deck.slides[1].elements;
        assert_eq!(second[0].text, "Café\nhai");
        let cell = [
            second[1].x_pt,
            second[1].y_pt,
            second[1].w_pt,
            second[1].h_pt,
        ];
        assert_eq!(
            (second[1].text.as_str(), cell),
            ("Ô", [150.0, 100.0, 50.0, 25.0])
        );
    }
}
