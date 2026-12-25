//! Saving a Word file without losing what the editor cannot show.
//!
//! The editor knows only a part of what a file can hold. When a file is opened, each paragraph and
//! table gets the number of its place in the file ([`number_blocks`]). When it is saved, [`merge`]
//! starts from the original package. Blocks and parts that did not change since the file was opened
//! are taken over as they are, and in a changed paragraph only the changed text is replaced.

use std::collections::{HashMap, HashSet};
use std::io::{Cursor, Read, Write};

use quick_xml::events::BytesStart;
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipArchive, ZipWriter};

use crate::word_ooxml::{
    self as ooxml, WordBlock, WordDocumentModel, WordParagraph, WordRun, WordTable, NEW_LIST,
};
use crate::word_styles::{sort_props, Styles};
use crate::xml_util::{escape, parse_attr, Item, Node};

const SRC: &str = "hms:src";
const DOCUMENT: &str = "word/document.xml";
const REL_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

// ---------------------------------------------------------------------------------------------
// Numbers of the blocks

/// Number all paragraphs and tables from 1, and all table cells from 0, in the order of the file.
pub fn number_blocks(document: &mut Node) {
    fn walk(node: &mut Node, src: &mut u32, cell: &mut u32) {
        for kid in node.nodes_mut() {
            match kid.name.as_str() {
                "w:p" | "w:tbl" => {
                    *src += 1;
                    let n = src.to_string();
                    kid.set_attr(SRC, &n);
                    if kid.name == "w:tbl" {
                        walk(kid, src, cell);
                    }
                }
                "w:tc" => {
                    let n = cell.to_string();
                    kid.set_attr("hms:cellNo", &n);
                    *cell += 1;
                    walk(kid, src, cell);
                }
                "mc:AlternateContent" => {}
                _ => walk(kid, src, cell),
            }
        }
    }
    walk(document, &mut 0, &mut 0);
}

/// The table cells in the order of their numbers.
pub fn cells(document: &Node) -> Vec<&Node> {
    fn walk<'a>(node: &'a Node, out: &mut Vec<&'a Node>) {
        for kid in node.nodes() {
            if matches!(kid.name.as_str(), "w:p" | "mc:AlternateContent") {
                continue;
            }
            if kid.name == "w:tc" {
                out.push(kid);
            }
            walk(kid, out);
        }
    }
    let mut out = Vec::new();
    walk(document, &mut out);
    out
}

/// The number that an element got, or 0.
pub fn src_of(e: &BytesStart<'_>) -> u32 {
    parse_attr(e, "src")
        .and_then(|v| v.parse().ok())
        .unwrap_or(0)
}

fn node_src(n: &Node) -> u32 {
    n.attr(SRC).and_then(|v| v.parse().ok()).unwrap_or(0)
}

// ---------------------------------------------------------------------------------------------
// Lists

const LEVELS: [(&str, &str); 4] = [
    ("decimal", "%1."),
    ("lowerLetter", "%2."),
    ("lowerRoman", "%3."),
    ("decimal", "(%4)"),
];

#[derive(Clone)]
struct Level {
    format: String,
    text: String,
    start: u32,
}

/// The list definitions of a file: format of each level by `w:numId`.
pub struct Numbering {
    lists: HashMap<u32, Vec<Level>>,
}

impl Numbering {
    pub fn parse(xml: &str) -> Option<Self> {
        let root = Node::parse(xml)?;
        let id = |n: &Node, a: &str| n.attr(a).and_then(|v| v.parse::<u32>().ok());
        let val =
            |n: &Node, tag: &str| n.child(tag).and_then(|c| c.attr("w:val")).map(String::from);
        let level = |n: &Node| Level {
            format: val(n, "w:numFmt").unwrap_or_else(|| "decimal".into()),
            text: val(n, "w:lvlText").unwrap_or_default(),
            start: val(n, "w:start").and_then(|v| v.parse().ok()).unwrap_or(0),
        };
        let empty = || Level {
            format: "none".into(),
            text: String::new(),
            start: 0,
        };
        let abstracts: Vec<&Node> = root.nodes().filter(|n| n.name == "w:abstractNum").collect();
        let mut lists = HashMap::new();
        for num in root.nodes().filter(|n| n.name == "w:num") {
            let wanted = num
                .child("w:abstractNumId")
                .and_then(|n| n.attr("w:val"))
                .unwrap_or("");
            let mut def = abstracts
                .iter()
                .find(|a| a.attr("w:abstractNumId") == Some(wanted));
            // A list style keeps its levels in another definition
            if let Some(link) = def.and_then(|d| val(d, "w:numStyleLink")) {
                def = abstracts
                    .iter()
                    .find(|a| val(a, "w:styleLink").as_deref() == Some(link.as_str()))
                    .or(def);
            }
            let (Some(num_id), Some(def)) = (id(num, "w:numId"), def) else {
                continue;
            };
            let mut levels = vec![empty(); 9];
            for lvl in def.nodes().filter(|n| n.name == "w:lvl") {
                if let Some(slot) = id(lvl, "w:ilvl").and_then(|i| levels.get_mut(i as usize)) {
                    *slot = level(lvl);
                }
            }
            for over in num.nodes().filter(|n| n.name == "w:lvlOverride") {
                if let Some(slot) = id(over, "w:ilvl").and_then(|i| levels.get_mut(i as usize)) {
                    if let Some(lvl) = over.child("w:lvl") {
                        *slot = level(lvl);
                    }
                    if let Some(start) = val(over, "w:startOverride").and_then(|v| v.parse().ok()) {
                        slot.start = start;
                    }
                }
            }
            lists.insert(num_id, levels);
        }
        Some(Self { lists })
    }

    /// Fill in how the number of `p` looks.
    pub fn describe(&self, p: &mut WordParagraph) {
        if p.list_id == 0 {
            return;
        }
        let i = usize::from(p.list_level.min(3));
        let level = self.lists.get(&p.list_id).map(|l| &l[i]);
        let Some(level) = level.filter(|l| l.format != "none") else {
            p.list_kind.clear();
            p.list_id = 0;
            return;
        };
        if level.format == "bullet" {
            p.list_kind = "bullet".into();
            return;
        }
        p.list_kind = "numbered".into();
        if level.format != LEVELS[i].0 {
            p.list_fmt = level.format.clone();
        }
        if level.text != LEVELS[i].1 {
            p.list_text = level.text.clone();
        }
        if level.start != 1 {
            p.list_start = level.start.max(1);
        }
    }
}

/// Give each numbered list its own `w:num`, so that it starts at its own first number.
/// Returns the part and the `w:numId` for each list of the model.
pub fn write_numbering(paragraphs: &[&WordParagraph], usual: &str) -> (String, HashMap<u32, u32>) {
    let mut lists: Vec<(u32, HashMap<usize, &WordParagraph>)> = Vec::new();
    let mut ids = HashMap::new();
    for p in paragraphs.iter().filter(|p| p.list_id > 0) {
        if p.list_kind == "bullet" {
            ids.entry(p.list_id).or_insert(1);
        } else if p.list_kind == "numbered" {
            let i = lists.iter().position(|(id, _)| *id == p.list_id);
            let i = i.unwrap_or_else(|| {
                lists.push((p.list_id, HashMap::new()));
                lists.len() - 1
            });
            lists[i]
                .1
                .entry(usize::from(p.list_level.min(3)))
                .or_insert(p);
        }
    }
    let (mut definitions, mut nums) = (String::new(), String::new());
    let mut usual_is_free = true;
    let mut next = 3;
    for (id, levels) in lists {
        let own = |p: &&WordParagraph| {
            !p.list_fmt.is_empty() || !p.list_text.is_empty() || p.list_start > 1
        };
        if !levels.values().any(own) && usual_is_free {
            usual_is_free = false;
            ids.insert(id, 2);
            continue;
        }
        ids.insert(id, next);
        let (mut lvls, mut starts) = (String::new(), String::new());
        for (i, (format, text)) in LEVELS.iter().enumerate() {
            let p = levels.get(&i);
            let pick = |own: Option<&String>, usual: &str| {
                own.filter(|v| !v.is_empty())
                    .map_or(usual.to_string(), |v| escape(v))
            };
            let start = p.map_or(1, |p| p.list_start.max(1));
            lvls.push_str(&format!(
                r#"<w:lvl w:ilvl="{i}"><w:start w:val="{start}"/><w:numFmt w:val="{}"/><w:lvlText w:val="{}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="{}" w:hanging="360"/></w:pPr></w:lvl>"#,
                pick(p.map(|p| &p.list_fmt), format),
                pick(p.map(|p| &p.list_text), text),
                720 * (i + 1),
            ));
            starts.push_str(&format!(
                r#"<w:lvlOverride w:ilvl="{i}"><w:startOverride w:val="{start}"/></w:lvlOverride>"#
            ));
        }
        definitions.push_str(&format!(
            r#"<w:abstractNum w:abstractNumId="{next}"><w:multiLevelType w:val="multilevel"/>{lvls}</w:abstractNum>"#
        ));
        nums.push_str(&format!(
            r#"<w:num w:numId="{next}"><w:abstractNumId w:val="{next}"/>{starts}</w:num>"#
        ));
        next += 1;
    }
    let xml = usual
        .replacen("<w:num ", &format!("{definitions}<w:num "), 1)
        .replace("</w:numbering>", &format!("{nums}</w:numbering>"));
    (xml, ids)
}

// ---------------------------------------------------------------------------------------------
// The package

/// The files in a .docx.
struct Package {
    names: Vec<String>,
    parts: HashMap<String, Vec<u8>>,
}

fn rels_path(part: &str) -> String {
    let (dir, file) = part.rsplit_once('/').map_or(("", part), |(d, f)| (d, f));
    let dir = if dir.is_empty() {
        String::new()
    } else {
        format!("{dir}/")
    };
    format!("{dir}_rels/{file}.rels")
}

/// The path that `target` has when it is used in `part`.
fn resolve(part: &str, target: &str) -> String {
    if let Some(path) = target.strip_prefix('/') {
        return path.to_string();
    }
    let mut dirs: Vec<&str> = part.split('/').collect();
    dirs.pop();
    for step in target.split('/') {
        match step {
            ".." => {
                dirs.pop();
            }
            "." | "" => {}
            _ => dirs.push(step),
        }
    }
    dirs.join("/")
}

impl Package {
    fn read(bytes: &[u8]) -> Result<Self, String> {
        let mut zip = ZipArchive::new(Cursor::new(bytes)).map_err(|e| e.to_string())?;
        let mut p = Self {
            names: Vec::new(),
            parts: HashMap::new(),
        };
        for i in 0..zip.len() {
            let mut f = zip.by_index(i).map_err(|e| e.to_string())?;
            if f.is_dir() {
                continue;
            }
            let mut data = Vec::new();
            f.read_to_end(&mut data).map_err(|e| e.to_string())?;
            let name = f.name().to_string();
            p.put(&name, data);
        }
        Ok(p)
    }

    fn write(&self) -> Result<Vec<u8>, String> {
        let mut out = Vec::new();
        let mut zip = ZipWriter::new(Cursor::new(&mut out));
        let opts = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
        for name in &self.names {
            zip.start_file(name.as_str(), opts)
                .map_err(|e| e.to_string())?;
            zip.write_all(&self.parts[name])
                .map_err(|e| e.to_string())?;
        }
        zip.finish().map_err(|e| e.to_string())?;
        Ok(out)
    }

    fn put(&mut self, name: &str, data: Vec<u8>) {
        if self.parts.insert(name.into(), data).is_none() {
            self.names.push(name.into());
        }
    }

    fn put_node(&mut self, name: &str, node: &Node) {
        let head = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
        self.put(name, format!("{head}\n{}", node.to_xml()).into_bytes());
    }

    fn remove(&mut self, name: &str) {
        self.parts.remove(name);
        self.names.retain(|n| n != name);
    }

    fn node(&self, name: &str) -> Option<Node> {
        let text = String::from_utf8_lossy(self.parts.get(name)?);
        Node::parse(text.trim_start_matches('\u{feff}'))
    }

    fn rels(&self, part: &str) -> Node {
        self.node(&rels_path(part)).unwrap_or_else(|| {
            let ns = "http://schemas.openxmlformats.org/package/2006/relationships";
            Node::new("Relationships", &[("xmlns", ns)])
        })
    }

    /// The path of the part that `part` uses with the relationship type ending in `kind`.
    fn related(&self, part: &str, kind: &str) -> Option<String> {
        let rels = self.rels(part);
        let rel = rels.nodes().find(|r| {
            r.attr("Type")
                .is_some_and(|t| t.rsplit('/').next() == Some(kind))
        })?;
        Some(resolve(part, rel.attr("Target")?))
    }

    /// Add a relationship to `part`, or find the same one. Returns its ID.
    fn relate(&mut self, part: &str, kind: &str, target: &str, external: bool) -> String {
        let mut rels = self.rels(part);
        let same = rels.nodes().find(|r| {
            r.attr("Type") == Some(kind)
                && (r.attr("TargetMode") == Some("External")) == external
                && r.attr("Target").is_some_and(|t| {
                    t == target || (!external && resolve(part, t) == resolve(part, target))
                })
        });
        if let Some(id) = same.and_then(|r| r.attr("Id")) {
            return id.to_string();
        }
        let id = (rels.kids.len() + 1..)
            .map(|n| format!("rId{n}"))
            .find(|id| !rels.nodes().any(|r| r.attr("Id") == Some(id)))
            .expect("there is always a free number");
        let mut rel = Node::new(
            "Relationship",
            &[("Id", &id), ("Type", kind), ("Target", target)],
        );
        if external {
            rel.set_attr("TargetMode", "External");
        }
        rels.kids.push(Item::Node(rel));
        self.put_node(&rels_path(part), &rels);
        id
    }

    fn content_type(&self, part: &str) -> Option<(bool, String)> {
        let types = self.node("[Content_Types].xml")?;
        let full = format!("/{part}");
        let find = |tag: &str, attr: &str, value: &str| {
            types
                .nodes()
                .filter(|n| n.name == tag)
                .find(|n| n.attr(attr).is_some_and(|v| v.eq_ignore_ascii_case(value)))
                .and_then(|n| n.attr("ContentType"))
                .map(String::from)
        };
        if let Some(kind) = find("Override", "PartName", &full) {
            return Some((true, kind));
        }
        let ext = part.rsplit_once('.')?.1;
        find("Default", "Extension", ext).map(|kind| (false, kind))
    }

    fn forget_content_type(&mut self, name: &str) {
        const TYPES: &str = "[Content_Types].xml";
        if let Some(mut types) = self.node(TYPES) {
            let part = format!("/{name}");
            types
                .kids
                .retain(|k| !matches!(k, Item::Node(n) if n.attr("PartName") == Some(&part)));
            self.put_node(TYPES, &types);
        }
    }

    fn set_content_type(&mut self, part: &str, (own, kind): (bool, String)) {
        if self.content_type(part).is_some_and(|(_, k)| k == kind) {
            return;
        }
        let Some(mut types) = self.node("[Content_Types].xml") else {
            return;
        };
        let full = format!("/{part}");
        types
            .kids
            .retain(|k| !matches!(k, Item::Node(n) if n.attr("PartName") == Some(full.as_str())));
        let ext = part.rsplit_once('.').map_or("", |(_, e)| e);
        let known = types.nodes().any(|n| {
            n.attr("Extension")
                .is_some_and(|e| e.eq_ignore_ascii_case(ext))
        });
        if own || known || ext.is_empty() {
            let attrs = [("PartName", full.as_str()), ("ContentType", kind.as_str())];
            types.kids.push(Item::Node(Node::new("Override", &attrs)));
        } else {
            let attrs = [("Extension", ext), ("ContentType", kind.as_str())];
            types
                .kids
                .insert(0, Item::Node(Node::new("Default", &attrs)));
        }
        self.put_node("[Content_Types].xml", &types);
    }

    /// Copy `name` with all that it uses from `other`. A part that is already here with the same
    /// content is used again. Returns the path here.
    fn import(&mut self, other: &Package, name: &str) -> String {
        let Some(data) = other.parts.get(name) else {
            return name.to_string();
        };
        let (stem, ext) = name.rsplit_once('.').unwrap_or((name, ""));
        let path = std::iter::once(name.to_string())
            .chain((2..).map(|n| format!("{stem}_{n}.{ext}")))
            .find(|p| self.parts.get(p).is_none_or(|old| old == data))
            .expect("there is always a free name");
        if self.parts.contains_key(&path) {
            return path;
        }
        self.put(&path, data.clone());
        if let Some(kind) = other.content_type(name) {
            self.set_content_type(&path, kind);
        }
        if other.parts.contains_key(&rels_path(name)) {
            let mut rels = other.rels(name);
            for rel in rels.nodes_mut() {
                if rel.attr("TargetMode") != Some("External") {
                    let target = resolve(name, rel.attr("Target").unwrap_or(""));
                    let target = format!("/{}", self.import(other, &target));
                    rel.set_attr("Target", &target);
                }
            }
            self.put_node(&rels_path(&path), &rels);
        }
        path
    }

    /// Make the relationship `id` of `part` in `other` also here. Returns the ID here.
    fn import_rel(&mut self, other: &Package, part: &str, id: &str) -> Option<String> {
        let rels = other.rels(part);
        let rel = rels.nodes().find(|r| r.attr("Id") == Some(id))?;
        let (kind, target) = (rel.attr("Type")?, rel.attr("Target")?);
        if rel.attr("TargetMode") == Some("External") {
            return Some(self.relate(part, kind, target, true));
        }
        let path = self.import(other, &resolve(part, target));
        Some(self.relate(part, kind, &format!("/{path}"), false))
    }

    /// Give the elements in `node`, which come from `part` in `other`, relationship IDs of this package.
    fn import_rels_in(&mut self, other: &Package, part: &str, node: &mut Node) {
        node.visit_mut(&mut |n| {
            for (name, value) in &mut n.attrs {
                if name.starts_with("r:") {
                    if let Some(id) = self.import_rel(other, part, value) {
                        *value = id;
                    }
                }
            }
        });
    }
}

// ---------------------------------------------------------------------------------------------
// Three-way merge of elements

/// What tells the children of an element apart.
fn key(n: &Node) -> String {
    let id = [
        "w:id",
        "w15:paraId",
        "w16cid:paraId",
        "w16cex:durableId",
        "name",
        "w15:author",
    ]
    .iter()
    .chain(&["w:type", "w:val"])
    .find_map(|a| n.attr(a));
    match n.name.as_str() {
        "w:footnote"
        | "w:endnote"
        | "w:comment"
        | "w15:commentEx"
        | "w16cid:commentId"
        | "w16cex:commentExtensible"
        | "property"
        | "w15:person"
        | "w:headerReference"
        | "w:footerReference"
        | "w:rsid" => format!("{} {}", n.name, id.unwrap_or("")),
        _ => n.name.clone(),
    }
}

/// Apply the changes between `base` and `new`, both written by this program, to `original`.
/// Children that neither of them has stay.
fn merge3(original: &Node, base: &Node, new: &Node) -> Node {
    let find = |n: &'_ Node, k: &str| n.nodes().find(|c| key(c) == k).cloned();
    let mut out = original.clone();
    out.kids.clear();
    let mut seen = HashSet::new();
    for kid in &original.kids {
        let Item::Node(n) = kid else {
            continue;
        };
        let k = key(n);
        match (find(base, &k), find(new, &k)) {
            (b, Some(c)) if b.as_ref() != Some(&c) => {
                if seen.insert(k) {
                    out.kids.push(Item::Node(c));
                }
            }
            (Some(_), None) => {}
            _ => {
                seen.insert(k);
                out.kids.push(kid.clone());
            }
        }
    }
    // What is new goes behind its neighbour, because the order of the children is fixed
    let mut at = 0;
    for n in new.nodes() {
        let k = key(n);
        let here = out
            .kids
            .iter()
            .position(|o| matches!(o, Item::Node(o) if key(o) == k));
        if let Some(i) = here {
            at = i + 1;
        } else if find(base, &k).as_ref() != Some(n) && !seen.contains(&k) {
            out.kids
                .insert(at.min(out.kids.len()), Item::Node(n.clone()));
            at += 1;
        }
    }
    out
}

/// Merge the part `name`, which has the same children in all three packages.
fn merge_part(out: &mut Package, base: &Package, new: &Package, name: &str) {
    let (b, n) = (base.node(name), new.node(name));
    if base.parts.get(name) == new.parts.get(name) {
        return;
    }
    let empty = |other: &Option<Node>| {
        other.as_ref().map(|o| Node {
            kids: Vec::new(),
            ..o.clone()
        })
    };
    let (Some(b), Some(mut n)) = (b.clone().or(empty(&n)), n.clone().or(empty(&b))) else {
        return;
    };
    if let Some(original) = out.node(name) {
        // A changed link to a template or a data source
        for kid in n.nodes_mut() {
            if !b.nodes().any(|o| o == kid) {
                out.import_rels_in(new, name, kid);
            }
        }
        let mut merged = merge3(&original, &b, &n);
        for (k, v) in &n.attrs {
            if k.starts_with("xmlns:") && merged.attr(k).is_none() {
                merged.set_attr(k, v);
            }
        }
        out.put_node(name, &merged);
    } else if let Some((user, kind)) = [DOCUMENT, ""].iter().find_map(|user| {
        let rels = new.rels(user);
        let rel = rels
            .nodes()
            .find(|r| resolve(user, r.attr("Target").unwrap_or("")) == name)?;
        Some((*user, rel.attr("Type")?.to_string()))
    }) {
        let path = out.import(new, name);
        out.relate(user, &kind, &format!("/{path}"), false);
    }
}

// ---------------------------------------------------------------------------------------------
// Places in the original

struct Place<'a> {
    node: &'a Node,
    /// The content controls around it, outermost first
    path: Vec<&'a Node>,
    /// Elements in front of it and behind it that the editor does not know
    before: Vec<&'a Item>,
    after: Vec<&'a Item>,
    /// Row and cell of the table that it is directly in
    cell: Option<(u32, usize, usize)>,
}

type Places<'a> = HashMap<u32, Place<'a>>;

fn is_container(n: &Node) -> bool {
    matches!(n.name.as_str(), "w:sdt" | "w:customXml")
}

fn content_of(n: &Node) -> &Node {
    n.child("w:sdtContent").unwrap_or(n)
}

/// Rows of a table or cells of a row, also those in content controls.
fn parts_of<'a>(node: &'a Node, tag: &str) -> Vec<&'a Node> {
    let mut out = Vec::new();
    for kid in node.nodes() {
        if kid.name == tag {
            out.push(kid);
        } else if is_container(kid) {
            out.extend(parts_of(content_of(kid), tag));
        }
    }
    out
}

/// Find the blocks in `parent`, the body or a cell. `known` are the blocks that the editor has.
fn find_places<'a>(
    parent: &'a Node,
    cell: Option<(u32, usize, usize)>,
    known: &HashMap<u32, &WordBlock>,
    out: &mut Places<'a>,
) {
    struct Walk<'a, 'b> {
        loose: Vec<&'a Item>,
        last: Option<u32>,
        known: &'b HashMap<u32, &'b WordBlock>,
    }
    fn walk<'a>(
        parent: &'a Node,
        path: &[&'a Node],
        cell: Option<(u32, usize, usize)>,
        w: &mut Walk<'a, '_>,
        out: &mut Places<'a>,
    ) {
        for item in &parent.kids {
            let Item::Node(n) = item else {
                continue;
            };
            match n.name.as_str() {
                "w:p" | "w:tbl" if w.known.contains_key(&node_src(n)) => {
                    let place = Place {
                        node: n,
                        path: path.to_vec(),
                        before: std::mem::take(&mut w.loose),
                        after: Vec::new(),
                        cell,
                    };
                    out.insert(node_src(n), place);
                    w.last = Some(node_src(n));
                }
                "w:sectPr" | "w:tcPr" => {}
                _ if is_container(n) => {
                    let mut inner = path.to_vec();
                    inner.push(n);
                    walk(content_of(n), &inner, cell, w, out);
                }
                _ => w.loose.push(item),
            }
        }
    }
    let mut w = Walk {
        loose: Vec::new(),
        last: None,
        known,
    };
    walk(parent, &[], cell, &mut w, out);
    if let Some(place) = w.last.and_then(|s| out.get_mut(&s)) {
        place.after = w.loose;
    }
    let mut tables: Vec<&Node> = Vec::new();
    collect_tables(parent, &mut tables);
    for table in tables {
        for (r, row) in parts_of(table, "w:tr").into_iter().enumerate() {
            for (c, tc) in parts_of(row, "w:tc").into_iter().enumerate() {
                find_places(tc, Some((node_src(table), r, c)), known, out);
            }
        }
    }
}

fn collect_tables<'a>(parent: &'a Node, out: &mut Vec<&'a Node>) {
    for n in parent.nodes() {
        if n.name == "w:tbl" {
            out.push(n);
        } else if is_container(n) {
            collect_tables(content_of(n), out);
        }
    }
}

fn block_src(b: &WordBlock) -> u32 {
    match b {
        WordBlock::Paragraph(p) => p.src,
        WordBlock::Table(t) => t.src,
    }
}

fn index_blocks<'a>(blocks: &'a [WordBlock], out: &mut HashMap<u32, &'a WordBlock>) {
    for b in blocks {
        if block_src(b) > 0 {
            out.entry(block_src(b)).or_insert(b);
        }
        if let WordBlock::Table(t) = b {
            for cell in t.rows.iter().flatten() {
                index_blocks(&cell.blocks, out);
            }
        }
    }
}

// ---------------------------------------------------------------------------------------------
// What to do with each block

enum Plan<'a> {
    /// Take the original
    Keep(u32),
    /// Put a piece written by the editor in place of the original, or as a new block
    Write {
        src: u32,
        piece: usize,
        old: Option<&'a WordParagraph>,
        new: Option<&'a WordParagraph>,
    },
    /// Replace the characters `from..to` of the original
    Patch {
        src: u32,
        from: usize,
        to: usize,
        insert: Insert,
        /// Pieces with the paragraph properties before and after, if they changed
        props: Option<(usize, usize)>,
        /// The original is used a second time, because the user split the paragraph
        again: bool,
    },
    Table {
        src: u32,
        piece: usize,
        same_props: bool,
        same_columns: bool,
        rows: Vec<RowPlan<'a>>,
    },
}

struct RowPlan<'a> {
    row: Option<usize>,
    cells: Vec<CellPlan<'a>>,
}

struct CellPlan<'a> {
    cell: Option<usize>,
    same_props: bool,
    /// `None`: the content is as it was
    content: Option<Vec<Plan<'a>>>,
}

enum Insert {
    Nothing,
    /// Text with the format of the character in front of it (`true`) or behind it
    Text(String, bool),
    Piece(usize),
}

struct Planner<'a> {
    old: HashMap<u32, &'a WordBlock>,
    places: &'a Places<'a>,
    used: HashSet<u32>,
    /// Blocks that the writer has to produce
    pieces: Vec<WordBlock>,
}

/// The characters of the runs with the number of their format. Objects count as one character.
fn characters(runs: &[WordRun], formats: &mut Vec<WordRun>) -> Vec<(char, usize)> {
    let mut out = Vec::new();
    for run in runs {
        let object = is_object(run);
        let format = WordRun {
            text: if object {
                run.text.clone()
            } else {
                String::new()
            },
            ..run.clone()
        };
        let f = formats
            .iter()
            .position(|o| *o == format)
            .unwrap_or_else(|| {
                formats.push(format);
                formats.len() - 1
            });
        if object {
            out.push(('\u{fffc}', f));
        } else {
            out.extend(run.text.chars().map(|c| (c, f)));
        }
    }
    out
}

fn is_object(r: &WordRun) -> bool {
    r.footnote_ref + r.endnote_ref > 0
        || r.no_break_hyphen
        || r.soft_hyphen
        || ![
            &r.image_name,
            &r.symbol_char,
            &r.ptab_alignment,
            &r.break_type,
            &r.form_field_type,
        ]
        .iter()
        .all(|v| v.is_empty())
}

/// The runs for `chars`, the reverse of [`characters`].
fn runs_of(chars: &[(char, usize)], formats: &[WordRun]) -> Vec<WordRun> {
    let mut out: Vec<(usize, WordRun)> = Vec::new();
    for (c, f) in chars {
        if is_object(&formats[*f]) {
            out.push((*f, formats[*f].clone()));
        } else if let Some((_, run)) = out.last_mut().filter(|(g, _)| g == f) {
            run.text.push(*c);
        } else {
            let mut run = formats[*f].clone();
            run.text.push(*c);
            out.push((*f, run));
        }
    }
    out.into_iter().map(|(_, r)| r).collect()
}

fn without_runs(p: &WordParagraph) -> WordParagraph {
    WordParagraph {
        runs: Vec::new(),
        ..p.clone()
    }
}

impl<'a> Planner<'a> {
    fn piece(&mut self, block: WordBlock) -> usize {
        self.pieces.push(block);
        self.pieces.len() - 1
    }

    fn plan(&mut self, blocks: &'a [WordBlock]) -> Vec<Plan<'a>> {
        blocks.iter().map(|b| self.block(b)).collect()
    }

    fn block(&mut self, new: &'a WordBlock) -> Plan<'a> {
        let src = block_src(new);
        let old = self.old.get(&src).copied();
        let place = self.places.get(&src);
        let (Some(old), Some(place)) = (old, place) else {
            return self.write(new, None);
        };
        let first = self.used.insert(src);
        if first && old == new {
            return Plan::Keep(src);
        }
        match (old, new) {
            (WordBlock::Paragraph(o), WordBlock::Paragraph(n)) => self
                .patch(o, n, place.node, !first)
                .unwrap_or_else(|| self.write(new, Some(o))),
            (WordBlock::Table(o), WordBlock::Table(n)) if first => self
                .table(o, n, place.node)
                .unwrap_or_else(|| self.write(new, None)),
            _ => self.write(new, None),
        }
    }

    fn write(&mut self, new: &'a WordBlock, old: Option<&'a WordParagraph>) -> Plan<'a> {
        Plan::Write {
            src: old.map_or(0, |o| o.src),
            piece: self.piece(new.clone()),
            old,
            new: match new {
                WordBlock::Paragraph(p) => Some(p),
                WordBlock::Table(_) => None,
            },
        }
    }

    fn patch(
        &mut self,
        old: &WordParagraph,
        new: &WordParagraph,
        node: &Node,
        again: bool,
    ) -> Option<Plan<'a>> {
        // These write more than one paragraph, or fields around the whole text
        let special = |p: &WordParagraph| {
            (
                p.drop_cap_lines,
                p.is_toc,
                p.is_index,
                p.caption_kind.clone(),
                p.equation_omml.clone(),
                p.sdt_kind.clone(),
                p.sdt_checked,
                p.sdt_repeating_items.clone(),
            )
        };
        if special(old) != special(new) {
            return None;
        }
        let mut formats = Vec::new();
        let a = characters(&old.runs, &mut formats);
        let b = characters(&new.runs, &mut formats);
        let mut atoms = Vec::new();
        text_of(node, &mut atoms);
        if !atoms.iter().copied().eq(a.iter().map(|(c, _)| *c)) {
            return None;
        }
        let from = a.iter().zip(&b).take_while(|(x, y)| x == y).count();
        let left = a.len().min(b.len()) - from;
        let (ra, rb) = (a.iter().rev(), b.iter().rev());
        let same_end = ra.zip(rb).take(left).take_while(|(x, y)| x == y).count();
        let to = a.len() - same_end;
        let middle = &b[from..b.len() - same_end];
        let is_text = |c: &(char, usize)| !is_object(&formats[c.1]);
        let one_format = |c: Option<&(char, usize)>| {
            c.is_some_and(|c| is_text(c) && middle.iter().all(|m| m.1 == c.1))
        };
        let text = || middle.iter().map(|c| c.0).collect();
        let insert = if middle.is_empty() {
            Insert::Nothing
        } else if from > 0 && one_format(a.get(from - 1)) {
            Insert::Text(text(), true)
        } else if one_format(a.get(from)) {
            Insert::Text(text(), false)
        } else {
            let only_text = WordParagraph {
                runs: runs_of(middle, &formats),
                style_id: new.style_id.clone(),
                ..Default::default()
            };
            Insert::Piece(self.piece(WordBlock::Paragraph(only_text)))
        };
        let (o, n) = (without_runs(old), without_runs(new));
        let props = (o != n).then(|| {
            (
                self.piece(WordBlock::Paragraph(o)),
                self.piece(WordBlock::Paragraph(n)),
            )
        });
        Some(Plan::Patch {
            src: new.src,
            from,
            to,
            insert,
            props,
            again,
        })
    }

    fn table(&mut self, old: &'a WordTable, new: &'a WordTable, node: &Node) -> Option<Plan<'a>> {
        let rows = parts_of(node, "w:tr");
        if rows.len() != old.rows.len() {
            return None;
        }
        let columns: Vec<usize> = rows.iter().map(|r| parts_of(r, "w:tc").len()).collect();
        let mut plans = Vec::new();
        for row in &new.rows {
            // A row is known by the paragraphs in it
            let places = |c: &ooxml::WordTableCell| {
                c.blocks
                    .iter()
                    .filter_map(|b| self.places.get(&block_src(b))?.cell)
                    .find(|(table, _, _)| *table == old.src)
            };
            let found: Vec<_> = row.iter().map(places).collect();
            let r = found.iter().flatten().map(|(_, r, _)| *r).next();
            let same_count = r.is_some_and(|r| old.rows[r].len() == row.len());
            let mut cells = Vec::new();
            for (c, cell) in row.iter().enumerate() {
                let at = if same_count {
                    Some(c)
                } else {
                    found[c].filter(|f| Some(f.1) == r).map(|f| f.2)
                };
                // The editor fills short rows up
                if same_count && r.is_some_and(|r| c >= columns[r]) && cell.text.is_empty() {
                    continue;
                }
                let at = at.filter(|c| r.is_some_and(|r| *c < columns[r]));
                let before = r.zip(at).map(|(r, c)| &old.rows[r][c]);
                let bare = |c: &ooxml::WordTableCell| ooxml::WordTableCell {
                    blocks: Vec::new(),
                    text: String::new(),
                    bold: false,
                    italic: false,
                    font_family: String::new(),
                    font_size_pt: 0.0,
                    color: String::new(),
                    align: String::new(),
                    ..c.clone()
                };
                let same_content = before.is_some_and(|b| b.blocks == cell.blocks);
                if same_content {
                    let mut inside = HashMap::new();
                    index_blocks(&cell.blocks, &mut inside);
                    self.used.extend(inside.keys());
                }
                cells.push(CellPlan {
                    cell: at,
                    same_props: before.is_some_and(|b| bare(b) == bare(cell)),
                    content: (!same_content).then(|| self.plan(&cell.blocks)),
                });
            }
            plans.push(RowPlan { row: r, cells });
        }
        let bare = |t: &WordTable| WordTable {
            rows: Vec::new(),
            row_revisions: Vec::new(),
            hidden_rows: Vec::new(),
            row_cnf_styles: Vec::new(),
            ..t.clone()
        };
        let width = |t: &WordTable| t.rows.iter().map(|r| r.len()).max();
        Some(Plan::Table {
            src: new.src,
            piece: self.piece(WordBlock::Table(new.clone())),
            same_props: bare(old) == bare(new),
            same_columns: width(old) == width(new) && old.col_widths_twips == new.col_widths_twips,
            rows: plans,
        })
    }
}

// ---------------------------------------------------------------------------------------------
// Text of a paragraph in the file

/// Containers of runs that may be cut in two.
fn is_wrapper(n: &Node) -> bool {
    matches!(
        n.name.as_str(),
        "w:hyperlink" | "w:ins" | "w:del" | "w:moveFrom" | "w:moveTo"
    )
}

fn holds_runs(n: &Node) -> bool {
    is_wrapper(n)
        || matches!(
            n.name.as_str(),
            "w:sdt"
                | "w:sdtContent"
                | "w:smartTag"
                | "w:customXml"
                | "w:fldSimple"
                | "w:dir"
                | "w:bdo"
        )
}

fn has_picture(n: &Node) -> bool {
    (n.name == "a:blip" && n.attr("r:embed").is_some())
        || n.nodes()
            .any(|k| !matches!(k.name.as_str(), "mc:Fallback" | "wps:txbx") && has_picture(k))
}

/// The characters that the reader makes of a child of a run.
fn atoms_of(n: &Node) -> Vec<char> {
    let text = |n: &Node| {
        n.kids
            .iter()
            .filter_map(|k| match k {
                Item::Text(t) => Some(t.chars()),
                Item::Node(_) => None,
            })
            .flatten()
            .collect()
    };
    match n.name.as_str() {
        "w:t" | "w:delText" => text(n),
        "w:tab" => vec!['\t'],
        "w:br" => match (n.attr("w:type"), n.attr("w:clear")) {
            (Some("page"), _) => vec![],
            (Some("column"), _) | (Some("textWrapping"), Some("all")) => vec!['\u{fffc}'],
            _ => vec!['\n'],
        },
        "w:noBreakHyphen" => vec!['\u{2011}'],
        "w:softHyphen" => vec!['\u{ad}'],
        "w:sym" | "w:ptab" | "w:footnoteReference" | "w:endnoteReference" => vec!['\u{fffc}'],
        "w:drawing" | "w:pict" | "mc:AlternateContent" if has_picture(n) => vec!['\u{fffc}'],
        _ => vec![],
    }
}

fn text_of(node: &Node, out: &mut Vec<char>) {
    for kid in node.nodes() {
        if kid.name == "w:r" {
            let start = out.len();
            for n in kid.nodes() {
                out.extend(atoms_of(n));
            }
            // Alone in a run they are objects for the editor
            if matches!(out[start..], ['\u{2011}' | '\u{ad}']) {
                out[start] = '\u{fffc}';
            }
        } else if holds_runs(kid) {
            text_of(kid, out);
        }
    }
}

fn push_text(run: &mut Node, tag: &str, text: &str) {
    let mut part = String::new();
    let flush = |run: &mut Node, part: &mut String| {
        if !part.is_empty() {
            let mut t = Node::new(tag, &[("xml:space", "preserve")]);
            t.kids.push(Item::Text(std::mem::take(part)));
            run.kids.push(Item::Node(t));
        }
    };
    for c in text.chars() {
        let tag = match c {
            '\t' => "w:tab",
            '\n' => "w:br",
            '\u{2011}' => "w:noBreakHyphen",
            '\u{ad}' => "w:softHyphen",
            _ => {
                part.push(c);
                continue;
            }
        };
        flush(run, &mut part);
        run.kids.push(Item::Node(Node::new(tag, &[])));
    }
    flush(run, &mut part);
}

const HERE: &str = "hms:here";

fn is_here(i: &Item) -> bool {
    matches!(i, Item::Node(n) if n.name == HERE)
}

/// Replaces characters of a paragraph and leaves everything else in it alone.
struct Cutter {
    from: usize,
    to: usize,
    /// Text for the run at the place
    text: Option<(String, bool)>,
    /// Mark the place for new elements
    mark: bool,
    at: usize,
}

impl Cutter {
    /// Put `items` in place of the characters `from..to`, outside of links and tracked changes.
    fn cut(mut self, paragraph: &Node, items: Vec<Item>) -> Node {
        let mut out = paragraph.clone();
        out.kids = self.content(paragraph);
        if self.mark && self.from == 0 {
            let is_run = |i: &Item| matches!(i, Item::Node(n) if n.name == "w:r" || holds_runs(n));
            let at = out.kids.iter().position(is_run).unwrap_or(out.kids.len());
            out.kids.insert(at, Item::Node(Node::new(HERE, &[])));
        }
        let mut items = Some(items);
        out.visit_mut(&mut |n| {
            if let Some(i) = n.kids.iter().position(is_here) {
                n.kids.splice(i..=i, items.take().unwrap_or_default());
            }
        });
        out
    }

    fn content(&mut self, node: &Node) -> Vec<Item> {
        let mut out = Vec::new();
        for item in &node.kids {
            let kid = match item {
                Item::Node(n) if n.name == "w:r" => {
                    self.run(n, &mut out);
                    continue;
                }
                Item::Node(n) if holds_runs(n) => n,
                _ => {
                    out.push(item.clone());
                    continue;
                }
            };
            let mut kids = self.content(kid);
            let mut wrap = |kids: Vec<Item>| {
                out.push(Item::Node(Node {
                    kids,
                    name: kid.name.clone(),
                    attrs: kid.attrs.clone(),
                }));
            };
            match kids.iter().position(is_here).filter(|_| is_wrapper(kid)) {
                Some(i) => {
                    let rest = kids.split_off(i + 1);
                    kids.pop();
                    wrap(kids);
                    let empty = rest.is_empty();
                    if !empty {
                        wrap(rest);
                    }
                    let at = out.len() - usize::from(!empty);
                    out.insert(at, Item::Node(Node::new(HERE, &[])));
                }
                None if kids.is_empty() && is_wrapper(kid) => {}
                None => wrap(kids),
            }
        }
        out
    }

    fn run(&mut self, run: &Node, out: &mut Vec<Item>) {
        let empty = || {
            let mut r = Node::new("w:r", &[]);
            r.attrs = run.attrs.clone();
            if let Some(p) = run.child("w:rPr") {
                r.kids.push(Item::Node(p.clone()));
            }
            r
        };
        let has_content = |r: &Node| r.nodes().any(|k| k.name != "w:rPr");
        let mut cur = empty();
        for n in run.nodes().filter(|n| n.name != "w:rPr") {
            let atoms = atoms_of(n);
            if atoms.is_empty() {
                cur.kids.push(Item::Node(n.clone()));
                continue;
            }
            let plain = matches!(n.name.as_str(), "w:t" | "w:delText");
            let tag = if n.name == "w:delText" {
                "w:delText"
            } else {
                "w:t"
            };
            let mut kept = String::new();
            for c in atoms {
                if self.at == self.from {
                    if let Some((text, _)) = self.text.take_if(|(_, after)| !*after) {
                        if plain {
                            kept.push_str(&text);
                        } else {
                            push_text(&mut cur, tag, &text);
                        }
                    }
                }
                if !(self.from..self.to).contains(&self.at) {
                    if plain {
                        kept.push(c);
                    } else {
                        cur.kids.push(Item::Node(n.clone()));
                    }
                }
                self.at += 1;
                if self.at == self.from {
                    if let Some((text, _)) = self.text.take_if(|(_, after)| *after) {
                        kept.push_str(&text);
                    } else if self.mark {
                        push_text(&mut cur, tag, &kept);
                        kept.clear();
                        out.push(Item::Node(std::mem::replace(&mut cur, empty())));
                        out.push(Item::Node(Node::new(HERE, &[])));
                    }
                }
            }
            push_text(&mut cur, tag, &kept);
        }
        if has_content(&cur) || !has_content(run) {
            out.push(Item::Node(cur));
        }
    }
}

// ---------------------------------------------------------------------------------------------
// Building the new document

struct Builder<'a> {
    places: &'a Places<'a>,
    /// Nodes for each piece
    pieces: Vec<Vec<Node>>,
    styles: Styles,
}

struct Entry<'a> {
    path: Vec<&'a Node>,
    fixed: bool,
    items: Vec<Item>,
}

fn node_item(n: Node) -> Item {
    Item::Node(n)
}

/// The paragraph in a piece, which may be in a content control.
fn paragraph_in(nodes: &[Node]) -> Option<&Node> {
    nodes.iter().find_map(|n| match n.name.as_str() {
        "w:p" => Some(n),
        "w:sdt" => {
            let inner: Vec<Node> = content_of(n).nodes().cloned().collect();
            let i = inner.iter().position(|n| n.name == "w:p")?;
            content_of(n).nodes().nth(i)
        }
        _ => None,
    })
}

fn join<'a>(entries: Vec<Entry<'a>>) -> Vec<Item> {
    let mut out = Vec::new();
    let mut entries = entries.into_iter().peekable();
    let mut opened: HashSet<*const Node> = HashSet::new();
    while let Some(mut e) = entries.next() {
        if e.path.is_empty() {
            out.append(&mut e.items);
            continue;
        }
        let container = e.path.remove(0);
        let mut inside = vec![e];
        while let Some(mut more) =
            entries.next_if(|n| n.path.first().is_some_and(|c| std::ptr::eq(*c, container)))
        {
            more.path.remove(0);
            inside.push(more);
        }
        let mut kids = join(inside);
        let mut node = container.clone();
        if let Some(content) = node.child_mut("w:sdtContent") {
            content.kids = kids;
        } else {
            node.kids
                .retain(|k| matches!(k, Item::Node(n) if n.name.ends_with("Pr")));
            node.kids.append(&mut kids);
        }
        if !opened.insert(container as *const Node) {
            if let Some(props) = node.child_mut("w:sdtPr") {
                props.remove("w:id");
            }
        }
        out.push(node_item(node));
    }
    out
}

impl<'a> Builder<'a> {
    fn fitted(&self, piece: usize, table: Option<&str>) -> Vec<Node> {
        let mut nodes = self.pieces[piece].clone();
        for n in &mut nodes {
            self.styles.fit(n, table);
        }
        nodes
    }

    /// The paragraph properties of the file with the changes from piece `old` to piece `new`.
    fn props(
        &self,
        node: &Node,
        change: Option<(usize, usize)>,
        table: Option<&str>,
    ) -> Option<Node> {
        let own = node.child("w:pPr");
        let Some((old, new)) = change else {
            return own.cloned();
        };
        let empty = Node::new("w:pPr", &[]);
        let part = |piece| {
            let nodes = self.fitted(piece, table);
            paragraph_in(&nodes)
                .and_then(|p| p.child("w:pPr"))
                .cloned()
                .unwrap_or_else(|| empty.clone())
        };
        let mut out = merge3(own.unwrap_or(&empty), &part(old), &part(new));
        sort_props(&mut out);
        Some(out)
    }

    fn list(&self, plans: &[Plan<'a>], table: Option<&str>) -> Vec<Item> {
        let mut entries: Vec<Entry> = plans.iter().map(|p| self.entry(p, table)).collect();
        settle(&mut entries);
        join(entries)
    }

    fn entry(&self, plan: &Plan<'a>, table: Option<&str>) -> Entry<'a> {
        let (src, again) = match plan {
            Plan::Keep(src) | Plan::Table { src, .. } | Plan::Write { src, .. } => (*src, false),
            Plan::Patch { src, again, .. } => (*src, *again),
        };
        let place = self.places.get(&src);
        let mut path = place.map(|p| p.path.clone()).unwrap_or_default();
        let nodes: Vec<Node> = match (plan, place) {
            (Plan::Keep(_), Some(p)) => vec![p.node.clone()],
            (
                Plan::Patch {
                    from,
                    to,
                    insert,
                    props,
                    ..
                },
                Some(p),
            ) => {
                let items = match insert {
                    Insert::Piece(k) => paragraph_in(&self.fitted(*k, table))
                        .map(|p| {
                            let runs = p.nodes().filter(|n| n.name != "w:pPr");
                            runs.cloned().map(node_item).collect()
                        })
                        .unwrap_or_default(),
                    _ => Vec::new(),
                };
                let cutter = Cutter {
                    from: *from,
                    to: *to,
                    text: match insert {
                        Insert::Text(t, after) => Some((t.clone(), *after)),
                        _ => None,
                    },
                    mark: matches!(insert, Insert::Piece(_)),
                    at: 0,
                };
                let mut node = cutter.cut(p.node, items);
                let ppr = self.props(p.node, *props, table);
                node.remove("w:pPr");
                if let Some(ppr) = ppr {
                    node.kids.insert(0, node_item(ppr));
                }
                if again {
                    drop_unique(&mut node);
                }
                vec![node]
            }
            (
                Plan::Write {
                    piece, old, new, ..
                },
                place,
            ) => {
                let mut nodes = self.fitted(*piece, table);
                if let (Some(p), Some(old), Some(new)) = (place, old, new) {
                    if old.sdt_kind == new.sdt_kind
                        && old.sdt_checked == new.sdt_checked
                        && p.path.last().is_some_and(|c| c.name == "w:sdt")
                    {
                        // The control around it is still there
                        nodes = nodes
                            .into_iter()
                            .flat_map(|n| match n.name.as_str() {
                                "w:sdt" => content_of(&n).nodes().cloned().collect(),
                                _ => vec![n],
                            })
                            .collect();
                    } else if old.sdt_kind != new.sdt_kind || old.sdt_checked != new.sdt_checked {
                        path.clear();
                    }
                    let last = nodes.iter_mut().rev().find(|n| n.name == "w:p");
                    if let Some(node) = last {
                        carry_over(p.node, node);
                    }
                }
                nodes
            }
            (
                Plan::Table {
                    piece,
                    same_props,
                    same_columns,
                    rows,
                    ..
                },
                Some(p),
            ) => {
                let new = self.fitted(*piece, table);
                let new = new.iter().find(|n| n.name == "w:tbl");
                vec![self.table(p.node, new, *same_props, *same_columns, rows)]
            }
            _ => Vec::new(),
        };
        let mut items: Vec<Item> = Vec::new();
        if let Some(p) = place.filter(|_| !again) {
            // The writer makes the paragraph with the drop cap again
            let made_again =
                matches!(plan, Plan::Write { old: Some(o), .. } if o.drop_cap_lines > 0);
            let is_drop_cap = |i: &Item| matches!(i, Item::Node(n) if n.at(&["w:pPr", "w:framePr"]).is_some_and(|f| f.attr("w:dropCap").is_some()));
            let before = p.before.iter().filter(|i| !(made_again && is_drop_cap(i)));
            items.extend(before.map(|i| (*i).clone()));
        }
        items.extend(nodes.into_iter().map(node_item));
        if let Some(p) = place.filter(|_| !again) {
            items.extend(p.after.iter().map(|i| (*i).clone()));
        }
        Entry {
            path,
            fixed: src > 0,
            items,
        }
    }

    fn table(
        &self,
        node: &Node,
        new: Option<&Node>,
        same_props: bool,
        same_columns: bool,
        rows: &[RowPlan<'a>],
    ) -> Node {
        let Some(new) = new else {
            return node.clone();
        };
        let mut out = node.clone();
        out.kids.clear();
        for (tag, same) in [("w:tblPr", same_props), ("w:tblGrid", same_columns)] {
            let from = if same { node.child(tag) } else { None };
            if let Some(n) = from.or(new.child(tag)) {
                let mut n = n.clone();
                if !same {
                    // The style of the table stays; what changed is written out
                    if let Some(style) = node.at(&["w:tblPr", "w:tblStyle"]) {
                        if tag == "w:tblPr" && n.child("w:tblStyle").is_none() {
                            n.kids.insert(0, node_item(style.clone()));
                        }
                    }
                }
                out.kids.push(node_item(n));
            }
        }
        let style = self.styles.table_style(node);
        let old_rows = parts_of(node, "w:tr");
        let new_rows = parts_of(new, "w:tr");
        for (plan, new_row) in rows.iter().zip(new_rows) {
            let old_row = plan.row.map(|r| old_rows[r]);
            let mut row = old_row.unwrap_or(new_row).clone();
            row.kids.retain(
                |k| matches!(k, Item::Node(n) if matches!(n.name.as_str(), "w:trPr" | "w:tblPrEx")),
            );
            let old_cells = old_row.map(|r| parts_of(r, "w:tc")).unwrap_or_default();
            for (plan, new_cell) in plan.cells.iter().zip(parts_of(new_row, "w:tc")) {
                let old_cell = plan.cell.map(|c| old_cells[c]);
                let mut cell = old_cell.unwrap_or(new_cell).clone();
                let Some(content) = &plan.content else {
                    if !plan.same_props {
                        cell.remove("w:tcPr");
                        cell.kids
                            .splice(0..0, new_cell.child("w:tcPr").cloned().map(node_item));
                    }
                    row.kids.push(node_item(cell));
                    continue;
                };
                let props = old_cell.filter(|_| plan.same_props).unwrap_or(new_cell);
                cell.kids = props
                    .child("w:tcPr")
                    .cloned()
                    .map(node_item)
                    .into_iter()
                    .collect();
                cell.kids.extend(self.list(content, style.as_deref()));
                if !matches!(cell.kids.last(), Some(Item::Node(n)) if n.name != "w:tbl" && n.name != "w:tcPr")
                {
                    cell.kids.push(node_item(Node::new("w:p", &[])));
                }
                row.kids.push(node_item(cell));
            }
            out.kids.push(node_item(row));
        }
        out
    }
}

/// Things that may be in the document only once.
fn drop_unique(node: &mut Node) {
    node.attrs.retain(|(k, _)| k != "w14:paraId");
    node.visit_mut(&mut |n| {
        n.kids.retain(|k| {
            let Item::Node(k) = k else {
                return true;
            };
            let lost = matches!(
                k.name.as_str(),
                "w:drawing" | "w:pict" | "w:object" | "mc:AlternateContent"
            ) && !has_picture(k);
            let unique = k.name.starts_with("w:bookmark")
                || k.name.starts_with("w:commentR")
                || k.name.starts_with("w:perm")
                || k.name.starts_with("m:oMath");
            !lost && !unique
        });
    });
}

/// Copy what the editor cannot show from the original paragraph to the one written in its place.
fn carry_over(original: &Node, new: &mut Node) {
    fn collect(node: &Node, out: &mut Vec<Node>) {
        for kid in node.nodes() {
            match kid.name.as_str() {
                "w:drawing" | "w:pict" | "w:object" | "mc:AlternateContent"
                    if !has_picture(kid) =>
                {
                    let mut run = Node::new("w:r", &[]);
                    run.kids.push(node_item(kid.clone()));
                    out.push(run);
                }
                "w:bookmarkStart" | "w:bookmarkEnd" => out.push(kid.clone()),
                "w:r" => collect(kid, out),
                _ if holds_runs(kid) => collect(kid, out),
                _ => {}
            }
        }
    }
    let mut lost = Vec::new();
    collect(original, &mut lost);
    let at = usize::from(new.child("w:pPr").is_some());
    for (i, n) in lost
        .iter()
        .filter(|n| n.name == "w:bookmarkStart")
        .enumerate()
    {
        new.kids.insert(at + i, node_item(n.clone()));
    }
    let rest = lost.into_iter().filter(|n| n.name != "w:bookmarkStart");
    new.kids.extend(rest.map(node_item));
    if let Some(sect) = original.at(&["w:pPr", "w:sectPr"]) {
        if let Some(own) = new.child_mut("w:pPr").and_then(|p| p.child_mut("w:sectPr")) {
            *own = sect.clone();
        }
    }
}

// ---------------------------------------------------------------------------------------------
// Merging the package

/// Write `new` into the file `original`. `base` is the model as it was when the file was opened.
pub fn merge(
    new: &WordDocumentModel,
    base: &WordDocumentModel,
    original: &[u8],
    is_template: bool,
) -> Result<Vec<u8>, String> {
    let mut out = Package::read(original)?;
    let mut tree = out.node(DOCUMENT).ok_or("no document")?;
    if tree.attr("xmlns:w") != Some("http://schemas.openxmlformats.org/wordprocessingml/2006/main")
    {
        return Err("unknown kind of document".into());
    }
    number_blocks(&mut tree);
    let body = tree.child("w:body").ok_or("no body")?;

    let mut known = HashMap::new();
    index_blocks(&base.blocks, &mut known);
    let mut places = HashMap::new();
    find_places(body, None, &known, &mut places);

    let mut planner = Planner {
        old: known,
        places: &places,
        used: HashSet::new(),
        pieces: Vec::new(),
    };
    let plans = planner.plan(&new.blocks);
    let mut work = WordDocumentModel {
        blocks: Vec::new(),
        ..new.clone()
    };
    // New notes and boxes that only know the number of their paragraph
    let mut extras: Vec<(usize, usize)> = Vec::new();
    {
        let marks: Vec<&WordRun> = new.blocks.iter().flat_map(block_runs).collect();
        let last = new.blocks.len().saturating_sub(1);
        let mut anchor = |at: &mut usize, marked: bool, elsewhere: bool| {
            let to = std::mem::replace(at, usize::MAX);
            if !marked && !elsewhere {
                *at = planner.piece(WordBlock::Paragraph(WordParagraph::default()));
                extras.push((if to > last { 0 } else { to }, *at));
            }
        };
        for c in &mut work.comments {
            let marked = marks.iter().any(|r| r.comment_ids.contains(&c.id));
            anchor(&mut c.block_index, marked, c.elsewhere);
        }
        for f in &mut work.footnotes {
            let marked = marks.iter().any(|r| r.footnote_ref == f.id);
            anchor(&mut f.block_index, marked, f.elsewhere);
        }
        for e in &mut work.endnotes {
            let marked = marks.iter().any(|r| r.endnote_ref == e.id);
            anchor(&mut e.block_index, marked, e.elsewhere);
        }
        // The text boxes of the file cannot be changed and stay in their paragraphs
        work.text_boxes
            .retain(|t| !t.elsewhere && !base.text_boxes.iter().any(|b| b.id == t.id));
        for t in &mut work.text_boxes {
            anchor(&mut t.block_index, false, false);
        }
    }
    work.blocks = std::mem::take(&mut planner.pieces);
    let used: HashSet<&String> = work
        .blocks
        .iter()
        .flat_map(block_runs)
        .map(|r| &r.image_name)
        .collect();
    work.media.retain(|name, _| used.contains(name));
    let mut written = Package::read(&ooxml::write_package(&work, is_template, true)?)?;
    let empty = WordDocumentModel {
        blocks: Vec::new(),
        text_boxes: Vec::new(),
        media: HashMap::new(),
        ..base.clone()
    };
    let mut before = Package::read(&ooxml::write_package(&empty, is_template, true)?)?;

    let gen_tree = written.node(DOCUMENT).ok_or("no pieces")?;
    let mut pieces = split_pieces(&gen_tree);
    if pieces.len() != work.blocks.len() {
        return Err("pieces do not match".into());
    }
    let shift = highest_id(&tree) + 1;
    let lists = import_lists(&mut out, &written, &work);
    for node in pieces.iter_mut().flatten() {
        out.import_rels_in(&written, DOCUMENT, node);
        node.visit_mut(&mut |n| {
            if matches!(
                n.name.as_str(),
                "w:bookmarkStart" | "w:bookmarkEnd" | "w:ins" | "w:del"
            ) {
                if let Some(id) = n.attr("w:id").and_then(|v| v.parse::<u32>().ok()) {
                    n.set_attr("w:id", &(id + shift).to_string());
                }
            } else if n.name == "w:numId" {
                let id = n.attr("w:val").and_then(|v| v.parse::<u32>().ok());
                if let Some(id) = id.and_then(|id| lists.get(&id)) {
                    n.set_attr("w:val", &id.to_string());
                }
            } else if n.name == "w:sectPr" {
                n.kids.retain(|k| !is_hf_reference(k));
            }
        });
    }
    let styles = import_styles(&mut out, &written, &mut pieces)?;

    let builder = Builder {
        places: &places,
        pieces,
        styles,
    };
    let mut kids = Vec::new();
    let mut entries: Vec<Entry> = Vec::new();
    for (i, plan) in plans.iter().enumerate() {
        let mut entry = builder.entry(plan, None);
        for (_, piece) in extras.iter().filter(|(to, _)| *to == i) {
            let nodes = builder.fitted(*piece, None);
            let Some(p) = paragraph_in(&nodes) else {
                continue;
            };
            let target = entry.items.iter_mut().rev().find_map(|k| match k {
                Item::Node(n) if n.name == "w:p" => Some(n),
                _ => None,
            });
            match target {
                Some(t) => t.kids.extend(
                    p.kids
                        .iter()
                        .filter(|k| !matches!(k, Item::Node(n) if n.name == "w:pPr"))
                        .cloned(),
                ),
                None => entry.items.push(node_item(p.clone())),
            }
        }
        entries.push(entry);
    }
    settle(&mut entries);
    kids.extend(join(entries));

    // The last section
    let section = |p: &Package| {
        let mut s = p.node(DOCUMENT)?.at(&["w:body", "w:sectPr"])?.clone();
        s.kids.retain(|k| !is_hf_reference(k));
        Some(s)
    };
    if let (Some(b), Some(n)) = (section(&before), section(&written)) {
        let own = body.child("w:sectPr").cloned();
        let own = own.unwrap_or_else(|| if b == n { b.clone() } else { n.clone() });
        kids.push(node_item(merge3(&own, &b, &n)));
    }
    let mut result = tree.clone();
    result.child_mut("w:body").expect("checked above").kids = kids;
    result.visit_mut(&mut |n| n.attrs.retain(|(k, _)| !k.starts_with("hms:")));
    let colour = |t: Option<Node>| t.and_then(|t| t.child("w:background").cloned());
    let (old_colour, new_colour) = (
        colour(before.node(DOCUMENT)),
        colour(written.node(DOCUMENT)),
    );
    if old_colour != new_colour {
        result.remove("w:background");
        result
            .kids
            .splice(0..0, new_colour.into_iter().map(node_item));
    }
    declare(&mut result, &gen_tree);

    let mut sections = Vec::new();
    collect_sections(&result, &mut sections);
    headers(&mut out, &written, &mut result, &sections, base, new);
    sections_need_headers(&mut result);

    for (kind, usual) in [
        ("settings", "word/settings.xml"),
        ("footnotes", "word/footnotes.xml"),
        ("endnotes", "word/endnotes.xml"),
        ("comments", "word/comments.xml"),
        ("commentsExtended", "word/commentsExtended.xml"),
        ("commentsIds", "word/commentsIds.xml"),
        ("commentsExtensible", "word/commentsExtensible.xml"),
        ("people", "word/people.xml"),
    ] {
        // Only the usual names; other programs may use their own
        let known = out.related(DOCUMENT, kind);
        if known.is_none_or(|p| p == usual) {
            merge_part(&mut out, &before, &written, usual);
        }
    }
    // The pieces are not the whole text; Word counts again itself
    for p in [&mut before, &mut written] {
        if let Some(mut app) = p.node("docProps/app.xml") {
            for count in ["Pages", "Words", "Characters", "Lines", "Paragraphs"] {
                app.remove(count);
            }
            p.put_node("docProps/app.xml", &app);
        }
    }
    for part in [
        "docProps/core.xml",
        "docProps/app.xml",
        "docProps/custom.xml",
    ] {
        merge_part(&mut out, &before, &written, part);
    }
    for name in &written.names {
        let own = name.starts_with("customXml/item") || name == "word/glossary/document.xml";
        if own && !name.contains("Props") && before.parts.get(name) != written.parts.get(name) {
            let kind = if name.contains("glossary") {
                "glossaryDocument"
            } else {
                "customXml"
            };
            let path = out.import(&written, name);
            out.relate(
                DOCUMENT,
                &format!("{REL_NS}/{kind}"),
                &format!("/{path}"),
                false,
            );
        }
    }

    let ids = |out: &Package, part: &str| -> HashSet<String> {
        out.node(part)
            .map(|n| {
                n.nodes()
                    .filter_map(|c| c.attr("w:id").map(String::from))
                    .collect()
            })
            .unwrap_or_default()
    };
    let notes = [
        ids(&out, "word/comments.xml"),
        ids(&out, "word/footnotes.xml"),
        ids(&out, "word/endnotes.xml"),
    ];
    tidy(&mut result, &notes);
    let revised = |doc: &WordDocumentModel| {
        doc.blocks
            .iter()
            .flat_map(block_runs)
            .any(|r| !r.revision.is_empty())
    };
    if revised(base) && !revised(new) {
        settle_revisions(&mut result);
    }
    out.put_node(DOCUMENT, &result);
    if let Some(kind) = written.content_type(DOCUMENT) {
        out.set_content_type(DOCUMENT, kind);
    }
    drop_unused(&mut out, &result);
    out.write()
}

fn block_runs(b: &WordBlock) -> Vec<&WordRun> {
    match b {
        WordBlock::Paragraph(p) => p.runs.iter().collect(),
        WordBlock::Table(t) => {
            let cells = t.rows.iter().flatten();
            cells.flat_map(|c| &c.blocks).flat_map(block_runs).collect()
        }
    }
}

fn is_hf_reference(k: &Item) -> bool {
    matches!(k, Item::Node(n) if matches!(n.name.as_str(), "w:headerReference" | "w:footerReference"))
}

/// All changes were accepted or rejected: take the marks away that the editor does not show.
fn settle_revisions(document: &mut Node) {
    document.visit_mut(&mut |n| {
        let props = matches!(
            n.name.as_str(),
            "w:rPr" | "w:pPr" | "w:trPr" | "w:tcPr" | "w:tblPr" | "w:sectPr"
        );
        n.kids.retain(|k| match k {
            Item::Node(k) => {
                !(k.name.ends_with("PrChange")
                    || (props
                        && matches!(
                            k.name.as_str(),
                            "w:ins" | "w:del" | "w:moveFrom" | "w:moveTo"
                        )))
            }
            Item::Text(_) => true,
        });
    });
}

/// Set the kind of the main part for a file with macros, or leave the macros out.
pub fn set_macros(bytes: &[u8], macros: bool, is_template: bool) -> Result<Vec<u8>, String> {
    let mut out = Package::read(bytes)?;
    if macros {
        let kind = if is_template {
            "application/vnd.ms-word.template.macroEnabledTemplate.main+xml"
        } else {
            "application/vnd.ms-word.document.macroEnabled.main+xml"
        };
        out.set_content_type(DOCUMENT, (true, kind.to_string()));
        return out.write();
    }
    let Some(project) = out.related(DOCUMENT, "vbaProject") else {
        return Ok(bytes.to_vec());
    };
    let mut rels = out.rels(DOCUMENT);
    rels.kids.retain(|k| {
        !matches!(k, Item::Node(r) if r.attr("Type").is_some_and(|t| t.ends_with("/vbaProject")))
    });
    out.put_node(&rels_path(DOCUMENT), &rels);
    let mut gone = vec![rels_path(&project), "word/vbaData.xml".to_string(), project];
    for name in gone.drain(..) {
        out.remove(&name);
        out.forget_content_type(&name);
    }
    out.write()
}

/// The nodes that the writer made for each block.
fn split_pieces(document: &Node) -> Vec<Vec<Node>> {
    let mut out: Vec<Vec<Node>> = Vec::new();
    for n in document.child("w:body").into_iter().flat_map(Node::nodes) {
        match n.name.as_str() {
            "hms:piece" => out.push(Vec::new()),
            "w:sectPr" => {}
            _ => {
                if let Some(piece) = out.last_mut() {
                    piece.push(n.clone());
                }
            }
        }
    }
    out
}

/// A new block between two blocks of a content control belongs to it.
fn settle(entries: &mut [Entry]) {
    for i in 1..entries.len() {
        if entries[i].fixed {
            continue;
        }
        let next = entries[i..].iter().find(|e| e.fixed).map(|e| &e.path);
        let path: Vec<&Node> = next
            .into_iter()
            .flatten()
            .zip(&entries[i - 1].path)
            .take_while(|(a, b)| std::ptr::eq(**a, **b))
            .map(|(a, _)| *a)
            .collect();
        entries[i].path = path;
    }
}

fn highest_id(tree: &Node) -> u32 {
    let own = tree
        .attr("w:id")
        .and_then(|v| v.parse::<u32>().ok())
        .filter(|v| *v < 100_000_000)
        .unwrap_or(0);
    tree.nodes().map(highest_id).max().unwrap_or(0).max(own)
}

/// Add the lists that the pieces use and the file does not have. Returns their numbers there.
fn import_lists(
    out: &mut Package,
    written: &Package,
    work: &WordDocumentModel,
) -> HashMap<u32, u32> {
    const PART: &str = "word/numbering.xml";
    let mut paragraphs = Vec::new();
    for b in &work.blocks {
        collect_paragraphs(b, &mut paragraphs);
    }
    let own = out.node(PART).map(|n| n.to_xml());
    let own = own.as_deref().and_then(Numbering::parse);
    let in_file =
        |id: u32| id < NEW_LIST && own.as_ref().is_some_and(|n| n.lists.contains_key(&id));
    let (_, ids) = write_numbering(&ooxml::all_paragraphs(&work.blocks), "");
    let wanted: Vec<(u32, u32)> = ids.into_iter().filter(|(id, _)| !in_file(*id)).collect();
    let plain = paragraphs
        .iter()
        .any(|p| p.list_id == 0 && !p.list_kind.is_empty());
    let mut map = HashMap::new();
    let (Some(new), true) = (written.node(PART), plain || !wanted.is_empty()) else {
        return map;
    };
    if own.is_none() {
        out.import(written, PART);
        out.relate(
            DOCUMENT,
            &format!("{REL_NS}/numbering"),
            "numbering.xml",
            false,
        );
        return wanted.into_iter().collect();
    }
    let mut part = out.node(PART).expect("read above");
    let number = |n: &Node, a: &str| n.attr(a).and_then(|v| v.parse::<u32>().ok()).unwrap_or(0);
    let mut next_num = part
        .nodes()
        .map(|n| number(n, "w:numId"))
        .max()
        .unwrap_or(0)
        + 1;
    let mut next_def = part
        .nodes()
        .map(|n| number(n, "w:abstractNumId"))
        .max()
        .unwrap_or(0)
        + 1;
    let mut all = wanted;
    if plain {
        all.extend([(1, 1), (2, 2)].into_iter().filter(|(id, _)| !in_file(*id)));
    }
    for (id, n) in all {
        let Some(num) = new
            .nodes()
            .find(|c| number(c, "w:numId") == n && c.name == "w:num")
        else {
            continue;
        };
        let def = num.child("w:abstractNumId").and_then(|a| a.attr("w:val"));
        let def = new.nodes().find(|c| c.attr("w:abstractNumId") == def);
        let Some(def) = def else {
            continue;
        };
        let (mut num, mut def) = (num.clone(), def.clone());
        def.set_attr("w:abstractNumId", &next_def.to_string());
        num.set_attr("w:numId", &next_num.to_string());
        if let Some(a) = num.child_mut("w:abstractNumId") {
            a.set_attr("w:val", &next_def.to_string());
        }
        let nodes: Vec<&str> = part.nodes().map(|n| n.name.as_str()).collect();
        let first_num = nodes
            .iter()
            .position(|n| *n == "w:num")
            .unwrap_or(nodes.len());
        part.kids.retain(|k| matches!(k, Item::Node(_)));
        part.kids.insert(first_num, node_item(def));
        let last = part
            .kids
            .iter()
            .rposition(|k| matches!(k, Item::Node(n) if n.name == "w:num"))
            .unwrap_or(first_num);
        part.kids.insert(last + 1, node_item(num));
        map.insert(id, next_num);
        next_num += 1;
        next_def += 1;
    }
    out.put_node(PART, &part);
    map
}

fn collect_paragraphs<'a>(b: &'a WordBlock, out: &mut Vec<&'a WordParagraph>) {
    match b {
        WordBlock::Paragraph(p) => out.push(p),
        WordBlock::Table(t) => {
            for b in t.rows.iter().flatten().flat_map(|c| &c.blocks) {
                collect_paragraphs(b, out);
            }
        }
    }
}

/// Give the pieces the style IDs of the file and add the styles that it does not have.
fn import_styles(
    out: &mut Package,
    written: &Package,
    pieces: &mut [Vec<Node>],
) -> Result<Styles, String> {
    const PART: &str = "word/styles.xml";
    if !out.parts.contains_key(PART) {
        out.import(written, PART);
        out.relate(DOCUMENT, &format!("{REL_NS}/styles"), "styles.xml", false);
    }
    let mut part = out.node(PART).ok_or("no styles")?;
    let theme = out.related(DOCUMENT, "theme");
    let theme = theme.and_then(|t| out.node(&t)).map(|t| t.to_xml());
    let load = |part: &Node| Styles::load(&part.to_xml(), theme.as_deref()).ok_or("bad styles");
    let mut styles = load(&part)?;
    let mut missing: Vec<String> = Vec::new();
    for node in pieces.iter_mut().flatten() {
        node.visit_mut(&mut |n| {
            if matches!(n.name.as_str(), "w:pStyle" | "w:rStyle" | "w:tblStyle") {
                let id = n.attr("w:val").unwrap_or("").to_string();
                match styles.id_in_file(&id) {
                    Some(own) => n.set_attr("w:val", &own),
                    None if !missing.contains(&id) => missing.push(id),
                    None => {}
                }
            }
        });
    }
    if !missing.is_empty() {
        let new = written.node(PART).ok_or("no styles")?;
        for id in missing {
            let Some(style) = new.nodes().find(|s| s.attr("w:styleId") == Some(&id)) else {
                continue;
            };
            let mut style = style.clone();
            for kid in style.nodes_mut() {
                if matches!(kid.name.as_str(), "w:basedOn" | "w:next" | "w:link") {
                    let own = styles.id_in_file(kid.attr("w:val").unwrap_or(""));
                    kid.set_attr("w:val", &own.unwrap_or_default());
                }
            }
            style.kids.retain(
                |k| !matches!(k, Item::Node(n) if n.name == "w:basedOn" && n.attr("w:val") == Some("")),
            );
            part.kids.push(node_item(style));
        }
        styles = load(&part)?;
        out.put_node(PART, &part);
    }
    Ok(styles)
}

/// Declare the namespaces that the pieces use.
fn declare(root: &mut Node, from: &Node) {
    for (k, v) in &from.attrs {
        if k.starts_with("xmlns:") && root.attr(k).is_none() {
            root.set_attr(k, v);
        }
    }
    let mut ignorable: Vec<String> = Vec::new();
    for n in [&*root, from] {
        let list = n.attr("mc:Ignorable").unwrap_or("").split_whitespace();
        for prefix in list.map(String::from) {
            if !ignorable.contains(&prefix) {
                ignorable.push(prefix);
            }
        }
    }
    root.set_attr("mc:Ignorable", &ignorable.join(" "));
}

fn collect_sections(node: &Node, out: &mut Vec<Node>) {
    for kid in node.nodes() {
        if kid.name == "w:sectPr" {
            out.push(kid.clone());
        } else if kid.name != "w:sectPrChange" && kid.name != "w:r" {
            collect_sections(kid, out);
        }
    }
}

/// A section without a header takes the one of the section in front of it. Only the first has none
/// to take, which happens when the user put a break in front of it.
fn sections_need_headers(document: &mut Node) {
    let mut sections = Vec::new();
    collect_sections(document, &mut sections);
    let refs = |s: &Node| -> Vec<Item> {
        s.kids
            .iter()
            .filter(|k| is_hf_reference(k))
            .cloned()
            .collect()
    };
    let Some(first) = sections.first().filter(|s| refs(s).is_empty()) else {
        return;
    };
    let wanted = sections.iter().map(refs).find(|r| !r.is_empty());
    let Some(wanted) = wanted else {
        return;
    };
    // An empty first section in the file has none on purpose
    if first.attr("w:rsidR").is_some() || first.attr("w:rsidSect").is_some() {
        return;
    }
    let mut done = false;
    document.visit_mut(&mut |n| {
        if n.name == "w:sectPr" && !done {
            done = true;
            n.kids.splice(0..0, wanted.clone());
        }
    });
}

/// Put changed header and footer text into the parts of the file.
fn headers(
    out: &mut Package,
    written: &Package,
    document: &mut Node,
    sections: &[Node],
    base: &WordDocumentModel,
    new: &WordDocumentModel,
) {
    let rels = out.rels(DOCUMENT);
    let part_of = |r: &Node| {
        let id = r.attr("r:id")?;
        let rel = rels.nodes().find(|n| n.attr("Id") == Some(id))?;
        Some(resolve(DOCUMENT, rel.attr("Target")?))
    };
    let text = |b: bool, t: &String| if b { t.clone() } else { String::new() };
    let mark = base.watermark != new.watermark;
    let slots = [
        (
            "header",
            "default",
            1,
            base.header_text.clone(),
            new.header_text.clone(),
        ),
        (
            "header",
            "first",
            2,
            text(base.different_first_page, &base.first_header_text),
            text(new.different_first_page, &new.first_header_text),
        ),
        (
            "header",
            "even",
            3,
            text(base.different_odd_even, &base.even_header_text),
            text(new.different_odd_even, &new.even_header_text),
        ),
        (
            "footer",
            "default",
            1,
            base.footer_text.clone(),
            new.footer_text.clone(),
        ),
        (
            "footer",
            "first",
            2,
            text(base.different_first_page, &base.first_footer_text),
            text(new.different_first_page, &new.first_footer_text),
        ),
        (
            "footer",
            "even",
            3,
            text(base.different_odd_even, &base.even_footer_text),
            text(new.different_odd_even, &new.even_footer_text),
        ),
    ];
    for (part, kind, number, old_text, new_text) in slots {
        let needs_mark = mark && part == "header" && kind == "default";
        if old_text.trim() == new_text.trim() && !needs_mark {
            continue;
        }
        let tag = format!("w:{part}Reference");
        let mut found: Vec<String> = sections
            .iter()
            .flat_map(Node::nodes)
            .filter(|n| n.name == tag && n.attr("w:type").unwrap_or("default") == kind)
            .filter_map(part_of)
            .collect();
        found.dedup();
        let has_text = |p: &String| {
            let text = out
                .node(p)
                .map(|n| ooxml::parse_simple_hf_text(&n.to_xml()));
            text.is_some_and(|t| !t.trim().is_empty())
        };
        // The same choice as when reading
        let path = if kind == "default" {
            found.iter().find(|p| has_text(p)).or(found.first())
        } else {
            found.last()
        };
        if let Some(path) = path {
            if let Some(mut node) = out.node(path) {
                if old_text.trim() != new_text.trim() {
                    set_header_text(&mut node, &old_text, &new_text);
                }
                if needs_mark {
                    set_watermark(&mut node, &new.watermark);
                }
                let path = path.clone();
                out.put_node(&path, &node);
            }
            continue;
        }
        let name = format!("word/{part}{number}.xml");
        if !written.parts.contains_key(&name) {
            continue;
        }
        let path = out.import(written, &name);
        let id = out.relate(
            DOCUMENT,
            &format!("{REL_NS}/{part}"),
            &format!("/{path}"),
            false,
        );
        document.visit_mut(&mut |n| {
            let has = n
                .nodes()
                .any(|r| r.name == tag && r.attr("w:type").unwrap_or("default") == kind);
            if n.name == "w:sectPr" && !has {
                let r = Node::new(&tag, &[("w:type", kind), ("r:id", &id)]);
                n.kids.insert(0, node_item(r));
            }
        });
    }
}

fn set_header_text(header: &mut Node, old: &str, new: &str) {
    let lines: Vec<&str> = new.split('\n').collect();
    let before: Vec<&str> = old.split('\n').collect();
    let mut i = 0;
    header.visit_mut(&mut |n| {
        if n.name != "w:p" || n.nodes().any(|k| k.name == "w:txbxContent") {
            return;
        }
        if ooxml::parse_simple_hf_text(&n.to_xml()).trim().is_empty() {
            return;
        }
        let line = lines.get(i).copied().unwrap_or("");
        if before.get(i).copied() != Some(line) {
            set_line(n, line);
        }
        i += 1;
    });
    for line in lines.iter().skip(i).filter(|l| !l.is_empty()) {
        let empty = header
            .nodes_mut()
            .find(|n| n.name == "w:p" && n.child("w:r").is_none());
        if let Some(p) = empty {
            set_line(p, line);
        } else {
            let mut p = Node::new("w:p", &[]);
            set_line(&mut p, line);
            header.kids.push(node_item(p));
        }
    }
}

/// Replace the text and the fields of a paragraph; pictures stay.
fn set_line(p: &mut Node, line: &str) {
    fn strip(node: &mut Node, props: &mut Option<Node>, first: &mut Option<usize>, top: bool) {
        let mut kept: Vec<Item> = Vec::new();
        for item in std::mem::take(&mut node.kids) {
            let Item::Node(mut n) = item else {
                continue;
            };
            if n.name == "w:r" {
                let is_text = n.nodes().any(|k| {
                    matches!(
                        k.name.as_str(),
                        "w:t" | "w:tab" | "w:fldChar" | "w:instrText" | "w:pgNum"
                    )
                });
                if is_text {
                    if n.child("w:t").is_some() || props.is_none() {
                        props.get_or_insert_with(|| {
                            n.child("w:rPr")
                                .cloned()
                                .unwrap_or_else(|| Node::new("w:rPr", &[]))
                        });
                    }
                    if top && first.is_none() {
                        *first = Some(kept.len());
                    }
                    continue;
                }
            } else if holds_runs(&n) {
                strip(&mut n, props, first, false);
                if top && first.is_none() {
                    *first = Some(kept.len());
                }
                if n.name != "w:sdt" && n.nodes().next().is_none() {
                    continue;
                }
            }
            kept.push(Item::Node(n));
        }
        node.kids = kept;
    }
    let (mut props, mut first) = (None, None);
    strip(p, &mut props, &mut first, true);
    let runs =
        Node::parse(&format!("<x>{}</x>", ooxml::build_hf_runs_xml(line))).unwrap_or_default();
    let at = first.unwrap_or(p.kids.len()).min(p.kids.len());
    let runs = runs.nodes().cloned().map(|mut r| {
        if let Some(props) = &props {
            r.kids.insert(0, node_item(props.clone()));
        }
        node_item(r)
    });
    let runs: Vec<Item> = if line.is_empty() {
        Vec::new()
    } else {
        runs.collect()
    };
    p.kids.splice(at..at, runs);
}

fn set_watermark(header: &mut Node, text: &str) {
    fn has_mark(n: &Node) -> bool {
        n.name == "v:textpath" || n.nodes().any(has_mark)
    }
    let text = text.trim();
    if has_mark(header) {
        header.visit_mut(&mut |n| {
            if n.name == "v:textpath" {
                n.set_attr("string", text);
            }
            if text.is_empty() {
                n.kids
                    .retain(|k| !matches!(k, Item::Node(k) if k.name == "w:r" && has_mark(k)));
            }
        });
    } else if !text.is_empty() {
        let mark = format!("<x>{}</x>", ooxml::build_watermark_vml_xml(text));
        if let Some(mark) = Node::parse(&mark) {
            header.kids.extend(mark.kids);
        }
        for (k, v) in [
            ("xmlns:v", "urn:schemas-microsoft-com:vml"),
            ("xmlns:o", "urn:schemas-microsoft-com:office:office"),
        ] {
            header.set_attr(k, v);
        }
    }
}

/// Remove marks without a partner: references to notes that are gone, halves of ranges and fields.
fn tidy(document: &mut Node, notes: &[HashSet<String>; 3]) {
    // First pass: number all marks
    let mut marks: Vec<(String, String, String)> = Vec::new();
    let is_mark = |n: &Node| {
        matches!(
            n.name.as_str(),
            "w:commentRangeStart"
                | "w:commentRangeEnd"
                | "w:commentReference"
                | "w:footnoteReference"
                | "w:endnoteReference"
                | "w:bookmarkStart"
                | "w:bookmarkEnd"
                | "w:fldChar"
        )
    };
    document.visit_mut(&mut |n| {
        if is_mark(n) {
            let id = n.attr("w:id").or(n.attr("w:fldCharType")).unwrap_or("");
            let name = n.attr("w:name").unwrap_or("");
            marks.push((n.name.clone(), id.into(), name.into()));
        }
    });
    let mut bad: HashSet<usize> = HashSet::new();
    let count = |tag: &str, id: &str| marks.iter().filter(|m| m.0 == tag && m.1 == id).count();
    let mut seen: HashMap<(&str, &str), usize> = HashMap::new();
    let mut names: HashSet<&str> = HashSet::new();
    let mut open: HashSet<&str> = HashSet::new();
    let mut fields: Vec<Vec<usize>> = Vec::new();
    for (i, (tag, id, name)) in marks.iter().enumerate() {
        let nth = seen.entry((tag.as_str(), id.as_str())).or_default();
        *nth += 1;
        let ok = match tag.as_str() {
            "w:commentRangeStart" => {
                notes[0].contains(id) && *nth == 1 && count("w:commentRangeEnd", id) > 0
            }
            "w:commentRangeEnd" => {
                notes[0].contains(id)
                    && *nth == count(tag, id)
                    && count("w:commentRangeStart", id) > 0
            }
            "w:commentReference" => notes[0].contains(id) && *nth == count(tag, id),
            "w:footnoteReference" => notes[1].contains(id) && *nth == 1,
            "w:endnoteReference" => notes[2].contains(id) && *nth == 1,
            "w:bookmarkStart" => {
                let ok = *nth == 1 && count("w:bookmarkEnd", id) > 0 && names.insert(name);
                if ok {
                    open.insert(id);
                }
                ok
            }
            "w:bookmarkEnd" => open.remove(id.as_str()),
            _ => match id.as_str() {
                "begin" => {
                    fields.push(vec![i]);
                    true
                }
                "separate" => match fields.last_mut() {
                    Some(f) if f.len() == 1 => {
                        f.push(i);
                        true
                    }
                    _ => false,
                },
                _ => fields.pop().is_some(),
            },
        };
        if !ok {
            bad.insert(i);
        }
    }
    bad.extend(fields.into_iter().flatten());
    if bad.is_empty() {
        return;
    }
    let mut i = 0;
    document.visit_mut(&mut |n| {
        if is_mark(n) {
            if bad.contains(&i) {
                n.name = "hms:bad".into();
            }
            i += 1;
        }
    });
    document.visit_mut(&mut |n| {
        let run = n.name == "w:r";
        let had = n.kids.len();
        n.kids
            .retain(|k| !matches!(k, Item::Node(k) if k.name == "hms:bad"));
        if run && n.kids.len() < had && !n.nodes().any(|k| k.name != "w:rPr") {
            n.name = "hms:bad".into();
        }
    });
    document.visit_mut(&mut |n| {
        n.kids
            .retain(|k| !matches!(k, Item::Node(k) if k.name == "hms:bad"));
    });
}

/// Remove pictures and links that the document used before.
fn drop_unused(out: &mut Package, document: &Node) {
    fn ids(n: &Node, out: &mut HashSet<String>) {
        for (k, v) in &n.attrs {
            if v.starts_with("rId") || k.starts_with("r:") {
                out.extend(v.split_whitespace().map(String::from));
            }
        }
        for kid in n.nodes() {
            ids(kid, out);
        }
    }
    let mut used = HashSet::new();
    ids(document, &mut used);
    let mut rels = out.rels(DOCUMENT);
    rels.kids.retain(|k| match k {
        Item::Node(r) => {
            let kind = r.attr("Type").unwrap_or("").rsplit('/').next();
            !matches!(kind, Some("image" | "hyperlink"))
                || used.contains(r.attr("Id").unwrap_or(""))
        }
        Item::Text(_) => false,
    });
    out.put_node(&rels_path(DOCUMENT), &rels);
    let mut targets = HashSet::new();
    for name in out.names.iter().filter(|n| n.ends_with(".rels")) {
        let user = name.replacen("_rels/", "", 1);
        let user = user.strip_suffix(".rels").unwrap_or("");
        for r in out.node(name).iter().flat_map(Node::nodes) {
            targets.insert(resolve(user, r.attr("Target").unwrap_or("")));
        }
    }
    let gone: Vec<String> = out
        .names
        .iter()
        .filter(|n| n.starts_with("word/media/") && !targets.contains(*n))
        .cloned()
        .collect();
    for name in gone {
        out.remove(&name);
    }
}
