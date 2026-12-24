//! Parts of a presentation that the editor does not change: the slide master with its layouts and
//! theme, the animation timing and the groups. They are kept from the file and written back.

use std::collections::{HashMap, HashSet};
use std::io::{Cursor, Read};
use std::ops::Range;

use base64::engine::general_purpose::STANDARD as B64;
use base64::Engine;
use serde::{Deserialize, Serialize};
use zip::ZipArchive;

use crate::xml_util::{escape, Item, Node};

/// One part of the design: a master, a layout, a theme or something that they use.
///
/// Pictures are not here, because the deck has all media. The names are the ones to write.
#[derive(Debug, Clone, Serialize, Deserialize, Default, PartialEq)]
pub struct PptTemplatePart {
    pub path: String,
    pub content_type: String,
    #[serde(default)]
    pub xml: String,
    /// Base64, if the part is not XML
    #[serde(default)]
    pub data_b64: String,
    /// The relationships part, or empty
    #[serde(default)]
    pub rels: String,
    /// ID in the list of masters; 0 for other parts
    #[serde(default)]
    pub master_id: u32,
}

/// A group around an element.
#[derive(Debug, Clone, Serialize, Deserialize, Default, PartialEq)]
pub struct PptGroup {
    /// Shape ID in the file that the group came from
    pub id: String,
    pub name: String,
    #[serde(default)]
    pub alt_text: String,
}

type Archive<'a, 'b> = ZipArchive<Cursor<&'a [u8]>>;

fn read(archive: &mut Archive, name: &str) -> Option<Vec<u8>> {
    let mut data = Vec::new();
    archive.by_name(name).ok()?.read_to_end(&mut data).ok()?;
    Some(data)
}

pub fn read_node(archive: &mut Archive, name: &str) -> Option<Node> {
    Node::parse(&String::from_utf8(read(archive, name)?).ok()?)
}

pub fn rels_path(part: &str) -> String {
    let (dir, file) = part.rsplit_once('/').unwrap_or(("", part));
    format!("{dir}/_rels/{file}.rels")
}

/// The path that `target` has when it is used in `part`.
pub fn resolve(part: &str, target: &str) -> String {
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

/// The design of the presentation, with the name that each part had before.
///
/// Empty if a part is missing or has a use that cannot be kept, such as a link to a slide.
pub fn read_template(archive: &mut Archive) -> (Vec<PptTemplatePart>, HashMap<String, String>) {
    collect(archive).unwrap_or_default()
}

fn collect(archive: &mut Archive) -> Option<(Vec<PptTemplatePart>, HashMap<String, String>)> {
    const PRES: &str = "ppt/presentation.xml";
    let pres = read_node(archive, PRES)?;
    let pres_rels = read_node(archive, &rels_path(PRES))?;
    let target = |id: &str| {
        let rel = pres_rels.nodes().find(|r| r.attr("Id") == Some(id))?;
        Some(resolve(PRES, rel.attr("Target")?))
    };
    let mut queue: Vec<(String, u32)> = Vec::new();
    for master in pres.child("p:sldMasterIdLst")?.nodes() {
        let id = master.attr("id").and_then(|v| v.parse().ok()).unwrap_or(0);
        queue.push((target(master.attr("r:id")?)?, id));
    }
    let mut counts: HashMap<&str, usize> = HashMap::new();
    let name = |path: &str| {
        let kind = ["slideMaster", "slideLayout", "theme"]
            .into_iter()
            .find(|k| path.contains(&format!("/{k}s/")) || path.contains(&format!("/{k}/")))
            .unwrap_or("template");
        let n = counts.entry(kind).or_default();
        *n += 1;
        let ext = path.rsplit('.').next().unwrap_or("bin");
        match kind {
            "slideMaster" | "slideLayout" => format!("ppt/{kind}s/{kind}{n}.xml"),
            // Other themes belong to the notes and the handouts
            "theme" if *n > 1 => format!("ppt/theme/theme{}.xml", 100 + *n),
            "theme" => "ppt/theme/theme1.xml".to_string(),
            _ => format!("ppt/template/part{n}.{ext}"),
        }
    };
    closure(archive, queue, name, &HashMap::new())
}

/// The parts `start` and all that they use, renamed to `dir`. Media and slides are not included.
///
/// Links to slides get the number that `slides` has for them.
pub fn read_parts(
    archive: &mut Archive,
    start: Vec<String>,
    dir: &str,
    slides: &HashMap<String, usize>,
) -> Option<(Vec<PptTemplatePart>, HashMap<String, String>)> {
    let own = |path: &String| !path.starts_with("ppt/media/") && !slides.contains_key(path);
    let queue = start.iter().filter(|p| own(p)).map(|p| (p.clone(), 0));
    let queue = queue.collect();
    let mut n = 0;
    let name = |path: &str| {
        n += 1;
        format!("{dir}/part{n}.{}", path.rsplit('.').next().unwrap_or("bin"))
    };
    let (parts, mut names) = closure(archive, queue, name, slides)?;
    for path in start {
        if let Some(i) = slides.get(&path) {
            names.insert(path, format!("ppt/slides/slide{}.xml", i + 1));
        }
    }
    Some((parts, names))
}

fn closure(
    archive: &mut Archive,
    mut queue: Vec<(String, u32)>,
    mut name: impl FnMut(&str) -> String,
    slides: &HashMap<String, usize>,
) -> Option<(Vec<PptTemplatePart>, HashMap<String, String>)> {
    let types = read_node(archive, "[Content_Types].xml")?;
    let type_of = |path: &str| {
        let ext = path.rsplit('.').next().unwrap_or("");
        let part = format!("/{path}");
        let same = |a: Option<&str>, b: &str| a.is_some_and(|a| a.eq_ignore_ascii_case(b));
        let named = types.nodes().find(|t| same(t.attr("PartName"), &part));
        let found = named.or_else(|| types.nodes().find(|t| same(t.attr("Extension"), ext)));
        Some(found?.attr("ContentType")?.to_string())
    };

    let mut names: HashMap<String, String> = HashMap::new();
    let mut found: Vec<(String, u32, Option<Node>)> = Vec::new();
    let mut next = 0;
    while next < queue.len() {
        let (path, id) = queue[next].clone();
        next += 1;
        if names.contains_key(&path) {
            continue;
        }
        names.insert(path.clone(), name(&path));
        let rels = read_node(archive, &rels_path(&path));
        for rel in rels.iter().flat_map(|r| r.nodes()) {
            if rel.attr("TargetMode") == Some("External") {
                continue;
            }
            let kind = rel.attr("Type")?.rsplit('/').next()?;
            let to = resolve(&path, rel.attr("Target")?);
            if kind == "slide" {
                let i = slides.get(&to)?;
                names.insert(to, format!("ppt/slides/slide{}.xml", i + 1));
                continue;
            }
            if !to.starts_with("ppt/media/") {
                queue.push((to, 0));
            }
        }
        found.push((path, id, rels));
    }

    let mut parts = Vec::with_capacity(found.len());
    for (path, master_id, rels) in found {
        let data = read(archive, &path)?;
        let mut part = PptTemplatePart {
            path: names[&path].clone(),
            content_type: type_of(&path).unwrap_or_else(|| "application/octet-stream".into()),
            master_id,
            ..Default::default()
        };
        match String::from_utf8(data) {
            Ok(xml) if path.ends_with(".xml") => part.xml = xml,
            Ok(text) => part.data_b64 = B64.encode(text),
            Err(e) => part.data_b64 = B64.encode(e.as_bytes()),
        }
        if let Some(mut rels) = rels {
            for rel in rels.nodes_mut() {
                if rel.attr("TargetMode") != Some("External") {
                    let to = resolve(&path, rel.attr("Target")?);
                    let to = names.get(&to).unwrap_or(&to);
                    let to = format!("../{}", to.strip_prefix("ppt/")?);
                    rel.set_attr("Target", &to);
                }
            }
            part.rels = rels.to_xml();
        }
        parts.push(part);
    }
    Some((parts, names))
}

/// Give a theme another first accent colour.
pub fn set_accent1(theme_xml: &str, hex: &str) -> Option<String> {
    let mut theme = Node::parse(theme_xml)?;
    let accent = theme
        .child_mut("a:themeElements")?
        .child_mut("a:clrScheme")?
        .child_mut("a:accent1")?;
    accent.kids = vec![Item::Node(Node::new("a:srgbClr", &[("val", hex)]))];
    Some(theme.to_xml())
}

/// Namespaces that a slide declares, other than those that every slide has.
pub fn namespaces(slide: &Node) -> Vec<(String, String)> {
    let known = ["xmlns:a", "xmlns:p", "xmlns:r"];
    let new = |k: &str| k.starts_with("xmlns:") && !known.contains(&k);
    slide
        .attrs
        .iter()
        .filter(|(k, _)| new(k))
        .cloned()
        .collect()
}

/// Declare those of `names` that `node` uses, so that it can be put into another slide.
pub fn declare(node: &mut Node, names: &[(String, String)]) {
    let xml = node.to_xml();
    for (k, v) in names {
        let prefix = &k[6..];
        let used = xml.contains(&format!("{prefix}:"))
            || xml.split("Requires=\"").skip(1).any(|r| {
                let list = r.split('"').next().unwrap_or("");
                list.split(' ').any(|p| p == prefix)
            });
        if used && node.attr(k).is_none() {
            node.set_attr(k, v);
        }
    }
}

/// The timing of a slide, or nothing if it needs other parts of the file.
pub fn read_timing(slide_xml: &str) -> String {
    let find = || {
        let slide = Node::parse(slide_xml)?;
        let timing = slide.nodes().find(|n| {
            n.name == "p:timing"
                || n.name == "mc:AlternateContent"
                    && n.nodes().any(|choice| choice.child("p:timing").is_some())
        })?;
        let mut timing = timing.clone();
        declare(&mut timing, &namespaces(&slide));
        let xml = timing.to_xml();
        (!xml.contains(" r:")).then_some(xml)
    };
    find().unwrap_or_default()
}

/// The colour map of a slide that does not use the one of its design.
pub fn read_color_map(slide_xml: &str) -> String {
    Node::parse(slide_xml)
        .and_then(|s| s.child("p:clrMapOvr").cloned())
        .filter(|m| m.child("a:overrideClrMapping").is_some())
        .map_or_else(String::new, |m| m.to_xml())
}

/// Whether the timing animates single paragraphs.
pub fn timing_uses_text(xml: &str) -> bool {
    xml.contains("<p:txEl")
}

/// Point the timing to the new shape IDs. `None` if one of its shapes is gone.
pub fn write_timing(xml: &str, ids: &HashMap<String, usize>) -> Option<String> {
    let mut timing = Node::parse(xml)?;
    let mut complete = true;
    timing.visit_mut(&mut |n| {
        if let Some(old) = n.attr("spid").map(str::to_string) {
            match ids.get(&old) {
                Some(new) => n.set_attr("spid", &new.to_string()),
                None => complete = false,
            }
        }
    });
    complete.then(|| timing.to_xml())
}

/// An element that was written to the slide.
pub struct Written<'a> {
    pub xml: Range<usize>,
    pub groups: &'a [PptGroup],
    /// Left, top, right, bottom in EMU
    pub bounds: [i64; 4],
}

/// The bounds of a rotated rectangle.
pub fn bounds(x: i64, y: i64, w: i64, h: i64, rotation_deg: f64) -> [i64; 4] {
    let (sin, cos) = rotation_deg.to_radians().sin_cos();
    let (w, h) = (w as f64, h as f64);
    let (cx, cy) = (x as f64 + w / 2.0, y as f64 + h / 2.0);
    let dx = (w * cos.abs() + h * sin.abs()) / 2.0;
    let dy = (w * sin.abs() + h * cos.abs()) / 2.0;
    [cx - dx, cy - dy, cx + dx, cy + dy].map(|v| v.round() as i64)
}

/// Put the groups around their elements again. Elements that another one has come between, or
/// that are the only one left, stay outside. New IDs start at `next_id` and are added to `ids`.
pub fn write_groups(
    xml: &str,
    items: &[Written<'_>],
    depth: usize,
    next_id: &mut usize,
    ids: &mut HashMap<String, usize>,
) -> String {
    let mut out = String::new();
    let mut i = 0;
    while i < items.len() {
        let Some(group) = items[i].groups.get(depth) else {
            out.push_str(&xml[items[i].xml.clone()]);
            i += 1;
            continue;
        };
        let same = |w: &&Written<'_>| w.groups.get(depth).is_some_and(|g| g.id == group.id);
        let n = items[i..].iter().take_while(same).count();
        let members = &items[i..i + n];
        i += n;
        if n < 2 {
            out.push_str(&write_groups(xml, members, depth + 1, next_id, ids));
            continue;
        }
        let id = *next_id;
        *next_id += 1;
        ids.entry(group.id.clone()).or_insert(id);
        let edge = |k: usize| members.iter().map(move |w| w.bounds[k]);
        let (x, y) = (edge(0).min().unwrap_or(0), edge(1).min().unwrap_or(0));
        let w = edge(2).max().unwrap_or(0) - x;
        let h = edge(3).max().unwrap_or(0) - y;
        let descr = match group.alt_text.as_str() {
            "" => String::new(),
            alt => format!(r#" descr="{}""#, escape(alt)),
        };
        out.push_str(&format!(
            r#"<p:grpSp><p:nvGrpSpPr><p:cNvPr id="{id}" name="{}"{descr}/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/><a:chOff x="{x}" y="{y}"/><a:chExt cx="{w}" cy="{h}"/></a:xfrm></p:grpSpPr>"#,
            escape(&group.name)
        ));
        out.push_str(&write_groups(xml, members, depth + 1, next_id, ids));
        out.push_str("</p:grpSp>");
    }
    out
}

/// The first use of each ID, for elements that may have been copied.
pub fn first_ids<'a>(ids: impl Iterator<Item = (&'a str, usize)>) -> HashMap<String, usize> {
    let mut seen = HashSet::new();
    ids.filter(|(old, _)| !old.is_empty() && seen.insert(*old))
        .map(|(old, new)| (old.to_string(), new))
        .collect()
}

#[cfg(test)]
mod tests {
    use super::*;

    fn group(id: &str) -> PptGroup {
        PptGroup {
            id: id.into(),
            name: format!("G{id}"),
            ..Default::default()
        }
    }

    #[test]
    fn groups_wrap_neighbours_only() {
        let (a, ab) = ([group("7")], [group("7"), group("8")]);
        let item = |i: usize, groups| Written {
            xml: i..i + 1,
            groups,
            bounds: [i as i64, 0, i as i64 + 1, 5],
        };
        let items = [
            item(0, &a[..]),
            item(1, &ab[..]),
            item(2, &ab[..]),
            item(3, &[]),
            item(4, &a[..]),
        ];
        let mut ids = HashMap::new();
        let xml = write_groups("ABCDE", &items, 0, &mut 20, &mut ids);
        let short: String = xml
            .replace("</p:grpSp>", ")")
            .split("</p:grpSpPr>")
            .map(|s| match s.find("<p:grpSp>") {
                Some(p) => format!("{}(", &s[..p]),
                None => s.to_string(),
            })
            .collect();
        assert_eq!(short, "(A(BC))DE");
        assert_eq!((ids["7"], ids["8"]), (20, 21));
        assert!(xml.contains(r#"<a:ext cx="3" cy="5"/>"#), "{xml}");
    }

    #[test]
    fn timing_follows_the_shapes() {
        let slide = r#"<p:sld xmlns:p="p" xmlns:x="u"><p:cSld/><p:timing><x:a/><p:spTgt spid="4"/></p:timing></p:sld>"#;
        let kept = read_timing(slide);
        let ids = |old: &str| HashMap::from([(old.to_string(), 9)]);
        let out = write_timing(&kept, &ids("4")).unwrap();
        assert!(
            out.contains(r#"spid="9""#) && out.contains(r#"xmlns:x="u""#),
            "{out}"
        );
        assert_eq!(write_timing(&kept, &ids("5")), None);
    }

    #[test]
    fn targets_are_resolved() {
        assert_eq!(
            resolve("ppt/slides/s.xml", "../theme/t.xml"),
            "ppt/theme/t.xml"
        );
        assert_eq!(resolve("ppt/p.xml", "/ppt/x.xml"), "ppt/x.xml");
        assert_eq!(resolve("ppt/p.xml", "slides/s.xml"), "ppt/slides/s.xml");
    }
}
