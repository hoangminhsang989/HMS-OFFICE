//! Objects on a slide that the editor cannot change inside: SmartArt, embedded files, videos,
//! 3D models, ink and other new content.
//!
//! [`extract`] takes them out of the slide and leaves a picture in their place, so that the
//! position, group and animations are read like those of a picture. The object keeps its XML and
//! the parts that it uses, and [`PptObject::write`] puts them back.

use std::collections::{HashMap, HashSet};
use std::io::Cursor;

use serde::{Deserialize, Serialize};
use zip::ZipArchive;

use crate::ppt_inherit::clean;
use crate::ppt_keep::{self, PptTemplatePart};
use crate::ppt_ooxml::PptElement;
use crate::xml_util::{escape, Item, Node};
use crate::{ppt_look, ppt_outline};

const EMU_PER_PT: f64 = 12700.0;
/// Where the parts of an object are until they are written
const PART_DIR: &str = "ppt/object";
const REL_TYPES: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct PptObject {
    pub xml: String,
    #[serde(default)]
    pub parts: Vec<PptTemplatePart>,
    #[serde(default)]
    pub rels: Vec<PptObjectRel>,
    /// The place in the file, see [`frame`]
    #[serde(default)]
    pub frame: [f64; 7],
    /// What the editor shows, in an area of `preview_size` points
    #[serde(default)]
    pub preview: Vec<PptElement>,
    #[serde(default)]
    pub preview_size: [f64; 2],
}

/// A relationship from the slide to something that the object uses.
#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct PptObjectRel {
    pub id: String,
    pub kind: String,
    pub target: String,
    #[serde(default)]
    pub external: bool,
}

/// Path and content of each part.
type Files = Vec<(String, Vec<u8>)>;

/// Position, size, rotation and flips of an element.
pub fn frame(el: &PptElement) -> [f64; 7] {
    let flip = |on| if on { 1.0 } else { 0.0 };
    let [h, v] = [flip(el.flip_h), flip(el.flip_v)];
    [el.x_pt, el.y_pt, el.w_pt, el.h_pt, el.rotation_deg, h, v]
}

pub fn graphic_uri(shape: &Node) -> &str {
    shape
        .at(&["a:graphic", "a:graphicData"])
        .and_then(|d| d.attr("uri"))
        .unwrap_or("")
}

fn is_object(shape: &Node) -> bool {
    match shape.name.as_str() {
        "mc:AlternateContent" | "p:contentPart" | "p14:contentPart" => true,
        "p:graphicFrame" => {
            let uri = graphic_uri(shape);
            !uri.is_empty() && !uri.ends_with("/table") && !uri.ends_with("/chart")
        }
        "p:pic" => shape.at(&["p:nvPicPr", "p:nvPr"]).is_some_and(|nv| {
            nv.child("a:videoFile").is_some() || nv.child("a:quickTimeFile").is_some()
        }),
        _ => false,
    }
}

/// The shapes that stand for the object: itself, or one for each version of its content.
fn shapes(object: &mut Node) -> Vec<&mut Node> {
    if object.name != "mc:AlternateContent" {
        return vec![object];
    }
    let versions = object.nodes_mut();
    versions.flat_map(|version| version.nodes_mut()).collect()
}

fn c_nv_pr(shape: &mut Node) -> Option<&mut Node> {
    let nv = shape.nodes_mut().find(|n| {
        let name = n.name.rsplit(':').next().unwrap_or("");
        name.starts_with("nv")
    })?;
    nv.nodes_mut().find(|n| n.name.ends_with(":cNvPr"))
}

/// Links to slides by their ID break when the slides change, so these show their picture instead.
fn is_zoom(shape: &Node) -> bool {
    let xml = shape.to_xml();
    ["pslz:", "psez:", "psuz:"].iter().any(|p| xml.contains(p))
}

/// Take the objects out of a slide. Each one leaves a `p:pic` with its index in `hmsObject`.
pub fn extract(slide_xml: &str) -> Option<(String, Vec<Node>)> {
    let mut slide = Node::parse(slide_xml)?;
    let names = ppt_keep::namespaces(&slide);
    let tree = slide.child_mut("p:cSld")?.child_mut("p:spTree")?;
    let mut found = Vec::new();
    take(tree, &names, &mut found).then(|| (slide.to_xml(), found))
}

fn take(tree: &mut Node, names: &[(String, String)], found: &mut Vec<Node>) -> bool {
    let mut changed = false;
    let mut out = Vec::with_capacity(tree.kids.len());
    for kid in std::mem::take(&mut tree.kids) {
        match kid {
            Item::Node(mut group) if group.name == "p:grpSp" => {
                changed |= take(&mut group, names, found);
                out.push(Item::Node(group));
            }
            Item::Node(zoom) if zoom.name == "mc:AlternateContent" && is_zoom(&zoom) => {
                changed = true;
                let shown = zoom.child("mc:Fallback").cloned().unwrap_or_default();
                out.extend(shown.kids);
            }
            Item::Node(mut object) if is_object(&object) => {
                changed = true;
                if let Some(pic) = stand_in(&mut object, found.len()) {
                    ppt_keep::declare(&mut object, names);
                    found.push(object);
                    out.push(Item::Node(pic));
                }
            }
            other => out.push(other),
        }
    }
    tree.kids = out;
    changed
}

fn stand_in(object: &mut Node, index: usize) -> Option<Node> {
    let shape = shapes(object).into_iter().next()?;
    let mut c_nv = Node::new("p:cNvPr", &[("hmsObject", &index.to_string())]);
    for (k, v) in &c_nv_pr(shape)?.attrs {
        c_nv.set_attr(k, v);
    }
    let ph = shape
        .nodes()
        .find_map(|nv| nv.child("p:nvPr")?.child("p:ph").cloned());
    let mut nv_pr = Node::new("p:nvPr", &[]);
    nv_pr.kids.extend(ph.map(Item::Node));
    let nv = Node::new("p:nvPicPr", &[])
        .with(c_nv)
        .with(Node::new("p:cNvPicPr", &[]))
        .with(nv_pr);
    let mut sp_pr = Node::new("p:spPr", &[]);
    if let Some(mut xfrm) = xfrm(shape).cloned() {
        xfrm.name = "a:xfrm".into();
        sp_pr = sp_pr.with(xfrm);
    }
    Some(Node::new("p:pic", &[]).with(nv).with(sp_pr))
}

fn xfrm(shape: &Node) -> Option<&Node> {
    let own = |n: &&Node| n.name.ends_with(":xfrm");
    let props = |n: &&Node| n.name == "p:spPr" || n.name == "p:grpSpPr";
    shape
        .nodes()
        .find(own)
        .or_else(|| shape.nodes().find(props)?.child("a:xfrm"))
}

fn move_to(shape: &mut Node, to: &[f64; 7]) {
    let emu = |v: f64| ((v * EMU_PER_PT).round() as i64).to_string();
    let [x, y, w, h, rotation, flip_h, flip_v] = *to;
    let framed = shape.nodes().any(|n| n.name.ends_with(":xfrm"));
    let place = if framed {
        shape.nodes_mut().find(|n| n.name.ends_with(":xfrm"))
    } else {
        let props = |n: &&mut Node| n.name == "p:spPr" || n.name == "p:grpSpPr";
        let props = shape.nodes_mut().find(props);
        props.map(|p| p.child_or_first("a:xfrm"))
    };
    let Some(place) = place else { return };
    for (name, attrs) in [
        ("a:off", [("x", x), ("y", y)]),
        ("a:ext", [("cx", w), ("cy", h)]),
    ] {
        if place.child(name).is_none() {
            place.kids.push(Item::Node(Node::new(name, &[])));
        }
        if let Some(n) = place.child_mut(name) {
            attrs.iter().for_each(|(k, v)| n.set_attr(k, &emu(*v)));
        }
    }
    if !framed {
        for (k, v) in [
            ("rot", rotation * 60000.0),
            ("flipH", flip_h),
            ("flipV", flip_v),
        ] {
            if v != 0.0 || place.attr(k).is_some() {
                place.set_attr(k, &format!("{}", v.round()));
            }
        }
    }
}

/// The picture in an embedded object, which can be shown without the program that made it.
fn ole_picture(shape: &mut Node) -> Option<&mut Node> {
    shape
        .child_mut("a:graphic")?
        .child_mut("a:graphicData")?
        .child_mut("p:oleObj")?
        .child_mut("p:pic")
}

/// Leave only the version of an embedded object that has its picture. The other one takes it
/// from a VML drawing that all objects of the slide share.
fn without_vml(
    shape: &mut Node,
    archive: &mut ZipArchive<Cursor<&[u8]>>,
    slide: &str,
    rels: &Node,
) -> Option<()> {
    let place = xfrm(shape).cloned();
    let data = shape.child_mut("a:graphic")?.child_mut("a:graphicData")?;
    if let Some(alt) = data.child("mc:AlternateContent") {
        let with_pic = alt.nodes().find_map(|version| {
            let ole = version.child("p:oleObj")?;
            ole.child("p:pic").is_some().then(|| ole.clone())
        });
        let first = || alt.nodes().find_map(|v| v.child("p:oleObj")).cloned();
        let ole = with_pic.or_else(first)?;
        data.kids = vec![Item::Node(ole)];
    }
    let ole = data.child_mut("p:oleObj")?;
    let spid = ole.attr("spid").unwrap_or("").to_string();
    ole.attrs.retain(|(k, _)| k != "spid");
    if ole.child("p:pic").is_some() {
        return Some(());
    }
    // PowerPoint 2007: make the picture from the VML drawing
    let vml_rel = rels
        .nodes()
        .find(|r| r.attr("Type").is_some_and(|t| t.ends_with("/vmlDrawing")))?;
    let vml_path = ppt_keep::resolve(slide, vml_rel.attr("Target")?);
    let mut vml = ppt_keep::read_node(archive, &vml_path)?;
    let mut image = None;
    vml.visit_mut(&mut |n| {
        if n.attr("id") == Some(&spid) || n.attr("o:spid") == Some(&spid) {
            image = image.take().or(n.child("v:imagedata").cloned());
        }
    });
    let id = image?.attr("o:relid")?.to_string();
    let vml_rels = ppt_keep::read_node(archive, &ppt_keep::rels_path(&vml_path))?;
    let rel = vml_rels.nodes().find(|r| r.attr("Id") == Some(&id))?;
    let file = rel.attr("Target")?.rsplit('/').next()?.to_string();
    let mut place = place?;
    place.name = "a:xfrm".into();
    // `read` turns this into a relationship
    let blip = Node::new("a:blip", &[("r:embed", &format!("media:{file}"))]);
    let fill = Node::new("p:blipFill", &[])
        .with(blip)
        .with(Node::new("a:stretch", &[]).with(Node::new("a:fillRect", &[])));
    let rect = Node::new("a:prstGeom", &[("prst", "rect")]).with(Node::new("a:avLst", &[]));
    let nv = Node::new("p:nvPicPr", &[])
        .with(Node::new("p:cNvPr", &[("id", "0"), ("name", "")]))
        .with(Node::new("p:cNvPicPr", &[]))
        .with(Node::new("p:nvPr", &[]));
    let props = Node::new("p:spPr", &[]).with(place).with(rect);
    ole.kids.push(Item::Node(
        Node::new("p:pic", &[]).with(nv).with(fill).with(props),
    ));
    Some(())
}

/// Read what `object`, a node from [`extract`], uses. `order` has the position of each slide.
///
/// `None` if a part is missing, because PowerPoint does not open a file with such an object.
pub fn read(
    archive: &mut ZipArchive<Cursor<&[u8]>>,
    slide: &str,
    mut object: Node,
    order: &HashMap<String, usize>,
) -> Option<PptObject> {
    let rels = ppt_keep::read_node(archive, &ppt_keep::rels_path(slide)).unwrap_or_default();
    if graphic_uri(&object).ends_with("/ole") {
        let _ = without_vml(&mut object, archive, slide, &rels);
    }
    let mut ids: Vec<String> = Vec::new();
    object.visit_mut(&mut |n| {
        for (k, v) in &n.attrs {
            if k.starts_with("r:") && !v.is_empty() && !ids.contains(v) {
                ids.push(v.clone());
            }
        }
    });
    let find = |id: &str| rels.nodes().find(|r| r.attr("Id") == Some(id));
    let is = |r: &Node, kind: &str| r.attr("Type").is_some_and(|t| t.ends_with(kind));
    // The data of SmartArt names the drawing by the ID that it has in the slide
    for i in 0..ids.len() {
        let Some(rel) = find(&ids[i]).filter(|r| is(r, "/diagramData")) else {
            continue;
        };
        let path = ppt_keep::resolve(slide, rel.attr("Target").unwrap_or(""));
        let data = ppt_keep::read_node(archive, &path)
            .unwrap_or_default()
            .to_xml();
        if let Some(id) = drawing_id(&data) {
            ids.push(id.to_string());
        }
    }

    let mut out = PptObject::default();
    for id in ids {
        if let Some(file) = id.strip_prefix("media:") {
            out.rels.push(PptObjectRel {
                kind: format!("{REL_TYPES}/image"),
                target: format!("ppt/media/{file}"),
                id,
                external: false,
            });
        } else if let Some(rel) = find(&id) {
            let target = rel.attr("Target").unwrap_or("");
            let external = rel.attr("TargetMode") == Some("External");
            let target = if external {
                target.to_string()
            } else {
                ppt_keep::resolve(slide, target)
            };
            out.rels.push(PptObjectRel {
                kind: rel.attr("Type").unwrap_or("").into(),
                target,
                id,
                external,
            });
        }
    }
    let start = out.rels.iter().filter(|r| !r.external);
    let start = start.map(|r| r.target.clone()).collect();
    let (parts, names) = ppt_keep::read_parts(archive, start, PART_DIR, order)?;
    out.parts = parts;
    for rel in &mut out.rels {
        if let (false, Some(name)) = (rel.external, names.get(&rel.target)) {
            rel.target = name.clone();
        }
    }
    out.xml = object.to_xml();
    Some(out)
}

fn drawing_id(data_xml: &str) -> Option<&str> {
    let (_, rest) = data_xml.split_once(r#" relId=""#)?;
    rest.split('"').next()
}

/// Shapes that show the object, as a slide. `Some(true)` if they start at the corner of the
/// object, and `Some(false)` if they are where the object is.
pub fn preview_slide(object: &PptObject) -> Option<(String, HashMap<String, String>, bool)> {
    let part = |kind: &str| {
        let rel = object.rels.iter().find(|r| r.kind.ends_with(kind))?;
        object.parts.iter().find(|p| p.path == rel.target)
    };
    let mut rels: HashMap<String, String> = object
        .rels
        .iter()
        .map(|r| (r.id.clone(), r.target.clone()))
        .collect();
    let mut inside = false;
    let shown: Vec<Node> = if let Some(drawing) = part("/diagramDrawing") {
        inside = true;
        let drawing_rels = Node::parse(&drawing.rels).unwrap_or_default();
        rels = drawing_rels
            .nodes()
            .filter_map(|r| Some((r.attr("Id")?.to_string(), r.attr("Target")?.to_string())))
            .collect();
        let xml = drawing
            .xml
            .replace("<dsp:", "<p:")
            .replace("</dsp:", "</p:");
        let drawing = Node::parse(&xml)?;
        let all = drawing.child("p:spTree")?.nodes().cloned();
        all.filter(|n| !n.name.contains("rpSpPr"))
            .flat_map(with_text_box)
            .collect()
    } else if let Some(data) = part("/diagramData") {
        inside = true;
        vec![text_list(&Node::parse(&data.xml)?)]
    } else {
        let mut xml = Node::parse(&object.xml)?;
        if xml.name == "mc:AlternateContent" {
            xml.child("mc:Fallback")?.nodes().cloned().collect()
        } else if xml.name == "p:graphicFrame" {
            vec![ole_picture(&mut xml)?.clone()]
        } else {
            vec![xml]
        }
    };
    let mut shown = shown;
    for shape in &mut shown {
        ppt_outline::draw(shape);
    }
    let mut tree = Node::new("p:spTree", &[]);
    tree.kids = shown.into_iter().map(Item::Node).collect();
    let slide = Node::new("p:sld", &[]).with(Node::new("p:cSld", &[]).with(tree));
    Some((slide.to_xml(), rels, inside))
}

/// The text of a SmartArt shape can have its own place, for which it gets a box of its own.
fn with_text_box(mut shape: Node) -> Vec<Node> {
    let (Some(body), Some(mut place)) = (
        shape.child("p:txBody").cloned(),
        shape.child("p:txXfrm").cloned(),
    ) else {
        return vec![shape];
    };
    place.name = "a:xfrm".into();
    // The rotation of the text adds to that of the shape
    let rotation = |x: Option<&Node>| x.and_then(|x| x.attr("rot")?.parse::<i64>().ok());
    let turned = rotation(xfrm(&shape)).unwrap_or(0) + rotation(Some(&place)).unwrap_or(0);
    place.set_attr("rot", &turned.rem_euclid(21_600_000).to_string());
    let none = || Node::new("a:noFill", &[]);
    let rect = Node::new("a:prstGeom", &[("prst", "rect")]);
    let line = Node::new("a:ln", &[]).with(none());
    let props = Node::new("p:spPr", &[]);
    let props = props.with(place).with(rect).with(none()).with(line);
    let mut text = Node::new("p:sp", &[]);
    text.kids
        .extend(shape.child("p:nvSpPr").cloned().map(Item::Node));
    text = text.with(props);
    text.kids
        .extend(shape.child("p:style").cloned().map(Item::Node));
    shape.remove("p:txBody");
    shape.remove("p:txXfrm");
    vec![shape, text.with(body)]
}

/// The text of SmartArt that has no drawing.
fn text_list(data: &Node) -> Node {
    let mut body = Node::new("p:txBody", &[]).with(Node::new("a:bodyPr", &[]));
    for point in data.child("dgm:ptLst").iter().flat_map(|l| l.nodes()) {
        let paras = point.child("dgm:t").into_iter().flat_map(|t| t.nodes());
        for p in paras.filter(|n| n.name == "a:p" && n.child("a:r").is_some()) {
            body = body.with(p.clone());
        }
    }
    let nv = Node::new("p:nvSpPr", &[]).with(Node::new("p:cNvPr", &[("id", "2")]));
    Node::new("p:sp", &[])
        .with(nv)
        .with(Node::new("p:spPr", &[]))
        .with(body)
}

impl PptObject {
    /// Set the place in the file and the shapes for the editor.
    pub fn set_preview(&mut self, el: &PptElement, mut shown: Vec<PptElement>, inside: bool) {
        self.frame = frame(el);
        self.preview_size = [el.w_pt, el.h_pt];
        if let (false, [only]) = (inside, shown.as_mut_slice()) {
            // The object itself is rotated and flipped
            only.rotation_deg = 0.0;
            (only.flip_h, only.flip_v) = (false, false);
            (only.x_pt, only.y_pt) = (0.0, 0.0);
            self.preview_size = [only.w_pt, only.h_pt];
        } else if !inside {
            let left = shown.iter().map(|s| s.x_pt).fold(f64::MAX, f64::min);
            let top = shown.iter().map(|s| s.y_pt).fold(f64::MAX, f64::min);
            for s in &mut shown {
                s.x_pt -= left;
                s.y_pt -= top;
            }
        }
        for s in &mut shown {
            ppt_look::tidy(s);
            if inside && s.w_pt <= 0.0 {
                [s.w_pt, s.h_pt] = self.preview_size;
            }
        }
        self.preview = shown;
    }

    /// The parts to write for the object number `k` of the file.
    ///
    /// The drawing of SmartArt has a fixed size. Without it, PowerPoint makes a new one.
    pub fn parts(&self, k: usize, el: &PptElement) -> Vec<(String, &PptTemplatePart)> {
        let old = self
            .rels
            .iter()
            .filter(|r| self.resized(el) && r.kind.ends_with("/diagramDrawing"));
        let old: HashSet<&str> = old.map(|r| r.target.as_str()).collect();
        self.parts
            .iter()
            .filter(|p| !old.contains(p.path.as_str()))
            .map(|p| (p.path.replacen(PART_DIR, &format!("{PART_DIR}{k}"), 1), p))
            .collect()
    }

    fn resized(&self, el: &PptElement) -> bool {
        let differs = |a: f64, b: f64| (a - b).abs() > 0.05;
        differs(el.w_pt, self.frame[2]) || differs(el.h_pt, self.frame[3])
    }

    /// The XML for the slide, the relationships and the content of the parts.
    pub fn write(
        &self,
        k: usize,
        el: &PptElement,
        shape_id: usize,
        next_rid: &mut u32,
        slides: usize,
    ) -> Option<(String, String, Files)> {
        use base64::engine::general_purpose::STANDARD as B64;
        use base64::Engine;

        let mut object = Node::parse(&self.xml)?;
        let parts = self.parts(k, el);
        let mut ids: HashMap<&str, String> = HashMap::new();
        let mut rels = String::new();
        for rel in &self.rels {
            let target = if rel.external {
                rel.target.clone()
            } else if rel.target.starts_with(PART_DIR) {
                let own = parts.iter().find(|(_, p)| p.path == rel.target);
                let Some((path, _)) = own else { continue };
                path.replacen("ppt/", "../", 1)
            } else {
                on_slide(&rel.target, slides).replacen("ppt/", "../", 1)
            };
            let id = format!("rId{next_rid}");
            *next_rid += 1;
            let mode = if rel.external {
                r#" TargetMode="External""#
            } else {
                ""
            };
            rels.push_str(&format!(
                r#"<Relationship Id="{id}" Type="{}" Target="{}"{mode}/>"#,
                escape(&rel.kind),
                escape(&target)
            ));
            ids.insert(&rel.id, id);
        }
        object.visit_mut(&mut |n| {
            for (name, value) in &mut n.attrs {
                if let (true, Some(id)) = (name.starts_with("r:"), ids.get(value.as_str())) {
                    *value = id.clone();
                }
            }
        });

        let to = frame(el);
        let moved = to
            .iter()
            .zip(&self.frame)
            .any(|(a, b)| (a - b).abs() > 0.05);
        for shape in shapes(&mut object) {
            if let Some(c_nv) = c_nv_pr(shape) {
                c_nv.set_attr("id", &shape_id.to_string());
                if !el.name.trim().is_empty() {
                    c_nv.set_attr("name", &clean(el.name.trim()));
                }
                if !el.alt_text.is_empty() {
                    c_nv.set_attr("descr", &clean(&el.alt_text));
                }
                c_nv.attrs.retain(|(name, _)| name != "hidden");
                if el.hidden {
                    c_nv.set_attr("hidden", "1");
                }
            }
            if moved || !el.groups.is_empty() {
                move_to(shape, &to);
                if let Some(pic) = ole_picture(shape) {
                    move_to(pic, &to);
                }
            }
        }

        let mut files = Vec::new();
        for (path, part) in parts {
            let data = if !part.data_b64.is_empty() {
                B64.decode(&part.data_b64).ok()?
            } else if let Some(old) = drawing_id(&part.xml) {
                if let Some(id) = ids.get(old) {
                    let was = format!(r#" relId="{old}""#);
                    let new = format!(r#" relId="{id}""#);
                    part.xml.replacen(&was, &new, 1).into_bytes()
                } else {
                    let mut data = Node::parse(&part.xml)?;
                    data.remove("dgm:extLst");
                    data.to_xml().into_bytes()
                }
            } else {
                part.xml.clone().into_bytes()
            };
            if let (false, Some(mut own)) = (part.rels.is_empty(), Node::parse(&part.rels)) {
                for rel in own.nodes_mut() {
                    if rel.attr("TargetMode") != Some("External") {
                        let to = rel.attr("Target").unwrap_or("").replacen("../", "ppt/", 1);
                        let to = on_slide(&to, slides);
                        let to = to.replacen(PART_DIR, &format!("{PART_DIR}{k}"), 1);
                        rel.set_attr("Target", &to.replacen("ppt/", "../", 1));
                    }
                }
                files.push((ppt_keep::rels_path(&path), own.to_xml().into_bytes()));
            }
            files.push((path, data));
        }
        Some((object.to_xml(), rels, files))
    }
}

/// A link to a slide that is not there any more goes to the last one.
fn on_slide(target: &str, slides: usize) -> String {
    let number = target
        .strip_prefix("ppt/slides/slide")
        .and_then(|t| t.strip_suffix(".xml")?.parse::<usize>().ok());
    match number {
        Some(n) => format!("ppt/slides/slide{}.xml", n.clamp(1, slides.max(1))),
        None => target.to_string(),
    }
}
