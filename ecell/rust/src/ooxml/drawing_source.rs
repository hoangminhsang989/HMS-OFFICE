//! The XML of shapes, pictures and groups as their file holds it, so that saving gives back what
//! this program has no field for: groups, arrow heads, shadows, crops, letters of many formats.

use std::collections::{HashMap, HashSet};

use quick_xml::events::{BytesStart, Event};
use quick_xml::Reader;

use super::drawings_xml::{NS_REL, REL_IMAGE};
use super::reader::RelationshipEntry;
use super::{
    decode_xml_to_utf8, escape_ooxml_text, escape_xml_text, get_attr, get_attr_bool,
    normalize_zip_path, unescape_ooxml_text, OoxmlArchiveCache,
};
use crate::grid::{
    content_type_for_extension, AnchorKind, DrawingObject, DrawingSource, DrawingSourceRel,
    Workbook, EMU_ROT_PER_DEG,
};

const REL_DIAGRAM_DRAWING: &str =
    "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing";

/// One object of a drawing part, as text.
#[derive(Debug, Clone, Default)]
pub(crate) struct RawObject {
    pub(crate) xml: String,
    pub(crate) client_data: String,
    pub(crate) id: u32,
    pub(crate) name: String,
    pub(crate) hidden: bool,
    pub(crate) rotation_deg: f64,
}

/// Cuts a drawing part into its objects, one entry per anchor in the order of the file. An anchor
/// whose object has to be written anew (controls, cameras) has `None`.
pub(crate) fn split_objects(bytes: &[u8]) -> Vec<Option<RawObject>> {
    decode_xml_to_utf8(bytes)
        .and_then(|xml| split_text(&xml))
        .unwrap_or_default()
}

fn split_text(xml: &str) -> Option<Vec<Option<RawObject>>> {
    let mut reader = Reader::from_str(xml);
    let mut out: Vec<Option<RawObject>> = Vec::new();
    // Name spaces declared by each open element above the object.
    let mut scopes: Vec<Vec<(String, String)>> = Vec::new();
    let mut fallback_at: Option<usize> = None;
    let mut choice_at: Option<usize> = None;
    let mut anchor_at: Option<usize> = None;
    let mut object: Option<RawObject> = None;

    loop {
        let start = reader.buffer_position() as usize;
        let event = reader.read_event().ok()?;
        let (e, is_empty) = match event {
            Event::Eof => break,
            Event::End(_) => {
                scopes.pop();
                let depth = scopes.len();
                if anchor_at == Some(depth) {
                    anchor_at = None;
                    out.push(object.take().filter(|o| !o.xml.is_empty()));
                }
                if fallback_at == Some(depth) {
                    fallback_at = None;
                }
                if choice_at == Some(depth) {
                    choice_at = None;
                }
                continue;
            }
            Event::Start(e) => (e, false),
            Event::Empty(e) => (e, true),
            _ => continue,
        };
        let name = e.name();
        let local = name.local_name();
        let tag = local.as_ref();
        let depth = scopes.len();

        if fallback_at.is_none() && anchor_at == Some(depth.wrapping_sub(1)) {
            let slot = object.get_or_insert_with(RawObject::default);
            let is_object = matches!(
                tag,
                "sp" | "cxnSp"
                    | "pic"
                    | "grpSp"
                    | "graphicFrame"
                    | "AlternateContent"
                    | "contentPart"
            );
            if (is_object && slot.xml.is_empty()) || tag == "clientData" {
                let own = declared(&e);
                let head_end = reader.buffer_position() as usize;
                let mut facts = Facts::default();
                if !is_empty {
                    skip_element(&mut reader, is_object.then_some(&mut facts))?;
                }
                let end = reader.buffer_position() as usize;
                let piece = xml.get(start..end)?;
                if is_object {
                    let head = xml.get(start..head_end)?;
                    let mut added = String::new();
                    let mut seen: HashSet<&str> = own.iter().map(|(p, _)| p.as_str()).collect();
                    for (prefix, uri) in scopes.iter().rev().flatten() {
                        if seen.insert(prefix) && uses_prefix(piece, prefix) {
                            let attr = if prefix.is_empty() {
                                "xmlns".to_string()
                            } else {
                                format!("xmlns:{prefix}")
                            };
                            added.push_str(&format!(" {attr}=\"{uri}\""));
                        }
                    }
                    let cut = head.trim_end_matches('>').trim_end_matches('/').len();
                    slot.xml = format!("{}{added}{}", &piece[..cut], &piece[cut..]);
                    (slot.id, slot.name, slot.hidden, slot.rotation_deg) = facts;
                    // Controls belong to the old drawing part, which is written anew.
                    if choice_at.is_some() || piece.contains("compatExt") {
                        slot.xml.clear();
                    }
                } else {
                    slot.client_data = piece.to_string();
                }
                continue;
            }
        }
        if is_empty {
            continue;
        }
        if fallback_at.is_none() && anchor_at.is_none() {
            match tag {
                "Fallback" => fallback_at = Some(depth),
                "Choice" => choice_at = Some(depth),
                "twoCellAnchor" | "oneCellAnchor" | "absoluteAnchor" => {
                    anchor_at = Some(depth);
                    object = None;
                }
                _ => {}
            }
        }
        scopes.push(declared(&e));
    }
    Some(out)
}

fn uses_prefix(piece: &str, prefix: &str) -> bool {
    prefix.is_empty()
        || piece
            .match_indices(&format!("{prefix}:"))
            .any(|(at, _)| at == 0 || !piece.as_bytes()[at - 1].is_ascii_alphanumeric())
        || (piece.contains("Requires=") && piece.contains(prefix))
}

fn declared(e: &BytesStart<'_>) -> Vec<(String, String)> {
    e.attributes()
        .with_checks(false)
        .flatten()
        .filter_map(|a| {
            let key = a.key.as_ref();
            let prefix = if key == "xmlns" {
                ""
            } else {
                key.strip_prefix("xmlns:")?
            };
            Some((prefix.to_string(), a.value.to_string()))
        })
        .collect()
}

type Facts = (u32, String, bool, f64);

/// Reads to the end of the element just opened, noting the number, name and turn of the object.
fn skip_element(reader: &mut Reader<&[u8]>, mut facts: Option<&mut Facts>) -> Option<()> {
    let mut depth = 1usize;
    let (mut named, mut placed) = (false, false);
    while depth > 0 {
        let event = reader.read_event().ok()?;
        let e = match event {
            Event::Start(ref e) => {
                depth += 1;
                e
            }
            Event::Empty(ref e) => e,
            Event::End(_) => {
                depth -= 1;
                continue;
            }
            Event::Eof => return None,
            _ => continue,
        };
        let Some(facts) = facts.as_deref_mut() else {
            continue;
        };
        match e.name().local_name().as_ref() {
            "cNvPr" if !named => {
                named = true;
                facts.0 = get_attr(e, "id")
                    .and_then(|v| v.trim().parse().ok())
                    .unwrap_or(0);
                facts.1 = get_attr(e, "name").map_or_else(String::new, |v| unescape_ooxml_text(&v));
                facts.2 = get_attr_bool(e, "hidden").unwrap_or(false);
            }
            "xfrm" if !placed => {
                placed = true;
                let rot = get_attr(e, "rot").and_then(|v| v.trim().parse::<f64>().ok());
                facts.3 = rot.unwrap_or(0.0) / EMU_ROT_PER_DEG;
            }
            _ => {}
        }
    }
    Some(())
}

/// Ties a piece to the parts it names. `None` if one of them is missing.
#[allow(clippy::too_many_arguments)]
pub(crate) fn source_of(
    raw: RawObject,
    rel_map: &HashMap<&str, &RelationshipEntry>,
    cache: &OoxmlArchiveCache,
    wb: &mut Workbook,
    managed_media_lower: &mut HashSet<String>,
    anchor: &AnchorKind,
    rotation_deg: f64,
    locked: bool,
) -> Option<DrawingSource> {
    let mut ids = rel_ids(&raw.xml);
    ids.sort();
    ids.dedup();
    let mut rels: Vec<DrawingSourceRel> = Vec::with_capacity(ids.len());
    let mut diagram = None;
    let mut take = |id: &str, wb: &mut Workbook, needed: bool| -> Option<()> {
        let Some(rel) = rel_map.get(id) else {
            return (!needed).then_some(());
        };
        let mut kept = DrawingSourceRel {
            id: id.to_string(),
            rel_type: rel.rel_type.clone(),
            target: rel.target.clone(),
            external: rel.is_external,
            media_id: None,
        };
        if !rel.is_external {
            kept.target = normalize_zip_path(&rel.target);
            let bytes = cache.get_part(&kept.target)?;
            if rel.rel_type == REL_IMAGE {
                let ext = kept.target.rsplit_once('.').map(|(_, e)| e.to_string());
                let kind = ext.as_deref().and_then(content_type_for_extension);
                if let Ok(id) = wb.intern_media(bytes.to_vec(), kind, ext.as_deref()) {
                    kept.media_id = Some(id);
                    managed_media_lower.insert(kept.target.to_ascii_lowercase());
                }
            } else if rel.rel_type.ends_with("/diagramData") {
                let data = decode_xml_to_utf8(bytes)?;
                let drawn = rel_map
                    .values()
                    .find(|r| {
                        r.rel_type == REL_DIAGRAM_DRAWING
                            && data.contains(&format!("relId=\"{}\"", r.id))
                    })
                    .map(|r| r.id.clone());
                diagram = drawn;
            }
        }
        rels.push(kept);
        Some(())
    };
    for id in ids.iter().filter(|id| !id.is_empty()) {
        take(id, wb, true)?;
    }
    let mut drawn_xml = None;
    if let Some(id) = diagram.take() {
        if !ids.contains(&id) {
            if let Some(rel) = rel_map.get(id.as_str()).filter(|r| !r.is_external) {
                let target = normalize_zip_path(&rel.target);
                drawn_xml = cache.get_part(&target).and_then(decode_xml_to_utf8);
                rels.push(DrawingSourceRel {
                    id,
                    rel_type: rel.rel_type.clone(),
                    target,
                    external: false,
                    media_id: None,
                });
            }
        }
    }
    Some(DrawingSource {
        xml: raw.xml,
        rels,
        anchor: anchor.clone(),
        rotation_deg,
        client_data: raw.client_data,
        locked,
        diagram_xml: drawn_xml,
    })
}

fn rel_prefixes(xml: &str) -> HashSet<String> {
    let mut found: HashSet<String> = HashSet::new();
    for (at, _) in xml.match_indices("xmlns:") {
        let rest = &xml[at + 6..];
        if let Some((prefix, value)) = rest.split_once('=') {
            let value = value.trim_start_matches(['"', '\'']);
            if value.starts_with(NS_REL)
                && !value[NS_REL.len()..].starts_with('/')
                && prefix.len() < 20
            {
                found.insert(prefix.trim().to_string());
            }
        }
    }
    found
}

/// Relationship numbers a piece of drawing XML uses.
pub(crate) fn rel_ids(xml: &str) -> Vec<String> {
    let prefixes = rel_prefixes(xml);
    let mut reader = Reader::from_str(xml);
    let mut out = Vec::new();
    loop {
        match reader.read_event() {
            Ok(Event::Start(e) | Event::Empty(e)) => {
                for a in e.attributes().with_checks(false).flatten() {
                    let key = a.key.as_ref();
                    if key
                        .split_once(':')
                        .is_some_and(|(p, _)| prefixes.contains(p))
                    {
                        out.push(a.value.to_string());
                    }
                }
            }
            Ok(Event::Eof) | Err(_) => return out,
            _ => {}
        }
    }
}

/// Whether a turn of `deg` lays the box on its side: Excel then anchors the turned box.
pub(crate) fn lies_on_side(deg: f64) -> bool {
    let turn = deg.rem_euclid(180.0);
    (45.0..135.0).contains(&turn)
}

/// The XML of `d` for a file: the kept text with the name, place and links of today.
/// `frame` is the place on the sheet in EMU: left, top, width, height.
pub(crate) fn source_for_file(
    d: &DrawingObject,
    source: &DrawingSource,
    ids: &HashMap<String, String>,
    frame: (i64, i64, i64, i64),
) -> String {
    let xml = source.xml.as_str();
    let prefixes = rel_prefixes(xml);
    let moved = source.anchor != d.anchor || source.rotation_deg != d.rotation_deg;
    let (x, y, mut cx, mut cy) = frame;
    let (mut x, mut y) = (x, y);
    if lies_on_side(d.rotation_deg) {
        (x, y) = (x + (cx - cy) / 2, y + (cy - cx) / 2);
        std::mem::swap(&mut cx, &mut cy);
    }

    let mut reader = Reader::from_str(xml);
    let mut out = String::with_capacity(xml.len() + 64);
    let (mut named, mut placed) = (false, false);
    // Inside the first `xfrm`, whose first `off` and `ext` are the place of the object.
    let (mut in_xfrm, mut off_done, mut ext_done) = (false, false, false);
    loop {
        let start = reader.buffer_position() as usize;
        let Ok(event) = reader.read_event() else {
            return xml.to_string();
        };
        let end = reader.buffer_position() as usize;
        let piece = &xml[start..end];
        let (e, is_empty) = match event {
            Event::Eof => break,
            Event::Start(e) => (e, false),
            Event::Empty(e) => (e, true),
            Event::End(e) => {
                if in_xfrm && e.name().local_name().as_ref() == "xfrm" {
                    in_xfrm = false;
                }
                out.push_str(piece);
                continue;
            }
            _ => {
                out.push_str(piece);
                continue;
            }
        };
        let name = e.name();
        let local = name.local_name();
        let mut set: Vec<(&str, Option<String>)> = Vec::new();
        match local.as_ref() {
            "cNvPr" if !named => {
                named = true;
                set.push(("id", Some(d.id.to_string())));
                set.push(("name", Some(escape_xml_text(&escape_ooxml_text(&d.name)))));
                set.push(("hidden", d.hidden.then(|| "1".to_string())));
                if let crate::grid::DrawingKind::Picture { description, .. } = &d.kind {
                    let text = escape_xml_text(&escape_ooxml_text(description));
                    set.push(("descr", (!text.is_empty()).then_some(text)));
                }
            }
            "xfrm" if !placed => {
                placed = true;
                in_xfrm = !is_empty;
                if moved {
                    let rot = (d.rotation_deg * EMU_ROT_PER_DEG).round() as i64;
                    set.push(("rot", (rot != 0).then(|| rot.to_string())));
                }
            }
            "off" if in_xfrm && !off_done => {
                off_done = true;
                if moved {
                    set.push(("x", Some(x.to_string())));
                    set.push(("y", Some(y.to_string())));
                }
            }
            "ext" if in_xfrm && !ext_done => {
                ext_done = true;
                if moved {
                    set.push(("cx", Some(cx.to_string())));
                    set.push(("cy", Some(cy.to_string())));
                }
            }
            _ => {}
        }
        for a in e.attributes().with_checks(false).flatten() {
            let key = a.key.as_ref();
            if key
                .split_once(':')
                .is_some_and(|(p, _)| prefixes.contains(p))
            {
                if let Some(new) = ids.get(a.value.as_ref()) {
                    if *new != a.value {
                        // The name lives in `xml`, which outlives the event.
                        if let Some(at) = piece.find(key) {
                            set.push((&piece[at..at + key.len()], Some(new.clone())));
                        }
                    }
                }
            }
        }
        if set.is_empty() {
            out.push_str(piece);
            continue;
        }
        out.push('<');
        out.push_str(name.as_ref());
        let mut left = set;
        for a in e.attributes().with_checks(false).flatten() {
            let key = a.key.as_ref();
            let value = match left.iter().position(|(k, _)| *k == key) {
                Some(i) => match left.remove(i).1 {
                    Some(v) => v,
                    None => continue,
                },
                None => a.value.to_string(),
            };
            out.push_str(&format!(" {key}=\"{}\"", value.replace('"', "&quot;")));
        }
        for (key, value) in left {
            if let Some(v) = value {
                out.push_str(&format!(" {key}=\"{}\"", v.replace('"', "&quot;")));
            }
        }
        out.push_str(if is_empty { "/>" } else { ">" });
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::grid::{AnchorKind, DrawingKind, ShapePreset, ShapeStyle};

    const DRAWING: &str = r#"<?xml version="1.0"?><xdr:wsDr xmlns:xdr="urn:x" xmlns:a="urn:a" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><xdr:twoCellAnchor><xdr:from/><xdr:to/><xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="4" name="A &amp; B"/></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm rot="5400000"><a:off x="1" y="2"/><a:ext cx="30" cy="10"/><a:chOff x="0" y="0"/><a:chExt cx="3" cy="1"/></a:xfrm></xdr:grpSpPr><xdr:sp><xdr:nvSpPr><xdr:cNvPr id="5" name="in"/></xdr:nvSpPr><a:blip r:embed="rId7"/></xdr:sp></xdr:grpSp><xdr:clientData fPrintsWithSheet="0"/></xdr:twoCellAnchor><xdr:oneCellAnchor><xdr:sp macro=""><xdr:cNvPr id="6" name="x"/></xdr:sp><xdr:clientData/></xdr:oneCellAnchor></xdr:wsDr>"#;

    #[test]
    fn cuts_objects_and_puts_them_back_moved() {
        let got = split_objects(DRAWING.as_bytes());
        assert_eq!(got.len(), 2);
        let group = got[0].clone().unwrap();
        assert_eq!((group.id, group.name.as_str()), (4, "A & B"));
        assert_eq!(group.rotation_deg, 90.0);
        assert_eq!(
            group.client_data,
            r#"<xdr:clientData fPrintsWithSheet="0"/>"#
        );
        assert_eq!(rel_ids(&group.xml), vec!["rId7"]);
        assert!(!got[1].as_ref().unwrap().xml.contains("xmlns:r="));

        let place = |x_emu| AnchorKind::Absolute {
            x_emu,
            y_emu: 0,
            width_emu: 10,
            height_emu: 30,
        };
        let source = DrawingSource {
            xml: group.xml,
            rels: Vec::new(),
            anchor: place(0),
            rotation_deg: 90.0,
            client_data: group.client_data,
            locked: false,
            diagram_xml: None,
        };
        let mut d = DrawingObject {
            source: None,
            id: 9,
            name: "C \"<".to_string(),
            anchor: place(0),
            z_order: 0,
            rotation_deg: 90.0,
            hidden: false,
            locked: false,
            kind: DrawingKind::Shape {
                preset: ShapePreset::Rect,
                text: String::new(),
                style: ShapeStyle::default(),
            },
        };
        let ids = HashMap::from([("rId7".to_string(), "rId2".to_string())]);
        let same = source_for_file(&d, &source, &ids, (100, 100, 10, 30));
        assert!(same.contains(r#"id="9" name="C &quot;&lt;""#), "{same}");
        assert!(same.contains(r#"<a:off x="1" y="2"/><a:ext cx="30" cy="10"/>"#));
        assert!(same.contains(r#"r:embed="rId2""#));
        assert!(same.contains(r#"<xdr:cNvPr id="5" name="in"/>"#));
        d.anchor = place(100);
        let moved = source_for_file(&d, &source, &ids, (100, 100, 10, 30));
        assert!(
            moved.contains(
                r#"rot="5400000"><a:off x="90" y="110"/><a:ext cx="30" cy="10"/><a:chOff x="0" y="0"/>"#
            ),
            "{moved}"
        );
    }
}
