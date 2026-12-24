//! What the design of a presentation adds to its slides, for the editor to paint.
//!
//! The writer never uses this: files keep the masters and the layouts themselves.

use crate::ppt_inherit::{Deck, Part};
use crate::ppt_ooxml::{parse_slide_xml, PptElement};
use crate::xml_util::Node;
use serde::{Deserialize, Serialize, Serializer};
use serde_json::Value;
use std::collections::HashMap;

/// A layout or a master, without its placeholders.
#[derive(Debug, Clone, Default, Serialize, Deserialize)]
#[serde(default)]
pub struct PptLook {
    pub layout_type: String,
    /// The look that is painted first, that is, the master of a layout
    pub under: String,
    /// The fonts of the theme for titles and for other text, and those for Vietnamese
    pub fonts: [String; 4],
    pub backdrop: Option<PptBackdrop>,
    #[serde(serialize_with = "without_blanks")]
    pub elements: Vec<PptElement>,
}

/// The fill behind a slide.
#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(default)]
pub struct PptBackdrop {
    /// `linear`, or the shape that a gradient spreads in: `circle`, `rect` or `shape`
    pub gradient: String,
    /// Position from 0 to 1, colour and opacity; one stop is a plain colour
    pub stops: Vec<(f64, String, f64)>,
    pub angle_deg: f64,
    /// The angle is for a square slide
    pub scaled: bool,
    /// Where a gradient that spreads starts: insets from the left, top, right and bottom edge
    pub focus: [f64; 4],
    pub image_name: String,
    /// Opacity of the picture
    pub image_alpha: f64,
    /// The colours that black and white become in the picture
    pub duotone: Vec<String>,
    /// Scale of the picture when it is repeated, else empty
    pub tile: Vec<f64>,
    /// Insets of the picture from the edges of the slide
    pub inset: [f64; 4],
}

/// The design has many shapes, and most of the values in a shape are empty.
fn without_blanks<S: Serializer>(elements: &[PptElement], s: S) -> Result<S::Ok, S::Error> {
    let mut all = serde_json::to_value(elements).map_err(serde::ser::Error::custom)?;
    for el in all.as_array_mut().into_iter().flatten() {
        if let Some(el) = el.as_object_mut() {
            el.retain(|_, v| match v {
                Value::Null | Value::Bool(false) => false,
                Value::String(s) => !s.is_empty(),
                Value::Array(a) => !a.is_empty(),
                _ => true,
            });
        }
    }
    all.serialize(s)
}

/// Drop what only the writer needs, and correct what the reader takes for a sound.
pub fn tidy(el: &mut PptElement) {
    // The reader takes every picture with a media file for a sound
    if el.kind == "audio" {
        el.kind = "image".into();
    }
    for unused in [
        &mut el.source_text,
        &mut el.source_shape,
        &mut el.source_text_key,
    ] {
        unused.clear();
    }
}

/// The shapes of a layout or a master.
fn elements(deck: &Deck, part: Part) -> Vec<PptElement> {
    let slide = deck
        .decoration(part)
        .and_then(|xml| parse_slide_xml(&xml, &deck.pictures, &HashMap::new()).ok());
    let mut found = slide.map_or_else(Vec::new, |s| s.elements);
    let lost = |el: &PptElement| el.kind == "image" && el.image_name.is_empty();
    found.retain(|el| el.object_index.is_none() && !lost(el));
    found.iter_mut().for_each(tidy);
    found
}

/// The looks of the layouts in the file: `names` has the names that its parts get in the template.
pub fn read(
    names: &HashMap<String, String>,
    mut load: impl FnMut(&str) -> Option<(Deck, String)>,
) -> HashMap<String, PptLook> {
    let mut looks = HashMap::new();
    for (path, name) in names {
        if !name.starts_with("ppt/slideLayouts/") {
            continue;
        }
        let Some((deck, layout_type)) = load(path) else {
            continue;
        };
        let master = names.get(&deck.master_path).cloned().unwrap_or_default();
        add(&mut looks, &deck, name, &master, layout_type);
    }
    looks
}

/// Add the look of a layout and, if it is not there yet, that of its master.
pub fn add(
    looks: &mut HashMap<String, PptLook>,
    deck: &Deck,
    name: &str,
    master: &str,
    layout_type: String,
) {
    let mut under = String::new();
    if deck.shows_master() {
        under = if deck.own_colors {
            format!("{master}#{name}")
        } else {
            master.to_string()
        };
        looks.entry(under.clone()).or_insert_with(|| PptLook {
            elements: elements(deck, Part::Master),
            ..Default::default()
        });
    }
    let fill = deck.backdrop(None);
    let look = PptLook {
        layout_type,
        under,
        fonts: [
            deck.major_font.clone(),
            deck.minor_font.clone(),
            deck.vietnamese_fonts[0].clone(),
            deck.vietnamese_fonts[1].clone(),
        ],
        backdrop: fill.and_then(|f| backdrop(&f, &deck.pictures)),
        elements: elements(deck, Part::Layout),
    };
    looks.insert(name.to_string(), look);
}

/// Read a fill whose colours are RGB.
pub fn backdrop(fill: &Node, rels: &HashMap<String, String>) -> Option<PptBackdrop> {
    let number = |n: &Node, k: &str| n.attr(k).and_then(|v| v.parse::<f64>().ok());
    let share = |n: &Node, k: &str| number(n, k).unwrap_or(0.0) / 100_000.0;
    let sides =
        |n: Option<&Node>| n.map_or([0.0; 4], |n| ["l", "t", "r", "b"].map(|k| share(n, k)));
    let color = |n: &Node| {
        let c = n.child("a:srgbClr")?;
        let alpha = c.child("a:alpha").map_or(1.0, |a| share(a, "val"));
        Some((format!("#{}", c.attr("val")?), alpha))
    };
    let mut out = PptBackdrop::default();
    match fill.name.as_str() {
        "a:solidFill" => {
            let (c, alpha) = color(fill)?;
            out.stops.push((0.0, c, alpha));
        }
        "a:gradFill" => {
            for stop in fill.child("a:gsLst")?.nodes() {
                let (c, alpha) = color(stop)?;
                out.stops.push((share(stop, "pos"), c, alpha));
            }
            out.stops.sort_by(|a, b| a.0.total_cmp(&b.0));
            if let Some(path) = fill.child("a:path") {
                out.gradient = path.attr("path").unwrap_or("circle").into();
                out.focus = sides(path.child("a:fillToRect"));
            } else {
                let line = fill.child("a:lin");
                out.gradient = "linear".into();
                out.angle_deg = line.and_then(|l| number(l, "ang")).unwrap_or(0.0) / 60_000.0;
                out.scaled = line.and_then(|l| l.attr("scaled")) == Some("1");
            }
        }
        "a:blipFill" => {
            let blip = fill.child("a:blip")?;
            let target = rels.get(blip.attr("r:embed")?)?;
            out.image_name = target.rsplit('/').next()?.to_string();
            let alpha = blip.child("a:alphaModFix");
            out.image_alpha = alpha.map_or(1.0, |a| share(a, "amt"));
            out.duotone = blip
                .child("a:duotone")
                .iter()
                .flat_map(|d| d.nodes())
                .filter_map(|c| Some(format!("#{}", c.attr("val")?)))
                .collect();
            if let Some(tile) = fill.child("a:tile") {
                let scale = |k| number(tile, k).unwrap_or(100_000.0) / 100_000.0;
                out.tile = vec![scale("sx"), scale("sy")];
            }
            out.inset = sides(fill.at(&["a:stretch", "a:fillRect"]));
        }
        _ => return None,
    }
    Some(out)
}
