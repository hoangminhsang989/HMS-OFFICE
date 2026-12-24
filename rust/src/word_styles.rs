//! Resolves Word style inheritance, so that the document reader sees explicit formatting.
//!
//! Word stores most formatting in `styles.xml` (defaults and style chains) and in the theme.
//! [`flatten`] copies the effective values into each paragraph and run of `document.xml`.

use std::collections::{HashMap, HashSet};

use crate::xml_util::{Item, Node};

/// Run properties that the reader keeps for each run.
const RUN_PROPS: [&str; 13] = [
    "w:rFonts",
    "w:b",
    "w:i",
    "w:caps",
    "w:smallCaps",
    "w:strike",
    "w:dstrike",
    "w:color",
    "w:spacing",
    "w:sz",
    "w:highlight",
    "w:u",
    "w:vertAlign",
];
/// Paragraph properties that the reader keeps for each paragraph.
const PARA_PROPS: [&str; 9] = [
    "w:keepNext",
    "w:keepLines",
    "w:pageBreakBefore",
    "w:numPr",
    "w:shd",
    "w:spacing",
    "w:ind",
    "w:contextualSpacing",
    "w:jc",
];

struct Styles {
    by_id: HashMap<String, Node>,
    /// Style ID in the file -> language-independent ID, for example `u1` -> `Heading1`
    canonical: HashMap<String, String>,
    default_para: String,
    base_run: Node,
    base_para: Node,
    major_font: String,
    minor_font: String,
}

/// Return `document_xml` with inherited formatting written out and style IDs made canonical.
/// Returns `None` if either part cannot be parsed.
pub fn flatten(document_xml: &str, styles_xml: &str, theme_xml: Option<&str>) -> Option<String> {
    let styles = Styles::load(styles_xml, theme_xml)?;
    let mut doc = Node::parse(document_xml)?;
    walk(&mut doc, &styles, false);
    Some(doc.to_xml())
}

/// Built-in styles keep an English `w:name` whatever the display language of Word is.
fn canonical_id(name: &str) -> String {
    name.split_whitespace()
        .map(|word| {
            let mut c = word.chars();
            c.next()
                .map_or_else(String::new, |f| f.to_uppercase().chain(c).collect())
        })
        .collect()
}

/// The `w:name` that Word expects for a canonical style ID.
pub fn builtin_name(id: &str) -> Option<String> {
    if let Some(n) = id.strip_prefix("Heading").filter(|n| n.len() == 1) {
        return n
            .parse::<u8>()
            .ok()
            .filter(|n| *n >= 1)
            .map(|n| format!("heading {n}"));
    }
    let name = match id {
        "ListParagraph" => "List Paragraph",
        "NoSpacing" => "No Spacing",
        "IntenseQuote" => "Intense Quote",
        "Caption" => "caption",
        "BodyText" => "Body Text",
        _ => return None,
    };
    Some(name.into())
}

fn is_custom(style: &Node) -> bool {
    matches!(style.attr("w:customStyle"), Some("1" | "true"))
}

impl Styles {
    fn load(styles_xml: &str, theme_xml: Option<&str>) -> Option<Self> {
        let root = Node::parse(styles_xml)?;
        let default = |a, b| {
            root.at(&["w:docDefaults", a, b])
                .cloned()
                .unwrap_or_else(|| Node::new(b, &[]))
        };
        let theme = theme_xml.and_then(Node::parse);
        let font = |kind| {
            theme
                .as_ref()
                .and_then(|t| t.at(&["a:themeElements", "a:fontScheme", kind, "a:latin"]))
                .and_then(|n| n.attr("typeface"))
                .unwrap_or("")
                .to_string()
        };
        let mut s = Self {
            by_id: HashMap::new(),
            canonical: HashMap::new(),
            default_para: String::new(),
            base_run: default("w:rPrDefault", "w:rPr"),
            base_para: default("w:pPrDefault", "w:pPr"),
            major_font: font("a:majorFont"),
            minor_font: font("a:minorFont"),
        };
        for style in root.nodes().filter(|n| n.name == "w:style") {
            let Some(id) = style.attr("w:styleId") else {
                continue;
            };
            let kind = style.attr("w:type").unwrap_or("paragraph");
            if kind == "paragraph" && matches!(style.attr("w:default"), Some("1" | "true")) {
                s.default_para = id.into();
            }
            if kind != "table" && kind != "numbering" && !is_custom(style) {
                if let Some(name) = style.child("w:name").and_then(|n| n.attr("w:val")) {
                    s.canonical.insert(id.into(), canonical_id(name));
                }
            }
            s.by_id.insert(id.into(), style.clone());
        }
        // Do not rename a style to an ID that another style already has
        let ids: HashSet<String> = s.by_id.keys().cloned().collect();
        s.canonical
            .retain(|old, new| old != new && !new.is_empty() && !ids.contains(new.as_str()));
        Some(s)
    }

    /// Merge the `part` (`w:rPr` or `w:pPr`) of style `id` and its ancestors into `into`.
    fn apply(&self, id: &str, part: &str, into: &mut Node) {
        let mut chain = Vec::new();
        let mut next = Some(id);
        while let Some(style) = next.and_then(|id| self.by_id.get(id)) {
            // The limit stops a damaged file whose styles are based on each other
            if chain.len() == 20 {
                break;
            }
            chain.push(style);
            next = style.child("w:basedOn").and_then(|n| n.attr("w:val"));
        }
        for props in chain.iter().rev().filter_map(|s| s.child(part)) {
            merge(into, props);
        }
    }

    fn rename(&self, props: &mut Node, tag: &str) -> Option<String> {
        let style = props.child_mut(tag)?;
        let id = style.attr("w:val")?.to_string();
        if let Some(new) = self.canonical.get(&id) {
            style.set_attr("w:val", new);
        }
        Some(id)
    }

    /// Replace theme font references such as `minorHAnsi` with the font name.
    fn resolve_fonts(&self, fonts: &mut Node) {
        for slot in ["w:ascii", "w:hAnsi"] {
            let theme = fonts
                .attr(&format!("{slot}Theme"))
                .unwrap_or("")
                .to_string();
            let name = match theme.get(..5) {
                Some("major") => &self.major_font,
                Some("minor") => &self.minor_font,
                _ => continue,
            };
            if !name.is_empty() {
                fonts.set_attr(slot, name);
            }
        }
    }
}

/// Lay `over` on top of `base`. Properties made of several attributes are merged attribute by
/// attribute, as Word does.
fn merge(base: &mut Node, over: &Node) {
    for prop in over.nodes() {
        let by_attr = matches!(prop.name.as_str(), "w:rFonts" | "w:ind")
            || (prop.name == "w:spacing" && over.name == "w:pPr");
        match base.child_mut(&prop.name) {
            Some(old) if by_attr => {
                for (k, v) in &prop.attrs {
                    let replaced = match k.as_str() {
                        "w:firstLine" => "w:hanging".to_string(),
                        "w:hanging" => "w:firstLine".to_string(),
                        _ => k
                            .strip_suffix("Theme")
                            .map_or(format!("{k}Theme"), String::from),
                    };
                    old.attrs.retain(|(name, _)| *name != replaced);
                    old.set_attr(k, v);
                }
            }
            Some(old) => *old = prop.clone(),
            None => base.kids.push(Item::Node(prop.clone())),
        }
    }
}

/// Put the properties named in `keep` that `direct` does not set itself into `direct`.
fn fill(direct: &mut Node, effective: &Node, keep: &[&str]) {
    for prop in effective
        .nodes()
        .filter(|p| keep.contains(&p.name.as_str()))
    {
        match direct.child_mut(&prop.name) {
            Some(old) => *old = prop.clone(),
            None => direct.kids.push(Item::Node(prop.clone())),
        }
    }
    for prop in direct.nodes_mut() {
        if let Some("false" | "off") = prop.attr("w:val") {
            prop.set_attr("w:val", "0");
        }
    }
}

fn walk(node: &mut Node, styles: &Styles, in_cell: bool) {
    let in_cell = in_cell || node.name == "w:tc";
    if node.name == "w:p" {
        paragraph(node, styles, in_cell);
    }
    for kid in node.nodes_mut() {
        walk(kid, styles, in_cell);
    }
}

fn paragraph(p: &mut Node, styles: &Styles, in_cell: bool) {
    let ppr = p.child_or_first("w:pPr");
    let own_style = styles.rename(ppr, "w:pStyle");
    let style = own_style.as_deref().unwrap_or(&styles.default_para);

    let mut effective = styles.base_para.clone();
    styles.apply(style, "w:pPr", &mut effective);
    // The indent of a list item comes from its list level, not from its style
    if effective
        .child("w:numPr")
        .or(ppr.child("w:numPr"))
        .is_some()
    {
        effective.remove("w:ind");
    }
    let direct = ppr.clone();
    merge(&mut effective, &direct);
    // A table cell keeps only the alignment of its paragraphs
    fill(
        ppr,
        &effective,
        if in_cell { &["w:jc"] } else { &PARA_PROPS },
    );

    let mut run_base = styles.base_run.clone();
    styles.apply(style, "w:rPr", &mut run_base);
    for kid in p.nodes_mut() {
        runs(kid, styles, &run_base);
    }
}

fn runs(node: &mut Node, styles: &Styles, base: &Node) {
    match node.name.as_str() {
        // Nested paragraphs, as in text boxes, have their own style
        "w:p" | "w:pPr" => return,
        "w:r" => {
            let rpr = node.child_or_first("w:rPr");
            let mut effective = base.clone();
            if let Some(id) = styles.rename(rpr, "w:rStyle") {
                styles.apply(&id, "w:rPr", &mut effective);
            }
            merge(&mut effective, rpr);
            if let Some(fonts) = effective.child_mut("w:rFonts") {
                styles.resolve_fonts(fonts);
                // Only a font set on the run itself is kept for complex scripts
                if rpr.child("w:rFonts").and_then(|f| f.attr("w:cs")).is_none() {
                    fonts.attrs.retain(|(k, _)| k != "w:cs");
                }
            }
            fill(rpr, &effective, &RUN_PROPS);
        }
        _ => {}
    }
    for kid in node.nodes_mut() {
        runs(kid, styles, base);
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    const STYLES: &str = r#"<w:styles><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi"/><w:sz w:val="24"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="278" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Binhthng"><w:name w:val="Normal"/></w:style>
<w:style w:type="paragraph" w:styleId="u1"><w:name w:val="heading 1"/><w:basedOn w:val="Binhthng"/><w:pPr><w:keepNext/><w:spacing w:before="360" w:after="80"/></w:pPr><w:rPr><w:rFonts w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi"/><w:color w:val="0F4761"/><w:sz w:val="40"/></w:rPr></w:style>
<w:style w:type="paragraph" w:customStyle="1" w:styleId="Rieng"><w:name w:val="my own"/><w:basedOn w:val="u1"/><w:rPr><w:b/><w:rFonts w:ascii="Arial"/></w:rPr></w:style></w:styles>"#;
    const THEME: &str = r#"<a:theme><a:themeElements><a:fontScheme><a:majorFont><a:latin typeface="Big"/></a:majorFont><a:minorFont><a:latin typeface="Small"/></a:minorFont></a:fontScheme></a:themeElements></a:theme>"#;

    fn first_run(doc: &str) -> (Node, Node) {
        let out = flatten(
            &format!("<w:document><w:body>{doc}</w:body></w:document>"),
            STYLES,
            Some(THEME),
        )
        .unwrap();
        let root = Node::parse(&out).unwrap();
        let p = root.at(&["w:body", "w:p"]).unwrap();
        (
            p.child("w:pPr").unwrap().clone(),
            p.at(&["w:r", "w:rPr"]).unwrap().clone(),
        )
    }

    fn val<'a>(n: &'a Node, tag: &str, attr: &str) -> Option<&'a str> {
        n.child(tag).and_then(|c| c.attr(attr))
    }

    #[test]
    fn localized_heading_gets_its_english_id_and_formatting() {
        let (ppr, rpr) =
            first_run(r#"<w:p><w:pPr><w:pStyle w:val="u1"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#);
        assert_eq!(val(&ppr, "w:pStyle", "w:val"), Some("Heading1"));
        assert_eq!(val(&ppr, "w:spacing", "w:before"), Some("360"));
        assert_eq!(val(&ppr, "w:spacing", "w:after"), Some("80"));
        assert_eq!(val(&ppr, "w:spacing", "w:line"), Some("278"));
        assert!(ppr.child("w:keepNext").is_some());
        assert_eq!(val(&rpr, "w:rFonts", "w:ascii"), Some("Big"));
        assert_eq!(val(&rpr, "w:sz", "w:val"), Some("40"));
        assert_eq!(val(&rpr, "w:color", "w:val"), Some("0F4761"));
    }

    #[test]
    fn plain_text_uses_defaults_and_direct_formatting_wins() {
        let (_, rpr) = first_run(r#"<w:p><w:r><w:t>x</w:t></w:r></w:p>"#);
        assert_eq!(val(&rpr, "w:sz", "w:val"), Some("24"));
        assert_eq!(val(&rpr, "w:rFonts", "w:ascii"), Some("Small"));
        let (_, rpr) = first_run(
            r#"<w:p><w:r><w:rPr><w:sz w:val="50"/><w:rFonts w:ascii="Own"/></w:rPr><w:t>x</w:t></w:r></w:p>"#,
        );
        assert_eq!(val(&rpr, "w:sz", "w:val"), Some("50"));
        assert_eq!(val(&rpr, "w:rFonts", "w:ascii"), Some("Own"));
    }

    #[test]
    fn custom_style_keeps_its_id_and_inherits() {
        let (ppr, rpr) = first_run(
            r#"<w:p><w:pPr><w:pStyle w:val="Rieng"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#,
        );
        assert_eq!(val(&ppr, "w:pStyle", "w:val"), Some("Rieng"));
        assert!(rpr.child("w:b").is_some());
        assert_eq!(val(&rpr, "w:sz", "w:val"), Some("40"));
        assert_eq!(val(&rpr, "w:rFonts", "w:ascii"), Some("Arial"));
    }
}
