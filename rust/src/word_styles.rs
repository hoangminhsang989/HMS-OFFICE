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
const PARA_PROPS: [&str; 10] = [
    "w:tabs",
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

pub struct Styles {
    by_id: HashMap<String, Node>,
    /// Style ID in the file -> language-independent ID, for example `u1` -> `Heading1`
    canonical: HashMap<String, String>,
    default_para: String,
    default_table: String,
    base_run: Node,
    base_para: Node,
    major_font: String,
    minor_font: String,
}

/// Write inherited formatting out in `document` and make its style IDs canonical.
/// Nothing happens if the styles cannot be parsed.
pub fn flatten(document: &mut Node, styles_xml: &str, theme_xml: Option<&str>) {
    if let Some(styles) = Styles::load(styles_xml, theme_xml) {
        walk(document, &styles, None);
    }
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
    pub fn load(styles_xml: &str, theme_xml: Option<&str>) -> Option<Self> {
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
            default_table: String::new(),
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
            if kind == "table" && matches!(style.attr("w:default"), Some("1" | "true")) {
                s.default_table = id.into();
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

    /// The style of a table.
    pub fn table_style(&self, table: &Node) -> Option<String> {
        let own = table.at(&["w:tblPr", "w:tblStyle"]);
        let id = own
            .and_then(|n| n.attr("w:val"))
            .unwrap_or(&self.default_table);
        self.by_id.contains_key(id).then(|| id.to_string())
    }

    /// Whether a table has any line that can be seen.
    fn has_lines(&self, table: &Node) -> bool {
        let own = table.at(&["w:tblPr", "w:tblBorders"]);
        if own.is_some_and(visible_line) {
            return true;
        }
        // Lines that the table sets itself, even to nothing, replace those of the style
        if own.is_none_or(|b| b.nodes().count() < 4) {
            let mut next = self.table_style(table);
            for _ in 0..20 {
                let Some(style) = next.and_then(|id| self.by_id.get(&id)) else {
                    break;
                };
                if visible_line(style) {
                    return true;
                }
                next = style
                    .child("w:basedOn")
                    .and_then(|n| n.attr("w:val"))
                    .map(String::from);
            }
        }
        let rows = table
            .nodes()
            .filter(|n| n.name == "w:tr")
            .flat_map(Node::nodes);
        rows.filter_map(|c| c.at(&["w:tcPr", "w:tcBorders"]))
            .any(visible_line)
    }

    /// The ID that the file has for a canonical ID, or `None` if it has no such style.
    pub fn id_in_file(&self, id: &str) -> Option<String> {
        let old = self.canonical.iter().find(|(_, new)| new.as_str() == id);
        if let Some((old, _)) = old {
            return Some(old.clone());
        }
        if self.by_id.contains_key(id) {
            return Some(id.into());
        }
        (id == "Normal").then(|| self.default_para.clone())
    }

    /// Make paragraphs that carry their whole format look the same under the styles of this file:
    /// what a style sets and the paragraph does not have is switched off.
    pub fn fit(&self, node: &mut Node, table: Option<&str>) {
        let own = (node.name == "w:tbl")
            .then(|| self.table_style(node))
            .flatten();
        let table = own.as_deref().or(table);
        if node.name == "w:p" {
            self.fit_paragraph(node, table);
        }
        for kid in node.nodes_mut() {
            self.fit(kid, table);
        }
    }

    fn fit_paragraph(&self, p: &mut Node, table: Option<&str>) {
        let ppr = p.child_or_first("w:pPr");
        let style = ppr.child("w:pStyle").and_then(|n| n.attr("w:val"));
        let style = style.unwrap_or(&self.default_para).to_string();
        let mut inherited = self.base_para.clone();
        if let Some(id) = table {
            self.apply(id, "w:pPr", &mut inherited);
        }
        self.apply(&style, "w:pPr", &mut inherited);
        let in_list = ppr.child("w:numPr").is_some();
        for prop in inherited
            .nodes()
            .filter(|n| PARA_PROPS.contains(&n.name.as_str()))
        {
            let set = |kind: &str| Node::new(&prop.name, &[("w:val", kind)]);
            let attrs: &[(&str, &str)] = match prop.name.as_str() {
                "w:spacing" => &[("w:before", "0"), ("w:after", "0"), ("w:line", "240")],
                "w:ind" if in_list => continue,
                "w:ind" => &[("w:left", "0"), ("w:right", "0"), ("w:firstLine", "0")],
                _ => &[],
            };
            if !attrs.is_empty() {
                if ppr.child(&prop.name).is_none() {
                    ppr.kids.push(Item::Node(Node::new(&prop.name, &[])));
                }
                let own = ppr.child_mut(&prop.name).expect("just added");
                for (name, value) in attrs {
                    let hanging = *name == "w:firstLine" && own.attr("w:hanging").is_some();
                    if own.attr(name).is_none() && !hanging {
                        own.set_attr(name, value);
                        if *name == "w:line" {
                            own.set_attr("w:lineRule", "auto");
                        }
                    }
                }
                continue;
            }
            if ppr.child(&prop.name).is_some() {
                continue;
            }
            let neutral = match prop.name.as_str() {
                "w:numPr" => {
                    Node::new("w:numPr", &[]).with(Node::new("w:numId", &[("w:val", "0")]))
                }
                "w:shd" => {
                    let attrs = [("w:val", "clear"), ("w:color", "auto"), ("w:fill", "auto")];
                    Node::new("w:shd", &attrs)
                }
                "w:jc" => set("left"),
                _ if is_off(prop) => continue,
                _ => set("0"),
            };
            ppr.kids.push(Item::Node(neutral));
        }
        sort_props(ppr);
        let mut inherited = self.base_run.clone();
        if let Some(id) = table {
            self.apply(id, "w:rPr", &mut inherited);
        }
        self.apply(&style, "w:rPr", &mut inherited);
        for kid in p.nodes_mut() {
            self.fit_runs(kid, &inherited);
        }
    }

    fn fit_runs(&self, node: &mut Node, base: &Node) {
        if matches!(node.name.as_str(), "w:p" | "w:pPr") {
            return;
        }
        if node.name == "w:r" && node.child("w:t").is_some() {
            let rpr = node.child_or_first("w:rPr");
            let mut inherited = base.clone();
            if let Some(id) = rpr.child("w:rStyle").and_then(|n| n.attr("w:val")) {
                self.apply(id, "w:rPr", &mut inherited);
            }
            for prop in inherited
                .nodes()
                .filter(|n| RUN_PROPS.contains(&n.name.as_str()))
            {
                if rpr.child(&prop.name).is_some() {
                    continue;
                }
                let value = match prop.name.as_str() {
                    "w:rFonts" | "w:sz" => continue,
                    "w:color" => "auto",
                    "w:highlight" | "w:u" => "none",
                    "w:vertAlign" => "baseline",
                    _ if is_off(prop) => continue,
                    _ => "0",
                };
                rpr.kids
                    .push(Item::Node(Node::new(&prop.name, &[("w:val", value)])));
            }
            sort_props(rpr);
        }
        for kid in node.nodes_mut() {
            self.fit_runs(kid, base);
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

fn is_off(prop: &Node) -> bool {
    matches!(prop.attr("w:val"), Some("0" | "false" | "off" | "none"))
}

/// Whether there is a line to be seen in `node`, a set of borders or a table style.
fn visible_line(node: &Node) -> bool {
    node.nodes().any(|n| {
        let side = matches!(
            n.name.as_str(),
            "w:top"
                | "w:left"
                | "w:start"
                | "w:bottom"
                | "w:right"
                | "w:end"
                | "w:insideH"
                | "w:insideV"
        );
        (side
            && n.attr("w:val")
                .is_some_and(|v| !matches!(v, "none" | "nil")))
            || (!matches!(n.name.as_str(), "w:pPr" | "w:tblCellMar") && visible_line(n))
    })
}

const PPR_ORDER: &str = "pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange";
const RPR_ORDER: &str = "ins del moveFrom moveTo rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath";

/// Word reads the properties only in this order.
pub fn sort_props(node: &mut Node) {
    let order = match node.name.as_str() {
        "w:pPr" => PPR_ORDER,
        "w:rPr" => RPR_ORDER,
        _ => return,
    };
    let rank = |i: &Item| match i {
        Item::Node(n) => {
            let name = n.name.strip_prefix("w:");
            let at = name.and_then(|name| order.split(' ').position(|o| o == name));
            // Extensions stand behind, but in front of the record of the change
            match n.name.as_str() {
                "w:rPrChange" => 1000,
                _ => at.unwrap_or(500),
            }
        }
        Item::Text(_) => 1001,
    };
    node.kids.sort_by_key(rank);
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

fn walk(node: &mut Node, styles: &Styles, table: Option<&str>) {
    let own = (node.name == "w:tbl")
        .then(|| styles.table_style(node))
        .flatten();
    if node.name == "w:tbl" && !styles.has_lines(node) {
        node.set_attr("hms:openTable", "1");
    }
    let table = own.as_deref().or(table);
    if node.name == "w:p" {
        paragraph(node, styles, table);
    }
    for kid in node.nodes_mut() {
        walk(kid, styles, table);
    }
}

fn paragraph(p: &mut Node, styles: &Styles, table: Option<&str>) {
    let ppr = p.child_or_first("w:pPr");
    let own_style = styles.rename(ppr, "w:pStyle");
    let style = own_style.as_deref().unwrap_or(&styles.default_para);

    let mut effective = styles.base_para.clone();
    if let Some(id) = table {
        styles.apply(id, "w:pPr", &mut effective);
    }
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
    fill(ppr, &effective, &PARA_PROPS);

    let mut run_base = styles.base_run.clone();
    if let Some(id) = table {
        styles.apply(id, "w:rPr", &mut run_base);
    }
    styles.apply(style, "w:rPr", &mut run_base);
    if p.child("w:r").is_none() {
        // Text typed into an empty paragraph looks like its paragraph mark
        let mut mark = Node::new("w:r", &[]);
        mark.kids
            .extend(p.at(&["w:pPr", "w:rPr"]).cloned().map(Item::Node));
        runs(&mut mark, styles, &run_base);
        let of = |tag: &str, attr: &str| mark.at(&["w:rPr", tag])?.attr(attr).map(String::from);
        let found = [
            ("hms:markFont", of("w:rFonts", "w:ascii")),
            ("hms:markSize", of("w:sz", "w:val")),
        ];
        for (name, value) in found {
            if let Some(value) = value {
                p.set_attr(name, &value);
            }
        }
    }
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
        let mut root =
            Node::parse(&format!("<w:document><w:body>{doc}</w:body></w:document>")).unwrap();
        flatten(&mut root, STYLES, Some(THEME));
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
