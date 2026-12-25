//! Resolves PowerPoint inheritance, so that the slide reader sees explicit values.
//!
//! A slide stores only what differs from its layout, its master and the theme. [`Deck::flatten`]
//! copies the inherited position, text format, fill, line and background into the slide, and
//! turns theme colours into RGB.

use std::collections::HashMap;

use crate::ppt_keep::PptGroup;
use crate::xml_util::{Item, Node};
use crate::{ppt_look, ppt_outline};

const FILLS: [&str; 6] = [
    "a:noFill",
    "a:solidFill",
    "a:gradFill",
    "a:blipFill",
    "a:pattFill",
    "a:grpFill",
];
const BULLETS: [&str; 4] = ["a:buNone", "a:buChar", "a:buAutoNum", "a:buBlip"];
const BULLET_COLORS: [&str; 2] = ["a:buClr", "a:buClrTx"];
const BULLET_SIZES: [&str; 3] = ["a:buSzPct", "a:buSzPts", "a:buSzTx"];
const BULLET_FONTS: [&str; 2] = ["a:buFont", "a:buFontTx"];
const AUTOFITS: [&str; 3] = ["a:noAutofit", "a:normAutofit", "a:spAutoFit"];

/// The order in which the schema wants the children of `a:pPr` and `a:rPr`.
const CHILD_ORDER: [&str; 34] = [
    "a:lnSpc",
    "a:spcBef",
    "a:spcAft",
    "a:buClrTx",
    "a:buClr",
    "a:buSzTx",
    "a:buSzPct",
    "a:buSzPts",
    "a:buFontTx",
    "a:buFont",
    "a:buNone",
    "a:buAutoNum",
    "a:buChar",
    "a:buBlip",
    "a:tabLst",
    "a:defRPr",
    "a:ln",
    "a:noFill",
    "a:solidFill",
    "a:gradFill",
    "a:blipFill",
    "a:pattFill",
    "a:grpFill",
    "a:effectLst",
    "a:effectDag",
    "a:highlight",
    "a:latin",
    "a:ea",
    "a:cs",
    "a:sym",
    "a:hlinkClick",
    "a:hlinkMouseOver",
    "a:rtl",
    "a:extLst",
];

/// A part of the design that puts its own shapes on slides.
#[derive(Clone, Copy, PartialEq)]
pub enum Part {
    Layout,
    Master,
}

/// Everything a slide inherits from.
#[derive(Clone)]
pub struct Deck {
    layout: Option<Node>,
    master: Node,
    /// `presentation.xml`, for the format of text outside placeholders
    presentation: Option<Node>,
    colors: HashMap<String, String>,
    pub major_font: String,
    pub minor_font: String,
    /// What PowerPoint uses in place of these two for Vietnamese text, if anything
    pub vietnamese_fonts: [String; 2],
    line_widths: Vec<String>,
    /// The fills of the theme for shapes and for backgrounds
    fills: [Vec<Node>; 2],
    /// Maps names such as `bg1` to colours of the theme
    color_map: Option<Node>,
    /// Relationships of the pictures in the layout, the master and the theme, by the ID they have
    /// here
    pub pictures: HashMap<String, String>,
    /// Where the file has the master
    pub master_path: String,
    /// The colours are not those that the master gives its shapes
    pub own_colors: bool,
    /// Let `hmsText` name the fonts of the theme, which can differ for each language
    pub keep_theme_fonts: bool,
}

impl Deck {
    pub fn load(
        layout_xml: Option<&str>,
        master_xml: &str,
        theme_xml: &str,
        presentation_xml: Option<&str>,
    ) -> Option<Self> {
        let theme = Node::parse(theme_xml)?;
        let elements = theme.child("a:themeElements")?;
        let colors = elements
            .child("a:clrScheme")?
            .nodes()
            .filter_map(|slot| {
                let c = slot.nodes().next()?;
                let hex = c.attr("lastClr").or(c.attr("val"))?;
                Some((
                    slot.name.trim_start_matches("a:").to_string(),
                    hex.to_string(),
                ))
            })
            .collect();
        let font = |kind| {
            let latin = elements.at(&["a:fontScheme", kind, "a:latin"]);
            latin
                .and_then(|n| n.attr("typeface"))
                .unwrap_or("Calibri")
                .to_string()
        };
        let line_widths = elements
            .at(&["a:fmtScheme", "a:lnStyleLst"])
            .map(|l| {
                l.nodes()
                    .map(|n| n.attr("w").unwrap_or("9525").to_string())
                    .collect()
            })
            .unwrap_or_default();
        let fills = ["a:fillStyleLst", "a:bgFillStyleLst"].map(|list| {
            let list = elements.at(&["a:fmtScheme", list]);
            list.map_or_else(Vec::new, |l| l.nodes().cloned().collect())
        });
        let layout = layout_xml.and_then(Node::parse);
        let master = Node::parse(master_xml)?;
        let color_map = layout.as_ref().and_then(own_color_map);
        let own_colors = color_map.is_some();
        Some(Self {
            color_map: color_map.or_else(|| master.child("p:clrMap").cloned()),
            layout,
            master,
            presentation: presentation_xml.and_then(Node::parse),
            colors,
            major_font: font("a:majorFont"),
            minor_font: font("a:minorFont"),
            vietnamese_fonts: ["a:majorFont", "a:minorFont"].map(|kind| {
                let fonts = elements.at(&["a:fontScheme", kind]);
                fonts
                    .and_then(|f| f.nodes().find(|n| n.attr("script") == Some("Viet")))
                    .and_then(|n| n.attr("typeface"))
                    .unwrap_or("")
                    .to_string()
            }),
            line_widths,
            fills,
            pictures: HashMap::new(),
            master_path: String::new(),
            own_colors,
            keep_theme_fonts: false,
        })
    }

    /// Add the relationships of the layout, the master and the theme, for the pictures in them.
    pub fn with_rels(
        mut self,
        layout: &HashMap<String, String>,
        master: &HashMap<String, String>,
        theme: &HashMap<String, String>,
    ) -> Self {
        let mut pictures = HashMap::new();
        let layout = self.layout.iter_mut().map(|n| (n, "layout", layout));
        let master = (&mut self.master, "master", master);
        let fills = self.fills.iter_mut().flatten();
        let fills = fills.map(|n| (n, "theme", theme));
        for (part, prefix, rels) in layout.chain([master]).chain(fills) {
            part.visit_mut(&mut |n| {
                let old = n.attr("r:embed").unwrap_or("").to_string();
                if let Some(target) = rels.get(&old) {
                    let id = format!("{prefix}:{old}");
                    n.set_attr("r:embed", &id);
                    pictures.insert(id, target.clone());
                }
            });
        }
        self.pictures = pictures;
        self
    }

    /// Return `slide_xml` with inherited values written out, or `None` if it cannot be parsed.
    ///
    /// Each shape also gets an `hmsText` attribute with its complete text body. The reader keeps
    /// one format per shape, so the body that it sees itself has only the first format in it.
    pub fn flatten(&self, slide_xml: &str, rels: &HashMap<String, String>) -> Option<String> {
        let mut slide = Node::parse(slide_xml)?;
        if let Some(map) = own_color_map(&slide).filter(|m| self.color_map.as_ref() != Some(m)) {
            let mut deck = self.clone();
            deck.color_map = Some(map);
            return deck.flatten(slide_xml, rels);
        }
        self.background(&mut slide, rels);
        if let Some(tree) = slide
            .child_mut("p:cSld")
            .and_then(|c| c.child_mut("p:spTree"))
        {
            ungroup(tree);
            tree.nodes_mut().for_each(keep_shape);
        }
        self.colorize(&mut slide, None);
        if let Some(tree) = slide
            .child_mut("p:cSld")
            .and_then(|c| c.child_mut("p:spTree"))
        {
            for shape in tree.nodes_mut() {
                self.shape(shape, rels);
            }
        }
        Some(slide.to_xml())
    }

    /// This design with the colour map of `slide_xml`, if the slide has one of its own.
    pub fn recolored(&self, slide_xml: &str) -> Option<Self> {
        let map = own_color_map(&Node::parse(slide_xml)?)?;
        let mut deck = self.clone();
        deck.color_map = Some(map);
        deck.own_colors = true;
        Some(deck)
    }

    /// Whether the slides of the layout show the shapes of the master.
    pub fn shows_master(&self) -> bool {
        let shown = self.layout.as_ref().and_then(|l| l.attr("showMasterSp"));
        !matches!(shown, Some("0" | "false"))
    }

    /// A slide with the shapes of a part that are not placeholders.
    pub fn decoration(&self, part: Part) -> Option<String> {
        let from = match part {
            Part::Layout => self.layout.as_ref()?,
            Part::Master => &self.master,
        };
        let mut tree = Node::new("p:spTree", &[]);
        for shape in from.at(&["p:cSld", "p:spTree"])?.nodes() {
            match shape.name.as_str() {
                "p:nvGrpSpPr" | "p:grpSpPr" | "p:extLst" => {}
                "mc:AlternateContent" => {
                    let shown = shape.child("mc:Fallback");
                    let shown = shown.into_iter().flat_map(|f| f.nodes());
                    tree.kids.extend(shown.cloned().map(Item::Node));
                }
                _ if placeholder(shape).is_some() => {}
                _ => tree.kids.push(Item::Node(shape.clone())),
            }
        }
        if tree.kids.is_empty() {
            return None;
        }
        ungroup(&mut tree);
        for shape in tree.nodes_mut() {
            ppt_outline::draw(shape);
            // A vector picture can be without the bitmap for older programs
            shape.visit_mut(&mut |n| {
                if n.name == "a:blip" && n.attr("r:embed").is_none() {
                    let mut vector = None;
                    n.visit_mut(&mut |n| {
                        if n.name == "asvg:svgBlip" {
                            vector = n.attr("r:embed").map(str::to_string);
                        }
                    });
                    if let Some(id) = vector {
                        n.set_attr("r:embed", &id);
                    }
                }
            });
        }
        let slide = Node::new("p:sld", &[]).with(Node::new("p:cSld", &[]).with(tree));
        self.flatten(&slide.to_xml(), &self.pictures)
    }

    /// The fill behind a slide, with RGB colours: that of `slide_xml`, or else that of the design.
    pub fn backdrop(&self, slide_xml: Option<&str>) -> Option<Node> {
        let of = |n: &Node| n.at(&["p:cSld", "p:bg"]).cloned();
        let bg = match slide_xml {
            Some(xml) => of(&Node::parse(xml)?)?,
            None => {
                let layout = self.layout.as_ref().and_then(of);
                layout.or_else(|| of(&self.master))?
            }
        };
        if let Some(props) = bg.child("p:bgPr") {
            let mut fill = props.nodes().find(|n| n.name.ends_with("Fill"))?.clone();
            self.colorize(&mut fill, None);
            return Some(fill);
        }
        let style = bg.child("p:bgRef")?;
        let index: usize = style.attr("idx")?.parse().ok()?;
        let (list, index) = if index > 1000 {
            (&self.fills[1], index - 1001)
        } else {
            (&self.fills[0], index.checked_sub(1)?)
        };
        let mut fill = list.get(index)?.clone();
        let color = style.nodes().next().and_then(|c| self.rgb(c, None));
        self.colorize(&mut fill, color.as_ref().and_then(|c| c.attr("val")));
        Some(fill)
    }

    fn background(&self, slide: &mut Node, rels: &HashMap<String, String>) {
        let Some(c_sld) = slide.child_mut("p:cSld") else {
            return;
        };
        let own = c_sld.child("p:bg").cloned();
        let inherited = own.is_none();
        let from = |n: &Node| n.at(&["p:cSld", "p:bg"]).cloned();
        let found = own
            .or_else(|| self.layout.as_ref().and_then(from))
            .or_else(|| from(&self.master));
        let Some(mut bg) = found else { return };
        let picture = bg
            .at(&["p:bgPr", "a:blipFill", "a:blip"])
            .and_then(|b| b.attr("r:embed"))
            .and_then(|id| rels.get(id).or(self.pictures.get(id)))
            .and_then(|t| t.rsplit('/').next());
        if let Some(file) = picture.map(str::to_string) {
            bg.set_attr("hmsImage", &file);
        }
        if let Some(color) = bg.child("p:bgRef").and_then(|r| r.nodes().next()).cloned() {
            let fill = Node::new("a:solidFill", &[]).with(color);
            bg.kids = vec![Item::Node(Node::new("p:bgPr", &[]).with(fill))];
        }
        self.colorize(&mut bg, None);
        // White is what a slide without a background has
        let color = bg
            .at(&["p:bgPr", "a:solidFill", "a:srgbClr"])
            .and_then(|c| c.attr("val"));
        let skip = color.is_some_and(|c| c.eq_ignore_ascii_case("FFFFFF"));
        if inherited && !skip {
            c_sld.kids.insert(0, Item::Node(bg));
        } else if !inherited {
            c_sld.remove("p:bg");
            c_sld.kids.insert(0, Item::Node(bg));
        }
    }

    /// Replace theme colours below `node` with RGB. `ph` is the colour that `phClr` stands for.
    fn colorize(&self, node: &mut Node, ph: Option<&str>) {
        node.visit_mut(&mut |n| {
            if matches!(
                n.name.as_str(),
                "a:schemeClr" | "a:sysClr" | "a:srgbClr" | "a:prstClr"
            ) {
                if let Some(rgb) = self.rgb(n, ph) {
                    *n = rgb;
                }
            }
        });
    }

    fn rgb(&self, color: &Node, ph: Option<&str>) -> Option<Node> {
        let val = color.attr("val")?;
        let base = match color.name.as_str() {
            "a:srgbClr" => val.to_string(),
            "a:sysClr" => color.attr("lastClr")?.to_string(),
            "a:prstClr" => match val {
                "black" => "000000".into(),
                "white" => "FFFFFF".into(),
                _ => return None,
            },
            _ if val == "phClr" => ph?.to_string(),
            _ => {
                let map = self.color_map.as_ref();
                let slot = map.and_then(|m| m.attr(val)).unwrap_or(val);
                self.colors.get(slot)?.clone()
            }
        };
        let mut out = Node::new("a:srgbClr", &[("val", &adjust(&base, color)?)]);
        out.kids = color
            .nodes()
            .filter(|n| n.name == "a:alpha")
            .map(|n| Item::Node(n.clone()))
            .collect();
        Some(out)
    }

    fn shape(&self, sp: &mut Node, rels: &HashMap<String, String>) {
        let nv = match sp.name.as_str() {
            "p:sp" => "p:nvSpPr",
            "p:pic" => "p:nvPicPr",
            "p:cxnSp" => "p:nvCxnSpPr",
            _ => return,
        };
        let ph = sp.at(&[nv, "p:nvPr", "p:ph"]).cloned();
        // From the master to the layout, so that the nearer one wins
        let parents: Vec<&Node> = ph.as_ref().map_or_else(Vec::new, |ph| self.parents(ph));

        if let Some(sp_pr) = sp.child_mut("p:spPr") {
            for parent in parents.iter().rev().filter_map(|p| p.child("p:spPr")) {
                inherit_shape(sp_pr, parent);
            }
            self.colorize(sp_pr, None);
        }
        if sp.name == "p:cxnSp" {
            let geom = sp.at(&["p:spPr", "a:prstGeom"]).map(Node::to_xml);
            if let (Some(geom), Some(c_nv)) =
                (geom, sp.child_mut(nv).and_then(|n| n.child_mut("p:cNvPr")))
            {
                c_nv.set_attr("hmsConnector", &geom);
            }
        }
        let style = sp.child("p:style").cloned();
        if let (Some(style), Some(sp_pr)) = (&style, sp.child_mut("p:spPr")) {
            self.apply_style(sp_pr, style);
        }
        // The editor has only simple gradients of its own
        let fill = sp.child("p:spPr").and_then(|p| {
            let fill = p.child("a:gradFill").or(p.child("a:blipFill"))?;
            let look = ppt_look::backdrop(fill, rels);
            look.or_else(|| ppt_look::backdrop(fill, &self.pictures))
        });
        if let (Some(fill), Some(c_nv)) =
            (fill, sp.child_mut(nv).and_then(|n| n.child_mut("p:cNvPr")))
        {
            let fill = serde_json::to_string(&fill).unwrap_or_default();
            c_nv.set_attr("hmsFill", &fill);
        }

        let Some(mut body) = sp.child("p:txBody").cloned() else {
            return;
        };
        self.body_props(&mut body, &parents);
        self.text(&mut body, ph.as_ref(), &parents, style.as_ref());
        self.colorize(&mut body, None);
        let first_only = first_format(&body);
        if let Some(own) = sp.child_mut("p:txBody") {
            *own = first_only;
        }
        body.visit_mut(&mut |n| {
            if let Some(font) = n.attr("theme").map(str::to_string) {
                n.attrs = vec![("typeface".into(), font)];
            }
        });
        if portable(&mut body, rels) {
            if let Some(c_nv) = sp.child_mut(nv).and_then(|n| n.child_mut("p:cNvPr")) {
                c_nv.set_attr("hmsText", &body.to_xml());
            }
        }
    }

    /// The placeholders in the master and the layout that `ph` takes its format from.
    fn parents(&self, ph: &Node) -> Vec<&Node> {
        let layout = self.layout.as_ref().and_then(|l| {
            let idx = ph.attr("idx");
            find_placeholder(l, |p| idx.is_some() && p.attr("idx") == idx)
                .or_else(|| find_placeholder(l, |p| role(p) == role(ph)))
        });
        // The layout knows the type when the slide only gives an index
        let known = layout.and_then(placeholder).unwrap_or(ph);
        let master = find_placeholder(&self.master, |p| role(p) == role(known));
        master.into_iter().chain(layout).collect()
    }

    fn apply_style(&self, sp_pr: &mut Node, style: &Node) {
        let color = |name: &str| {
            let r = style.child(name).filter(|r| r.attr("idx") != Some("0"))?;
            self.rgb(r.nodes().next()?, None)
        };
        if let Some(c) = color("a:fillRef").filter(|_| !has_any(sp_pr, &FILLS)) {
            let fill = Item::Node(Node::new("a:solidFill", &[]).with(c));
            // The fill goes right after the geometry
            let after = |n: &Item| matches!(n, Item::Node(n) if n.name == "a:prstGeom" || n.name == "a:custGeom");
            let at = sp_pr
                .kids
                .iter()
                .position(after)
                .map_or(sp_pr.kids.len(), |i| i + 1);
            sp_pr.kids.insert(at, fill);
        }
        let Some(c) = color("a:lnRef") else { return };
        if sp_pr.child("a:ln").is_none() {
            let is_fill = |n: &Item| {
                matches!(n, Item::Node(n) if FILLS.contains(&n.name.as_str())
                    || matches!(n.name.as_str(), "a:xfrm" | "a:prstGeom" | "a:custGeom"))
            };
            let at = sp_pr.kids.iter().rposition(is_fill).map_or(0, |i| i + 1);
            sp_pr.kids.insert(at, Item::Node(Node::new("a:ln", &[])));
        }
        if let Some(ln) = sp_pr.child_mut("a:ln") {
            if ln.attr("w").is_none() {
                let idx = style
                    .child("a:lnRef")
                    .and_then(|r| r.attr("idx")?.parse::<usize>().ok());
                if let Some(w) = idx.and_then(|i| self.line_widths.get(i.wrapping_sub(1))) {
                    ln.set_attr("w", w);
                }
            }
            if !has_any(ln, &FILLS) {
                ln.kids
                    .insert(0, Item::Node(Node::new("a:solidFill", &[]).with(c)));
            }
        }
    }

    fn body_props(&self, body: &mut Node, parents: &[&Node]) {
        let own = body.child_or_first("a:bodyPr");
        for parent in parents
            .iter()
            .rev()
            .filter_map(|p| p.at(&["p:txBody", "a:bodyPr"]))
        {
            for (k, v) in &parent.attrs {
                if own.attr(k).is_none() {
                    own.set_attr(k, v);
                }
            }
            if !has_any(own, &AUTOFITS) {
                let fit = parent.nodes().find(|n| AUTOFITS.contains(&n.name.as_str()));
                own.kids.extend(fit.map(|n| Item::Node(n.clone())));
            }
        }
        if own.attr("anchor").is_none() {
            own.set_attr("anchor", "t");
        }
    }

    /// Write the inherited list, paragraph and run format into every paragraph of `body`.
    fn text(&self, body: &mut Node, ph: Option<&Node>, parents: &[&Node], style: Option<&Node>) {
        let known = parents.last().and_then(|p| placeholder(p)).or(ph);
        let tx_style = |name| self.master.at(&["p:txStyles", name]);
        let base = match known.map(role) {
            Some("title") => tx_style("p:titleStyle"),
            Some("body") => tx_style("p:bodyStyle"),
            Some(_) => tx_style("p:otherStyle"),
            None => self
                .presentation
                .as_ref()
                .and_then(|p| p.child("p:defaultTextStyle"))
                .or_else(|| tx_style("p:otherStyle")),
        };
        let own_list = body.child("a:lstStyle").cloned();
        let lists: Vec<&Node> = base
            .into_iter()
            .chain(
                parents
                    .iter()
                    .filter_map(|p| p.at(&["p:txBody", "a:lstStyle"])),
            )
            .collect();
        let style_color = style
            .and_then(|s| s.child("a:fontRef")?.nodes().next())
            .and_then(|c| self.rgb(c, None));

        for p in body.nodes_mut().filter(|n| n.name == "a:p") {
            let own = p
                .child("a:pPr")
                .cloned()
                .unwrap_or_else(|| Node::new("a:pPr", &[]));
            let level = own
                .attr("lvl")
                .and_then(|l| l.parse::<u8>().ok())
                .unwrap_or(0)
                .min(8);
            let level_name = format!("a:lvl{}pPr", level + 1);
            let mut ppr = Node::new("a:pPr", &[]);
            for list in &lists {
                if let Some(l) = list.child(&level_name) {
                    merge(&mut ppr, l);
                }
            }
            if let Some(c) = &style_color {
                let mut from_style = Node::new("a:pPr", &[]);
                let fill = Node::new("a:solidFill", &[]).with(c.clone());
                from_style
                    .kids
                    .push(Item::Node(Node::new("a:defRPr", &[]).with(fill)));
                merge(&mut ppr, &from_style);
            }
            if let Some(l) = own_list.as_ref().and_then(|l| l.child(&level_name)) {
                merge(&mut ppr, l);
            }
            let mut rpr = ppr
                .child("a:defRPr")
                .cloned()
                .unwrap_or_else(|| Node::new("", &[]));
            ppr.remove("a:defRPr");
            merge(&mut ppr, &own);
            ppr.attrs.retain(|(k, _)| {
                !matches!(
                    k.as_str(),
                    "eaLnBrk" | "latinLnBrk" | "hangingPunct" | "fontAlgn"
                )
            });
            sort_children(&mut ppr);
            p.remove("a:pPr");

            rpr.attrs.retain(|(k, _)| k != "kern");
            rpr.remove("a:ea");
            rpr.remove("a:cs");
            if rpr.attr("sz").is_none() {
                rpr.set_attr("sz", "1800");
            }
            if !has_any(&rpr, &FILLS) {
                let black = Node::new("a:schemeClr", &[("val", "tx1")]);
                rpr.kids
                    .push(Item::Node(Node::new("a:solidFill", &[]).with(black)));
            }
            let has_text = p.nodes().any(|n| n.name == "a:r" || n.name == "a:fld");
            for run in p.nodes_mut() {
                match run.name.as_str() {
                    "a:r" | "a:fld" | "a:br" => {
                        let own = run.child("a:rPr").cloned();
                        run.remove("a:rPr");
                        run.kids
                            .insert(0, Item::Node(self.run_props("a:rPr", &rpr, own.as_ref())));
                    }
                    "a:endParaRPr" if !has_text => {
                        *run = self.run_props("a:endParaRPr", &rpr, Some(run));
                    }
                    _ => {}
                }
            }
            p.kids.insert(0, Item::Node(ppr));
        }
    }

    fn run_props(&self, name: &str, base: &Node, own: Option<&Node>) -> Node {
        let mut out = Node {
            name: name.into(),
            ..base.clone()
        };
        if let Some(own) = own {
            merge(&mut out, own);
        }
        out.attrs
            .retain(|(k, _)| !matches!(k.as_str(), "dirty" | "err" | "smtClean"));
        for font in ["a:latin", "a:ea", "a:cs"] {
            let Some(node) = out.child_mut(font) else {
                continue;
            };
            let theme = node.attr("typeface").unwrap_or("").to_string();
            let name = match theme.as_str() {
                "+mj-lt" => &self.major_font,
                "+mn-lt" => &self.minor_font,
                _ => continue,
            };
            node.attrs = vec![("typeface".into(), name.clone())];
            if self.keep_theme_fonts {
                node.set_attr("theme", &theme);
            }
        }
        sort_children(&mut out);
        out
    }
}

fn has_any(node: &Node, names: &[&str]) -> bool {
    node.nodes().any(|n| names.contains(&n.name.as_str()))
}

fn sort_children(node: &mut Node) {
    node.kids.sort_by_key(|k| match k {
        Item::Node(n) => CHILD_ORDER
            .iter()
            .position(|c| *c == n.name)
            .unwrap_or(CHILD_ORDER.len()),
        Item::Text(_) => CHILD_ORDER.len(),
    });
}

/// Lay `over` on top of `base`. Only one fill, one bullet and so on can remain.
fn merge(base: &mut Node, over: &Node) {
    for (k, v) in &over.attrs {
        base.set_attr(k, v);
    }
    for prop in over.nodes() {
        if prop.name == "a:defRPr" {
            if let Some(old) = base.child_mut("a:defRPr") {
                merge(old, prop);
                continue;
            }
        }
        let groups: [&[&str]; 5] = [
            &FILLS,
            &BULLETS,
            &BULLET_COLORS,
            &BULLET_SIZES,
            &BULLET_FONTS,
        ];
        match groups.iter().find(|g| g.contains(&prop.name.as_str())) {
            Some(group) => group.iter().for_each(|name| base.remove(name)),
            None => base.remove(&prop.name),
        }
        base.kids.push(Item::Node(prop.clone()));
    }
}

/// The colour map of a layout or slide that does not use the one of its parent.
fn own_color_map(part: &Node) -> Option<Node> {
    part.at(&["p:clrMapOvr", "a:overrideClrMapping"]).cloned()
}

fn inherit_shape(own: &mut Node, parent: &Node) {
    let first = |own: &mut Node, n: &Node| own.kids.insert(0, Item::Node(n.clone()));
    if own.child("a:prstGeom").is_none() && own.child("a:custGeom").is_none() {
        if let Some(g) = parent.child("a:prstGeom").or(parent.child("a:custGeom")) {
            let at = usize::from(own.child("a:xfrm").is_some());
            own.kids
                .insert(at.min(own.kids.len()), Item::Node(g.clone()));
        }
    }
    if own.child("a:xfrm").is_none() {
        if let Some(x) = parent.child("a:xfrm") {
            first(own, x);
        }
    }
    if !has_any(own, &FILLS) {
        let fill = parent
            .nodes()
            .find(|n| FILLS.contains(&n.name.as_str()) && n.name != "a:grpFill");
        own.kids.extend(fill.map(|n| Item::Node(n.clone())));
    }
    if own.child("a:ln").is_none() {
        own.kids
            .extend(parent.child("a:ln").map(|n| Item::Node(n.clone())));
    }
}

fn placeholder(shape: &Node) -> Option<&Node> {
    ["p:nvSpPr", "p:nvPicPr"]
        .iter()
        .find_map(|nv| shape.at(&[nv, "p:nvPr", "p:ph"]))
}

fn find_placeholder(part: &Node, wanted: impl Fn(&Node) -> bool) -> Option<&Node> {
    part.at(&["p:cSld", "p:spTree"])?
        .nodes()
        .find(|s| placeholder(s).is_some_and(&wanted))
}

/// Which of the master's text formats a placeholder uses.
fn role(ph: &Node) -> &str {
    match ph.attr("type") {
        Some("title" | "ctrTitle") => "title",
        Some(t @ ("dt" | "ftr" | "sldNum" | "hdr")) => t,
        _ => "body",
    }
}

/// Move the shapes of each group to the slide itself, at the place where the group shows them.
/// Each shape gets its groups in an `hmsGroup` attribute, the outermost first.
fn ungroup(tree: &mut Node) {
    let mut out = Vec::with_capacity(tree.kids.len());
    for kid in std::mem::take(&mut tree.kids) {
        match kid {
            Item::Node(mut group) if group.name == "p:grpSp" => {
                ungroup(&mut group);
                let props = group.child("p:grpSpPr").cloned().unwrap_or_default();
                let fill = props.nodes().find(|n| {
                    n.name != "a:grpFill" && n.name.starts_with("a:") && n.name.ends_with("Fill")
                });
                let c_nv = group.at(&["p:nvGrpSpPr", "p:cNvPr"]);
                let get = |k| c_nv.and_then(|n| n.attr(k)).unwrap_or("").to_string();
                let this = PptGroup {
                    id: get("id"),
                    name: get("name"),
                    alt_text: get("descr"),
                };
                for mut kid in group.kids {
                    if let Item::Node(n) = &mut kid {
                        if n.name.starts_with("p:nvGrpSpPr") || n.name == "p:grpSpPr" {
                            continue;
                        }
                        if let Some(x) = props.child("a:xfrm") {
                            place(n, x);
                        }
                        if let (Some(fill), Some(sp_pr)) = (fill, n.child_mut("p:spPr")) {
                            for own in sp_pr.nodes_mut().filter(|n| n.name == "a:grpFill") {
                                *own = fill.clone();
                            }
                        }
                        let nv = n.nodes_mut().find(|n| n.name.starts_with("p:nv"));
                        if let Some(c_nv) = nv.and_then(|n| n.child_mut("p:cNvPr")) {
                            let mut path = c_nv.attr("hmsGroup").map_or_else(Vec::new, groups);
                            path.insert(0, this.clone());
                            let path = serde_json::to_string(&path).unwrap_or_default();
                            c_nv.set_attr("hmsGroup", &path);
                        }
                    }
                    out.push(kid);
                }
            }
            other => out.push(other),
        }
    }
    tree.kids = out;
}

/// Put the look of a shape as the file has it, with all that it inherits left out, into an
/// `hmsShape` attribute.
fn keep_shape(shape: &mut Node) {
    let mut look = String::new();
    for part in ["p:spPr", "p:style"] {
        look.extend(shape.child(part).map(Node::to_xml));
    }
    let nv = shape.nodes_mut().find(|n| n.name.starts_with("p:nv"));
    // A picture in it would need its relationship
    if look.is_empty() || look.contains(" r:") {
        return;
    }
    if let Some(c_nv) = nv.and_then(|n| n.child_mut("p:cNvPr")) {
        c_nv.set_attr("hmsShape", &look);
    }
}

/// Read an `hmsGroup` attribute.
pub fn groups(attr: &str) -> Vec<PptGroup> {
    serde_json::from_str(attr).unwrap_or_default()
}

/// Apply the scale, flips and rotation of `group`, an `a:xfrm`, to a shape in it.
fn place(shape: &mut Node, group: &Node) {
    let num = |n: Option<&Node>, k: &str| n.and_then(|n| n.attr(k)?.parse::<f64>().ok());
    let flag = |n: &Node, k: &str| matches!(n.attr(k), Some("1" | "true"));
    let xfrm = if shape.name == "p:graphicFrame" {
        shape.child_mut("p:xfrm")
    } else {
        shape
            .child_mut("p:spPr")
            .and_then(|s| s.child_mut("a:xfrm"))
    };
    let Some(xfrm) = xfrm else { return };
    let mut turn = num(Some(xfrm), "rot").unwrap_or(0.0) / 60000.0;
    // A shape on its side is scaled along the other axis
    let on_side = (45.0..135.0).contains(&turn.rem_euclid(180.0));
    let axes = [("x", "cx"), ("y", "cy")];
    let mut frame = [[0.0; 4]; 2];
    for (out, (pos, size)) in frame.iter_mut().zip(axes) {
        let (Some(off), Some(ext), Some(ch_off), Some(ch_ext), Some(p), Some(s)) = (
            num(group.child("a:off"), pos),
            num(group.child("a:ext"), size),
            num(group.child("a:chOff"), pos),
            num(group.child("a:chExt"), size),
            num(xfrm.child("a:off"), pos),
            num(xfrm.child("a:ext"), size),
        ) else {
            return;
        };
        let scale = if ch_ext > 0.0 { ext / ch_ext } else { 1.0 };
        let middle = off + (p + s / 2.0 - ch_off) * scale;
        *out = [middle, s, scale, off + ext / 2.0];
    }
    let [[mut mx, w, scale_x, gx], [mut my, h, scale_y, gy]] = frame;
    let (w, h) = if on_side {
        (w * scale_y, h * scale_x)
    } else {
        (w * scale_x, h * scale_y)
    };
    for (key, m, g) in [("flipH", &mut mx, gx), ("flipV", &mut my, gy)] {
        if flag(group, key) {
            *m = 2.0 * g - *m;
            turn = -turn;
            let flipped = if flag(xfrm, key) { "0" } else { "1" };
            xfrm.set_attr(key, flipped);
        }
    }
    let angle = num(Some(group), "rot").unwrap_or(0.0) / 60000.0;
    let (sin, cos) = angle.to_radians().sin_cos();
    let (dx, dy) = (mx - gx, my - gy);
    if angle != 0.0 {
        (mx, my) = (gx + dx * cos - dy * sin, gy + dx * sin + dy * cos);
    }
    turn = (turn + angle).rem_euclid(360.0);
    if turn != 0.0 || xfrm.attr("rot").is_some() {
        xfrm.set_attr("rot", &format!("{}", (turn * 60000.0).round()));
    }
    let values = [(mx - w / 2.0, w), (my - h / 2.0, h)];
    for ((pos, size), (p, s)) in axes.into_iter().zip(values) {
        xfrm.child_or_first("a:off")
            .set_attr(pos, &format!("{}", p.round()));
        xfrm.child_or_first("a:ext")
            .set_attr(size, &format!("{}", s.round()));
    }
}

/// A copy of `body` that has the format of its first text only. Bullets stay on each paragraph.
fn first_format(body: &Node) -> Node {
    let mut out = body.clone();
    let has_text = |n: &Node| {
        n.child("a:t").is_some_and(|t| {
            t.kids
                .iter()
                .any(|k| matches!(k, Item::Text(s) if !s.is_empty()))
        })
    };
    // A body without text still has the format that new text gets
    let any_text = out.nodes().any(|p| p.nodes().any(has_text));
    let mut done = false;
    for p in out.nodes_mut().filter(|n| n.name == "a:p") {
        let here = !done && (!any_text || p.nodes().any(has_text));
        if !here {
            if let Some(ppr) = p.child_mut("a:pPr") {
                ppr.attrs.clear();
                ppr.kids
                    .retain(|k| matches!(k, Item::Node(n) if n.name.starts_with("a:bu")));
            }
        }
        if any_text {
            p.remove("a:endParaRPr");
        }
        let mut run_done = !here;
        for run in p.nodes_mut() {
            if run_done {
                run.remove("a:rPr");
            }
            run_done |= has_text(run);
        }
        done |= here;
    }
    out
}

/// Make `body` independent of the slide that it came from. Returns false if that is impossible.
fn portable(body: &mut Node, rels: &HashMap<String, String>) -> bool {
    let mut ok = true;
    body.visit_mut(&mut |n| {
        n.remove("a:extLst");
        n.kids.retain_mut(|k| {
            let Item::Node(link) = k else { return true };
            if link.name != "a:hlinkClick" && link.name != "a:hlinkMouseOver" {
                return true;
            }
            // Only links to the outside; a link to another slide depends on the slide's number
            let target = link
                .attr("r:id")
                .and_then(|id| rels.get(id))
                .cloned()
                .unwrap_or_default();
            link.attrs.retain(|(k, _)| k == "tooltip");
            link.set_attr("url", &target);
            target.contains("://") || target.starts_with("mailto:")
        });
        ok &= n.name.starts_with("a:") || n.name == "p:txBody";
        ok &= !n.attrs.iter().any(|(k, _)| k.starts_with("r:"));
    });
    ok
}

/// Turn a body kept by [`Deck::flatten`] back into XML. `link` adds a relationship to the slide
/// and returns its ID. If `edited` is the new text, it takes the format of the text around it.
pub fn restore_text(
    xml: &str,
    edited: Option<&str>,
    link: &mut dyn FnMut(&str) -> String,
) -> Option<String> {
    let mut body = Node::parse(xml)?;
    if let Some(text) = edited {
        set_text(&mut body, text, true);
    }
    body.visit_mut(&mut |n| {
        if n.name == "a:hlinkClick" || n.name == "a:hlinkMouseOver" {
            let id = link(n.attr("url").unwrap_or(""));
            n.attrs.retain(|(k, _)| k != "url");
            n.attrs.insert(0, ("r:id".into(), id));
        }
    });
    Some(body.to_xml())
}

/// Text without the characters that XML does not allow. Other programs put a vertical tab into the
/// clipboard for a line break.
pub fn clean(text: &str) -> String {
    let allowed = |c: char| !matches!(c, '\0'..='\u{8}' | '\u{c}' | '\u{e}'..='\u{1f}' | '\u{fffe}' | '\u{ffff}');
    text.replace('\u{b}', "\n")
        .chars()
        .filter(|c| allowed(*c))
        .collect()
}

/// The text of a run, field or line break.
pub fn run_text(run: &Node) -> Option<String> {
    match run.name.as_str() {
        "a:br" => Some("\n".into()),
        "a:r" | "a:fld" => Some(
            run.child("a:t")
                .iter()
                .flat_map(|t| &t.kids)
                .filter_map(|k| match k {
                    Item::Text(s) => Some(s.as_str()),
                    Item::Node(_) => None,
                })
                .collect(),
        ),
        _ => None,
    }
}

fn para_text(para: &Node) -> String {
    para.nodes().filter_map(run_text).collect()
}

/// Change the text of `body`. Paragraphs that are the same keep everything. A changed one keeps
/// the format of what is left of it, and a new one gets the format of the one before it.
///
/// With `bullets`, a line that starts with "• " has a bullet.
pub fn set_text(body: &mut Node, text: &str, bullets: bool) {
    let text = &clean(text);
    let is_para = |k: &Item| matches!(k, Item::Node(n) if n.name == "a:p");
    let Some(first) = body.kids.iter().position(is_para) else {
        return;
    };
    // The reader shows the usual bullet as text, but not after it has seen another one
    let mut other_bullet = false;
    let mut old: Vec<(Node, bool)> = Vec::new();
    for para in body.nodes().filter(|n| n.name == "a:p") {
        let bullet = para.at(&["a:pPr", "a:buChar"]).and_then(|b| b.attr("char"));
        other_bullet |= bullet.is_some_and(|b| b != "•");
        let own = para_text(para);
        let shown = bullets && bullet.is_some() && !other_bullet && !own.trim().is_empty();
        old.push((para.clone(), shown && !own.starts_with("• ")));
    }
    while old.len() > 1 && old.last().is_some_and(|(p, _)| para_text(p).is_empty()) {
        old.pop();
    }
    let mut lines: Vec<&str> = text.split('\n').collect();
    // A paragraph with line breaks has several lines
    let takes = |(p, bullet): &(Node, bool), lines: &[&str], end: bool| {
        let own = format!("{}{}", if *bullet { "• " } else { "" }, para_text(p));
        let n = own.split('\n').count();
        let part = match lines.len().checked_sub(n)? {
            rest if end => &lines[rest..],
            _ => &lines[..n],
        };
        own.split('\n').eq(part.iter().copied()).then_some(n)
    };
    let mut head = Vec::new();
    while let Some(n) = old.first().and_then(|p| takes(p, &lines, false)) {
        head.push(old.remove(0));
        lines.drain(..n);
    }
    let mut tail = Vec::new();
    while let Some(n) = old.last().and_then(|p| takes(p, &lines, true)) {
        tail.extend(old.pop());
        lines.truncate(lines.len() - n);
    }
    let blank = (Node::new("a:p", &[]), false);
    let spare = head.last().or(tail.last()).cloned().unwrap_or(blank);
    for (i, line) in lines.iter().enumerate() {
        let (model, shown) = old.get(i).or(old.last()).unwrap_or(&spare);
        let plain = line.strip_prefix("• ").filter(|_| bullets);
        let mut para = with_line(model, plain.unwrap_or(line));
        let bulleted = model.at(&["a:pPr", "a:buChar"]).is_some();
        if *shown && plain.is_none() && !line.is_empty() {
            set_bullet(&mut para, false);
        } else if plain.is_some() && !bulleted {
            set_bullet(&mut para, true);
        }
        head.push((para, false));
    }
    head.extend(tail.into_iter().rev());
    if head.is_empty() {
        head.push((Node::new("a:p", &[]), false));
    }
    body.kids.retain(|k| !is_para(k));
    body.kids.splice(
        first..first,
        head.into_iter().map(|(para, _)| Item::Node(para)),
    );
}

fn set_bullet(para: &mut Node, on: bool) {
    let ppr = para.child_or_first("a:pPr");
    let indent = if on {
        ["228600", "-228600"]
    } else {
        ["0", "0"]
    };
    ppr.set_attr("marL", indent[0]);
    ppr.set_attr("indent", indent[1]);
    ppr.kids
        .retain(|k| !matches!(k, Item::Node(n) if n.name.starts_with("a:bu")));
    // Bullets come after the spacing
    let at = ppr
        .nodes()
        .filter(|n| matches!(n.name.as_str(), "a:lnSpc" | "a:spcBef" | "a:spcAft"))
        .count();
    let bullet = if on {
        Node::new("a:buChar", &[("char", "•")])
    } else {
        Node::new("a:buNone", &[])
    };
    let at = at.min(ppr.kids.len());
    ppr.kids.insert(at, Item::Node(bullet));
}

/// A copy of `para` with the text `line`.
fn with_line(para: &Node, line: &str) -> Node {
    let old: Vec<char> = para_text(para).chars().collect();
    let new: Vec<char> = line.chars().collect();
    let same = |a: &mut dyn Iterator<Item = (&char, &char)>| a.take_while(|(a, b)| a == b).count();
    let start = same(&mut old.iter().zip(&new));
    let end = same(&mut old[start..].iter().rev().zip(new[start..].iter().rev()));
    let (old_end, new_end) = (old.len() - end, new.len() - end);
    let mut insert: Option<String> = Some(new[start..new_end].iter().collect());
    let mut out = para.clone();
    out.kids.clear();
    let mut pos = 0;
    let mut last_format = None;
    for kid in &para.kids {
        let run = match kid {
            Item::Node(n) => run_text(n).map(|t| (n, t)),
            Item::Text(_) => None,
        };
        let Some((run, text)) = run else {
            out.kids.push(kid.clone());
            continue;
        };
        let from = pos;
        pos += text.chars().count();
        if run.name != "a:br" {
            last_format = run.child("a:rPr").cloned().or(last_format);
        }
        let here = pos >= start && run.name != "a:br" && (pos > 0 || old.is_empty());
        let added = if here { insert.take() } else { None };
        let kept = |a: usize, b: usize| -> String {
            old[a.clamp(from, pos)..b.clamp(from, pos).max(a.clamp(from, pos))]
                .iter()
                .collect()
        };
        let now = kept(from, start) + &added.unwrap_or_default() + &kept(old_end, pos);
        if now == text {
            out.kids.push(kid.clone());
        } else if !now.is_empty() {
            out.kids
                .push(Item::Node(run_with(run.child("a:rPr"), &now)));
        }
    }
    if let Some(rest) = insert.filter(|t| !t.is_empty()) {
        let end = out
            .kids
            .iter()
            .position(|k| matches!(k, Item::Node(n) if n.name == "a:endParaRPr"));
        let mut format = last_format.clone().or(para.child("a:endParaRPr").cloned());
        if let Some(f) = &mut format {
            f.name = "a:rPr".into();
        }
        let run = Item::Node(run_with(format.as_ref(), &rest));
        out.kids.insert(end.unwrap_or(out.kids.len()), run);
    }
    // An empty line remembers its format
    if let (true, None, Some(mut f)) = (new.is_empty(), out.child("a:endParaRPr"), last_format) {
        f.name = "a:endParaRPr".into();
        f.remove("a:hlinkClick");
        f.remove("a:hlinkMouseOver");
        out.kids.push(Item::Node(f));
    }
    out
}

fn run_with(format: Option<&Node>, text: &str) -> Node {
    let mut t = Node::new("a:t", &[]);
    t.kids.push(Item::Text(text.into()));
    let mut run = Node::new("a:r", &[]);
    run.kids.extend(format.cloned().map(Item::Node));
    run.with(t)
}

/// Apply the modifiers below a colour element, such as `a:lumMod`, to the RGB value `hex`.
fn adjust(hex: &str, color: &Node) -> Option<String> {
    let n = u32::from_str_radix(hex, 16).ok()?;
    let mut c = [16, 8, 0].map(|s| f64::from((n >> s) & 0xFF) / 255.0);
    for m in color.nodes() {
        let Some(v) = m.attr("val").and_then(|v| v.parse::<f64>().ok()) else {
            continue;
        };
        let v = v / 100_000.0;
        match m.name.as_str() {
            "a:lumMod" => c = with_hsl(c, |hsl| hsl[2] *= v),
            "a:lumOff" => c = with_hsl(c, |hsl| hsl[2] += v),
            // 21,600,000 is the whole circle, which has six parts here
            "a:hueOff" => c = with_hsl(c, |hsl| hsl[0] += v / 36.0),
            "a:hueMod" => c = with_hsl(c, |hsl| hsl[0] = hsl[0].rem_euclid(6.0) * v),
            "a:satOff" => c = with_hsl(c, |hsl| hsl[1] += v),
            "a:satMod" => c = with_hsl(c, |hsl| hsl[1] *= v),
            "a:shade" => c = c.map(|x| to_srgb(to_linear(x) * v)),
            "a:tint" => c = c.map(|x| to_srgb(to_linear(x) * v + 1.0 - v)),
            _ => {}
        }
    }
    let [r, g, b] = c.map(|x| (x.clamp(0.0, 1.0) * 255.0).round() as u8);
    Some(format!("{r:02X}{g:02X}{b:02X}"))
}

fn to_linear(x: f64) -> f64 {
    if x <= 0.04045 {
        x / 12.92
    } else {
        ((x + 0.055) / 1.055).powf(2.4)
    }
}

fn to_srgb(x: f64) -> f64 {
    if x <= 0.003_130_8 {
        x * 12.92
    } else {
        1.055 * x.powf(1.0 / 2.4) - 0.055
    }
}

fn with_hsl(rgb: [f64; 3], change: impl Fn(&mut [f64; 3])) -> [f64; 3] {
    let [r, g, b] = rgb;
    let (max, min) = (r.max(g).max(b), r.min(g).min(b));
    let (sum, d) = (max + min, max - min);
    let mut hsl = [0.0, 0.0, sum / 2.0];
    if d > 0.0 {
        hsl[1] = d / if sum > 1.0 { 2.0 - sum } else { sum };
        hsl[0] = if max == r {
            ((g - b) / d).rem_euclid(6.0)
        } else if max == g {
            (b - r) / d + 2.0
        } else {
            (r - g) / d + 4.0
        };
    }
    change(&mut hsl);
    let [h, s, l] = [hsl[0], hsl[1].clamp(0.0, 1.0), hsl[2].clamp(0.0, 1.0)];
    let chroma = (1.0 - (2.0 * l - 1.0).abs()) * s;
    // Red, green and blue peak at 0, 2 and 4 on the six-part hue circle
    [0.0, 4.0, 2.0].map(|shift| {
        let k = ((h + shift).rem_euclid(6.0) - 3.0).abs() - 1.0;
        l + chroma * (k.clamp(0.0, 1.0) - 0.5)
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    const THEME: &str = r#"<a:theme><a:themeElements><a:clrScheme><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1><a:accent1><a:srgbClr val="156082"/></a:accent1></a:clrScheme><a:fontScheme><a:majorFont><a:latin typeface="Big"/></a:majorFont><a:minorFont><a:latin typeface="Small"/></a:minorFont></a:fontScheme><a:fmtScheme><a:lnStyleLst><a:ln w="12700"/><a:ln w="19050"/></a:lnStyleLst></a:fmtScheme></a:themeElements></a:theme>"#;
    const MASTER: &str = r#"<p:sldMaster><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree><p:sp><p:nvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="1" y="2"/><a:ext cx="3" cy="4"/></a:xfrm></p:spPr><p:txBody><a:bodyPr anchor="ctr"/></p:txBody></p:sp><p:sp><p:nvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="5" y="6"/><a:ext cx="7" cy="8"/></a:xfrm></p:spPr></p:sp></p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" accent1="accent1"/><p:txStyles><p:titleStyle><a:lvl1pPr algn="l"><a:buNone/><a:defRPr sz="4400"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mj-lt"/></a:defRPr></a:lvl1pPr></p:titleStyle><p:bodyStyle><a:lvl1pPr marL="10"><a:buChar char="-"/><a:defRPr sz="2800"><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr><a:lvl2pPr marL="20"><a:buChar char="+"/><a:defRPr sz="2400"/></a:lvl2pPr></p:bodyStyle></p:txStyles></p:sldMaster>"#;
    const LAYOUT: &str = r#"<p:sldLayout><p:cSld><p:spTree><p:sp><p:nvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp><p:sp><p:nvSpPr><p:nvPr><p:ph idx="1"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="50" y="60"/><a:ext cx="70" cy="80"/></a:xfrm></p:spPr></p:sp></p:spTree></p:cSld></p:sldLayout>"#;

    fn flat(shapes: &str) -> Node {
        let deck = Deck::load(Some(LAYOUT), MASTER, THEME, None).unwrap();
        let xml = format!("<p:sld><p:cSld><p:spTree>{shapes}</p:spTree></p:cSld></p:sld>");
        let rels = HashMap::from([("rId2".to_string(), "https://e.com/?a=1&b=2".to_string())]);
        let out = deck.flatten(&xml, &rels).unwrap();
        Node::parse(&out)
            .unwrap()
            .at(&["p:cSld", "p:spTree"])
            .unwrap()
            .clone()
    }

    fn text(shape: &Node) -> Node {
        Node::parse(
            shape
                .at(&["p:nvSpPr", "p:cNvPr"])
                .unwrap()
                .attr("hmsText")
                .unwrap(),
        )
        .unwrap()
    }

    #[test]
    fn placeholder_gets_position_and_text_format() {
        let tree = flat(
            r#"<p:sp><p:nvSpPr><p:cNvPr id="2" name="T"/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:p><a:r><a:t>x</a:t></a:r></a:p></p:txBody></p:sp>
<p:sp><p:nvSpPr><p:cNvPr id="3" name="B"/><p:nvPr><p:ph idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:p><a:r><a:t>one</a:t></a:r></a:p><a:p><a:pPr lvl="1"/><a:r><a:rPr b="1"/><a:t>two</a:t></a:r></a:p></p:txBody></p:sp>"#,
        );
        let shapes: Vec<&Node> = tree.nodes().collect();
        assert_eq!(
            shapes[0]
                .at(&["p:spPr", "a:xfrm", "a:off"])
                .unwrap()
                .attr("x"),
            Some("1")
        );
        assert_eq!(
            shapes[0]
                .at(&["p:txBody", "a:bodyPr"])
                .unwrap()
                .attr("anchor"),
            Some("ctr")
        );
        let rpr = shapes[0].at(&["p:txBody", "a:p", "a:r", "a:rPr"]).unwrap();
        assert_eq!(rpr.attr("sz"), Some("4400"));
        assert_eq!(rpr.child("a:latin").unwrap().attr("typeface"), Some("Big"));
        assert_eq!(
            shapes[1]
                .at(&["p:spPr", "a:xfrm", "a:off"])
                .unwrap()
                .attr("x"),
            Some("50")
        );

        let body = text(shapes[1]);
        let paras: Vec<&Node> = body.nodes().filter(|n| n.name == "a:p").collect();
        assert_eq!(
            paras[0].at(&["a:r", "a:rPr"]).unwrap().attr("sz"),
            Some("2800")
        );
        assert_eq!(
            paras[1].at(&["a:r", "a:rPr"]).unwrap().attr("sz"),
            Some("2400")
        );
        assert_eq!(paras[1].at(&["a:r", "a:rPr"]).unwrap().attr("b"), Some("1"));
        assert_eq!(
            paras[1].at(&["a:pPr", "a:buChar"]).unwrap().attr("char"),
            Some("+")
        );
    }

    #[test]
    fn shape_style_gives_fill_line_and_text_colour() {
        let tree = flat(
            r#"<p:sp><p:nvSpPr><p:cNvPr id="2" name="S"/><p:nvPr/></p:nvSpPr><p:spPr><a:prstGeom prst="rect"/></p:spPr><p:style><a:lnRef idx="2"><a:schemeClr val="accent1"><a:shade val="15000"/></a:schemeClr></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef><a:fontRef idx="minor"><a:schemeClr val="bg1"/></a:fontRef></p:style><p:txBody><a:bodyPr/><a:p><a:r><a:t>x</a:t></a:r></a:p></p:txBody></p:sp>"#,
        );
        let sp = tree.child("p:sp").unwrap();
        let rgb = |path: &[&str]| sp.at(path).unwrap().attr("val").unwrap().to_string();
        assert_eq!(rgb(&["p:spPr", "a:solidFill", "a:srgbClr"]), "156082");
        assert_eq!(
            rgb(&["p:spPr", "a:ln", "a:solidFill", "a:srgbClr"]),
            "042433"
        );
        assert_eq!(sp.at(&["p:spPr", "a:ln"]).unwrap().attr("w"), Some("19050"));
        assert_eq!(
            rgb(&[
                "p:txBody",
                "a:p",
                "a:r",
                "a:rPr",
                "a:solidFill",
                "a:srgbClr"
            ]),
            "FFFFFF"
        );
    }

    #[test]
    fn grouped_shapes_keep_their_place() {
        let tree = flat(
            r#"<p:grpSp><p:nvGrpSpPr/><p:grpSpPr><a:xfrm><a:off x="100" y="100"/><a:ext cx="200" cy="50"/><a:chOff x="0" y="0"/><a:chExt cx="100" cy="50"/></a:xfrm></p:grpSpPr><p:sp><p:nvSpPr><p:cNvPr id="2" name="S"/></p:nvSpPr><p:spPr><a:xfrm><a:off x="10" y="10"/><a:ext cx="20" cy="20"/></a:xfrm></p:spPr></p:sp></p:grpSp>"#,
        );
        let xfrm = tree.at(&["p:sp", "p:spPr", "a:xfrm"]).unwrap();
        let get = |n: &str, k: &str| xfrm.child(n).unwrap().attr(k).unwrap().to_string();
        assert_eq!(
            [
                get("a:off", "x"),
                get("a:off", "y"),
                get("a:ext", "cx"),
                get("a:ext", "cy")
            ],
            ["120", "110", "40", "20"]
        );
    }

    #[test]
    fn links_in_text_survive() {
        let tree = flat(
            r#"<p:sp><p:nvSpPr><p:cNvPr id="2" name="S"/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:p><a:r><a:rPr><a:hlinkClick r:id="rId2"/></a:rPr><a:t>x</a:t></a:r></a:p></p:txBody></p:sp>"#,
        );
        let kept = text(tree.child("p:sp").unwrap()).to_xml();
        let mut urls = Vec::new();
        let xml = restore_text(&kept, None, &mut |url| {
            urls.push(url.to_string());
            "rId9".into()
        });
        assert_eq!(urls, ["https://e.com/?a=1&b=2"]);
        assert!(xml.unwrap().contains(r#"<a:hlinkClick r:id="rId9"/>"#));
    }

    #[test]
    fn colour_modifiers_match_powerpoint() {
        let c = |mods: &str| {
            adjust(
                "156082",
                &Node::parse(&format!("<a:x>{mods}</a:x>")).unwrap(),
            )
            .unwrap()
        };
        assert_eq!(c(""), "156082");
        assert_eq!(c(r#"<a:lumMod val="75000"/>"#), "104862");
    }

    #[test]
    fn edited_text_keeps_the_format_around_it() {
        let run = |f: &str, t: &str| format!("<a:r><a:rPr {f}=\"1\"/><a:t>{t}</a:t></a:r>");
        let xml = format!(
            r#"<p:txBody><a:bodyPr/><a:p><a:pPr algn="ctr"/>{}</a:p><a:p>{}{}</a:p><a:p>{}</a:p></p:txBody>"#,
            run("x", "One"),
            run("b", "Two "),
            run("i", "words"),
            run("u", "End")
        );
        let edit = |text: &str| {
            let out = restore_text(&xml, Some(text), &mut |_| String::new()).unwrap();
            let body = Node::parse(&out).unwrap();
            let paras = body.nodes().filter(|n| n.name == "a:p");
            let line = |p: &Node| {
                let runs = p.nodes().filter(|n| n.name == "a:r");
                let show = |r: &Node| {
                    format!(
                        "{}:{}",
                        r.child("a:rPr").unwrap().attrs[0].0,
                        run_text(r).unwrap()
                    )
                };
                runs.map(show).collect::<Vec<_>>().join("|")
            };
            paras.map(line).collect::<Vec<_>>()
        };
        assert_eq!(
            edit("One\nTwo words\nEnd"),
            ["x:One", "b:Two |i:words", "u:End"]
        );
        assert_eq!(
            edit("One\nTwo new words\nEnd"),
            ["x:One", "b:Two new |i:words", "u:End"]
        );
        assert_eq!(
            edit("One\nTwo wordy\nEnd"),
            ["x:One", "b:Two |i:wordy", "u:End"]
        );
        assert_eq!(edit("One\nEnd"), ["x:One", "u:End"]);
        assert_eq!(
            edit("One\nTwo words\nEnd\nMore"),
            ["x:One", "b:Two |i:words", "u:End", "u:More"]
        );
        assert_eq!(edit(""), [""]);
    }

    #[test]
    fn turned_and_flipped_groups_turn_their_shapes() {
        let at = |attrs: &str| {
            let tree = flat(&format!(
                r#"<p:grpSp><p:nvGrpSpPr><p:cNvPr id="5" name="G"/></p:nvGrpSpPr><p:grpSpPr><a:xfrm {attrs}><a:off x="0" y="0"/><a:ext cx="100" cy="100"/><a:chOff x="0" y="0"/><a:chExt cx="100" cy="100"/></a:xfrm></p:grpSpPr><p:sp><p:nvSpPr><p:cNvPr id="2" name="S"/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="40"/><a:ext cx="20" cy="20"/></a:xfrm></p:spPr></p:sp></p:grpSp>"#
            ));
            let sp = tree.child("p:sp").unwrap();
            let kept = sp
                .at(&["p:nvSpPr", "p:cNvPr"])
                .unwrap()
                .attr("hmsGroup")
                .unwrap();
            assert_eq!(groups(kept)[0].name, "G");
            let x = sp.at(&["p:spPr", "a:xfrm"]).unwrap();
            let off = x.child("a:off").unwrap();
            let get = |n: &Node, k| n.attr(k).unwrap_or("-").to_string();
            [get(off, "x"), get(off, "y"), get(x, "rot"), get(x, "flipH")]
        };
        assert_eq!(at(r#"rot="5400000""#), ["40", "0", "5400000", "-"]);
        assert_eq!(at(r#"flipH="1""#), ["80", "40", "-", "1"]);
    }
}
