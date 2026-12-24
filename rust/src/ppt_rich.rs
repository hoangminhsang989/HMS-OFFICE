//! The format of each paragraph and run of a text box, for the editor to paint.
//!
//! An element has one format for all of its text. The body kept from the file has more, and the
//! writer puts it back while the format of the element is as it was read. This gives the editor
//! the same text that the file will get.

use serde::Serialize;

use crate::ppt_inherit::restore_text;
use crate::ppt_ooxml::PptElement;
use crate::xml_util::Node;

#[derive(Serialize, Default, Debug, PartialEq)]
pub struct RichRun {
    pub text: String,
    pub lang: String,
    pub size: f64,
    pub font: String,
    pub bold: bool,
    pub italic: bool,
    /// The names of PowerPoint, such as "sng" or "wavy"; empty for none
    pub underline: String,
    pub strike: String,
    pub caps: String,
    pub spacing: f64,
    pub color: String,
    pub opacity: f64,
    pub highlight: String,
    /// Percent that the text is above the line
    pub raised: f64,
}

#[derive(Serialize, Default, Debug, PartialEq)]
pub struct RichParagraph {
    pub runs: Vec<RichRun>,
    pub level: u8,
    pub align: String,
    pub rtl: bool,
    pub left: f64,
    pub right: f64,
    pub first: f64,
    /// Distances are a share of the usual height of a line, or points if `*_pt` is not 0
    pub line: f64,
    pub line_pt: f64,
    pub before: f64,
    pub before_pt: f64,
    pub after: f64,
    pub after_pt: f64,
    pub bullet: String,
    pub bullet_font: String,
    pub bullet_color: String,
    /// Share of the size of the text, or points if `bullet_size_pt` is not 0
    pub bullet_size: f64,
    pub bullet_size_pt: f64,
    /// The kind of automatic number, such as "arabicPeriod"
    pub number: String,
    pub number_start: u32,
}

fn num(node: &Node, name: &str) -> f64 {
    node.attr(name).map_or(0.0, |v| {
        let part = if v.ends_with('%') { 1000.0 } else { 1.0 };
        v.trim_end_matches('%').parse::<f64>().unwrap_or(0.0) * part
    })
}

/// Colour and opacity of the first RGB colour in `node`.
fn color(node: Option<&Node>) -> Option<(String, f64)> {
    let node = node?;
    if node.name == "a:srgbClr" {
        let alpha = node.child("a:alpha").map_or(1.0, |a| num(a, "val") / 1e5);
        return Some((format!("#{}", node.attr("val")?), alpha));
    }
    node.nodes().find_map(|n| color(Some(n)))
}

/// Share of a line and points of `a:lnSpc`, `a:spcBef` or `a:spcAft`.
fn space(ppr: &Node, name: &str, usual: f64) -> (f64, f64) {
    let Some(space) = ppr.child(name) else {
        return (usual, 0.0);
    };
    if let Some(points) = space.child("a:spcPts") {
        return (usual, num(points, "val") / 100.0);
    }
    let share = space.child("a:spcPct").map(|p| num(p, "val") / 1e5);
    (share.unwrap_or(usual), 0.0)
}

fn run(props: Option<&Node>, text: String) -> RichRun {
    let blank = Node::new("a:rPr", &[]);
    let props = props.unwrap_or(&blank);
    let on = |name| matches!(props.attr(name), Some("1" | "true"));
    let named = |name: &str, none: &str| {
        let value = props.attr(name).filter(|v| *v != none);
        value.unwrap_or("").to_string()
    };
    let fill = props
        .child("a:solidFill")
        .or_else(|| props.child("a:gradFill"));
    let (color_, opacity) = color(fill).unwrap_or((String::new(), 1.0));
    RichRun {
        text,
        lang: named("lang", ""),
        size: num(props, "sz") / 100.0,
        font: props
            .child("a:latin")
            .and_then(|f| f.attr("typeface"))
            .unwrap_or("")
            .into(),
        bold: on("b"),
        italic: on("i"),
        underline: named("u", "none"),
        strike: named("strike", "noStrike"),
        caps: named("cap", "none"),
        spacing: num(props, "spc") / 100.0,
        color: color_,
        opacity,
        highlight: color(props.child("a:highlight")).map_or(String::new(), |c| c.0),
        raised: num(props, "baseline") / 1000.0,
    }
}

fn paragraph(para: &Node) -> RichParagraph {
    let blank = Node::new("a:pPr", &[]);
    let ppr = para.child("a:pPr").unwrap_or(&blank);
    let points = |name| num(ppr, name) / 12700.0;
    let mut runs: Vec<RichRun> = para
        .nodes()
        .filter_map(|n| Some(run(n.child("a:rPr"), crate::ppt_inherit::run_text(n)?)))
        .collect();
    if runs.is_empty() {
        runs.push(run(para.child("a:endParaRPr"), String::new()));
    }
    let (line, line_pt) = space(ppr, "a:lnSpc", 1.0);
    let (before, before_pt) = space(ppr, "a:spcBef", 0.0);
    let (after, after_pt) = space(ppr, "a:spcAft", 0.0);
    let auto = ppr.child("a:buAutoNum");
    RichParagraph {
        runs,
        level: num(ppr, "lvl") as u8,
        align: match ppr.attr("algn") {
            Some("ctr") => "center",
            Some("r") => "right",
            Some("l") => "left",
            _ => "",
        }
        .into(),
        rtl: matches!(ppr.attr("rtl"), Some("1" | "true")),
        left: points("marL"),
        right: points("marR"),
        first: points("indent"),
        line,
        line_pt,
        before,
        before_pt,
        after,
        after_pt,
        bullet: ppr
            .child("a:buChar")
            .and_then(|b| b.attr("char"))
            .unwrap_or("")
            .into(),
        bullet_font: ppr
            .child("a:buFont")
            .and_then(|b| b.attr("typeface"))
            .unwrap_or("")
            .into(),
        bullet_color: color(ppr.child("a:buClr")).map_or(String::new(), |c| c.0),
        bullet_size: ppr.child("a:buSzPct").map_or(1.0, |b| num(b, "val") / 1e5),
        bullet_size_pt: ppr
            .child("a:buSzPts")
            .map_or(0.0, |b| num(b, "val") / 100.0),
        number: auto
            .map(|a| a.attr("type").unwrap_or("arabicPeriod").into())
            .unwrap_or_default(),
        number_start: auto
            .and_then(|a| a.attr("startAt")?.parse().ok())
            .unwrap_or(1),
    }
}

#[derive(Serialize, Default, Debug, PartialEq)]
pub struct RichText {
    pub paragraphs: Vec<RichParagraph>,
    /// Left, top, right and bottom
    pub margins: [f64; 4],
    /// Whether the text is another one than in the file
    pub edited: bool,
}

/// The text that the file will have, or `None` if all of it gets the format of the element.
pub fn rich_text(el: &PptElement) -> Option<RichText> {
    let edited = el.kept_text()?;
    let xml = restore_text(&el.source_text, edited, &mut |_| String::new())?;
    let body = Node::parse(&xml)?;
    let blank = Node::new("a:bodyPr", &[]);
    let props = body.child("a:bodyPr").unwrap_or(&blank);
    let inset = |name: &str, usual| {
        props
            .attr(name)
            .map_or(usual, |_| num(props, name) / 12700.0)
    };
    let all = body.nodes().filter(|n| n.name == "a:p").map(paragraph);
    Some(RichText {
        paragraphs: all.collect(),
        margins: [
            inset("lIns", 7.2),
            inset("tIns", 3.6),
            inset("rIns", 7.2),
            inset("bIns", 3.6),
        ],
        edited: edited.is_some(),
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    fn element(text: &str) -> PptElement {
        let run = |size: u32, text: &str| {
            format!(
                r#"<a:r><a:rPr sz="{size}" b="1"><a:solidFill><a:srgbClr val="FF0000"><a:alpha val="50000"/></a:srgbClr></a:solidFill><a:latin typeface="Arial"/></a:rPr><a:t>{text}</a:t></a:r>"#
            )
        };
        let source = format!(
            r#"<p:txBody><a:bodyPr lIns="0" tIns="127000"/><a:p><a:pPr marL="127000" indent="-63500"><a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:spcBef><a:spcPts val="600"/></a:spcBef><a:buFont typeface="Wingdings"/><a:buChar char="§"/></a:pPr>{}</a:p><a:p><a:pPr lvl="1" marL="254000"><a:buAutoNum type="alphaLcPeriod" startAt="3"/></a:pPr>{}</a:p></p:txBody>"#,
            run(2800, "One"),
            run(2400, "Two")
        );
        let mut el = PptElement {
            source_text: source,
            text: "One\nTwo".into(),
            ..PptElement::default()
        };
        el.keep_text();
        el.text = text.into();
        el
    }

    #[test]
    fn every_level_has_its_own_format() {
        let rich = rich_text(&element("One\nTwo")).unwrap();
        assert!(!rich.edited);
        assert_eq!(rich.margins, [0.0, 10.0, 7.2, 3.6]);
        let all = rich.paragraphs;
        assert_eq!(all.len(), 2);
        let (one, two) = (&all[0], &all[1]);
        assert_eq!((one.left, one.first), (10.0, -5.0));
        assert_eq!((one.line, one.before_pt), (0.9, 6.0));
        assert_eq!(
            (one.bullet.as_str(), one.bullet_font.as_str()),
            ("§", "Wingdings")
        );
        assert_eq!((one.runs[0].size, two.runs[0].size), (28.0, 24.0));
        assert_eq!(one.runs[0].color, "#FF0000");
        assert_eq!(one.runs[0].opacity, 0.5);
        assert!(one.runs[0].bold && one.runs[0].font == "Arial");
        assert_eq!((two.level, two.left), (1, 20.0));
        assert_eq!(
            (two.number.as_str(), two.number_start),
            ("alphaLcPeriod", 3)
        );
    }

    #[test]
    fn new_text_has_the_format_that_the_file_gets() {
        let rich = rich_text(&element("One\nTwo\nThree")).unwrap();
        assert!(rich.edited);
        let all = rich.paragraphs;
        assert_eq!(all.len(), 3);
        assert_eq!(all[2].runs[0].text, "Three");
        assert_eq!((all[2].runs[0].size, all[2].level), (24.0, 1));
    }

    #[test]
    fn changed_format_is_the_same_for_all_text() {
        let mut el = element("One\nTwo");
        el.font_size_pt += 4.0;
        assert_eq!(rich_text(&el), None);
        assert_eq!(rich_text(&PptElement::default()), None);
    }
}
