//! Keeps what a chart of a file has beyond [`ChartSpec`]: fonts, fills, lines, effects.
//!
//! The chart as our writer would have written it when it was read is compared with the chart as it
//! is now, and what differs is put into the XML of the file. All else stays as it was.

use std::collections::{HashMap, HashSet};

use hms_shared::xml_tree::{Kid, Tree};

use super::charts_xml::{parse_chart_xml, write_chart_xml};
use super::theme::ThemePalette;
use crate::grid::chart::ChartSource;
use crate::grid::{ChartSpec, GridError, Workbook};

const FILLS: [&str; 6] = [
    "noFill",
    "solidFill",
    "gradFill",
    "blipFill",
    "pattFill",
    "grpFill",
];
const PLOTS: [&str; 16] = [
    "areaChart",
    "area3DChart",
    "lineChart",
    "line3DChart",
    "stockChart",
    "radarChart",
    "scatterChart",
    "pieChart",
    "pie3DChart",
    "doughnutChart",
    "barChart",
    "bar3DChart",
    "ofPieChart",
    "surfaceChart",
    "surface3DChart",
    "bubbleChart",
];
const AXES: [&str; 4] = ["valAx", "catAx", "dateAx", "serAx"];
const CACHES: [&str; 5] = [
    "strCache",
    "numCache",
    "multiLvlStrCache",
    "strLit",
    "numLit",
];

/// Mark of a series in the trees, which never gets into a file.
const MARK: &str = "\u{1}";

const SHAPE: &[&str] = &[
    "xfrm",
    "custGeom",
    "prstGeom",
    "noFill",
    "solidFill",
    "gradFill",
    "blipFill",
    "pattFill",
    "grpFill",
    "ln",
    "effectLst",
    "effectDag",
    "scene3d",
    "sp3d",
    "extLst",
];

/// The order the schema wants in an element. One list serves all kinds of plots and of axes.
pub fn chart_order(tag: &str) -> &'static [&'static str] {
    match tag {
        "chartSpace" => &[
            "date1904",
            "lang",
            "roundedCorners",
            "AlternateContent",
            "style",
            "clrMapOvr",
            "pivotSource",
            "protection",
            "chart",
            "spPr",
            "txPr",
            "externalData",
            "printSettings",
            "userShapes",
            "extLst",
        ],
        "chart" => &[
            "title",
            "autoTitleDeleted",
            "pivotFmts",
            "view3D",
            "floor",
            "sideWall",
            "backWall",
            "plotArea",
            "legend",
            "plotVisOnly",
            "dispBlanksAs",
            "showDLblsOverMax",
            "extLst",
        ],
        "title" => &["tx", "layout", "overlay", "spPr", "txPr", "extLst"],
        "legend" => &[
            "legendPos",
            "legendEntry",
            "layout",
            "overlay",
            "spPr",
            "txPr",
            "extLst",
        ],
        "plotArea" => &[
            "layout",
            "areaChart",
            "area3DChart",
            "lineChart",
            "line3DChart",
            "stockChart",
            "radarChart",
            "scatterChart",
            "pieChart",
            "pie3DChart",
            "doughnutChart",
            "barChart",
            "bar3DChart",
            "ofPieChart",
            "surfaceChart",
            "surface3DChart",
            "bubbleChart",
            "catAx",
            "dateAx",
            "valAx",
            "serAx",
            "dTable",
            "spPr",
            "extLst",
        ],
        "dTable" => &[
            "showHorzBorder",
            "showVertBorder",
            "showOutline",
            "showKeys",
            "spPr",
            "txPr",
            "extLst",
        ],
        "scaling" => &["logBase", "orientation", "max", "min", "extLst"],
        "ser" => &[
            "idx",
            "order",
            "tx",
            "spPr",
            "explosion",
            "invertIfNegative",
            "pictureOptions",
            "marker",
            "dPt",
            "dLbls",
            "trendline",
            "errBars",
            "cat",
            "xVal",
            "val",
            "yVal",
            "smooth",
            "bubbleSize",
            "bubble3D",
            "shape",
            "extLst",
        ],
        "dPt" => &[
            "idx",
            "invertIfNegative",
            "marker",
            "bubble3D",
            "explosion",
            "spPr",
            "pictureOptions",
            "extLst",
        ],
        "marker" => &["symbol", "size", "spPr", "extLst"],
        "dLbls" | "dLbl" => &[
            "dLbl",
            "idx",
            "delete",
            "layout",
            "tx",
            "numFmt",
            "spPr",
            "txPr",
            "dLblPos",
            "showLegendKey",
            "showVal",
            "showCatName",
            "showSerName",
            "showPercent",
            "showBubbleSize",
            "separator",
            "showLeaderLines",
            "leaderLines",
            "extLst",
        ],
        "trendline" => &[
            "name",
            "spPr",
            "trendlineType",
            "order",
            "period",
            "forward",
            "backward",
            "intercept",
            "dispRSqr",
            "dispEq",
            "trendlineLbl",
            "extLst",
        ],
        "errBars" => &[
            "errDir",
            "errBarType",
            "errValType",
            "noEndCap",
            "plus",
            "minus",
            "val",
            "spPr",
            "extLst",
        ],
        "upDownBars" => &["gapWidth", "upBars", "downBars", "extLst"],
        "spPr" => SHAPE,
        "ln" => &[
            "noFill",
            "solidFill",
            "gradFill",
            "pattFill",
            "prstDash",
            "custDash",
            "round",
            "bevel",
            "miter",
            "headEnd",
            "tailEnd",
            "extLst",
        ],
        t if AXES.contains(&t) => &[
            "axId",
            "scaling",
            "delete",
            "axPos",
            "majorGridlines",
            "minorGridlines",
            "title",
            "numFmt",
            "majorTickMark",
            "minorTickMark",
            "tickLblPos",
            "spPr",
            "txPr",
            "crossAx",
            "crosses",
            "crossesAt",
            "crossBetween",
            "auto",
            "lblAlgn",
            "lblOffset",
            "tickLblSkip",
            "tickMarkSkip",
            "noMultiLvlLbl",
            "baseTimeUnit",
            "majorUnit",
            "majorTimeUnit",
            "minorUnit",
            "minorTimeUnit",
            "dispUnits",
            "extLst",
        ],
        t if PLOTS.contains(&t) => &[
            "barDir",
            "ofPieType",
            "scatterStyle",
            "radarStyle",
            "wireframe",
            "grouping",
            "varyColors",
            "ser",
            "dLbls",
            "gapWidth",
            "overlap",
            "splitType",
            "splitPos",
            "custSplit",
            "secondPieSize",
            "serLines",
            "dropLines",
            "gapDepth",
            "shape",
            "hiLowLines",
            "upDownBars",
            "marker",
            "smooth",
            "bubble3D",
            "bubbleScale",
            "showNegBubbles",
            "sizeRepresents",
            "bandFmts",
            "firstSliceAng",
            "holeSize",
            "axId",
            "extLst",
        ],
        _ => &[],
    }
}

/// What makes two elements in the same place of two trees the same thing.
fn key_of(t: &Tree, seen: &mut HashMap<String, usize>) -> String {
    let tag = t.tag();
    let sub = |name: &str| t.child(name).and_then(|c| c.get("val"));
    let key = match tag {
        "ser" => t.get(MARK),
        "dPt" | "dLbl" | "legendEntry" => sub("idx").map(|i| format!("{tag} {i}")),
        "ext" => t.get("uri").map(|u| format!("ext {u}")),
        "strRef" | "numRef" | "multiLvlStrRef" | "rich" => Some("body".into()),
        "crosses" | "crossesAt" => Some("crosses".into()),
        _ if FILLS.contains(&tag) => Some("fill".into()),
        _ if AXES.contains(&tag) => sub("axId").map(|i| format!("axis {i}")),
        _ => None,
    };
    let key = key.unwrap_or_else(|| tag.to_string());
    let n = seen.entry(key.clone()).or_default();
    *n += 1;
    if *n > 1 {
        format!("{key} #{n}")
    } else {
        key
    }
}

fn keys(t: Option<&Tree>) -> Vec<(String, &Tree)> {
    let mut seen = HashMap::new();
    t.into_iter()
        .flat_map(Tree::elements)
        .map(|k| (key_of(k, &mut seen), k))
        .collect()
}

/// Puts into `old` what is another in `new` than it was in `base`.
fn merge(old: &mut Tree, base: Option<&Tree>, new: &Tree) {
    if base == Some(new) {
        return;
    }
    if new.tag() == "rich" {
        return new_words(old, new);
    }
    for (k, v) in &new.keys {
        let was = base.and_then(|b| b.keys.iter().find(|o| o.0 == *k));
        if was.is_none_or(|w| w.1 != *v) {
            match old.keys.iter_mut().find(|o| o.0 == *k) {
                Some(o) => o.1.clone_from(v),
                None => old.keys.push((k.clone(), v.clone())),
            }
        }
    }
    for (k, _) in base.iter().flat_map(|b| &b.keys) {
        if !new.keys.iter().any(|n| n.0 == *k) {
            old.unset(k);
        }
    }
    let has_kids = |t: &Tree| t.elements().next().is_some();
    if !has_kids(new) && !has_kids(old) {
        if base.is_none_or(|b| b.kids != new.kids) {
            old.kids.clone_from(&new.kids);
        }
        return;
    }
    let order = chart_order(old.tag());
    let (was, now) = (keys(base), keys(Some(new)));
    for (key, _) in &was {
        if !now.iter().any(|n| n.0 == *key) {
            if let Some(i) = place(old, key) {
                old.kids.remove(i);
            }
        }
    }
    for (key, n) in &now {
        let b = was.iter().find(|w| w.0 == *key).map(|w| w.1);
        if b == Some(*n) {
            continue;
        }
        match place(old, key) {
            Some(i) => {
                let Kid::El(o) = &mut old.kids[i] else {
                    continue;
                };
                if o.tag() == n.tag() {
                    merge(o, b, n);
                } else if AXES.contains(&n.tag()) {
                    o.name.clone_from(&n.name);
                    merge(o, b, n);
                } else {
                    *o = (*n).clone();
                }
            }
            None => {
                old.put((*n).clone(), order);
            }
        }
    }
    if old.tag() == "title" {
        one_font(old);
    }
}

fn place(t: &Tree, key: &str) -> Option<usize> {
    let mut seen = HashMap::new();
    t.kids.iter().position(|k| match k {
        Kid::El(e) => key_of(e, &mut seen) == key,
        Kid::Text(_) => false,
    })
}

/// Other words in the look of the first letters that stood there.
fn new_words(old: &mut Tree, new: &Tree) {
    let para = old.child("p");
    let look = para.and_then(|p| p.child("pPr")).cloned();
    let font = para
        .and_then(|p| p.child("r"))
        .and_then(|r| r.child("rPr"))
        .cloned();
    old.drop(&["p"]);
    for p in new.elements().filter(|k| k.tag() == "p") {
        let mut p = p.clone();
        if let Some(l) = &look {
            p.drop(&["pPr"]);
            p.kids.insert(0, Kid::El(l.clone()));
        }
        if let Some(f) = &font {
            for r in p.elements_mut().filter(|k| k.tag() == "r") {
                r.drop(&["rPr"]);
                r.kids.insert(0, Kid::El(f.clone()));
            }
        }
        old.push(p);
    }
}

/// A title with words of its own holds its font in them, one from a cell or by itself in `txPr`.
fn one_font(title: &mut Tree) {
    if title.at(&["tx", "rich"]).is_none() {
        return;
    }
    let Some(own) = title.child("txPr").cloned() else {
        return;
    };
    title.drop(&["txPr"]);
    let look = own.at(&["p", "pPr"]).cloned();
    let body = own.child("bodyPr").cloned();
    let Some(rich) = title.at_mut(&["tx", "rich"]) else {
        return;
    };
    if let (Some(b), Some(at)) = (body, rich.child_mut("bodyPr")) {
        *at = b;
    }
    let Some(look) = look else { return };
    for p in rich.elements_mut().filter(|k| k.tag() == "p") {
        if p.child("pPr").is_some() {
            continue;
        }
        p.kids.insert(0, Kid::El(look.clone()));
        let Some(font) = look.child("defRPr") else {
            continue;
        };
        for r in p.elements_mut().filter(|k| k.tag() == "r") {
            let mut f = font.clone();
            f.name = "a:rPr".into();
            r.drop(&["rPr"]);
            r.kids.insert(0, Kid::El(f));
        }
    }
}

/// The plots of a chart without their series, and the series with the plot each is in.
struct Parts {
    plots: Vec<Tree>,
    series: Vec<(usize, Tree)>,
}

fn take_apart(chart: &mut Tree) -> Parts {
    let mut parts = Parts {
        plots: vec![],
        series: vec![],
    };
    let Some(area) = chart.at_mut(&["chart", "plotArea"]) else {
        return parts;
    };
    let mut rest = Vec::new();
    for k in std::mem::take(&mut area.kids) {
        let Kid::El(mut t) = k else { continue };
        if !PLOTS.contains(&t.tag()) {
            rest.push(Kid::El(t));
            continue;
        }
        let i = parts.plots.len();
        for k in std::mem::take(&mut t.kids) {
            match k {
                Kid::El(s) if s.tag() == "ser" => parts.series.push((i, s)),
                k => t.kids.push(k),
            }
        }
        parts.plots.push(t);
    }
    area.kids = rest;
    let number = |s: &Tree, tag: &str| s.child(tag).and_then(|c| c.num("val")).unwrap_or(0.0);
    parts.series.sort_by(|a, b| {
        let of = |s: &Tree| (number(s, "order"), number(s, "idx"));
        of(&a.1)
            .partial_cmp(&of(&b.1))
            .unwrap_or(std::cmp::Ordering::Equal)
    });
    parts
}

/// Kind of a plot and the axes it stands on.
fn plot_key(p: &Tree) -> String {
    let axis = p.child("axId").and_then(|a| a.get("val"));
    format!("{} {}", p.tag(), axis.unwrap_or_default())
}

/// For each series now the one it was when the chart was read.
fn same_series(base: &ChartSpec, now: &ChartSpec) -> Vec<Option<usize>> {
    let mut free: Vec<bool> = vec![true; base.series.len()];
    let mut out = vec![None; now.series.len()];
    for strict in [true, false] {
        for (i, s) in now.series.iter().enumerate() {
            if out[i].is_some() {
                continue;
            }
            let fits = |j: usize| {
                let b = &base.series[j];
                if strict {
                    b.values_formula == s.values_formula && b.name_formula == s.name_formula
                } else {
                    // The same place in the list: its cells were changed.
                    j == i
                }
            };
            let near = std::iter::once(i).chain(0..free.len());
            let mut near = near.filter(|&j| j < free.len() && free[j]);
            if let Some(j) = near.find(|&j| fits(j)) {
                free[j] = false;
                out[i] = Some(j);
            }
        }
    }
    out
}

/// Parts of a series that only some plots know.
fn fits_plot(plot: &str, tag: &str) -> bool {
    match tag {
        "marker" => matches!(
            plot,
            "lineChart" | "line3DChart" | "scatterChart" | "radarChart" | "stockChart"
        ),
        "smooth" => matches!(
            plot,
            "lineChart" | "line3DChart" | "scatterChart" | "stockChart"
        ),
        "invertIfNegative" => matches!(plot, "barChart" | "bar3DChart" | "bubbleChart"),
        "shape" => plot == "bar3DChart",
        "pictureOptions" => matches!(plot, "barChart" | "bar3DChart"),
        "bubble3D" | "bubbleSize" => plot == "bubbleChart",
        "explosion" => matches!(
            plot,
            "pieChart" | "pie3DChart" | "doughnutChart" | "ofPieChart"
        ),
        "trendline" | "errBars" => !matches!(
            plot,
            "pieChart"
                | "pie3DChart"
                | "doughnutChart"
                | "ofPieChart"
                | "radarChart"
                | "surfaceChart"
                | "surface3DChart"
        ),
        _ => true,
    }
}

fn is_ref(t: &Tree) -> bool {
    matches!(t.tag(), "strRef" | "numRef" | "multiLvlStrRef")
}

/// Takes out the values read from cells, so that they do not count as changes.
fn without_values(t: &mut Tree) {
    t.each_mut(&mut |t| {
        if is_ref(t) {
            t.drop(&CACHES);
        }
    });
}

/// Gives the values of `new` to the same cells in `t`.
fn with_values(t: &mut Tree, new: &Tree) {
    let mut got: HashMap<(String, String), Tree> = HashMap::new();
    let of = |t: &Tree| {
        let f = t.child("f")?.text();
        Some((t.tag().to_string(), f))
    };
    new.each(&mut |t| {
        if let (true, Some(key)) = (is_ref(t), of(t)) {
            if let Some(c) = t.elements().find(|k| CACHES.contains(&k.tag())) {
                got.insert(key, c.clone());
            }
        }
    });
    t.each_mut(&mut |t| {
        if !is_ref(t) {
            return;
        }
        let Some(mut fresh) = of(t).and_then(|k| got.get(&k).cloned()) else {
            return;
        };
        let old = t.elements().find(|k| CACHES.contains(&k.tag())).cloned();
        if let Some(format) = old.as_ref().and_then(|o| o.child("formatCode")) {
            fresh.drop(&["formatCode"]);
            fresh.kids.insert(0, Kid::El(format.clone()));
        }
        t.drop(&CACHES);
        let i = t.position("f").map_or(0, |i| i + 1);
        t.kids.insert(i, Kid::El(fresh));
    });
}

fn plain(wb: &Workbook, chart: &ChartSpec) -> Option<Tree> {
    let mut out = Vec::new();
    write_chart_xml(&mut out, wb, chart).ok()?;
    Tree::read_known(std::str::from_utf8(&out).ok()?)
}

/// The chart of the file with the edits put into it.
fn merged(wb: &Workbook, chart: &ChartSpec, source: &ChartSource) -> Option<Tree> {
    let mut old = Tree::read_known(&source.xml).filter(|t| t.name == "c:chartSpace")?;
    let full = plain(wb, chart)?;
    let (mut base, mut new) = (plain(wb, &source.base)?, full.clone());
    without_values(&mut base);
    without_values(&mut new);
    if base == new {
        with_values(&mut old, &full);
        return Some(old);
    }
    let (mut o, b, mut n) = (
        take_apart(&mut old),
        take_apart(&mut base),
        take_apart(&mut new),
    );
    if o.series.len() != b.series.len() || new.at(&["chart", "plotArea"]).is_none() {
        return None;
    }

    // One name for each axis in all three trees: the one our writer gives it.
    let mut names: HashMap<String, String> = HashMap::new();
    let axes = |p: &Tree| -> Vec<String> {
        p.elements()
            .filter(|k| k.tag() == "axId")
            .filter_map(|k| k.get("val"))
            .collect()
    };
    for ((op, _), (bp, _)) in o.series.iter().zip(&b.series) {
        for (from, to) in axes(&o.plots[*op]).into_iter().zip(axes(&b.plots[*bp])) {
            names.entry(from).or_insert(to);
        }
    }
    let taken: HashSet<String> = names.values().cloned().collect();
    if taken.len() != names.len() {
        return None;
    }
    let mut rename = |t: &mut Tree| {
        if matches!(t.tag(), "axId" | "crossAx") {
            if let Some(to) = t.get("val").and_then(|v| names.get(&v)) {
                t.set("val", to);
            }
        }
    };
    old.each_mut(&mut rename);
    o.plots.iter_mut().for_each(|p| p.each_mut(&mut rename));

    // Series by series.
    let was = same_series(&source.base, chart);
    let old_keys: Vec<String> = {
        let mut of = vec![String::new(); o.plots.len()];
        for ((op, _), (bp, _)) in o.series.iter().zip(&b.series) {
            if of[*op].is_empty() {
                of[*op] = plot_key(&b.plots[*bp]);
            }
        }
        of
    };
    // A plot now: made from one of the file, or new.
    let mut plots: Vec<(Option<usize>, usize, Vec<Tree>)> = Vec::new();
    let number = |s: &Tree, tag: &str| s.child(tag).and_then(|c| c.num("val")).unwrap_or(0.0);
    let mut used: HashSet<u64> = was
        .iter()
        .flatten()
        .filter_map(|i| o.series.get(*i))
        .map(|s| number(&s.1, "idx") as u64)
        .collect();
    let count = n.series.len();
    for (i, (np, s)) in n.series.drain(..).enumerate() {
        let key = plot_key(&n.plots[np]);
        let from = was
            .get(i)
            .copied()
            .flatten()
            .filter(|j| *j < o.series.len());
        let home = from
            .map(|j| o.series[j].0)
            .filter(|p| old_keys[*p] == key)
            .or_else(|| old_keys.iter().position(|k| *k == key));
        let mut mine = match from {
            Some(j) => {
                let (mut mine, base) = (o.series[j].1.clone(), &b.series[j].1);
                merge(&mut mine, Some(base), &s);
                let idx = number(&o.series[j].1, "idx");
                mine.need("c:idx", chart_order("ser"))
                    .set("val", &idx.to_string());
                mine
            }
            None => {
                let mut mine = s.clone();
                let idx = (0..).find(|k| !used.contains(k)).unwrap_or(i as u64);
                used.insert(idx);
                mine.need("c:idx", chart_order("ser"))
                    .set("val", &idx.to_string());
                mine
            }
        };
        mine.need("c:order", chart_order("ser"))
            .set("val", &i.to_string());
        let tag = n.plots[np].tag().to_string();
        mine.kids.retain(|k| match k {
            Kid::El(t) => fits_plot(&tag, t.tag()) || s.child(t.tag()).is_some(),
            Kid::Text(_) => true,
        });
        let at = plots
            .iter()
            .position(|p| p.0 == home && (home.is_some() || p.1 == np));
        match at {
            Some(at) => plots[at].2.push(mine),
            None => plots.push((home, np, vec![mine])),
        }
    }
    if count == 0 {
        plots = (0..n.plots.len())
            .map(|i| {
                let key = plot_key(&n.plots[i]);
                (old_keys.iter().position(|k| *k == key), i, vec![])
            })
            .collect();
    }

    // The frame around the plots, then the plots in it.
    merge(&mut old, Some(&base), &new);
    let area = old.at_mut(&["chart", "plotArea"])?;
    for (home, np, series) in plots {
        let shell = &n.plots[np];
        let mut plot = match home {
            Some(h) => {
                let mut p = o.plots[h].clone();
                let base = b.plots.iter().find(|p| plot_key(p) == old_keys[h]);
                merge(&mut p, base, shell);
                p
            }
            None => shell.clone(),
        };
        for s in series {
            plot.put(s, chart_order(plot.tag()));
        }
        // All plots share one place in the order: before the axes.
        let i = area
            .kids
            .iter()
            .rposition(
                |k| matches!(k, Kid::El(t) if t.tag() == "layout" || PLOTS.contains(&t.tag())),
            )
            .map_or(0, |i| i + 1);
        area.kids.insert(i, Kid::El(plot));
    }
    with_values(&mut old, &full);
    Some(old)
}

const HEAD: &str = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n";

/// XML of the part of a chart: the one of the file with the edits in it, or a new one.
pub fn chart_xml(wb: &Workbook, chart: &ChartSpec) -> Result<String, GridError> {
    if let Some(t) = chart.source.as_ref().and_then(|s| merged(wb, chart, s)) {
        return Ok(format!("{HEAD}{t}"));
    }
    let mut out = Vec::new();
    write_chart_xml(&mut out, wb, chart)?;
    Ok(String::from_utf8_lossy(&out).into_owned())
}

/// Takes what hangs on parts that are not kept out of the XML. `None`: not a chart we know.
fn cleaned(xml: &str) -> Option<String> {
    let mut t = Tree::read_known(xml).filter(|t| t.name == "c:chartSpace")?;
    t.drop(&["userShapes", "externalData"]);
    t.each_mut(&mut |t| {
        for k in t.elements_mut() {
            let mut far = false;
            if k.tag() == "blipFill" {
                k.each(&mut |b| far |= b.keys.iter().any(|a| a.0.starts_with("r:")));
            }
            if far {
                *k = Tree::new("a:noFill");
            }
        }
    });
    Some(format!("{HEAD}{t}"))
}

pub(crate) fn source_of(
    xml: &str,
    chart: &ChartSpec,
    style: Option<String>,
    colors: Option<String>,
) -> Option<ChartSource> {
    let mut base = chart.clone();
    base.source = None;
    Some(ChartSource {
        xml: cleaned(xml)?,
        style,
        colors,
        base: Box::new(base),
    })
}

/// The chart again from its own XML after an edit there: fonts, fills and lines. What the XML
/// does not hold comes from `chart`.
// Only the native program edits looks; here the tests use it.
#[cfg_attr(not(test), allow(dead_code))]
pub fn chart_from_xml(wb: &Workbook, chart: &ChartSpec, xml: &str) -> Result<ChartSpec, GridError> {
    let plain = ThemePalette::default_office();
    let theme = wb.ooxml_cache().map_or(&plain, |c| &c.theme_palette);
    let bad = || GridError::InvalidChart("the chart cannot be read again".into());
    let mut new = parse_chart_xml(
        xml.as_bytes(),
        "xl/charts/chart1.xml",
        theme,
        &chart.sheet,
        chart.id,
    )?
    .ok_or_else(bad)?;
    new.sheet.clone_from(&chart.sheet);
    new.row_col = chart.row_col;
    new.source_range.clone_from(&chart.source_range);
    new.pivot_source.clone_from(&chart.pivot_source);
    let (style, colors) = chart
        .source
        .as_ref()
        .map_or((None, None), |s| (s.style.clone(), s.colors.clone()));
    let source = source_of(xml, &new, style, colors).ok_or_else(bad)?;
    new.source = Some(std::sync::Arc::new(source));
    Ok(new)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::grid::chart::{ChartSeries, ChartType};
    use crate::grid::{CellCoord, CellValue};
    use std::sync::Arc;

    const HEADER: &str = r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">"#;

    fn series(i: u32, col: char, idx: u32, look: &str) -> String {
        format!(
            r#"<c:ser><c:idx val="{idx}"/><c:order val="{i}"/><c:tx><c:strRef><c:f>Data!${col}$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>{col}</c:v></c:pt></c:strCache></c:strRef></c:tx>{look}<c:invertIfNegative val="0"/><c:dPt><c:idx val="1"/><c:invertIfNegative val="0"/><c:bubble3D val="0"/><c:spPr><a:pattFill prst="pct20"/></c:spPr></c:dPt><c:cat><c:strRef><c:f>Data!$A$2:$A$4</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>Data!${col}$2:${col}$4</c:f><c:numCache><c:formatCode>0.0</c:formatCode><c:ptCount val="1"/><c:pt idx="0"><c:v>9</c:v></c:pt></c:numCache></c:numRef></c:val><c:extLst><c:ext uri="u{idx}"/></c:extLst></c:ser>"#
        )
    }

    fn sample() -> String {
        let a = series(
            0,
            'B',
            0,
            r#"<c:spPr><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="112233"/></a:gs><a:gs pos="100000"><a:schemeClr val="accent1"/></a:gs></a:gsLst></a:gradFill><a:ln w="19050"><a:solidFill><a:srgbClr val="445566"/></a:solidFill><a:prstDash val="dash"/></a:ln></c:spPr>"#,
        );
        let b = series(1, 'C', 3, "");
        let title = r#"<c:title><c:tx><c:rich><a:bodyPr rot="0"/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="2000"/></a:pPr><a:r><a:rPr lang="vi-VN" sz="2000" b="1"/><a:t>One</a:t></a:r><a:r><a:rPr sz="900"/><a:t> two</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/><c:spPr><a:noFill/></c:spPr></c:title>"#;
        let axis = |tag: &str, id: u32, other: u32, pos: &str, more: &str| {
            format!(
                r#"<c:{tag}><c:axId val="{id}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="{pos}"/>{more}<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="700"/></a:pPr></a:p></c:txPr><c:crossAx val="{other}"/><c:crosses val="autoZero"/></c:{tag}>"#
            )
        };
        format!(
            r#"{HEADER}<c:roundedCorners val="1"/><c:chart>{title}<c:autoTitleDeleted val="0"/><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>{a}{b}<c:gapWidth val="80"/><c:axId val="7"/><c:axId val="8"/></c:barChart>{}{}<c:spPr><a:solidFill><a:srgbClr val="E0F0FF"/></a:solidFill></c:spPr></c:plotArea><c:legend><c:legendPos val="b"/><c:overlay val="0"/><c:txPr><a:bodyPr/><a:p/></c:txPr></c:legend><c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart><c:spPr><a:ln><a:noFill/></a:ln></c:spPr></c:chartSpace>"#,
            axis("catAx", 7, 8, "b", ""),
            axis(
                "valAx",
                8,
                7,
                "l",
                r#"<c:majorGridlines><c:spPr><a:ln w="9525"/></c:spPr></c:majorGridlines>"#
            ),
        )
    }

    fn book() -> (Workbook, ChartSpec) {
        let mut wb = Workbook::new();
        let first = wb.sheet_names()[0].to_string();
        wb.rename_sheet_direct(&first, "Data").unwrap();
        let ws = wb.sheet_mut("Data").unwrap();
        for (r, row) in [
            ["", "B", "C"],
            ["x", "1", "4"],
            ["y", "2", "5"],
            ["z", "3", "6"],
        ]
        .iter()
        .enumerate()
        {
            for (c, v) in row.iter().enumerate() {
                let v = v
                    .parse()
                    .map_or_else(|_| CellValue::Text((*v).into()), CellValue::Number);
                ws.set_value(CellCoord::new(r as u32, c as u16).unwrap(), v);
            }
        }
        let mut spec = parse_chart_xml(
            sample().as_bytes(),
            "chart1.xml",
            &ThemePalette::default_office(),
            "Data",
            1,
        )
        .unwrap()
        .unwrap();
        spec.source = source_of(&sample(), &spec, None, None).map(Arc::new);
        (wb, spec)
    }

    fn saved(wb: &Workbook, spec: &ChartSpec) -> Tree {
        let xml = chart_xml(wb, spec).unwrap();
        assert!(!xml.contains(MARK));
        Tree::read(&xml).unwrap()
    }
    const AREA: [&str; 2] = ["chart", "plotArea"];

    #[test]
    fn an_untouched_chart_keeps_its_looks_and_gets_new_values() {
        let (wb, spec) = book();
        let mut got = saved(&wb, &spec);
        let values = got
            .at(&["chart", "plotArea", "barChart", "ser", "val"])
            .unwrap();
        assert!(values.to_string().contains("<c:v>3</c:v>"), "{values}");
        assert!(
            values.to_string().contains("<c:formatCode>0.0<"),
            "{values}"
        );
        let mut was = Tree::read(&sample()).unwrap();
        without_values(&mut got);
        without_values(&mut was);
        let mut names = |t: &mut Tree| {
            if matches!(t.tag(), "axId" | "crossAx") {
                t.unset("val");
            }
        };
        got.each_mut(&mut names);
        was.each_mut(&mut names);
        assert_eq!(got.kids, was.kids);
    }

    #[test]
    fn edits_leave_the_other_looks_alone() {
        let (wb, mut spec) = book();
        spec.title = Some("New".into());
        spec.series[0].color_rgb = Some(0xFF0000);
        spec.series[1].color_rgb = Some(0x00FF00);
        spec.y_axis.max = Some(10.0);
        let got = saved(&wb, &spec);
        let title = got.at(&["chart", "title"]).unwrap().to_string();
        assert!(
            title.contains(r#"sz="2000" b="1"/><a:t>New</a:t>"#),
            "{title}"
        );
        assert!(!title.contains("two") && title.contains(r#"bodyPr rot="0""#));
        let plot = got.at(&["chart", "plotArea", "barChart"]).unwrap();
        let sers: Vec<_> = plot.elements().filter(|k| k.tag() == "ser").collect();
        assert_eq!(
            sers[0].child("spPr").unwrap().to_string(),
            r#"<c:spPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:ln w="19050"><a:solidFill><a:srgbClr val="445566"/></a:solidFill><a:prstDash val="dash"/></a:ln></c:spPr>"#
        );
        assert_eq!(sers[1].at(&["idx"]).unwrap().get("val").unwrap(), "3");
        let tags: Vec<_> = sers[1].elements().map(Tree::tag).collect();
        assert_eq!(
            tags,
            [
                "idx",
                "order",
                "tx",
                "spPr",
                "invertIfNegative",
                "dPt",
                "cat",
                "val",
                "extLst"
            ]
        );
        assert!(sers[1].to_string().contains("pct20"));
        let axis = got.at(&AREA).unwrap().child("valAx").unwrap().to_string();
        assert!(
            axis.contains(r#"<c:orientation val="minMax"/><c:max val="10"/>"#),
            "{axis}"
        );
        assert!(axis.contains(r#"sz="700""#));
    }

    #[test]
    fn series_are_found_again_when_one_goes_or_comes() {
        let (wb, mut spec) = book();
        spec.series.remove(0);
        spec.series.push(ChartSeries {
            values_formula: "Data!$B$2:$B$3".into(),
            ..spec.series[0].clone()
        });
        let got = saved(&wb, &spec);
        let plot = got.at(&["chart", "plotArea", "barChart"]).unwrap();
        let sers: Vec<_> = plot.elements().filter(|k| k.tag() == "ser").collect();
        assert_eq!(sers.len(), 2);
        let of = |s: &Tree, t: &str| s.child(t).unwrap().get("val").unwrap();
        assert_eq!(
            (of(sers[0], "idx"), of(sers[0], "order")),
            ("3".into(), "0".into())
        );
        assert!(sers[0].to_string().contains(r#"uri="u3""#));
        assert_eq!(of(sers[1], "order"), "1");
        assert_ne!(of(sers[1], "idx"), "3");
        assert_eq!(plot.child("gapWidth").unwrap().get("val").unwrap(), "80");
    }

    #[test]
    fn another_kind_of_chart_keeps_fonts_and_names() {
        let (wb, mut spec) = book();
        for kind in [
            ChartType::Line,
            ChartType::BarClustered,
            ChartType::Pie,
            ChartType::XYScatter,
            ChartType::Area,
        ] {
            spec.chart_type = kind;
            for s in &mut spec.series {
                s.chart_type = None;
            }
            let got = saved(&wb, &spec);
            let area = got.at(&AREA).unwrap();
            let plots: Vec<_> = area
                .elements()
                .filter(|k| PLOTS.contains(&k.tag()))
                .collect();
            assert_eq!(plots.len(), 1, "{kind:?}: {area}");
            assert_eq!(plots[0].elements().filter(|k| k.tag() == "ser").count(), 2);
            assert!(got.to_string().contains("E0F0FF"));
            // It reads as the chart it was made.
            let again = chart_from_xml(&wb, &spec, &got.to_string()).unwrap();
            assert_eq!(again.chart_type, kind);
            assert_eq!(again.title.as_deref(), Some("One two"));
            assert_eq!(again.series.len(), 2);
            if kind == ChartType::Line {
                let one = plots[0].child("ser").unwrap();
                assert!(one.child("invertIfNegative").is_none());
                assert!(area
                    .child("valAx")
                    .unwrap()
                    .to_string()
                    .contains("sz=\"700\""));
            }
        }
    }

    #[test]
    fn a_new_chart_can_be_given_looks() {
        let (wb, spec) = book();
        let mut plain = spec.clone();
        plain.source = None;
        let mut tree = saved(&wb, &plain);
        tree.need("c:spPr", chart_order("chartSpace"))
            .push(Tree::new("a:noFill"));
        let mut new = chart_from_xml(&wb, &plain, &tree.to_string()).unwrap();
        assert!(saved(&wb, &new)
            .child("spPr")
            .unwrap()
            .to_string()
            .contains("noFill"));
        new.show_legend = false;
        let got = saved(&wb, &new);
        assert!(got.at(&["chart", "legend"]).is_none());
        assert!(got.child("spPr").is_some());
    }
}
