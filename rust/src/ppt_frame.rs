//! Tables and charts as they are in the file.
//!
//! The editor knows less about them than PowerPoint does. So the XML, the parts of a chart and its
//! workbook are kept, and what the user has not changed is written back as it was. Changed cells and
//! numbers are put into the kept content. After any other change the element is written anew.

use std::borrow::Cow;
use std::collections::HashMap;
use std::io::{Cursor, Read, Write};

use base64::engine::general_purpose::STANDARD as B64;
use base64::Engine;
use serde::{Deserialize, Serialize};
use zip::write::SimpleFileOptions;
use zip::{ZipArchive, ZipWriter};

use crate::ppt_inherit::{clean, set_text};
use crate::ppt_keep;
use crate::ppt_object::{self, frame, PptObject};
use crate::ppt_ooxml::{
    build_embedded_chart_xlsx, hash_json, parse_chart_xml, xlsx_col_letter, PptChartData,
    PptChartSeries, PptElement, PptTableCellStyle, PptTableMerge,
};
use crate::xml_util::{Item, Node};

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct PptFrame {
    pub object: PptObject,
    /// Identifies the format that the element had
    pub key: String,
    /// The text of the cells in `object`
    #[serde(default)]
    pub rows: Vec<Vec<String>>,
}

type Archive<'a, 'b> = ZipArchive<Cursor<&'a [u8]>>;

/// Keep the tables and charts of a slide. `slide_xml` is the slide without its objects.
pub fn keep(
    archive: &mut Archive,
    slide: &str,
    slide_xml: &str,
    order: &HashMap<String, usize>,
    elements: &mut [PptElement],
) {
    let is_frame = |el: &PptElement| el.kind == "table" || el.kind == "chart";
    if !elements.iter().any(is_frame) {
        return;
    }
    let Some(root) = Node::parse(slide_xml) else {
        return;
    };
    let names = ppt_keep::namespaces(&root);
    let mut found: HashMap<String, Vec<Node>> = HashMap::new();
    frames(&root, &mut found);
    for el in elements.iter_mut().filter(|el| is_frame(el)) {
        let Some([node]) = found.get(&el.source_id).map(Vec::as_slice) else {
            continue;
        };
        let uri = ppt_object::graphic_uri(node);
        if !uri.ends_with(&format!("/{}", el.kind)) {
            continue;
        }
        let mut node = node.clone();
        ppt_keep::declare(&mut node, &names);
        let Some(mut object) = ppt_object::read(archive, slide, node, order) else {
            continue;
        };
        object.frame = frame(el);
        el.source_frame = Some(Box::new(PptFrame {
            object,
            key: key(el),
            rows: el.table_rows.clone(),
        }));
    }
}

fn frames(node: &Node, found: &mut HashMap<String, Vec<Node>>) {
    for kid in node.nodes() {
        if kid.name == "p:graphicFrame" {
            let id = kid.at(&["p:nvGraphicFramePr", "p:cNvPr"]);
            let id = id.and_then(|n| n.attr("id")).unwrap_or("").to_string();
            found.entry(id).or_default().push(kid.clone());
        } else {
            frames(kid, found);
        }
    }
}

fn key(el: &PptElement) -> String {
    if el.kind == "chart" {
        return el.chart.as_ref().map_or_else(String::new, chart_key);
    }
    hash_json(&(
        (&el.table_cell_styles, &el.table_merges),
        (&el.table_col_widths_pt, &el.table_style_id),
        (el.table_first_col, el.table_last_row, el.table_last_col),
        (el.table_band_col, el.table_look_from_style),
    ))
}

/// The format of the chart and of each series, separated by colons.
fn chart_key(chart: &PptChartData) -> String {
    let all = PptChartData {
        title: String::new(),
        categories: Vec::new(),
        series: Vec::new(),
        ..chart.clone()
    };
    let mut keys = vec![hash_json(&all)];
    keys.extend(chart.series.iter().map(|s| {
        hash_json(&PptChartSeries {
            name: String::new(),
            values: Vec::new(),
            ..s.clone()
        })
    }));
    keys.join(":")
}

/// The content to write for a table or chart from a file, or `None` if it has to be made anew.
pub fn current(el: &PptElement) -> Option<PptObject> {
    let source = el.source_frame.as_deref()?;
    match el.kind.as_str() {
        "table" if source.key == key(el) => table(source, el),
        "chart" => chart(source, el),
        _ => None,
    }
}

// ---------------------------------------------------------------------------------- tables

fn tbl(frame: &mut Node) -> Option<&mut Node> {
    frame
        .child_mut("a:graphic")?
        .child_mut("a:graphicData")?
        .child_mut("a:tbl")
}

fn set_cell(cell: &mut Node, text: &str) {
    if let Some(body) = cell.child_mut("a:txBody") {
        set_text(body, text, false);
    }
}

/// Multiply the sizes in attribute `name` of the elements `tag` so that they add up to `total` points.
fn scale(parent: &mut Node, tag: &str, name: &str, total: f64) {
    let size = |n: &Node| n.attr(name).and_then(|v| v.parse::<f64>().ok());
    let now: f64 = parent
        .nodes()
        .filter(|n| n.name == tag)
        .filter_map(size)
        .sum();
    if now <= 0.0 || total <= 0.0 {
        return;
    }
    let share = total * 12700.0 / now;
    for n in parent.nodes_mut().filter(|n| n.name == tag) {
        if let Some(v) = size(n) {
            n.set_attr(name, &format!("{}", (v * share).round()));
        }
    }
}

fn table(source: &PptFrame, el: &PptElement) -> Option<PptObject> {
    let same_size = source.rows.len() == el.table_rows.len()
        && (source.rows.iter().zip(&el.table_rows)).all(|(a, b)| a.len() == b.len());
    if !same_size {
        return None;
    }
    let resized = |i: usize, now: f64| (source.object.frame[i] - now).abs() > 0.05;
    let (wider, higher) = (resized(2, el.w_pt), resized(3, el.h_pt));
    let mut object = source.object.clone();
    if source.rows == el.table_rows && !wider && !higher {
        return Some(object);
    }
    let mut node = Node::parse(&object.xml)?;
    let tbl = tbl(&mut node)?;
    if wider {
        scale(tbl.child_mut("a:tblGrid")?, "a:gridCol", "w", el.w_pt);
    }
    if higher {
        scale(tbl, "a:tr", "h", el.h_pt);
    }
    let rows = tbl.nodes_mut().filter(|n| n.name == "a:tr");
    for (row, (old, new)) in rows.zip(source.rows.iter().zip(&el.table_rows)) {
        let cells = row.nodes_mut().filter(|n| n.name == "a:tc");
        for (cell, (old, new)) in cells.zip(old.iter().zip(new)) {
            if old != new {
                set_cell(cell, new);
            }
        }
    }
    object.xml = node.to_xml();
    Some(object)
}

/// Whether the table has the look that this app gives to new ones: each cell has the colours of
/// its place, which would be wrong after rows have moved.
fn is_own_look(xml: &str) -> bool {
    xml.contains(r#"<a:lnL w="12700"><a:solidFill><a:srgbClr val="CBD5E1"/>"#)
}

/// Give a table other rows and columns. `rows` and `cols` have the old place of each one, or
/// `None` if it is new. The formats, merged cells and sizes move with them.
pub fn edit_table(
    mut el: PptElement,
    rows: &[Option<usize>],
    cols: &[Option<usize>],
    text: Vec<Vec<String>>,
) -> PptElement {
    let old_rows = el.table_rows.len();
    let old_cols = el.table_rows.iter().map(Vec::len).max().unwrap_or(0);
    let same = |to: &[Option<usize>], n: usize| to.iter().copied().eq((0..n).map(Some));
    if same(rows, old_rows) && same(cols, old_cols) {
        el.table_rows = text;
        return el;
    }
    let kept = current(&PptElement {
        table_rows: el
            .source_frame
            .as_ref()
            .map_or_else(Vec::new, |s| s.rows.clone()),
        ..el.clone()
    });

    let place = |to: &[Option<usize>], old: usize| to.iter().position(|o| *o == Some(old));
    let styles = std::mem::take(&mut el.table_cell_styles);
    el.table_cell_styles = styles
        .into_iter()
        .filter_map(|s| {
            let (row, col) = (place(rows, s.row)?, place(cols, s.col)?);
            Some(PptTableCellStyle { row, col, ..s })
        })
        .collect();
    let span = |to: &[Option<usize>], from: usize, n: usize| {
        let left: Vec<usize> = (from..from + n.max(1))
            .filter_map(|i| place(to, i))
            .collect();
        let (first, last) = (*left.first()?, *left.last()?);
        Some((first, last + 1 - first))
    };
    let merges = std::mem::take(&mut el.table_merges);
    el.table_merges = merges
        .iter()
        .filter_map(|m| {
            let (row, row_span) = span(rows, m.row, m.row_span)?;
            let (col, col_span) = span(cols, m.col, m.col_span)?;
            (row_span > 1 || col_span > 1).then_some(PptTableMerge {
                row,
                col,
                row_span,
                col_span,
            })
        })
        .collect();
    if el.table_col_widths_pt.len() == old_cols {
        let models = models(cols);
        let widths = models.iter().map(|m| el.table_col_widths_pt[m.0]);
        el.table_col_widths_pt = widths.collect();
        let total: f64 = el.table_col_widths_pt.iter().sum();
        if total > 0.0 {
            let share = el.w_pt / total;
            el.table_col_widths_pt.iter_mut().for_each(|w| *w *= share);
        }
    }
    el.h_pt = el.h_pt / old_rows.max(1) as f64 * rows.len() as f64;

    let source = el.source_frame.take();
    if let (Some(mut source), Some(mut object)) = (source, kept) {
        if !is_own_look(&object.xml) {
            let node = Node::parse(&object.xml);
            let node = node.and_then(|n| move_cells(n, rows, cols, &el.table_merges, el.h_pt));
            if let Some(node) = node {
                object.xml = node.to_xml();
                object.frame = frame(&el);
                source.object = object;
                source.key = key(&el);
                let cell = |r: Option<usize>, c: Option<usize>| {
                    let text = r.zip(c).and_then(|(r, c)| source.rows.get(r)?.get(c));
                    text.cloned().unwrap_or_default()
                };
                let row = |r: &Option<usize>| cols.iter().map(|c| cell(*r, *c)).collect();
                source.rows = rows.iter().map(row).collect();
                el.source_frame = Some(source);
            }
        }
    }
    el.table_rows = text;
    el
}

/// For each row or column the old one that it looks like, and whether it is that one.
fn models(to: &[Option<usize>]) -> Vec<(usize, bool)> {
    let mut last = to.iter().flatten().next().copied().unwrap_or(0);
    to.iter()
        .map(|old| {
            last = old.unwrap_or(last);
            (last, old.is_some())
        })
        .collect()
}

fn move_cells(
    mut frame: Node,
    rows: &[Option<usize>],
    cols: &[Option<usize>],
    merges: &[PptTableMerge],
    height: f64,
) -> Option<Node> {
    let table = tbl(&mut frame)?;
    let (rows, cols) = (models(rows), models(cols));
    let copy = |node: &Node, kept: bool| {
        let mut node = node.clone();
        if !kept {
            // It has the ID of the row or column
            node.remove("a:extLst");
        }
        node
    };
    let grid = table.child_mut("a:tblGrid")?;
    let total: f64 = widths(grid).iter().sum();
    let old: Vec<Node> = grid
        .nodes()
        .filter(|n| n.name == "a:gridCol")
        .cloned()
        .collect();
    grid.kids.retain(|k| !named(k, "a:gridCol"));
    for (i, (from, kept)) in cols.iter().enumerate() {
        grid.kids
            .insert(i, Item::Node(copy(old.get(*from)?, *kept)));
    }
    scale(grid, "a:gridCol", "w", total / 12700.0);

    let old: Vec<Node> = table
        .nodes()
        .filter(|n| n.name == "a:tr")
        .cloned()
        .collect();
    table.kids.retain(|k| !named(k, "a:tr"));
    let at = table
        .kids
        .iter()
        .position(|k| named(k, "a:extLst"))
        .unwrap_or(table.kids.len());
    for (r, (from, row_kept)) in rows.iter().enumerate() {
        let model = old.get(*from)?;
        let cells: Vec<&Node> = model.nodes().filter(|n| n.name == "a:tc").collect();
        let mut row = copy(model, *row_kept);
        row.kids.retain(|k| !named(k, "a:tc"));
        for (c, (from, col_kept)) in cols.iter().enumerate() {
            let mut cell = copy(cells.get(*from)?, true);
            if !(*row_kept && *col_kept) {
                set_cell(&mut cell, "");
            }
            span_cell(&mut cell, r, c, merges);
            row.kids.insert(c, Item::Node(cell));
        }
        table.kids.insert(at + r, Item::Node(row));
    }
    scale(table, "a:tr", "h", height);
    Some(frame)
}

fn named(kid: &Item, name: &str) -> bool {
    matches!(kid, Item::Node(n) if n.name == name)
}

fn widths(grid: &Node) -> Vec<f64> {
    let width = |n: &Node| n.attr("w").and_then(|w| w.parse().ok()).unwrap_or(0.0);
    let cols = grid.nodes().filter(|n| n.name == "a:gridCol");
    cols.map(width).collect()
}

fn span_cell(cell: &mut Node, r: usize, c: usize, merges: &[PptTableMerge]) {
    cell.attrs
        .retain(|(k, _)| !matches!(k.as_str(), "gridSpan" | "rowSpan" | "hMerge" | "vMerge"));
    let covers = |m: &&PptTableMerge| {
        (m.row..m.row + m.row_span).contains(&r) && (m.col..m.col + m.col_span).contains(&c)
    };
    let Some(m) = merges.iter().find(covers) else {
        return;
    };
    let mut set = |name: &str, n: usize| cell.set_attr(name, &n.to_string());
    if c == m.col && m.col_span > 1 {
        set("gridSpan", m.col_span);
    }
    if r == m.row && m.row_span > 1 {
        set("rowSpan", m.row_span);
    }
    if c > m.col {
        set("hMerge", 1);
    }
    if r > m.row {
        set("vMerge", 1);
    }
}

// ---------------------------------------------------------------------------------- charts

/// The XML of a chart with the usual prefix, which some programs leave out.
pub fn chart_xml(xml: &str) -> Cow<'_, str> {
    let root = Node::parse(xml).filter(|root| root.name == "chartSpace");
    let Some(mut root) = root else {
        return Cow::Borrowed(xml);
    };
    root.visit_mut(&mut |n| {
        if !n.name.contains(':') {
            n.name = format!("c:{}", n.name);
        }
        for (name, _) in &mut n.attrs {
            if name == "xmlns" {
                *name = "xmlns:c".into();
            }
        }
    });
    Cow::Owned(root.to_xml())
}

fn chart(source: &PptFrame, el: &PptElement) -> Option<PptObject> {
    let new = el.chart.as_ref()?;
    let rel = source.object.rels.iter();
    let rel = rel.clone().find(|r| r.kind.ends_with("/chart"))?;
    let at = |path: &str| source.object.parts.iter().position(|p| p.path == path);
    let part = at(&rel.target)?;
    let xml = chart_xml(&source.object.parts[part].xml);
    let old = parse_chart_xml(&xml);
    let key = chart_key(new);
    let data = |c: &PptChartData| {
        let series: Vec<_> = c.series.iter().map(|s| (&s.name, &s.values)).collect();
        hash_json(&(&c.title, &c.categories, series))
    };
    if source.key == key && data(&old) == data(new) {
        return Some(source.object.clone());
    }
    // The format of the chart as a whole is the same, and each series still has one of the file
    let (all, own) = source.key.split_once(':').unwrap_or((&source.key, ""));
    let (now, wanted) = key.split_once(':').unwrap_or((&key, ""));
    if all != now {
        return None;
    }
    let own: Vec<&str> = own.split(':').collect();
    let mut next = 0;
    let mut models: Vec<Option<usize>> = Vec::new();
    for (key, series) in wanted.split(':').zip(&new.series) {
        let named = |i: &usize| old.series.get(*i).is_some_and(|s| s.name == series.name);
        let same = || (next..own.len()).filter(|i| own[*i] == key);
        let found = same().find(named).or_else(|| same().next());
        next = found.map_or(next, |i| i + 1);
        models.push(found);
    }

    let mut object = source.object.clone();
    let mut root = Node::parse(&xml)?;
    let edited = ChartEdit {
        old: &old,
        new,
        models: &models,
    };
    let book = Node::parse(&object.parts[part].rels).and_then(|rels| {
        let book = rels
            .nodes()
            .find(|r| r.attr("Type").is_some_and(|t| t.ends_with("/package")))?;
        at(&book.attr("Target")?.replacen("../", "ppt/", 1))
    });
    let mut cells = Vec::new();
    edited.apply(&mut root, &mut cells)?;
    if let Some(book) = book {
        let same_places = edited.same_places();
        let part = &mut object.parts[book];
        let data = B64.decode(&part.data_b64).ok()?;
        let patched = same_places.then(|| patch_workbook(&data, &cells)).flatten();
        let data = match patched {
            Some(data) => data,
            None => {
                let numbers = edited.point_to_new_workbook(&mut root);
                part.content_type =
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet".into();
                build_embedded_chart_xlsx(new, numbers).ok()?
            }
        };
        part.data_b64 = B64.encode(data);
    }
    object.parts[part].xml = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>{}"#,
        root.to_xml()
    );
    Some(object)
}

/// A changed cell of the workbook.
struct Cell {
    range: String,
    /// The place in the range
    index: usize,
    old: Option<Value>,
    value: Value,
}

#[derive(Clone)]
enum Value {
    Number(f64),
    Text(String),
}

struct ChartEdit<'a> {
    old: &'a PptChartData,
    new: &'a PptChartData,
    /// The series of the file that each new one was
    models: &'a [Option<usize>],
}

impl ChartEdit<'_> {
    /// Whether every value still has its cell in the workbook.
    fn same_places(&self) -> bool {
        let n = self.old.series.len();
        // Without a copy of the numbers in the chart, the workbook tells whether they fit
        let same = |old: usize, new: usize| old == new || old == 0;
        self.models.iter().copied().eq((0..n).map(Some))
            && same(self.old.categories.len(), self.new.categories.len())
            && (self.old.series.iter().zip(&self.new.series))
                .all(|(a, b)| same(a.values.len(), b.values.len()))
    }

    fn apply(&self, root: &mut Node, cells: &mut Vec<Cell>) -> Option<()> {
        let chart = root.child_mut("c:chart")?;
        if self.old.title != self.new.title {
            set_title(chart, &self.new.title);
        }
        let area = chart.child_mut("c:plotArea")?;
        let mut series: Vec<Node> = Vec::new();
        area.visit_mut(&mut |n| {
            if n.name == "c:ser" {
                series.push(n.clone());
            }
        });
        if series.len() != self.old.series.len() || series.is_empty() {
            return None;
        }
        let number = |n: &Node, name: &str| {
            let v = n
                .child(name)
                .and_then(|i| i.attr("val")?.parse::<u32>().ok());
            v.unwrap_or(0)
        };
        let top = |name: &str| series.iter().map(|s| number(s, name)).max().unwrap_or(0);
        let (mut idx, mut order) = (top("c:idx"), top("c:order"));

        // Each plot gets the series that it had; new ones go to the plot of the last one
        let mut written: Vec<Vec<Node>> = vec![Vec::new(); series.len()];
        let mut last = 0;
        for (new, model) in self.new.series.iter().zip(self.models) {
            let from = model.unwrap_or(series.len() - 1);
            let mut node = series[from].clone();
            if model.is_none() {
                (idx, order) = (idx + 1, order + 1);
                node.kids.retain(|k| {
                    !["c:spPr", "c:dPt", "c:marker", "c:extLst"]
                        .iter()
                        .any(|name| named(k, name))
                });
                for (name, v) in [("c:idx", idx), ("c:order", order)] {
                    if let Some(n) = node.child_mut(name) {
                        n.set_attr("val", &v.to_string());
                    }
                }
            }
            let old = &self.old.series[from];
            self.series(&mut node, old, new, cells)?;
            last = model.unwrap_or(last);
            written[last].push(node);
        }
        let mut n = 0;
        area.visit_mut(&mut |plot| {
            if !plot.nodes().any(|k| k.name == "c:ser") {
                return;
            }
            let kids = std::mem::take(&mut plot.kids);
            for kid in kids {
                if named(&kid, "c:ser") {
                    plot.kids
                        .extend(std::mem::take(&mut written[n]).into_iter().map(Item::Node));
                    n += 1;
                } else {
                    plot.kids.push(kid);
                }
            }
        });
        Some(())
    }

    fn series(
        &self,
        node: &mut Node,
        old: &PptChartSeries,
        new: &PptChartSeries,
        cells: &mut Vec<Cell>,
    ) -> Option<()> {
        let text = |v: &str| Value::Text(v.into());
        if old.name != new.name {
            if node.child("c:tx").is_none() {
                let after = node
                    .kids
                    .iter()
                    .position(|k| named(k, "c:order"))
                    .map_or(0, |i| i + 1);
                let tx = Node::new("c:tx", &[]).with(Node::new("c:v", &[]));
                node.kids.insert(after, Item::Node(tx));
            }
            let tx = node.child_mut("c:tx")?;
            if tx.child("c:v").is_some() {
                *tx = Node::new("c:tx", &[]).with(value_node(&text(&new.name)));
            } else {
                set_points(tx, &[text(&old.name)], &[text(&new.name)], cells)?;
            }
        }
        if self.old.categories != self.new.categories {
            let all = |c: &PptChartData| c.categories.iter().map(|v| text(v)).collect::<Vec<_>>();
            let numeric = |c: &PptChartData| {
                let numbers: Option<Vec<f64>> =
                    c.categories.iter().map(|v| v.trim().parse().ok()).collect();
                numbers.map(|n| n.into_iter().map(Value::Number).collect::<Vec<_>>())
            };
            if let Some(cat) = node.child_mut("c:cat") {
                let is_number = cat
                    .nodes()
                    .any(|n| matches!(n.name.as_str(), "c:numRef" | "c:numLit"));
                if cat.nodes().any(|n| n.name == "c:multiLvlStrRef") {
                    return None;
                }
                match (is_number, numeric(self.old), numeric(self.new)) {
                    (true, Some(old), Some(new)) => set_points(cat, &old, &new, cells)?,
                    (true, ..) => return None,
                    _ => set_points(cat, &all(self.old), &all(self.new), cells)?,
                }
            } else if node.child("c:xVal").is_some() {
                return None;
            } else {
                let points = all(self.new);
                let mut lit = Node::new("c:strLit", &[]);
                fill(&mut lit, &points, &[], 0);
                let at = node.kids.iter().position(|k| named(k, "c:val"))?;
                let cat = Node::new("c:cat", &[]).with(lit);
                node.kids.insert(at, Item::Node(cat));
            }
        }
        if old.values != new.values {
            let all = |s: &PptChartSeries| s.values.iter().copied().map(Value::Number).collect();
            let (old, new): (Vec<Value>, Vec<Value>) = (all(old), all(new));
            let name = if node.child("c:val").is_some() {
                "c:val"
            } else {
                "c:yVal"
            };
            set_points(node.child_mut(name)?, &old, &new, cells)?;
        }
        Some(())
    }

    /// Name the cells of the workbook that this app makes. `true` if it has numbers as categories.
    fn point_to_new_workbook(&self, root: &mut Node) -> bool {
        let rows = |n: usize| n.max(1) + 1;
        let cats = self.new.categories.len();
        let mut numbers = false;
        let mut n = 0;
        root.visit_mut(&mut |ser| {
            if ser.name != "c:ser" {
                return;
            }
            let col = xlsx_col_letter(n + 1);
            let count = self.new.series.get(n).map_or(0, |s| s.values.len());
            n += 1;
            for (name, range) in [
                ("c:tx", format!("Sheet1!${col}$1")),
                ("c:cat", format!("Sheet1!$A$2:$A${}", rows(cats))),
                ("c:val", format!("Sheet1!${col}$2:${col}${}", rows(count))),
                ("c:yVal", format!("Sheet1!${col}$2:${col}${}", rows(count))),
            ] {
                if let Some(refs) = ser.child_mut(name).and_then(|n| n.nodes_mut().next()) {
                    numbers |= name == "c:cat" && refs.name == "c:numRef";
                    if let Some(f) = refs.child_mut("c:f") {
                        f.kids = vec![Item::Text(range)];
                    }
                }
            }
        });
        numbers
    }
}

fn value_node(value: &Value) -> Node {
    let mut v = Node::new("c:v", &[]);
    v.kids.push(Item::Text(match value {
        Value::Number(n) => format!("{n}"),
        Value::Text(t) => clean(t),
    }));
    v
}

/// Change the points in `node` and note the cells. Points that are the same stay as they are.
fn set_points(node: &mut Node, old: &[Value], new: &[Value], cells: &mut Vec<Cell>) -> Option<()> {
    let refs = node.nodes_mut().next()?;
    let range = refs.child("c:f").map(|f| {
        f.kids
            .iter()
            .filter_map(|k| match k {
                Item::Text(t) => Some(t.as_str()),
                Item::Node(_) => None,
            })
            .collect::<String>()
    });
    let differs = |a: Option<&Value>, b: &Value| match (a, b) {
        (Some(Value::Number(a)), Value::Number(b)) => a != b,
        (Some(Value::Text(a)), Value::Text(b)) => a != b,
        _ => true,
    };
    if let Some(range) = range {
        for (index, value) in new.iter().enumerate() {
            if differs(old.get(index), value) {
                cells.push(Cell {
                    range: range.clone(),
                    index,
                    old: old.get(index).cloned(),
                    value: value.clone(),
                });
            }
        }
    }
    let cache = match refs.name.as_str() {
        "c:strRef" | "c:numRef" => {
            let name = refs.name.replace("Ref", "Cache");
            if refs.child(&name).is_none() {
                refs.kids.push(Item::Node(Node::new(&name, &[])));
            }
            refs.child_mut(&name)?
        }
        "c:strLit" | "c:numLit" => refs,
        _ => return None,
    };
    let empty: Vec<bool> = (0..new.len())
        .map(|i| {
            let has = |n: &Node| n.name == "c:pt" && n.attr("idx") == Some(&i.to_string());
            i < old.len() && !cache.nodes().any(has) && !differs(old.get(i), &new[i])
        })
        .collect();
    let count = cache.child("c:ptCount").and_then(|n| n.attr("val"));
    let count = count.and_then(|v| v.parse().ok()).unwrap_or(0);
    let count = if old.len() == new.len() { count } else { 0 };
    fill(cache, new, &empty, count);
    Some(())
}

/// `empty` tells which points are empty cells. There are `count` cells or more.
fn fill(cache: &mut Node, points: &[Value], empty: &[bool], count: usize) {
    let rest = cache.child("c:extLst").cloned();
    cache.kids.retain(|k| {
        !["c:pt", "c:ptCount", "c:extLst"]
            .iter()
            .any(|n| named(k, n))
    });
    let count = count.max(points.len()).to_string();
    let count = Node::new("c:ptCount", &[("val", &count)]);
    cache.kids.push(Item::Node(count));
    for (i, v) in points.iter().enumerate() {
        if empty.get(i) == Some(&true) {
            continue;
        }
        let pt = Node::new("c:pt", &[("idx", &i.to_string())]).with(value_node(v));
        cache.kids.push(Item::Node(pt));
    }
    cache.kids.extend(rest.map(Item::Node));
}

fn set_title(chart: &mut Node, title: &str) {
    let mut deleted = Node::new("c:autoTitleDeleted", &[]);
    deleted.set_attr("val", if title.is_empty() { "1" } else { "0" });
    if title.is_empty() {
        chart.remove("c:title");
    } else {
        let node = chart.child_or_first("c:title");
        // The first run keeps its format
        let run = node
            .at(&["c:tx", "c:rich"])
            .and_then(|rich| rich.nodes().find_map(|p| p.child("a:r")))
            .cloned();
        let rich = node.at(&["c:tx", "c:rich"]).cloned();
        let para = rich
            .as_ref()
            .and_then(|r| r.child("a:p")?.child("a:pPr"))
            .cloned();
        let mut run = run.unwrap_or_else(|| Node::new("a:r", &[]).with(Node::new("a:t", &[])));
        if let Some(t) = run.child_mut("a:t") {
            t.kids = vec![Item::Text(clean(title))];
        }
        let mut p = Node::new("a:p", &[]);
        p.kids.extend(para.map(Item::Node));
        let p = p.with(run);
        let mut rich = rich.unwrap_or_else(|| {
            let body = Node::new("c:rich", &[]).with(Node::new("a:bodyPr", &[]));
            body.with(Node::new("a:lstStyle", &[]))
        });
        rich.remove("a:p");
        *node.child_or_first("c:tx") = Node::new("c:tx", &[]).with(rich.with(p));
        if node.child("c:overlay").is_none() {
            let at = node
                .kids
                .iter()
                .position(|k| !named(k, "c:tx") && !named(k, "c:layout"))
                .unwrap_or(node.kids.len());
            let overlay = Node::new("c:overlay", &[("val", "0")]);
            node.kids.insert(at, Item::Node(overlay));
        }
    }
    chart.remove("c:autoTitleDeleted");
    let at = usize::from(chart.child("c:title").is_some());
    let at = chart
        .kids
        .iter()
        .position(|k| named(k, "c:title"))
        .map_or(at, |i| i + 1);
    chart.kids.insert(at, Item::Node(deleted));
}

/// Put values into the workbook of a chart. `None` if that is not possible, so that the workbook
/// has to be made anew.
fn patch_workbook(data: &[u8], cells: &[Cell]) -> Option<Vec<u8>> {
    let mut zip = ZipArchive::new(Cursor::new(data)).ok()?;
    if cells.is_empty() {
        return Some(data.to_vec());
    }
    let names: Vec<String> = zip.file_names().map(str::to_string).collect();
    let book = ppt_keep::read_node(&mut zip, "xl/workbook.xml")?;
    let rels = ppt_keep::read_node(&mut zip, "xl/_rels/workbook.xml.rels")?;
    let mut sheets: HashMap<String, Node> = HashMap::new();
    for cell in cells {
        let (sheet, range) = cell.range.rsplit_once('!')?;
        let sheet = sheet.trim_matches('\'').replace("''", "'");
        let (row, col) = place(range, cell.index)?;
        // The heading of a table is also in its list of columns
        if let (Some(Value::Text(old)), Value::Text(new)) = (&cell.old, &cell.value) {
            for path in names.iter().filter(|n| n.starts_with("xl/tables/")) {
                if !sheets.contains_key(path) {
                    sheets.insert(path.clone(), ppt_keep::read_node(&mut zip, path)?);
                }
                let cols = sheets.get_mut(path)?.child_mut("tableColumns")?;
                if cols.nodes().any(|c| c.attr("name") == Some(old)) {
                    if new.is_empty() || cols.nodes().any(|c| c.attr("name") == Some(new)) {
                        return None;
                    }
                    let mut all = cols.nodes_mut();
                    all.find(|c| c.attr("name") == Some(old))?
                        .set_attr("name", new);
                }
            }
        }
        let entry = book
            .child("sheets")?
            .nodes()
            .find(|s| s.attr("name") == Some(&sheet))?;
        let id = entry.attr("r:id")?;
        let rel = rels.nodes().find(|r| r.attr("Id") == Some(id))?;
        let path = ppt_keep::resolve("xl/workbook.xml", rel.attr("Target")?);
        if !sheets.contains_key(&path) {
            sheets.insert(path.clone(), ppt_keep::read_node(&mut zip, &path)?);
        }
        let name = format!("{}{row}", xlsx_col_letter(col));
        let rows = sheets.get_mut(&path)?.child_mut("sheetData")?;
        let found = rows
            .nodes_mut()
            .flat_map(|r| r.nodes_mut())
            .find(|c| c.attr("r") == Some(&name))?;
        // A shared formula may be used by other cells
        if found.child("f").is_some_and(|f| f.attr("t").is_some()) {
            return None;
        }
        found.kids.clear();
        found.attrs.retain(|(k, _)| k != "t");
        match &cell.value {
            Value::Number(n) => {
                let mut v = Node::new("v", &[]);
                v.kids.push(Item::Text(format!("{n}")));
                found.kids.push(Item::Node(v));
            }
            Value::Text(text) => {
                found.set_attr("t", "inlineStr");
                let mut t = Node::new("t", &[("xml:space", "preserve")]);
                t.kids.push(Item::Text(clean(text)));
                let is = Node::new("is", &[]).with(t);
                found.kids.push(Item::Node(is));
            }
        }
    }

    // The order of calculation may name a formula that is gone; Excel makes a new one
    let mut out = ZipWriter::new(Cursor::new(Vec::new()));
    let opts = SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);
    for name in names.iter().filter(|n| *n != "xl/calcChain.xml") {
        let content = if let Some(sheet) = sheets.get(name) {
            document(sheet)
        } else if name == "[Content_Types].xml" || name == "xl/_rels/workbook.xml.rels" {
            let mut list = ppt_keep::read_node(&mut zip, name)?;
            list.kids.retain(|k| {
                let is = |n: &Node, a| n.attr(a).is_some_and(|v| v.ends_with("calcChain.xml"));
                !matches!(k, Item::Node(n) if is(n, "PartName") || is(n, "Target"))
            });
            document(&list)
        } else {
            let mut all = Vec::new();
            zip.by_name(name).ok()?.read_to_end(&mut all).ok()?;
            all
        };
        out.start_file(name.as_str(), opts).ok()?;
        out.write_all(&content).ok()?;
    }
    Some(out.finish().ok()?.into_inner())
}

fn document(root: &Node) -> Vec<u8> {
    let head = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
    format!("{head}{}", root.to_xml()).into_bytes()
}

/// Row (from 1) and column (from 0) of a cell in a range such as `$B$2:$B$4`.
fn place(range: &str, index: usize) -> Option<(usize, usize)> {
    let cell = |s: &str| {
        let s = s.replace('$', "");
        let at = s.find(|c: char| c.is_ascii_digit())?;
        let col = s[..at].chars().try_fold(0, |n, c| {
            c.is_ascii_uppercase()
                .then(|| n * 26 + (c as usize - 'A' as usize) + 1)
        })?;
        Some((s[at..].parse::<usize>().ok()?, col.checked_sub(1)?))
    };
    let (from, to) = range.split_once(':').unwrap_or((range, range));
    let (from, to) = (cell(from)?, cell(to)?);
    let found = if from.1 == to.1 {
        (from.0 + index, from.1)
    } else if from.0 == to.0 {
        (from.0, from.1 + index)
    } else {
        return None;
    };
    (found.0 <= to.0 && found.1 <= to.1).then_some(found)
}
