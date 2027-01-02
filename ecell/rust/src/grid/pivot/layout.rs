//! Where each label and each value of a PivotTable goes, the way Excel lays them out.

use std::sync::OnceLock;

use super::*;

/// The fixed texts of a PivotTable.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct PivotWords {
    pub row_labels: &'static str,
    pub column_labels: &'static str,
    pub values: &'static str,
    pub grand_total: &'static str,
    /// Follows the name of an item on its total line.
    pub item_total: &'static str,
    /// Precedes the name of a value field on its grand total line.
    pub total_of: &'static str,
    pub blank: &'static str,
    pub all: &'static str,
    pub several: &'static str,
}

pub const PIVOT_ENGLISH: PivotWords = PivotWords {
    row_labels: "Row Labels",
    column_labels: "Column Labels",
    values: "Values",
    grand_total: "Grand Total",
    item_total: "Total",
    total_of: "Total",
    blank: "(blank)",
    all: "(All)",
    several: "(Multiple Items)",
};

pub const PIVOT_VIETNAMESE: PivotWords = PivotWords {
    row_labels: "Nhãn Hàng",
    column_labels: "Nhãn cột",
    values: "Giá trị",
    grand_total: "Tổng Cuối",
    item_total: "Tổng",
    total_of: "Tổng cộng",
    blank: "(trống)",
    all: "(Tất cả)",
    several: "(Nhiều khoản mục)",
};

/// How a program wants its PivotTables written.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct PivotManner {
    pub words: PivotWords,
    /// Colours go into the formats of the cells. Without it they are painted from
    /// the style of the table ([`Workbook::pivot_look`]), as Excel does.
    pub baked: bool,
}

static MANNER: OnceLock<PivotManner> = OnceLock::new();

/// Chooses the manner for the whole program; only the first call counts.
pub fn set_pivot_manner(manner: PivotManner) {
    let _ = MANNER.set(manner);
}

pub fn pivot_manner() -> PivotManner {
    *MANNER.get().unwrap_or(&PivotManner {
        words: PIVOT_ENGLISH,
        baked: true,
    })
}

/// What a line of the body is.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
pub enum PivotLine {
    /// The innermost items.
    Item,
    /// The name of an item over the lines that belong to it.
    Head(u8),
    /// The total of an item, under its lines.
    Total(u8),
    Grand,
    Blank,
}

/// What a column of values is.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
pub enum PivotColumn {
    Item,
    Total(u8),
    Grand,
}

/// What stands where in a PivotTable, counted from its upper left cell.
#[derive(Debug, Clone, Default, PartialEq, Eq, Serialize, Deserialize)]
pub struct PivotPlan {
    pub head_rows: u32,
    pub label_cols: u16,
    /// Levels of fields across, the values not counted.
    pub col_levels: u8,
    pub lines: Vec<PivotLine>,
    pub columns: Vec<PivotColumn>,
    /// First columns of the groups of the outermost field across.
    pub groups: Vec<u16>,
    /// Cells with a button for choosing items, and whose they are. An empty name
    /// stands for all fields of that side.
    pub buttons: Vec<(CellCoord, PivotFieldOrientation, String)>,
    /// Names beside the lines of their group: column, level, first and last line.
    pub names: Vec<(u16, u8, u32, u32)>,
}

/// A text, number or date of a label.
#[derive(Debug, Clone, PartialEq)]
pub(super) struct Face {
    pub value: CellValue,
    pub format: Option<String>,
}

impl Face {
    pub(super) fn none() -> Self {
        Self {
            value: CellValue::Empty,
            format: None,
        }
    }

    fn text(s: impl Into<String>) -> Self {
        Self {
            value: CellValue::Text(s.into()),
            format: None,
        }
    }
}

pub(super) struct Line {
    pub labels: Vec<Face>,
    pub kind: PivotLine,
    pub indent: u8,
    pub expand: Vec<PivotExpandButton>,
    pub cells: Vec<(CellValue, PivotCellEntry, Option<String>)>,
}

pub(super) struct Laid {
    pub pages: Vec<(Face, Face)>,
    pub head: Vec<Vec<Face>>,
    pub lines: Vec<Line>,
    pub cols: u16,
    pub label_cols: u16,
    pub first_header_row: u32,
    /// Buttons to open and close groups across; places count from the table's corner.
    pub expands: Vec<PivotExpandButton>,
    pub plan: PivotPlan,
}

pub(super) struct Given<'a> {
    pub pt: &'a PivotTable,
    pub layout: PivotReportLayout,
    pub row_levels: &'a [AxisLevel],
    pub col_levels: &'a [AxisLevel],
    pub page_levels: &'a [AxisLevel],
    pub rows: &'a [AxisEntry],
    pub cols: &'a [AxisEntry],
    pub words: PivotWords,
}

/// How an item is written in its cell.
pub(super) fn face(level: &AxisLevel, label: &str, words: &PivotWords) -> Face {
    match level.faces.get(label) {
        Some(PivotCacheValue::Number(n)) => Face {
            value: CellValue::Number(*n),
            format: None,
        },
        Some(PivotCacheValue::DateTime(n)) => Face {
            value: CellValue::Number(*n),
            format: Some(
                level
                    .date_format
                    .clone()
                    .unwrap_or_else(|| "m/d/yyyy".to_string()),
            ),
        },
        Some(PivotCacheValue::Boolean(b)) => Face {
            value: CellValue::Bool(*b),
            format: None,
        },
        Some(PivotCacheValue::Error(e)) => Face {
            value: CellValue::Error(*e),
            format: None,
        },
        Some(PivotCacheValue::String(s)) if !s.is_empty() => Face::text(label),
        Some(_) => Face::text(words.blank),
        None if label == PIVOT_ENGLISH.blank => Face::text(words.blank),
        None => Face::text(label),
    }
}

/// The text of an item inside another text.
fn named(level: &AxisLevel, label: &str, words: &PivotWords) -> String {
    match level.faces.get(label) {
        Some(PivotCacheValue::DateTime(n)) => {
            let f = level.date_format.as_deref().unwrap_or("m/d/yyyy");
            crate::format::format_cell_value(&CellValue::Number(*n), f, 0, false)
                .map_or_else(|_| label.to_string(), |t| t.text)
        }
        _ => match face(level, label, words).value {
            CellValue::Text(s) => s,
            _ => label.to_string(),
        },
    }
}

/// Lays the table out. `value(row entry, column entry, data field)` gives a value
/// and its number format.
pub(super) fn lay(
    g: &Given<'_>,
    value: &dyn Fn(usize, usize, usize) -> (CellValue, Option<String>),
) -> Laid {
    let w = &g.words;
    let (pt, rows, cols) = (g.pt, g.rows, g.cols);
    let d = pt.data_fields.len();
    let compact = g.layout == PivotReportLayout::Compact;
    let (has_rows, has_cols) = (!g.row_levels.is_empty(), !g.col_levels.is_empty());
    // Several values stand under each other, or next to each other.
    let down = d > 1 && pt.values_in_rows;
    let across = d > 1 && !down;
    let label_cols = match (has_rows, compact) {
        (true, true) => 1,
        (true, false) => g.row_levels.len() + usize::from(down),
        (false, _) => usize::from(down || (has_cols && d == 1)),
    };

    // The columns: which entry and which value.
    let mut slots: Vec<(usize, usize)> = Vec::new();
    for ci in 0..cols.len() {
        if across {
            slots.extend((0..d).map(|di| (ci, di)));
        } else if d > 0 || has_cols {
            slots.push((ci, 0));
        }
    }
    let width = (label_cols + slots.len()).max(1);

    let blank_row = || vec![Face::none(); width];
    let mut head = Vec::new();
    let mut expands = Vec::new();
    let mut buttons = Vec::new();
    let at = |r: usize, c: usize| CellCoord {
        row: r as u32,
        col: c as u16,
    };
    let first_header_row;
    if has_cols {
        first_header_row = 1;
        let n = g.col_levels.len();
        let mut top = blank_row();
        if has_rows && d == 1 {
            top[0] = Face::text(&pt.data_fields[0].caption);
        }
        if compact {
            if let Some(slot) = top.get_mut(label_cols) {
                *slot = Face::text(w.column_labels);
                buttons.push((
                    at(0, label_cols),
                    PivotFieldOrientation::ColumnField,
                    String::new(),
                ));
            }
        } else {
            let names = g.col_levels.iter().map(|l| l.header.as_str());
            for (i, name) in names.chain(across.then_some(w.values)).enumerate() {
                if let Some(slot) = top.get_mut(label_cols + i) {
                    *slot = Face::text(name);
                    if let Some(l) = g.col_levels.get(i) {
                        buttons.push((
                            at(0, label_cols + i),
                            PivotFieldOrientation::ColumnField,
                            l.spec_name.clone(),
                        ));
                    }
                }
            }
        }
        head.push(top);
        for _ in 0..n + usize::from(across) {
            head.push(blank_row());
        }
        let mut before: &[String] = &[];
        for (k, &(ci, di)) in slots.iter().enumerate() {
            let (ce, c) = (&cols[ci], label_cols + k);
            if ce.is_grand_total {
                head[1][c] = Face::text(if across {
                    format!("{} {}", w.total_of, pt.data_fields[di].caption)
                } else {
                    w.grand_total.to_string()
                });
                continue;
            }
            let deep = ce.path.len() - 1;
            if ce.is_subtotal {
                let item = named(&g.col_levels[deep], &ce.path[deep], w);
                let what = if across {
                    pt.data_fields[di].caption.as_str()
                } else {
                    w.item_total
                };
                head[1 + deep][c] = Face::text(format!("{item} {what}"));
                before = &ce.path;
                continue;
            }
            if di == 0 {
                for i in 0..=deep {
                    if before.len() > i && before[..=i] == ce.path[..=i] {
                        continue;
                    }
                    head[1 + i][c] = face(&g.col_levels[i], &ce.path[i], w);
                    if i + 1 < n && ce.calc_item.is_none() {
                        expands.push(PivotExpandButton {
                            coord: at(1 + i, c),
                            axis: PivotFieldOrientation::ColumnField,
                            field_name: g.col_levels[i].spec_name.clone(),
                            item_label: ce.path[i].clone(),
                            path: ce.path[..=i].to_vec(),
                            depth: i,
                            collapsed: ce.collapsed_parent && i == deep,
                        });
                    }
                }
                before = &ce.path;
            }
            if across {
                head[1 + n][c] = Face::text(&pt.data_fields[di].caption);
            }
        }
    } else {
        first_header_row = u32::from(!across);
        let mut top = blank_row();
        if !down {
            for (k, &(_, di)) in slots.iter().enumerate() {
                top[label_cols + k] = Face::text(&pt.data_fields[di].caption);
            }
        }
        head.push(top);
    }
    // Names of the fields down stand on the last line of the head.
    let last = head.len() - 1;
    if has_rows && compact {
        head[last][0] = Face::text(w.row_labels);
        buttons.push((at(last, 0), PivotFieldOrientation::RowField, String::new()));
    } else if has_rows {
        for (i, l) in g.row_levels.iter().enumerate() {
            head[last][i] = Face::text(&l.header);
            buttons.push((
                at(last, i),
                PivotFieldOrientation::RowField,
                l.spec_name.clone(),
            ));
        }
        if down {
            head[last][label_cols - 1] = Face::text(w.values);
        }
    } else if down {
        head[last][0] = Face::text(w.values);
    }

    // The lines.
    let mut lines: Vec<Line> = Vec::with_capacity(rows.len());
    let mut names: Vec<(u16, u8, u32, u32)> = Vec::new();
    let mut before: &[String] = &[];
    for (ri, re) in rows.iter().enumerate() {
        if re.is_blank_separator {
            lines.push(Line {
                labels: vec![Face::none(); label_cols],
                kind: PivotLine::Blank,
                indent: 0,
                expand: Vec::new(),
                cells: Vec::new(),
            });
            continue;
        }
        let row_items: Vec<(String, String)> = re
            .path
            .iter()
            .enumerate()
            .map(|(i, x)| (g.row_levels[i].key.clone(), x.clone()))
            .collect();
        // One line of cells: the value `only` in each, or nothing.
        let cells = |only: Option<usize>, shown: bool| {
            slots
                .iter()
                .map(|&(ci, di)| {
                    let (ce, di) = (&cols[ci], only.unwrap_or(di));
                    let (v, f) = if shown && d > 0 {
                        value(ri, ci, di)
                    } else {
                        (CellValue::Empty, None)
                    };
                    let entry = PivotCellEntry {
                        row_items: row_items.clone(),
                        col_items: ce
                            .path
                            .iter()
                            .enumerate()
                            .map(|(i, x)| (g.col_levels[i].key.clone(), x.clone()))
                            .collect(),
                        data_field_idx: di,
                        is_row_subtotal: re.is_subtotal,
                        is_col_subtotal: ce.is_subtotal,
                        is_row_grand_total: re.is_grand_total,
                        is_col_grand_total: ce.is_grand_total,
                        is_row_blank_parent: !shown,
                        value: v.clone(),
                    };
                    (v, entry, f)
                })
                .collect::<Vec<_>>()
        };
        let plain = |labels: Vec<Face>, kind, indent, cells| Line {
            labels,
            kind,
            indent,
            expand: Vec::new(),
            cells,
        };
        let put = |i: usize, f: Face| {
            let mut v = vec![Face::none(); label_cols];
            if let Some(slot) = v.get_mut(i) {
                *slot = f;
            }
            v
        };
        let caption = |di: usize| pt.data_fields[di].caption.as_str();
        if !has_rows {
            if down {
                for di in 0..d {
                    let labels = put(0, Face::text(caption(di)));
                    lines.push(plain(labels, PivotLine::Item, 0, cells(Some(di), true)));
                }
            } else {
                let (name, kind) = if label_cols > 0 {
                    (Face::text(caption(0)), PivotLine::Grand)
                } else {
                    (Face::none(), PivotLine::Item)
                };
                lines.push(plain(put(0, name), kind, 0, cells(None, d > 0)));
            }
            continue;
        }
        if re.is_grand_total {
            if down {
                for di in 0..d {
                    let t = format!("{} {}", w.total_of, caption(di));
                    let labels = put(0, Face::text(t));
                    lines.push(plain(labels, PivotLine::Grand, 0, cells(Some(di), true)));
                }
            } else {
                let labels = put(0, Face::text(w.grand_total));
                lines.push(plain(labels, PivotLine::Grand, 0, cells(None, true)));
            }
            continue;
        }

        let deep = re.path.len() - 1;
        let level = &g.row_levels[deep];
        let below = re.is_subtotal && !re.is_parent_header;
        // Names of the outer items, unless the line above already has them.
        let outer = |v: &mut Vec<Face>| {
            if compact {
                return;
            }
            for i in 0..deep {
                let again = before.len() > i && before[..=i] == re.path[..=i];
                if !again || pt.repeat_all_labels || g.row_levels[i].repeat_labels {
                    v[i] = face(&g.row_levels[i], &re.path[i], w);
                }
            }
        };
        let col = if compact { 0 } else { deep };
        if below {
            let item = named(level, &re.path[deep], w);
            let kind = PivotLine::Total(deep as u8);
            let indent = if compact { deep as u8 } else { 0 };
            if down {
                for di in 0..d {
                    let mut labels = put(col, Face::text(format!("{item} {}", caption(di))));
                    outer(&mut labels);
                    lines.push(plain(labels, kind, indent, cells(Some(di), true)));
                }
            } else {
                let mut labels = put(col, Face::text(format!("{item} {}", w.item_total)));
                outer(&mut labels);
                lines.push(plain(labels, kind, indent, cells(None, true)));
            }
            // The names of the outer items reach over it.
            if g.layout == PivotReportLayout::Tabular {
                for i in 0..deep {
                    if let Some(n) = names.iter_mut().rev().find(|n| n.1 == i as u8) {
                        n.3 = lines.len() as u32 - 1;
                    }
                }
            }
            before = &re.path;
            continue;
        }

        let mut labels = put(col, face(level, &re.path[deep], w));
        outer(&mut labels);
        // Groups are opened and closed where their name stands.
        let mut expand = Vec::new();
        if re.calc_item.is_none() {
            let tabular = g.layout == PivotReportLayout::Tabular;
            for depth in if tabular { 0 } else { deep }..=deep {
                let again = before.len() > depth && before[..=depth] == re.path[..=depth];
                if depth + 1 == g.row_levels.len() || again {
                    continue;
                }
                expand.push(PivotExpandButton {
                    coord: at(0, if compact { 0 } else { depth }),
                    axis: PivotFieldOrientation::RowField,
                    field_name: g.row_levels[depth].spec_name.clone(),
                    item_label: re.path[depth].clone(),
                    path: re.path[..=depth].to_vec(),
                    depth,
                    collapsed: re.collapsed_parent && depth == deep,
                });
            }
        }
        if g.layout == PivotReportLayout::Tabular && !re.collapsed_parent {
            let first = lines.len() as u32;
            let end = first + if down { d as u32 } else { 1 } - 1;
            for i in 0..deep {
                let again = before.len() > i && before[..=i] == re.path[..=i];
                let run = names.iter_mut().rev().find(|n| n.1 == i as u8);
                match run {
                    Some(n) if again => n.3 = end,
                    _ => names.push((i as u16, i as u8, first, end)),
                }
            }
        }
        before = &re.path;
        let over = re.is_parent_header && !re.collapsed_parent && re.calc_item.is_none();
        let kind = if over || (down && g.layout != PivotReportLayout::Tabular) {
            PivotLine::Head(deep as u8)
        } else {
            PivotLine::Item
        };
        if !down || over {
            lines.push(Line {
                labels,
                kind,
                indent: re.indent,
                expand,
                cells: cells(None, !over || (re.is_subtotal && !down)),
            });
        } else if g.layout == PivotReportLayout::Tabular {
            for di in 0..d {
                let mut names = if di == 0 || pt.repeat_all_labels {
                    labels.clone()
                } else {
                    vec![Face::none(); label_cols]
                };
                names[label_cols - 1] = Face::text(caption(di));
                lines.push(Line {
                    labels: names,
                    kind,
                    indent: 0,
                    expand: std::mem::take(&mut expand),
                    cells: cells(Some(di), true),
                });
            }
        } else {
            lines.push(Line {
                labels,
                kind,
                indent: re.indent,
                expand,
                cells: cells(None, false),
            });
            for di in 0..d {
                let names = put(label_cols - 1, Face::text(caption(di)));
                let indent = if compact { re.indent + 1 } else { 0 };
                lines.push(plain(names, PivotLine::Item, indent, cells(Some(di), true)));
            }
        }
    }

    let pages = g
        .page_levels
        .iter()
        .map(|l| {
            let shown = match &l.selected_items {
                None if l.hidden_items.is_empty() => Face::text(w.all),
                Some(one) if one.len() == 1 => {
                    face(l, one.iter().next().map_or("", String::as_str), w)
                }
                _ => Face::text(w.several),
            };
            (Face::text(&l.header), shown)
        })
        .collect();

    let mut groups = Vec::new();
    let mut before: Option<&String> = None;
    for (k, &(ci, _)) in slots.iter().enumerate() {
        let first = cols[ci].path.first();
        if k == 0 || first != before {
            groups.push((label_cols + k) as u16);
        }
        before = first;
    }
    let plan = PivotPlan {
        head_rows: head.len() as u32,
        label_cols: label_cols as u16,
        col_levels: g.col_levels.len() as u8,
        lines: lines.iter().map(|l| l.kind).collect(),
        columns: slots
            .iter()
            .map(|&(ci, _)| match &cols[ci] {
                e if e.is_grand_total => PivotColumn::Grand,
                e if e.is_subtotal => PivotColumn::Total(e.path.len() as u8 - 1),
                _ => PivotColumn::Item,
            })
            .collect(),
        groups,
        buttons,
        names,
    };
    Laid {
        pages,
        head,
        lines,
        cols: width as u16,
        label_cols: label_cols as u16,
        first_header_row,
        expands,
        plan,
    }
}
