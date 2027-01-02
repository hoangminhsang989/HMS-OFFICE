//! Colours of PivotTables: the 84 styles of Excel, painted over the cells.

use std::sync::OnceLock;

use super::*;
use crate::ooxml::theme::apply_tint;

/// One line for each style: its name, then `part:` and what that part sets.
/// Parts have the numbers of `XlTableStyleElementType`. `f`, `c` colour (of the
/// theme, with a tint), `B` bold, `t r b l h v` lines (`kind/weight/colour`; `h`
/// and `v` inside the part), `n` no lines at the sides.
const STYLES: &str = include_str!("styles.txt");

/// Later parts go over earlier ones.
const ORDER: [u8; 18] = [
    0, 7, 8, 5, 6, 3, 1, 9, 13, 14, 20, 21, 23, 24, 25, 16, 17, 2,
];

#[derive(Debug, Clone, Copy, PartialEq)]
struct Tint(u8, f64);

#[derive(Debug, Clone, Default)]
struct Part {
    fill: Option<Tint>,
    ink: Option<Tint>,
    bold: bool,
    bare: bool,
    /// Above, right, below, left, then between lines and between columns.
    edges: [Option<(BorderLineStyle, BorderWeight, Tint)>; 6],
}

type Style = HashMap<u8, Part>;

/// How the style of a PivotTable paints a cell.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct PivotLook {
    pub fill: Option<u32>,
    pub ink: Option<u32>,
    pub bold: bool,
    /// Above, right, below, left.
    pub edges: [Option<BorderEdge>; 4],
}

fn tint(s: &str) -> Option<Tint> {
    let at = s.find(['+', '-'])?;
    Some(Tint(s[..at].parse().ok()?, s[at..].parse().ok()?))
}

fn read_part(text: &str) -> Part {
    let mut part = Part::default();
    for word in text.split(',') {
        let (key, rest) = word.split_at(1);
        match key {
            "f" => part.fill = tint(rest),
            "c" => part.ink = tint(rest),
            "B" => part.bold = true,
            "n" => part.bare = true,
            _ => {
                let Some(i) = "trblhv".find(key) else {
                    continue;
                };
                let mut bits = rest.splitn(3, '/');
                let kind = match bits.next() {
                    Some("-4119") => BorderLineStyle::Double,
                    _ => BorderLineStyle::Continuous,
                };
                let weight = match bits.next() {
                    Some("-4138") => BorderWeight::Medium,
                    Some("4") => BorderWeight::Thick,
                    _ => BorderWeight::Thin,
                };
                part.edges[i] = bits.next().and_then(tint).map(|t| (kind, weight, t));
            }
        }
    }
    part
}

fn styles() -> &'static (Vec<String>, HashMap<String, Style>) {
    static READ: OnceLock<(Vec<String>, HashMap<String, Style>)> = OnceLock::new();
    READ.get_or_init(|| {
        let mut names = Vec::new();
        let mut all = HashMap::new();
        for line in STYLES.lines() {
            let mut words = line.split_whitespace();
            let Some(name) = words.next() else { continue };
            let style = words
                .filter_map(|w| {
                    let (n, rest) = w.split_once(':')?;
                    Some((n.parse().ok()?, read_part(rest)))
                })
                .collect();
            let name = format!("PivotStyle{name}");
            all.insert(name.to_ascii_lowercase(), style);
            names.push(name);
        }
        (names, all)
    })
}

/// Names of the styles Excel comes with: light, medium, dark.
pub fn pivot_style_names() -> &'static [String] {
    &styles().0
}

/// The sides of a part that a cell touches: above, right, below, left.
type Touch = [bool; 4];

/// Where the cell lies in the part, when it does.
fn touch(part: u8, pt: &PivotTable, row: u32, col: u16) -> Option<Touch> {
    let (plan, style) = (&pt.plan, &pt.style);
    let (head, labels) = (plan.head_rows, plan.label_cols);
    let tall = head + plan.lines.len() as u32;
    let wide = (labels + plan.columns.len() as u16).max(1);
    let (in_head, in_names) = (row < head, col < labels);
    let line = plan.lines.get(row.wrapping_sub(head) as usize).copied();
    let column = plan.columns.get(col.wrapping_sub(labels) as usize).copied();
    // A rectangle: first and last row, first and last column.
    let on = |r0: u32, r1: u32, c0: u16, c1: u16| {
        (row >= r0 && row <= r1 && col >= c0 && col <= c1).then_some([
            row == r0,
            col == c1,
            row == r1,
            col == c0,
        ])
    };
    let across = on(row, row, 0, wide - 1);
    // The line of an item begins in the column of its field.
    let from = |d: u8| on(row, row, u16::from(d).min(labels.max(1) - 1), wide - 1);
    match part {
        0 => on(0, tall - 1, 0, wide - 1),
        5 | 6 => {
            (style.show_row_stripes && !in_head && (row - head).is_multiple_of(2) == (part == 5))
                .then_some(across)?
        }
        7 | 8 => (style.show_col_stripes
            && !in_head
            && !in_names
            && (col - labels).is_multiple_of(2) == (part == 7))
            .then_some(on(head, tall - 1, col, col))?,
        3 if style.show_row_headers && labels > 0 => on(0, tall - 1, 0, labels - 1),
        1 if style.show_col_headers => on(0, head - 1, 0, wide - 1),
        9 if style.show_col_headers && head > 1 && labels > 0 => on(0, head - 2, 0, labels - 1),
        13 | 14 => match column? {
            PivotColumn::Total(d) if d.min(1) == part - 13 => on(1, tall - 1, col, col),
            _ => None,
        },
        20 | 21 if style.show_col_headers && plan.col_levels > 0 => {
            // The names of the items across, by the level they stand on.
            let level = part - 20;
            let total = !matches!(column?, PivotColumn::Item);
            if total || row != 1 + u32::from(level) || level >= plan.col_levels {
                return None;
            }
            if level > 0 {
                return on(row, row, labels, wide - 1);
            }
            let first = plan.groups.iter().rev().find(|&&g| g <= col)?;
            let end = (*first..wide)
                .take_while(|&c| {
                    plan.columns.get((c - labels) as usize) == Some(&PivotColumn::Item)
                        && (c == *first || !plan.groups.contains(&c))
                })
                .last()?;
            on(row, row, *first, end)
        }
        23..=25 if style.show_row_headers => {
            let level = part - 23;
            if let Some(PivotLine::Head(d)) = line {
                if d.min(2) == level {
                    if let Some(t) = from(d) {
                        return Some(t);
                    }
                }
            }
            plan.names.iter().find_map(|&(c, d, r0, r1)| {
                (d.min(2) == level)
                    .then(|| on(head + r0, head + r1, c, c))
                    .flatten()
            })
        }
        16 | 17 => match line? {
            PivotLine::Total(d) if d.min(1) == part - 16 => from(d),
            _ => None,
        },
        2 => (line? == PivotLine::Grand).then_some(across)?,
        _ => None,
    }
}

impl PivotTable {
    /// How the style paints a cell of the sheet; `theme` gives the colours 1..=10 of
    /// the theme: paper, ink, second paper, second ink, accents.
    pub fn look(&self, at: CellCoord, theme: &[u32; 10]) -> Option<PivotLook> {
        let mut look = self.own_look(at, theme)?;
        // Of two lines between cells the heavier is seen, then the darker.
        let strong = |e: &BorderEdge| {
            let heavy = match e.weight {
                BorderWeight::Hairline => 0,
                BorderWeight::Thin => 1,
                BorderWeight::Medium => 2,
                BorderWeight::Thick => 3,
            };
            let rgb = e.color_rgb.unwrap_or(0);
            let light = (rgb >> 16 & 255) * 299 + (rgb >> 8 & 255) * 587 + (rgb & 255) * 114;
            (heavy, std::cmp::Reverse((light, rgb)))
        };
        let (r, c) = (at.row, at.col);
        let beside = [
            r.checked_sub(1).map(|row| CellCoord { row, col: c }),
            Some(CellCoord { row: r, col: c + 1 }),
            Some(CellCoord { row: r + 1, col: c }),
            c.checked_sub(1).map(|col| CellCoord { row: r, col }),
        ];
        for (i, next) in beside.into_iter().enumerate() {
            let back = (i + 2) % 4;
            if let Some(theirs) = next
                .and_then(|n| self.own_look(n, theme))
                .and_then(|l| l.edges[back])
            {
                if look.edges[i].is_none_or(|e| strong(&theirs) > strong(&e)) {
                    look.edges[i] = Some(theirs);
                }
            }
        }
        Some(look)
    }

    /// How a cell looks by itself.
    fn own_look(&self, at: CellCoord, theme: &[u32; 10]) -> Option<PivotLook> {
        let (tl, br) = self.location_bounds?;
        let style = styles().1.get(&self.style.name.to_ascii_lowercase())?;
        if self.plan.head_rows == 0 {
            return None;
        }
        let mut look = PivotLook::default();
        let colour = |t: Tint| apply_tint(theme[(t.0 as usize).clamp(1, 10) - 1], t.1);
        let mut wear = |part: &Part, touch: Touch| {
            if part.bare {
                look.edges[1] = None;
                look.edges[3] = None;
            }
            if let Some(f) = part.fill {
                look.fill = Some(colour(f));
            }
            if let Some(c) = part.ink {
                look.ink = Some(colour(c));
            }
            look.bold |= part.bold;
            for (i, inner) in [(0, 4), (1, 5), (2, 4), (3, 5)] {
                let edge = part.edges[if touch[i] { i } else { inner }];
                if let Some((line_style, weight, t)) = edge {
                    look.edges[i] = Some(BorderEdge {
                        line_style,
                        weight,
                        color_rgb: Some(colour(t)),
                    });
                }
            }
        };
        if at.row < tl.row {
            // The fields that choose the page, over the table.
            let first = self.occupied_bounds?.0;
            let pages = self.page_filters.len() as u32;
            let (row, col) = (at.row.checked_sub(first.row)?, at.col.checked_sub(tl.col)?);
            if row >= pages || col > 1 {
                return None;
            }
            let touch = [row == 0, col == 1, row + 1 == pages, col == 0];
            for part in [0, 26 + col as u8] {
                if let Some(p) = style.get(&part) {
                    wear(p, touch);
                }
            }
            return Some(look);
        }
        if at.row > br.row || at.col < tl.col || at.col > br.col {
            return None;
        }
        let (row, col) = (at.row - tl.row, at.col - tl.col);
        for part in ORDER {
            if let Some(p) = style.get(&part) {
                if let Some(t) = touch(part, self, row, col) {
                    wear(p, t);
                }
            }
        }
        Some(look)
    }

    /// Item names under the button of a group begin as far in as the group's own name.
    pub fn is_beside_buttons(&self, at: CellCoord) -> bool {
        let (Some((tl, _)), 1) = (self.location_bounds, self.plan.label_cols) else {
            return false;
        };
        let line = at.row.checked_sub(tl.row + self.plan.head_rows);
        at.col == tl.col
            && matches!(
                line.and_then(|l| self.plan.lines.get(l as usize)),
                Some(PivotLine::Head(_) | PivotLine::Item)
            )
            && self
                .expand_buttons
                .iter()
                .any(|b| b.axis == PivotFieldOrientation::RowField)
    }
}

impl Workbook {
    /// How the style of a PivotTable paints a cell.
    pub fn pivot_look(&self, sheet: &str, row: u32, col: u16) -> Option<PivotLook> {
        let at = CellCoord { row, col };
        let pt = self
            .pivot_tables()
            .iter()
            .find(|p| p.sheet.eq_ignore_ascii_case(sheet) && p.contains_coord(at))?;
        pt.look(at, &self.pivot_theme())
    }

    /// Paper, ink, second paper, second ink and accents of the theme.
    pub fn pivot_theme(&self) -> [u32; 10] {
        let mut out = [
            0xFFFFFF, 0x000000, 0xE7E6E6, 0x44546A, 0x4472C4, 0xED7D31, 0xA5A5A5, 0xFFC000,
            0x5B9BD5, 0x70AD47,
        ];
        if let Some(all) = self.theme_colors() {
            out.copy_from_slice(&all[..10]);
        } else {
            out[4..].copy_from_slice(&super::super::table::DEFAULT_OFFICE_ACCENTS);
        }
        out
    }
}
