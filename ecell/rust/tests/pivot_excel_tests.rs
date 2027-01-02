//! PivotTables against what Excel made of the same data: where every text and number
//! stands, and how the styles paint the cells.

use std::collections::{HashMap, HashSet};

use hms_excel_core::commands::{
    CommandHistory, CreatePivotTableCommand, SetRangeCommand, UpdatePivotTableCommand,
};
use hms_excel_core::grid::{
    pivot_field_items, CellCoord, CellValue, ConsolidationFunction, PivotDataField,
    PivotDateGroupingKind, PivotFieldCalculation, PivotFieldFilter, PivotFieldOrientation,
    PivotFieldSpec, PivotFilterType, PivotGroupingSpec, PivotReportLayout, PivotTableStyleInfo,
    SortOrder, Workbook,
};
use hms_excel_core::ooxml::{read_xlsx_bytes, write_xlsx_bytes};

const TABLES: &str = include_str!("fixtures/pivot_tables.txt");
const LEVELS: &str = include_str!("fixtures/pivot_levels.txt");
const LOOKS: &str = include_str!("fixtures/pivot_looks.txt");

fn at(row: u32, col: u16) -> CellCoord {
    CellCoord { row, col }
}

/// The records of the file in a workbook of their own.
fn records() -> Workbook {
    let mut wb = Workbook::new();
    for (r, line) in TABLES
        .lines()
        .filter_map(|l| l.strip_prefix("r\t"))
        .enumerate()
    {
        for (c, t) in line.split('\t').enumerate().filter(|t| !t.1.is_empty()) {
            wb.set_cell_input("Sheet1", r as u32, c as u16, t).unwrap();
        }
    }
    wb
}

fn field(bits: &[&str]) -> PivotFieldSpec {
    let side = match bits[1] {
        "row" => PivotFieldOrientation::RowField,
        "column" => PivotFieldOrientation::ColumnField,
        _ => PivotFieldOrientation::PageField,
    };
    let mut f = PivotFieldSpec::new(bits[0], side);
    for b in &bits[2..] {
        let (what, to) = b.split_once('=').unwrap_or((b, ""));
        let all = || to.split('|').map(String::from).collect::<HashSet<_>>();
        match what {
            "hidden" => f.hidden_items = all(),
            "chosen" => f.selected_items = Some(all()),
            "shut" => f.collapsed_items = all(),
            "down" => f.sort_order = Some(SortOrder::Descending),
            "by" => f.sort_by_data_field = Some(to.into()),
            "nosub" => f.show_subtotals = false,
            "blank" => f.insert_blank_line = true,
            "below" => f.subtotals_below = true,
            "filter" => {
                let bits: Vec<&str> = to.split('|').collect();
                let some = |t: &str| (!t.is_empty()).then(|| t.to_string());
                f.filters.push(PivotFieldFilter {
                    filter_type: PivotFilterType::parse_flexible(bits[0]).unwrap(),
                    value1: bits[1].into(),
                    value2: some(bits[2]),
                    data_field: some(bits[3]),
                });
            }
            "date" => {
                f.grouping = Some(PivotGroupingSpec::Date {
                    levels: vec![PivotDateGroupingKind::Year, PivotDateGroupingKind::Month],
                    start_serial: None,
                    end_serial: None,
                });
            }
            "numeric" => {
                f.grouping = Some(PivotGroupingSpec::Numeric {
                    start: Some(1.0),
                    end: Some(9.0),
                    by: 3.0,
                });
            }
            _ => panic!("{b}"),
        }
    }
    f
}

/// Makes the table of a case; gives its number and the rows Excel showed.
fn make(wb: &mut Workbook, case: &str) -> (u32, Vec<(u32, Vec<String>)>) {
    let (mut fields, mut data, mut rows) = (Vec::new(), Vec::new(), Vec::new());
    let mut opts = Vec::new();
    for line in case.lines().skip(1) {
        let bits: Vec<&str> = line.split('\t').collect();
        match bits[0] {
            "f" => fields.push(field(&bits[1..])),
            "d" => {
                let way = ConsolidationFunction::parse_flexible(bits[2]).unwrap();
                let mut d = PivotDataField::new(bits[1], way);
                if !bits[3].is_empty() {
                    d.calculation = PivotFieldCalculation::parse_flexible(bits[3]).unwrap();
                }
                let some = |i: usize| bits.get(i).filter(|b| !b.is_empty()).map(|b| b.to_string());
                (d.base_field, d.base_item) = (some(4), some(5));
                data.push(d);
            }
            "o" => opts = bits[1..].to_vec(),
            n => rows.push((
                n.parse().unwrap(),
                bits[1..].iter().map(|t| t.to_string()).collect(),
            )),
        }
    }
    // Excel puts the page field that came last on top.
    let (mut pages, mut others): (Vec<_>, Vec<_>) = fields
        .into_iter()
        .partition(|f| f.orientation == PivotFieldOrientation::PageField);
    pages.reverse();
    others.append(&mut pages);
    let mut at_side = HashMap::new();
    for f in &mut others {
        let n: &mut usize = at_side.entry(f.orientation.as_str()).or_default();
        f.position = *n;
        *n += 1;
    }
    let layout = match opts[0] {
        "outline" => PivotReportLayout::Outline,
        "tabular" => PivotReportLayout::Tabular,
        _ => PivotReportLayout::Compact,
    };
    wb.add_sheet_direct("P").unwrap();
    let mut make = CreatePivotTableCommand::from_range(
        "Sheet1",
        at(0, 0),
        at(40, 5),
        "P",
        at(opts[1].parse().unwrap(), 0),
    )
    .with_fields(others)
    .with_data_fields(data)
    .with_report_layout(layout)
    .with_repeat_all_labels(false)
    .with_values_in_rows(opts[2] == "down")
    .with_row_grand_totals(opts[3] == "totals")
    .with_col_grand_totals(opts[3] == "totals");
    hms_excel_core::commands::Command::execute(&mut make, wb).unwrap();
    (make.created_pivot_id().unwrap(), rows)
}

fn check(wb: &Workbook, name: &str, rows: &[(u32, Vec<String>)]) {
    let want: HashMap<(u32, u16), &str> = rows
        .iter()
        .flat_map(|(r, t)| {
            t.iter()
                .enumerate()
                .map(|(c, t)| ((*r, c as u16), t.as_str()))
        })
        .collect();
    for r in 0..75 {
        for c in 0..32 {
            let want = want.get(&(r, c)).copied().unwrap_or("");
            let got = wb.get_cell_value("P", r, c).unwrap();
            let fits = match &got {
                CellValue::Number(n) => want.parse::<f64>().is_ok_and(|w| (w - n).abs() < 1e-9),
                CellValue::Text(t) => t == want,
                CellValue::Error(e) => e.as_str() == want,
                CellValue::Empty => want.is_empty(),
                _ => false,
            };
            assert!(fits, "{name} {r},{c}: {got:?}, Excel {want:?}");
        }
    }
}

#[test]
fn tables_stand_as_in_excel_also_after_a_file() {
    let mut n = 0;
    for case in TABLES.split("case\t").skip(1) {
        let name = case.lines().next().unwrap();
        let mut wb = records();
        let rows = make(&mut wb, case).1;
        check(&wb, name, &rows);
        let mut back = read_xlsx_bytes(&write_xlsx_bytes(&wb).unwrap()).unwrap();
        check(&back, name, &rows);
        // Read from the file and put together anew it is the same table.
        let pt = back.pivot_tables()[0].clone();
        CommandHistory::new()
            .execute(Box::new(UpdatePivotTableCommand::replace(pt)), &mut back)
            .unwrap();
        check(&back, &format!("{name}, read"), &rows);
        n += 1;
    }
    assert_eq!(n, 129);
}

#[test]
fn styles_paint_as_in_excel() {
    let rgb = |t: &str| u32::from_str_radix(t, 16).ok();
    let near = |a: Option<u32>, b: Option<u32>| match (a, b) {
        (Some(a), Some(b)) => [0, 8, 16]
            .iter()
            .all(|s| ((a >> s & 255) as i32 - (b >> s & 255) as i32).abs() < 4),
        (a, b) => a == b,
    };
    let (mut faults, mut cells) = (Vec::new(), 0);
    for case in LOOKS.split("case ").skip(2) {
        let mut lines = case.lines();
        let (name, top) = lines.next().unwrap().split_once(' ').unwrap();
        let top: u32 = top.parse().unwrap();
        let bits: Vec<&str> = name.split('|').collect();
        let on = |i: usize| bits[2].as_bytes()[i] == b'1';
        let mut wb = Workbook::new();
        for (c, t) in ["A", "B", "C", "D", "P", "V"].iter().enumerate() {
            wb.set_cell_input("Sheet1", 0, c as u16, t).unwrap();
        }
        for i in 0..16u32 {
            let pick = |a: &str, n: u32| a[(i / n % 2) as usize..][..1].to_string();
            let row = [
                pick("ab", 8),
                pick("xy", 4),
                pick("mn", 2),
                pick("uv", 1),
                "p".into(),
                (i + 1).to_string(),
            ];
            for (c, t) in row.iter().enumerate() {
                wb.set_cell_input("Sheet1", i + 1, c as u16, t).unwrap();
            }
        }
        let mut fields = Vec::new();
        for (n, side, at) in [
            ("A", PivotFieldOrientation::RowField, 0),
            ("B", PivotFieldOrientation::RowField, 1),
            ("C", PivotFieldOrientation::ColumnField, 0),
            ("D", PivotFieldOrientation::ColumnField, 1),
            ("P", PivotFieldOrientation::PageField, 0),
        ] {
            let mut f = PivotFieldSpec::new(n, side);
            f.position = at;
            fields.push(f);
        }
        wb.add_sheet_direct("P").unwrap();
        let mut make =
            CreatePivotTableCommand::from_range("Sheet1", at(0, 0), at(16, 5), "P", at(top - 1, 0))
                .with_fields(fields)
                .with_data_fields(vec![PivotDataField::new("V", ConsolidationFunction::Sum)])
                .with_repeat_all_labels(false)
                .with_report_layout(match bits[0] {
                    "outline" => PivotReportLayout::Outline,
                    "tabular" => PivotReportLayout::Tabular,
                    _ => PivotReportLayout::Compact,
                })
                .with_style(PivotTableStyleInfo {
                    name: format!("PivotStyle{}", bits[1]),
                    show_row_stripes: on(0),
                    show_col_stripes: on(1),
                    show_row_headers: on(2),
                    show_col_headers: on(3),
                    ..Default::default()
                });
        hms_excel_core::commands::Command::execute(&mut make, &mut wb).unwrap();
        let look = |r: u32, c: i32| {
            (c >= 0)
                .then(|| wb.pivot_look("P", r, c as u16))
                .flatten()
                .unwrap_or_default()
        };
        let mut kinds = Vec::new();
        for line in lines {
            if let Some(k) = line.strip_prefix("= ") {
                kinds.push(k.split(' ').collect::<Vec<_>>());
                continue;
            }
            let Some((r, letters)) = line.split_once(' ') else {
                continue;
            };
            let r = r.parse::<u32>().unwrap() - 1;
            for (c, l) in letters.chars().enumerate().filter(|l| l.1 != '.') {
                let all = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+*";
                let want = &kinds[all.find(l).unwrap()];
                let c = c as i32;
                let got = look(r, c);
                cells += 1;
                let mut fault = |what: &str| faults.push(format!("{name} {r},{c} {what} {want:?}"));
                // White paper is as good as none.
                let fill = rgb(want[0]).filter(|f| *f != 0xFFFFFF);
                if !near(fill, got.fill.filter(|f| *f != 0xFFFFFF)) {
                    fault("fill");
                }
                if !near(rgb(want[1]), Some(got.ink.unwrap_or(0))) {
                    fault("ink");
                }
                if (want[2] == "B") != got.bold {
                    fault("bold");
                }
                let beside = [(r.wrapping_sub(1), c), (r, c + 1), (r + 1, c), (r, c - 1)];
                for (i, (y, x)) in beside.into_iter().enumerate() {
                    // A line between two cells is the same seen from each of them, so that
                    // it does not matter which is painted last.
                    let edge = |l: &hms_excel_core::grid::PivotLook, i: usize| {
                        l.edges[i].and_then(|e| e.color_rgb)
                    };
                    let (a, b) = (edge(&got, i), edge(&look(y, x), (i + 2) % 4));
                    let want = rgb(want[3 + i]);
                    let fits = near(want, a.or(b)) && near(want, b.or(a));
                    if !fits {
                        fault(["above", "right", "below", "left"][i]);
                    }
                }
            }
        }
    }
    assert!(cells > 1000);
    assert!(
        faults.is_empty(),
        "{} of {cells}:\n{}",
        faults.len(),
        faults[..faults.len().min(40)].join("\n")
    );
}

#[test]
fn the_colours_of_the_file_keep_their_places() {
    let wb = read_xlsx_bytes(&write_xlsx_bytes(&records()).unwrap()).unwrap();
    assert_eq!(wb.pivot_theme()[..4], [0xFFFFFF, 0, 0xE7E6E6, 0x44546A]);
}

#[test]
fn items_come_in_the_order_they_are_shown_in() {
    let mut wb = records();
    let case = TABLES
        .split("case\t")
        .find(|c| c.lines().next() == Some("rr"))
        .unwrap();
    let (id, _) = make(&mut wb, case);
    let names = |wb: &Workbook, f: &str| -> Vec<String> {
        pivot_field_items(wb, id, f)
            .into_iter()
            .map(|i| i.label)
            .collect()
    };
    let all = names(&wb, "Hàng");
    assert_eq!(all, ["Bút", "Kéo", "Tẩy", "Vở", "(blank)"]);
    // A field that is not in use has items too.
    assert_eq!(names(&wb, "Tháng"), ["1", "2", "3", "4"]);
    let mut pt = wb.get_pivot_table(id).unwrap().clone();
    let f = pt.field_spec_mut("Hàng").unwrap();
    f.item_order = ["Vở", "Bút"].map(String::from).to_vec();
    let mut h = CommandHistory::new();
    h.execute(Box::new(UpdatePivotTableCommand::replace(pt)), &mut wb)
        .unwrap();
    assert_eq!(names(&wb, "Hàng")[..2], ["Vở", "Bút"]);
    h.undo(&mut wb).unwrap();
    assert_eq!(names(&wb, "Hàng"), all);
}

#[test]
fn another_source_takes_the_place_of_the_first() {
    let mut wb = records();
    let case = TABLES
        .split("case\t")
        .find(|c| c.lines().next() == Some("rr"))
        .unwrap();
    let (id, rows) = make(&mut wb, case);
    wb.add_sheet_direct("New").unwrap();
    let cells = [("Khu", "Lượng"), ("Tây", "5"), ("Đông", "7")];
    let edits = cells
        .iter()
        .enumerate()
        .flat_map(|(r, t)| {
            let r = r as u32;
            [(at(r, 0), t.0.to_string()), (at(r, 1), t.1.to_string())]
        })
        .collect();
    let mut h = CommandHistory::new();
    h.execute(Box::new(SetRangeCommand::new("New", edits)), &mut wb)
        .unwrap();
    let pt = wb.get_pivot_table(id).unwrap().clone();
    let to = UpdatePivotTableCommand::replace(pt).with_range("New", at(0, 0), at(2, 1));
    h.execute(Box::new(to), &mut wb).unwrap();
    let total = |wb: &Workbook| wb.get_cell_value("P", 5, 1).unwrap();
    assert_eq!(total(&wb), CellValue::Number(12.0));
    let pt = wb.get_pivot_table(id).unwrap();
    assert!(
        pt.field_spec("Hàng").is_none(),
        "the new source has no such field"
    );
    h.undo(&mut wb).unwrap();
    check(&wb, "taken back", &rows);
}

#[test]
fn a_table_without_fields_is_kept_in_the_file() {
    let mut wb = records();
    wb.add_sheet_direct("P").unwrap();
    let mut make =
        CreatePivotTableCommand::from_range("Sheet1", at(0, 0), at(40, 5), "P", at(2, 0));
    hms_excel_core::commands::Command::execute(&mut make, &mut wb).unwrap();
    let back = read_xlsx_bytes(&write_xlsx_bytes(&wb).unwrap()).unwrap();
    let pt = &back.pivot_tables()[0];
    assert_eq!(pt.top_left, at(2, 0));
    assert!(pt.data_fields.is_empty());
}

#[test]
fn names_under_a_button_make_room_for_it_as_in_excel() {
    let rooms = |case: &str| {
        let mut wb = records();
        let text = TABLES
            .split("case\t")
            .find(|c| c.lines().next() == Some(case))
            .unwrap();
        let (id, _) = make(&mut wb, text);
        let pt = wb.get_pivot_table(id).unwrap();
        let (tl, br) = pt.location_bounds.unwrap();
        (tl.row..=br.row)
            .map(|r| {
                let name = wb.get_cell_value("P", r, tl.col).unwrap();
                let CellValue::Text(name) = name else {
                    return ("number".to_string(), pt.is_beside_buttons(at(r, tl.col)));
                };
                (name, pt.is_beside_buttons(at(r, tl.col)))
            })
            .collect::<Vec<_>>()
    };
    let all = rooms("below");
    assert!(all.iter().any(|r| r.0 == "Bút" && r.1));
    for (name, room) in &all {
        let other = ["Total", "Labels", "Sum"].iter().any(|t| name.contains(t));
        assert_eq!(*room, !other, "{name}");
    }
    assert!(
        rooms("rr_tab").iter().all(|r| !r.1),
        "each field has its column"
    );
    assert!(rooms("r1").iter().all(|r| !r.1), "no groups, no buttons");
}

#[test]
fn three_levels_are_painted_as_in_excel() {
    let text = TABLES
        .split("case\t")
        .find(|c| c.lines().next() == Some("rrr"))
        .unwrap();
    let mut cells = 0;
    for case in LEVELS.split("case ").skip(2) {
        let mut lines = case.lines();
        let (style, layout) = lines.next().unwrap().split_once('|').unwrap();
        let mut wb = records();
        let (id, _) = make(&mut wb, text);
        let mut pt = wb.get_pivot_table(id).unwrap().clone();
        pt.style.name = style.into();
        pt.compact_layout = layout == "compact";
        pt.style.show_row_stripes = false;
        pt.style.show_col_stripes = false;
        pt.style.show_row_headers = true;
        pt.style.show_col_headers = true;
        pt.report_layout = match layout {
            "outline" => PivotReportLayout::Outline,
            "tabular" => PivotReportLayout::Tabular,
            _ => PivotReportLayout::Compact,
        };
        let mut h = CommandHistory::new();
        h.execute(Box::new(UpdatePivotTableCommand::replace(pt)), &mut wb)
            .unwrap();
        for (r, line) in lines.enumerate() {
            for (c, want) in line.split(' ').enumerate() {
                let l = wb
                    .pivot_look("P", r as u32 + 2, c as u16)
                    .unwrap_or_else(|| panic!("{style} {layout} {r},{c}"));
                let (fill, ink) = (l.fill.unwrap_or(0xFFFFFF), l.ink.unwrap_or(0));
                let bits: Vec<u32> = want
                    .split('/')
                    .map(|t| u32::from_str_radix(t, 16).unwrap())
                    .collect();
                for (a, b) in [(fill, bits[0]), (ink, bits[1])] {
                    assert!(
                        [0, 8, 16]
                            .iter()
                            .all(|s| (a >> s & 255).abs_diff(b >> s & 255) < 4),
                        "{style} {layout} {r},{c}: {a:06x} {want}"
                    );
                }
                assert_eq!(l.bold, bits[2] == 1, "{style} {layout} {r},{c}");
                cells += 1;
            }
        }
    }
    assert!(cells > 300);
}

#[test]
fn names_of_groups_keep_the_ground_of_the_style() {
    // The style writes them white: a white stripe of the cell itself would hide them.
    let text = TABLES
        .split("case\t")
        .find(|c| c.lines().next() == Some("below3"))
        .unwrap();
    let mut wb = records();
    let (_, rows) = make(&mut wb, text);
    let mut seen = 0;
    for (r, t) in rows {
        if ["Bắc", "Nam", "Trung"].contains(&t[0].as_str()) {
            let id = wb.sheet("P").unwrap().effective_style_id(at(r, 0));
            let own = wb.styles().get(id).fill.pattern;
            assert_eq!(own, hms_excel_core::grid::FillPattern::None, "{}", t[0]);
            seen += 1;
        }
    }
    assert_eq!(seen, 3);
}
