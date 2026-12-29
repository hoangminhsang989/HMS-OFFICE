use std::cmp::Reverse;
use std::collections::BinaryHeap;
use std::sync::{Arc, Mutex};

use serde::{Deserialize, Serialize};

use crate::commands::{
    Command, CommandHistory, GroupOutlineCommand, RemoveDuplicatesCommand, SetRangeCommand,
    ShiftRowsBelowCommand,
};
use crate::format::format_general_number;

use super::coord::{col_to_letters, CellCoord};
use super::table::TotalsCalculation;
use super::workbook::{CalcMode, Workbook};
use super::GridError;

/// Summary counts produced by `remove_duplicates`.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct RemoveDuplicatesResult {
    pub removed_count: u32,
    pub remaining_count: u32,
}

/// Single cell edit produced by `flash_fill`.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct FlashFillEdit {
    pub row: u32,
    pub col: u16,
    pub value: String,
}

/// Convergence result produced by `goal_seek`.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct GoalSeekResult {
    pub converged: bool,
    pub iterations: u32,
    pub achieved_value: f64,
    pub input_value: f64,
}

/// Summary counts produced by `insert_subtotal_groups`.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct SubtotalResult {
    pub groups_inserted: u32,
    pub total_rows_inserted: u32,
    pub new_end_row: u32,
}

/// Snapshot of row and column outline state on a worksheet.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct OutlineInfo {
    pub row_levels: Vec<(u32, u8)>,
    pub col_levels: Vec<(u16, u8)>,
    pub collapsed_rows: Vec<u32>,
    pub collapsed_cols: Vec<u16>,
    pub max_row_level: u8,
    pub max_col_level: u8,
    pub summary_below: bool,
    pub summary_right: bool,
}

/// Returns outline levels, collapsed summary markers, and summary direction for `sheet`.
pub fn get_outline_info(wb: &Workbook, sheet: &str) -> Result<OutlineInfo, GridError> {
    let ws = wb.sheet(sheet)?;
    let mut row_levels: Vec<(u32, u8)> = ws
        .row_outline_levels()
        .iter()
        .map(|(&r, &l)| (r, l))
        .collect();
    row_levels.sort_by_key(|&(r, _)| r);

    let mut col_levels: Vec<(u16, u8)> = ws
        .col_outline_levels()
        .iter()
        .map(|(&c, &l)| (c, l))
        .collect();
    col_levels.sort_by_key(|&(c, _)| c);

    let mut collapsed_rows: Vec<u32> = ws.collapsed_outline_rows().iter().copied().collect();
    collapsed_rows.sort_unstable();

    let mut collapsed_cols: Vec<u16> = ws.collapsed_outline_cols().iter().copied().collect();
    collapsed_cols.sort_unstable();

    Ok(OutlineInfo {
        max_row_level: ws.max_row_outline_level(),
        max_col_level: ws.max_col_outline_level(),
        row_levels,
        col_levels,
        collapsed_rows,
        collapsed_cols,
        summary_below: ws.outline_summary_below(),
        summary_right: ws.outline_summary_right(),
    })
}

/// Executes an atomic `RemoveDuplicatesCommand` and returns duplicate/remaining row counts.
pub fn remove_duplicates(
    wb: &mut Workbook,
    hist: &mut CommandHistory,
    sheet: &str,
    tl: CellCoord,
    br: CellCoord,
    col_offsets: Vec<u16>,
    has_header: bool,
) -> Result<RemoveDuplicatesResult, GridError> {
    let sink = Arc::new(Mutex::new(None));
    let cmd = RemoveDuplicatesCommand::new(sheet, tl, br, col_offsets, has_header)
        .with_result_sink(Arc::clone(&sink));
    hist.execute(Box::new(cmd), wb)?;
    let res = sink
        .lock()
        .ok()
        .and_then(|g| g.clone())
        .unwrap_or(RemoveDuplicatesResult {
            removed_count: 0,
            remaining_count: 0,
        });
    Ok(res)
}

// ============================================================================
// Flash Fill (Deterministic Programming-By-Example String Synthesis)
// ============================================================================

#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
enum CaseMode {
    AsIs,
    Upper,
    Lower,
    Title,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
enum RegexTokKind {
    Alpha,
    Digits,
}

#[derive(Debug, Clone, PartialEq, Eq, Hash)]
enum FlashAtom {
    Full {
        src_idx: usize,
        case: CaseMode,
    },
    DelimToken {
        src_idx: usize,
        delim: char,
        token_idx: usize,
        from_end: bool,
        case: CaseMode,
    },
    RegexToken {
        src_idx: usize,
        kind: RegexTokKind,
        token_idx: usize,
        from_end: bool,
        case: CaseMode,
    },
    Prefix {
        src_idx: usize,
        char_len: usize,
        case: CaseMode,
    },
    Suffix {
        src_idx: usize,
        char_len: usize,
        case: CaseMode,
    },
    Literal(String),
}

impl FlashAtom {
    fn cost(&self) -> u32 {
        let case_cost = |c: CaseMode| match c {
            CaseMode::AsIs => 0,
            CaseMode::Upper | CaseMode::Lower | CaseMode::Title => 1,
        };
        match self {
            Self::DelimToken { case, .. } => 10 + case_cost(*case),
            Self::RegexToken { case, .. } => 12 + case_cost(*case),
            Self::Full { case, .. } => 14 + case_cost(*case),
            Self::Prefix { char_len, case, .. } => 20 + (*char_len as u32) + case_cost(*case),
            Self::Suffix { char_len, case, .. } => 22 + (*char_len as u32) + case_cost(*case),
            Self::Literal(s) => 40 + (s.chars().count() as u32) * 30,
        }
    }

    fn apply(&self, srcs: &[String]) -> Option<String> {
        match self {
            Self::Literal(lit) => Some(lit.clone()),
            Self::Full { src_idx, case } => {
                let s = srcs.get(*src_idx)?.trim();
                Some(apply_case(s, *case))
            }
            Self::DelimToken {
                src_idx,
                delim,
                token_idx,
                from_end,
                case,
            } => {
                let s = srcs.get(*src_idx)?.trim();
                if !s.contains(*delim) {
                    return None;
                }
                let parts: Vec<&str> = s.split(*delim).collect();
                let idx = if *from_end {
                    parts.len().checked_sub(1 + *token_idx)?
                } else {
                    *token_idx
                };
                let tok = parts.get(idx)?.trim();
                Some(apply_case(tok, *case))
            }
            Self::RegexToken {
                src_idx,
                kind,
                token_idx,
                from_end,
                case,
            } => {
                let s = srcs.get(*src_idx)?;
                let toks = extract_regex_tokens(s, *kind);
                let idx = if *from_end {
                    toks.len().checked_sub(1 + *token_idx)?
                } else {
                    *token_idx
                };
                let tok = toks.get(idx)?;
                Some(apply_case(tok, *case))
            }
            Self::Prefix {
                src_idx,
                char_len,
                case,
            } => {
                let s = srcs.get(*src_idx)?.trim();
                let chars: Vec<char> = s.chars().collect();
                if *char_len == 0 || chars.len() < *char_len {
                    return None;
                }
                let slice: String = chars[..*char_len].iter().collect();
                Some(apply_case(&slice, *case))
            }
            Self::Suffix {
                src_idx,
                char_len,
                case,
            } => {
                let s = srcs.get(*src_idx)?.trim();
                let chars: Vec<char> = s.chars().collect();
                if *char_len == 0 || chars.len() < *char_len {
                    return None;
                }
                let slice: String = chars[chars.len() - *char_len..].iter().collect();
                Some(apply_case(&slice, *case))
            }
        }
    }
}

fn apply_case(s: &str, mode: CaseMode) -> String {
    match mode {
        CaseMode::AsIs => s.to_string(),
        CaseMode::Upper => s.to_uppercase(),
        CaseMode::Lower => s.to_lowercase(),
        CaseMode::Title => {
            let mut out = String::with_capacity(s.len());
            let mut new_word = true;
            for ch in s.chars() {
                if ch.is_alphanumeric() {
                    if new_word {
                        for uc in ch.to_uppercase() {
                            out.push(uc);
                        }
                        new_word = false;
                    } else {
                        for lc in ch.to_lowercase() {
                            out.push(lc);
                        }
                    }
                } else {
                    out.push(ch);
                    new_word = true;
                }
            }
            out
        }
    }
}

fn extract_regex_tokens(s: &str, kind: RegexTokKind) -> Vec<String> {
    let mut out = Vec::new();
    let mut cur = String::new();
    let pred = |ch: char| match kind {
        RegexTokKind::Alpha => ch.is_alphabetic(),
        RegexTokKind::Digits => ch.is_ascii_digit(),
    };
    for ch in s.chars() {
        if pred(ch) {
            cur.push(ch);
        } else if !cur.is_empty() {
            out.push(std::mem::take(&mut cur));
        }
    }
    if !cur.is_empty() {
        out.push(cur);
    }
    out
}

fn generate_atoms_for_source(src_idx: usize, src: &str) -> Vec<FlashAtom> {
    let trimmed = src.trim();
    if trimmed.is_empty() {
        return Vec::new();
    }
    let cases = [
        CaseMode::AsIs,
        CaseMode::Title,
        CaseMode::Upper,
        CaseMode::Lower,
    ];
    let mut atoms = Vec::new();

    for &delim in &['-', '_', '/', ' ', '.', ',', ':', '@', '|', ';', '\\'] {
        if trimmed.contains(delim) {
            let n_parts = trimmed.split(delim).count();
            for ti in 0..n_parts.min(6) {
                for &case in &cases {
                    atoms.push(FlashAtom::DelimToken {
                        src_idx,
                        delim,
                        token_idx: ti,
                        from_end: false,
                        case,
                    });
                    if ti > 0 || n_parts > 2 {
                        atoms.push(FlashAtom::DelimToken {
                            src_idx,
                            delim,
                            token_idx: ti,
                            from_end: true,
                            case,
                        });
                    }
                }
            }
        }
    }

    for kind in [RegexTokKind::Digits, RegexTokKind::Alpha] {
        let toks = extract_regex_tokens(trimmed, kind);
        for ti in 0..toks.len().min(6) {
            let tok_cases: &[CaseMode] = if kind == RegexTokKind::Digits {
                &[CaseMode::AsIs]
            } else {
                &cases
            };
            for &case in tok_cases {
                atoms.push(FlashAtom::RegexToken {
                    src_idx,
                    kind,
                    token_idx: ti,
                    from_end: false,
                    case,
                });
                if toks.len() > 1 {
                    atoms.push(FlashAtom::RegexToken {
                        src_idx,
                        kind,
                        token_idx: ti,
                        from_end: true,
                        case,
                    });
                }
            }
        }
    }

    for &case in &cases {
        atoms.push(FlashAtom::Full { src_idx, case });
    }

    let char_count = trimmed.chars().count();
    for len in 1..=char_count.min(8) {
        if len < char_count {
            for &case in &cases {
                atoms.push(FlashAtom::Prefix {
                    src_idx,
                    char_len: len,
                    case,
                });
                atoms.push(FlashAtom::Suffix {
                    src_idx,
                    char_len: len,
                    case,
                });
            }
        }
    }
    atoms
}

fn eval_program(prog: &[FlashAtom], srcs: &[String]) -> Option<String> {
    let mut out = String::new();
    for atom in prog {
        let part = atom.apply(srcs)?;
        out.push_str(&part);
    }
    Some(out)
}

fn merge_literal_atoms(mut prog: Vec<FlashAtom>) -> Vec<FlashAtom> {
    let mut merged: Vec<FlashAtom> = Vec::with_capacity(prog.len());
    for atom in prog.drain(..) {
        if let FlashAtom::Literal(s) = atom {
            if let Some(FlashAtom::Literal(prev)) = merged.last_mut() {
                prev.push_str(&s);
            } else {
                merged.push(FlashAtom::Literal(s));
            }
        } else {
            merged.push(atom);
        }
    }
    merged
}

fn synthesize_flash_program(
    examples: &[(Vec<String>, String)],
    target_srcs: &[Vec<String>],
) -> Option<Vec<FlashAtom>> {
    let (ex0_srcs, ex0_out) = examples.first()?;
    if ex0_out.is_empty() {
        return None;
    }

    let mut all_atoms = Vec::new();
    for (idx, s) in ex0_srcs.iter().enumerate() {
        all_atoms.extend(generate_atoms_for_source(idx, s));
    }

    // Build start_pos -> Vec<(end_pos, FlashAtom, u32)> transitions over `ex0_out`.
    let out_len = ex0_out.len();
    let mut transitions: Vec<Vec<(usize, FlashAtom, u32)>> = vec![Vec::new(); out_len + 1];

    for pos in 0..out_len {
        if !ex0_out.is_char_boundary(pos) {
            continue;
        }
        let rest = &ex0_out[pos..];
        for atom in &all_atoms {
            if let Some(rendered) = atom.apply(ex0_srcs) {
                if !rendered.is_empty() && rest.starts_with(&rendered) {
                    let end_pos = pos + rendered.len();
                    transitions[pos].push((end_pos, atom.clone(), atom.cost()));
                }
            }
        }
        if let Some(ch) = rest.chars().next() {
            let mut s = String::new();
            s.push(ch);
            let lit = FlashAtom::Literal(s);
            let c = lit.cost();
            transitions[pos].push((pos + ch.len_utf8(), lit, c));
        }
    }

    #[derive(Clone, Eq, PartialEq)]
    struct SearchState {
        cost: u32,
        pos: usize,
        steps: Vec<FlashAtom>,
    }

    impl Ord for SearchState {
        fn cmp(&self, other: &Self) -> std::cmp::Ordering {
            other
                .cost
                .cmp(&self.cost)
                .then_with(|| other.steps.len().cmp(&self.steps.len()))
        }
    }

    impl PartialOrd for SearchState {
        fn partial_cmp(&self, other: &Self) -> Option<std::cmp::Ordering> {
            Some(self.cmp(other))
        }
    }

    let mut heap: BinaryHeap<Reverse<(u32, usize, Vec<usize>)>> = BinaryHeap::new();
    // Use indices into an arena of programs/nodes, or compact SearchState directly with small cap
    let mut pq: BinaryHeap<SearchState> = BinaryHeap::new();
    let _ = &mut heap;
    pq.push(SearchState {
        cost: 0,
        pos: 0,
        steps: Vec::new(),
    });

    let mut visited_count_per_pos: Vec<u16> = vec![0; out_len + 1];
    let mut valid_programs: Vec<(u32, Vec<FlashAtom>)> = Vec::new();
    let mut expansions = 0usize;

    while let Some(state) = pq.pop() {
        expansions += 1;
        if expansions > 8_000 {
            break;
        }
        if state.pos == out_len {
            let candidate = merge_literal_atoms(state.steps);
            let has_non_literal = candidate
                .iter()
                .any(|a| !matches!(a, FlashAtom::Literal(_)));
            if !has_non_literal {
                continue;
            }
            let fits_all_examples = examples.iter().all(|(s, expected)| {
                eval_program(&candidate, s).as_deref() == Some(expected.as_str())
            });
            if fits_all_examples {
                let targets_apply_ok = target_srcs
                    .iter()
                    .filter(|ts| ts.iter().any(|x| !x.trim().is_empty()))
                    .all(|ts| eval_program(&candidate, ts).is_some());
                let penalty = if targets_apply_ok { 0 } else { 5000 };
                valid_programs.push((state.cost + penalty, candidate));
                if valid_programs.len() >= 12 {
                    break;
                }
            }
            continue;
        }

        if visited_count_per_pos[state.pos] >= 24 || state.steps.len() >= 16 {
            continue;
        }
        visited_count_per_pos[state.pos] += 1;

        for (end_pos, atom, edge_cost) in &transitions[state.pos] {
            let mut next_steps = state.steps.clone();
            // Small literal continuation bonus when continuing an existing Literal
            let extra = if matches!(atom, FlashAtom::Literal(_))
                && matches!(next_steps.last(), Some(FlashAtom::Literal(_)))
            {
                edge_cost.saturating_sub(15)
            } else {
                *edge_cost
            };
            next_steps.push(atom.clone());
            pq.push(SearchState {
                cost: state.cost + extra,
                pos: *end_pos,
                steps: next_steps,
            });
        }
    }

    valid_programs.sort_by_key(|(c, _)| *c);
    valid_programs.into_iter().map(|(_, p)| p).next()
}

/// Applies deterministic Flash Fill pattern induction over `tl..=br` using adjacent source
/// columns and commits predicted edits via `SetRangeCommand`.
pub fn flash_fill(
    wb: &mut Workbook,
    hist: &mut CommandHistory,
    sheet: &str,
    tl: CellCoord,
    br: CellCoord,
) -> Result<Vec<FlashFillEdit>, GridError> {
    let canonical = wb.sheet(sheet)?.name().to_string();
    let r_tl = tl.row.min(br.row);
    let r_br = tl.row.max(br.row);
    let c_tl = tl.col.min(br.col);
    let c_br = tl.col.max(br.col);

    let mut all_edits: Vec<(CellCoord, String)> = Vec::new();
    let mut returned: Vec<FlashFillEdit> = Vec::new();

    for target_col in c_tl..=c_br {
        // Expand single-cell selection vertically across contiguous populated adjacent rows if needed
        let (r0, r1) = if r_tl == r_br {
            let ws = wb.sheet(&canonical)?;
            let probe_col = if target_col > 0 {
                target_col - 1
            } else {
                target_col + 1
            };
            let mut min_r = r_tl;
            while min_r > 0 {
                let prev = min_r - 1;
                let has_probe = !wb.get_cell_display(&canonical, prev, probe_col)?.is_empty();
                let has_tgt = !wb
                    .get_cell_display(&canonical, prev, target_col)?
                    .is_empty();
                if !has_probe && !has_tgt {
                    break;
                }
                min_r = prev;
            }
            let mut max_r = r_tl;
            let used_max = ws.used_range().map_or(r_tl, |(_, (ur1, _))| ur1);
            while max_r < used_max {
                let nxt = max_r + 1;
                let has_probe = !wb.get_cell_display(&canonical, nxt, probe_col)?.is_empty();
                let has_tgt = !wb.get_cell_display(&canonical, nxt, target_col)?.is_empty();
                if !has_probe && !has_tgt {
                    break;
                }
                max_r = nxt;
            }
            (min_r, max_r)
        } else {
            (r_tl, r_br)
        };

        // Locate contiguous adjacent populated source columns (prefer left, fallback right)
        let mut src_cols: Vec<u16> = Vec::new();
        {
            let mut c = target_col;
            while c > 0 {
                c -= 1;
                let mut any = false;
                for r in r0..=r1 {
                    if !wb.get_cell_display(&canonical, r, c)?.is_empty() {
                        any = true;
                        break;
                    }
                }
                if any {
                    src_cols.push(c);
                } else {
                    break;
                }
            }
            src_cols.reverse();
            if src_cols.is_empty() {
                let mut c = target_col + 1;
                while c < crate::MAX_COLS {
                    let mut any = false;
                    for r in r0..=r1 {
                        if !wb.get_cell_display(&canonical, r, c)?.is_empty() {
                            any = true;
                            break;
                        }
                    }
                    if any {
                        src_cols.push(c);
                        c += 1;
                    } else {
                        break;
                    }
                }
            }
        }

        if src_cols.is_empty() {
            continue;
        }

        let mut examples: Vec<(Vec<String>, String)> = Vec::new();
        let mut targets: Vec<(u32, Vec<String>)> = Vec::new();

        for r in r0..=r1 {
            let mut srcs = Vec::with_capacity(src_cols.len());
            let mut any_src = false;
            for &sc in &src_cols {
                let disp = wb.get_cell_display(&canonical, r, sc)?;
                if !disp.trim().is_empty() {
                    any_src = true;
                }
                srcs.push(disp);
            }
            let tgt_disp = wb.get_cell_display(&canonical, r, target_col)?;
            let tgt_raw = wb.get_cell_raw(&canonical, r, target_col)?;
            if !tgt_raw.is_empty() || !tgt_disp.is_empty() {
                if any_src {
                    examples.push((srcs, tgt_disp));
                }
            } else if any_src {
                targets.push((r, srcs));
            }
        }

        if examples.is_empty() || targets.is_empty() {
            continue;
        }

        let target_src_vecs: Vec<Vec<String>> = targets.iter().map(|(_, s)| s.clone()).collect();
        let mut program = synthesize_flash_program(&examples, &target_src_vecs);
        // Handle leading header row gracefully if >= 2 examples exist
        if program.is_none() && examples.len() >= 2 {
            program = synthesize_flash_program(&examples[1..], &target_src_vecs);
        }

        if let Some(prog) = program {
            for (r, srcs) in targets {
                if let Some(pred) = eval_program(&prog, &srcs) {
                    let coord = CellCoord::new(r, target_col)?;
                    all_edits.push((coord, pred.clone()));
                    returned.push(FlashFillEdit {
                        row: r,
                        col: target_col,
                        value: pred,
                    });
                }
            }
        }
    }

    if all_edits.is_empty() {
        return Err(GridError::InvalidDataTool(
            "Flash Fill could not infer a consistent pattern from adjacent cells".to_string(),
        ));
    }

    hist.execute(Box::new(SetRangeCommand::new(&canonical, all_edits)), wb)?;
    wb.eval_if_auto();
    Ok(returned)
}

// ============================================================================
// Goal Seek (Damped Secant + Brent Fallback Root Finder)
// ============================================================================

fn format_goal_seek_input(val: f64) -> String {
    if !val.is_finite() {
        return "0".to_string();
    }
    let clean = if val.abs() < 1e-15 { 0.0 } else { val };
    format_general_number(clean)
}

/// Solves for `changing_coord` on `changing_sheet` so formula `target_coord` on `target_sheet`
/// equals `target_value`, and commits the winning input via an undoable `SetRangeCommand`.
pub fn goal_seek(
    wb: &mut Workbook,
    hist: &mut CommandHistory,
    target_sheet: &str,
    target_coord: CellCoord,
    target_value: f64,
    changing_sheet: &str,
    changing_coord: CellCoord,
) -> Result<GoalSeekResult, GridError> {
    if !target_value.is_finite() {
        return Err(GridError::InvalidDataTool(
            "Goal Seek target value must be finite".to_string(),
        ));
    }
    let canon_target = wb.sheet(target_sheet)?.name().to_string();
    let canon_changing = wb.sheet(changing_sheet)?.name().to_string();
    wb.ensure_cell_editable(&canon_changing, changing_coord)?;

    let target_has_formula = wb
        .sheet(&canon_target)?
        .get_record(target_coord)
        .and_then(|r| r.formula.as_ref())
        .is_some();
    if !target_has_formula {
        return Err(GridError::InvalidDataTool(
            "Goal Seek target cell must contain a formula".to_string(),
        ));
    }
    let changing_has_formula = wb
        .sheet(&canon_changing)?
        .get_record(changing_coord)
        .and_then(|r| r.formula.as_ref())
        .is_some();
    if changing_has_formula {
        return Err(GridError::InvalidDataTool(
            "Goal Seek changing cell must contain a value, not a formula".to_string(),
        ));
    }

    let orig_rec = wb
        .sheet(&canon_changing)?
        .get_record(changing_coord)
        .cloned();
    let orig_raw = wb.get_cell_raw(&canon_changing, changing_coord.row, changing_coord.col)?;
    let x0 = wb
        .get_cell_value(&canon_changing, changing_coord.row, changing_coord.col)?
        .as_number()
        .unwrap_or(0.0);
    let prev_calc_mode = wb.calc_mode();
    if prev_calc_mode == CalcMode::Manual {
        wb.set_calc_mode(CalcMode::Auto);
    }

    let max_iters: u32 = 200;
    let tol: f64 = 1e-7;
    let stop_tol: f64 = 1e-10;

    struct GoalSeekState<'a> {
        canon_changing: &'a str,
        changing_coord: CellCoord,
        canon_target: &'a str,
        target_coord: CellCoord,
        target_value: f64,
        eval_count: u32,
        best_x: f64,
        best_err: f64,
        best_f: f64,
        bracket: Option<(f64, f64, f64, f64)>,
        prev_sample: Option<(f64, f64)>,
    }

    impl GoalSeekState<'_> {
        fn eval_f(&mut self, wb_ref: &mut Workbook, x: f64) -> Option<f64> {
            if !x.is_finite() {
                return None;
            }
            self.eval_count += 1;
            let s = format_goal_seek_input(x);
            if wb_ref
                .set_cell_input(
                    self.canon_changing,
                    self.changing_coord.row,
                    self.changing_coord.col,
                    &s,
                )
                .is_err()
            {
                return None;
            }
            let val = wb_ref
                .get_cell_value(
                    self.canon_target,
                    self.target_coord.row,
                    self.target_coord.col,
                )
                .ok()?;
            let num = val.as_number()?;
            let fx = num - self.target_value;
            if !fx.is_finite() {
                return None;
            }
            let err = fx.abs();
            if err < self.best_err {
                self.best_err = err;
                self.best_x = x;
                self.best_f = fx;
            }
            if let Some((px, pfx)) = self.prev_sample {
                if pfx != 0.0 && fx != 0.0 && (pfx < 0.0) != (fx < 0.0) {
                    let (ax, fax, bx, fbx) = if px <= x {
                        (px, pfx, x, fx)
                    } else {
                        (x, fx, px, pfx)
                    };
                    self.bracket = match self.bracket {
                        Some((ba, _, bb, _)) if (bb - ba).abs() <= (bx - ax).abs() => self.bracket,
                        _ => Some((ax, fax, bx, fbx)),
                    };
                }
            }
            self.prev_sample = Some((x, fx));
            Some(fx)
        }
    }

    let mut st = GoalSeekState {
        canon_changing: &canon_changing,
        changing_coord,
        canon_target: &canon_target,
        target_coord,
        target_value,
        eval_count: 0,
        best_x: x0,
        best_err: f64::INFINITY,
        best_f: f64::NAN,
        bracket: None,
        prev_sample: None,
    };

    let mut iterations = 0u32;
    let f0 = st.eval_f(wb, x0);

    if let Some(mut f_prev) = f0 {
        if f_prev.abs() > stop_tol {
            // Damped Secant loop
            let delta = if x0.abs() > 1.0 {
                x0.abs() * 1e-4
            } else {
                1e-4
            };
            let mut x_prev = x0;
            let mut x_cur = x0 + delta;
            if let Some(mut f_cur) = st.eval_f(wb, x_cur) {
                for _ in 0..80 {
                    if f_cur.abs() <= stop_tol || iterations >= max_iters {
                        break;
                    }
                    iterations += 1;
                    let denom = f_cur - f_prev;
                    if !denom.is_finite() || denom.abs() < 1e-18 {
                        break;
                    }
                    let raw_step = -f_cur * (x_cur - x_prev) / denom;
                    if !raw_step.is_finite() {
                        break;
                    }
                    let max_step = 100.0 * (1.0 + x_cur.abs());
                    let step = raw_step.clamp(-max_step, max_step);

                    let mut accepted = None;
                    for alpha in [1.0, 0.5, 0.25, 0.1] {
                        let cand_x = x_cur + alpha * step;
                        if let Some(cand_f) = st.eval_f(wb, cand_x) {
                            if alpha == 0.1 || cand_f.abs() <= f_cur.abs() * 2.5 + 1.0 {
                                accepted = Some((cand_x, cand_f));
                                break;
                            }
                        }
                    }
                    let Some((next_x, next_f)) = accepted else {
                        break;
                    };
                    x_prev = x_cur;
                    f_prev = f_cur;
                    x_cur = next_x;
                    f_cur = next_f;
                }
            }
        }
    }

    // Search outward for a sign-change bracket if not yet converged
    if st.best_err > stop_tol && st.bracket.is_none() && iterations < max_iters {
        let mut anchors = vec![x0, 0.0, 1.0, -1.0];
        let mut mag = 1.0;
        for _ in 0..18 {
            anchors.push(x0 + mag);
            anchors.push(x0 - mag);
            anchors.push(mag);
            anchors.push(-mag);
            mag *= 2.0;
        }
        let mut samples: Vec<(f64, f64)> = Vec::new();
        for cand in anchors {
            if st.eval_count >= max_iters * 2 || st.best_err <= stop_tol {
                break;
            }
            if let Some(fc) = st.eval_f(wb, cand) {
                for &(sx, sfc) in &samples {
                    if (sfc < 0.0) != (fc < 0.0) {
                        st.bracket = Some(if sx <= cand {
                            (sx, sfc, cand, fc)
                        } else {
                            (cand, fc, sx, sfc)
                        });
                        break;
                    }
                }
                if st.bracket.is_some() {
                    break;
                }
                samples.push((cand, fc));
            }
        }
    }

    // Brent's method inside discovered sign bracket
    if st.best_err > stop_tol {
        if let Some((mut a, mut fa, mut b, mut fb)) = st.bracket {
            if fa.abs() < fb.abs() {
                std::mem::swap(&mut a, &mut b);
                std::mem::swap(&mut fa, &mut fb);
            }
            let mut c = a;
            let mut fc = fa;
            let mut mflag = true;
            let mut d = 0.0;

            while iterations < max_iters && fb.abs() > stop_tol && (b - a).abs() > 1e-13 {
                iterations += 1;
                let mut s = if (fa - fc).abs() > 1e-18 && (fb - fc).abs() > 1e-18 {
                    (a * fb * fc) / ((fa - fb) * (fa - fc))
                        + (b * fa * fc) / ((fb - fa) * (fb - fc))
                        + (c * fa * fb) / ((fc - fa) * (fc - fb))
                } else {
                    b - fb * (b - a) / (fb - fa)
                };

                let cond1 = {
                    let lo = (3.0 * a + b) / 4.0;
                    let (mn, mx) = if lo <= b { (lo, b) } else { (b, lo) };
                    s < mn || s > mx
                };
                let cond2 = mflag && (s - b).abs() >= (b - c).abs() / 2.0;
                let cond3 = !mflag && (s - b).abs() >= (c - d).abs() / 2.0;
                let cond4 = mflag && (b - c).abs() < 1e-13;
                let cond5 = !mflag && (c - d).abs() < 1e-13;

                if cond1 || cond2 || cond3 || cond4 || cond5 || !s.is_finite() {
                    s = 0.5 * (a + b);
                    mflag = true;
                } else {
                    mflag = false;
                }

                let Some(fs) = st.eval_f(wb, s) else {
                    s = 0.5 * (a + b);
                    mflag = true;
                    let Some(fs_mid) = st.eval_f(wb, s) else {
                        break;
                    };
                    d = c;
                    c = b;
                    fc = fb;
                    if (fa < 0.0) != (fs_mid < 0.0) {
                        b = s;
                        fb = fs_mid;
                    } else {
                        a = s;
                        fa = fs_mid;
                    }
                    continue;
                };
                d = c;
                c = b;
                fc = fb;
                if (fa < 0.0) != (fs < 0.0) {
                    b = s;
                    fb = fs;
                } else {
                    a = s;
                    fa = fs;
                }
                if fa.abs() < fb.abs() {
                    std::mem::swap(&mut a, &mut b);
                    std::mem::swap(&mut fa, &mut fb);
                }
            }
        }
    }

    let best_x = st.best_x;
    let best_err = st.best_err;
    let best_f = st.best_f;

    // Restore original cell state cleanly so SetRangeCommand records exact undo history
    {
        let _ = wb.set_cell_input(
            &canon_changing,
            changing_coord.row,
            changing_coord.col,
            &orig_raw,
        );
        if orig_rec.is_none() {
            let ws = wb.sheet_mut(&canon_changing)?;
            ws.set_record(changing_coord, None);
            wb.mark_cell_dirty(&canon_changing, changing_coord);
            wb.recalculate();
        } else {
            let ws = wb.sheet_mut(&canon_changing)?;
            ws.set_record(changing_coord, orig_rec);
            wb.mark_cell_dirty(&canon_changing, changing_coord);
            wb.recalculate();
        }
    }
    let converged = best_err.is_finite() && best_err <= tol;
    let final_str = format_goal_seek_input(best_x);
    let exec_res = hist.execute(
        Box::new(SetRangeCommand::single(
            &canon_changing,
            changing_coord,
            &final_str,
        )),
        wb,
    );
    if let Err(err) = exec_res {
        if prev_calc_mode == CalcMode::Manual {
            wb.set_calc_mode(CalcMode::Manual);
        }
        return Err(err);
    }
    // Always evaluate solved target before restoring CalcMode::Manual so achieved_value
    // and target cell cache reflect the committed changing_cell input.
    wb.recalculate();
    if prev_calc_mode == CalcMode::Manual {
        wb.set_calc_mode(CalcMode::Manual);
    }

    let achieved = wb
        .get_cell_value(&canon_target, target_coord.row, target_coord.col)?
        .as_number()
        .unwrap_or_else(|| {
            if best_f.is_finite() {
                target_value + best_f
            } else {
                f64::NAN
            }
        });

    Ok(GoalSeekResult {
        converged,
        iterations: iterations.min(max_iters),
        achieved_value: achieved,
        input_value: best_x,
    })
}

// ============================================================================
// Subtotal Groups & Outlines
// ============================================================================

fn is_prior_subtotal_row(
    raws: &[String],
    group_display: &str,
    outline_lvl: u8,
    has_outlines: bool,
) -> bool {
    let has_subtotal_formula = raws.iter().any(|r| {
        r.trim_start()
            .to_ascii_uppercase()
            .starts_with("=SUBTOTAL(")
    });
    if !has_subtotal_formula {
        return false;
    }
    if has_outlines && outline_lvl < 2 {
        return true;
    }
    let trimmed = group_display.trim();
    const SUFFIXES: &[&str] = &["Total", "Average", "Count", "Min", "Max", "StdDev", "Var"];
    SUFFIXES.iter().any(|suf| {
        trimmed.eq_ignore_ascii_case(suf)
            || trimmed.strip_suffix(suf).is_some_and(|prefix| {
                prefix.ends_with(' ') || prefix.eq_ignore_ascii_case("Grand ")
            })
    })
}

/// Inserts grouped `=SUBTOTAL(code, ...)` subtotal rows + Grand Total row and assigns
/// outline levels (`detail = 2`, `subtotal = 1`, `grand total/header = 0`) atomically via `BatchCommand`.
#[allow(clippy::too_many_arguments)]
pub fn insert_subtotal_groups(
    wb: &mut Workbook,
    hist: &mut CommandHistory,
    sheet: &str,
    tl: CellCoord,
    br: CellCoord,
    group_by_col_offset: u16,
    calc: TotalsCalculation,
    subtotal_col_offsets: &[u16],
    replace_existing: bool,
    summary_below: bool,
) -> Result<SubtotalResult, GridError> {
    let canonical = wb.sheet(sheet)?.name().to_string();
    let r0 = tl.row.min(br.row);
    let r1 = tl.row.max(br.row);
    let c0 = tl.col.min(br.col);
    let c1 = tl.col.max(br.col);
    let width = c1 - c0 + 1;

    if group_by_col_offset >= width {
        return Err(GridError::InvalidDataTool(format!(
            "group_by_col_offset {} exceeds range width {}",
            group_by_col_offset, width
        )));
    }
    if subtotal_col_offsets.is_empty() {
        return Err(GridError::InvalidDataTool(
            "at least one subtotal column offset is required".to_string(),
        ));
    }
    for &off in subtotal_col_offsets {
        if off >= width {
            return Err(GridError::InvalidDataTool(format!(
                "subtotal_col_offset {} exceeds range width {}",
                off, width
            )));
        }
    }
    let fn_code = calc
        .subtotal_code()
        .map(|c| if c > 100 { c - 100 } else { c })
        .unwrap_or(9);

    if r1 <= r0 {
        return Ok(SubtotalResult {
            groups_inserted: 0,
            total_rows_inserted: 0,
            new_end_row: r1,
        });
    }

    let group_abs_col = c0 + group_by_col_offset;
    let data_start = r0 + 1;

    struct RowSnap {
        raws: Vec<String>,
        group_key: String,
    }

    let has_outlines = wb.sheet(&canonical)?.max_row_outline_level() > 0;
    let mut data_rows: Vec<RowSnap> = Vec::new();
    let mut stripped_prior = 0u32;
    for r in data_start..=r1 {
        let mut raws = Vec::with_capacity(width as usize);
        for c in c0..=c1 {
            raws.push(wb.get_cell_raw(&canonical, r, c)?);
        }
        let key = wb.get_cell_display(&canonical, r, group_abs_col)?;
        let outline_lvl = wb.sheet(&canonical)?.get_row_outline_level(r);
        if replace_existing && is_prior_subtotal_row(&raws, &key, outline_lvl, has_outlines) {
            stripped_prior += 1;
            continue;
        }
        data_rows.push(RowSnap {
            raws,
            group_key: key,
        });
    }

    if data_rows.is_empty() {
        if stripped_prior > 0 {
            let mut edits = Vec::new();
            let mut levels = Vec::new();
            levels.push((r0, 0));
            for r in data_start..=r1 {
                levels.push((r, 0));
                for c in c0..=c1 {
                    edits.push((CellCoord::new(r, c)?, String::new()));
                }
            }
            let net_delta = -(stripped_prior as i32);
            let cmds: Vec<Box<dyn Command>> = vec![
                Box::new(SetRangeCommand::new(&canonical, edits)),
                Box::new(GroupOutlineCommand::set_row_levels(
                    &canonical,
                    levels,
                    summary_below,
                )),
                Box::new(ShiftRowsBelowCommand::new(&canonical, r1 + 1, net_delta)),
            ];
            hist.execute(
                Box::new(crate::commands::BatchCommand::new("Subtotal", cmds)),
                wb,
            )?;
            wb.eval_if_auto();
            return Ok(SubtotalResult {
                groups_inserted: 0,
                total_rows_inserted: 0,
                new_end_row: r0,
            });
        }
        return Ok(SubtotalResult {
            groups_inserted: 0,
            total_rows_inserted: 0,
            new_end_row: r1,
        });
    }

    // Partition contiguous runs by group key (case-insensitive, matching Excel)
    let mut groups: Vec<(String, usize, usize)> = Vec::new();
    let mut start = 0usize;
    while start < data_rows.len() {
        let key = data_rows[start].group_key.clone();
        let mut end = start;
        while end + 1 < data_rows.len() && data_rows[end + 1].group_key.eq_ignore_ascii_case(&key) {
            end += 1;
        }
        groups.push((key, start, end));
        start = end + 1;
    }

    let suffix = match calc {
        TotalsCalculation::Sum => "Total",
        TotalsCalculation::Average => "Average",
        TotalsCalculation::Count | TotalsCalculation::CountNums => "Count",
        TotalsCalculation::Min => "Min",
        TotalsCalculation::Max => "Max",
        TotalsCalculation::StdDev => "StdDev",
        TotalsCalculation::Var => "Var",
        TotalsCalculation::None | TotalsCalculation::Custom => "Total",
    };

    #[derive(Clone)]
    struct PlannedRow {
        cells: Vec<String>,
        outline_level: u8,
        summary_marker: bool,
    }

    let mut planned: Vec<PlannedRow> = Vec::new();
    let blank_row = vec![String::new(); width as usize];

    if !summary_below {
        planned.push(PlannedRow {
            cells: blank_row,
            outline_level: 0,
            summary_marker: false,
        });
    }

    for (key, g_start, g_end) in &groups {
        if summary_below {
            let first_excel_row = r0 + 1 + (planned.len() as u32) + 1;
            let count = (*g_end - *g_start + 1) as u32;
            let last_excel_row = first_excel_row + count - 1;
            for row in &data_rows[*g_start..=*g_end] {
                planned.push(PlannedRow {
                    cells: row.raws.clone(),
                    outline_level: 2,
                    summary_marker: false,
                });
            }
            let mut sum_cells = vec![String::new(); width as usize];
            let label = if key.trim().is_empty() {
                suffix.to_string()
            } else {
                format!("{key} {suffix}")
            };
            sum_cells[group_by_col_offset as usize] = label;
            for &off in subtotal_col_offsets {
                let col_ltr = col_to_letters(c0 + off);
                sum_cells[off as usize] = format!(
                    "=SUBTOTAL({},{col_ltr}{first_excel_row}:{col_ltr}{last_excel_row})",
                    fn_code
                );
            }
            planned.push(PlannedRow {
                cells: sum_cells,
                outline_level: 1,
                summary_marker: true,
            });
        } else {
            let sum_idx = planned.len();
            let first_excel_row = r0 + 1 + (sum_idx as u32) + 2;
            let count = (*g_end - *g_start + 1) as u32;
            let last_excel_row = first_excel_row + count - 1;
            let mut sum_cells = vec![String::new(); width as usize];
            let label = if key.trim().is_empty() {
                suffix.to_string()
            } else {
                format!("{key} {suffix}")
            };
            sum_cells[group_by_col_offset as usize] = label;
            for &off in subtotal_col_offsets {
                let col_ltr = col_to_letters(c0 + off);
                sum_cells[off as usize] = format!(
                    "=SUBTOTAL({},{col_ltr}{first_excel_row}:{col_ltr}{last_excel_row})",
                    fn_code
                );
            }
            planned.push(PlannedRow {
                cells: sum_cells,
                outline_level: 1,
                summary_marker: true,
            });
            for row in &data_rows[*g_start..=*g_end] {
                planned.push(PlannedRow {
                    cells: row.raws.clone(),
                    outline_level: 2,
                    summary_marker: false,
                });
            }
        }
    }

    let grand_label = match calc {
        TotalsCalculation::Sum => "Grand Total",
        TotalsCalculation::Average => "Grand Average",
        TotalsCalculation::Count | TotalsCalculation::CountNums => "Grand Count",
        TotalsCalculation::Min => "Grand Min",
        TotalsCalculation::Max => "Grand Max",
        TotalsCalculation::StdDev => "Grand StdDev",
        TotalsCalculation::Var => "Grand Var",
        TotalsCalculation::None | TotalsCalculation::Custom => "Grand Total",
    };

    if summary_below {
        let first_data_excel = r0 + 2;
        let last_data_excel = r0 + 1 + (planned.len() as u32);
        let mut grand_cells = vec![String::new(); width as usize];
        grand_cells[group_by_col_offset as usize] = grand_label.to_string();
        for &off in subtotal_col_offsets {
            let col_ltr = col_to_letters(c0 + off);
            grand_cells[off as usize] = format!(
                "=SUBTOTAL({},{col_ltr}{first_data_excel}:{col_ltr}{last_data_excel})",
                fn_code
            );
        }
        planned.push(PlannedRow {
            cells: grand_cells,
            outline_level: 0,
            summary_marker: true,
        });
    } else {
        let first_data_excel = r0 + 3;
        let last_data_excel = r0 + 1 + (planned.len() as u32);
        let mut grand_cells = vec![String::new(); width as usize];
        grand_cells[group_by_col_offset as usize] = grand_label.to_string();
        for &off in subtotal_col_offsets {
            let col_ltr = col_to_letters(c0 + off);
            grand_cells[off as usize] = format!(
                "=SUBTOTAL({},{col_ltr}{first_data_excel}:{col_ltr}{last_data_excel})",
                fn_code
            );
        }
        planned[0].cells = grand_cells;
        planned[0].summary_marker = true;
    }

    let groups_inserted = groups.len() as u32;
    let total_rows_inserted = groups_inserted + 1;
    let new_end_row = r0 + (planned.len() as u32);
    let net_delta = new_end_row as i32 - r1 as i32;

    let mut edits = Vec::new();
    for (offset, prow) in planned.iter().enumerate() {
        let abs_r = r0 + 1 + offset as u32;
        for (c_off, raw) in prow.cells.iter().enumerate() {
            let coord = CellCoord::new(abs_r, c0 + c_off as u16)?;
            edits.push((coord, raw.clone()));
        }
    }
    if new_end_row < r1 {
        for clear_r in (new_end_row + 1)..=r1 {
            for c_off in 0..width {
                let coord = CellCoord::new(clear_r, c0 + c_off)?;
                edits.push((coord, String::new()));
            }
        }
    }

    let mut level_targets: Vec<(u32, u8)> = Vec::new();
    level_targets.push((r0, 0));
    for (offset, prow) in planned.iter().enumerate() {
        level_targets.push((r0 + 1 + offset as u32, prow.outline_level));
    }

    let mut cmds: Vec<Box<dyn Command>> = Vec::new();
    if net_delta > 0 {
        cmds.push(Box::new(ShiftRowsBelowCommand::new(
            &canonical,
            r1 + 1,
            net_delta,
        )));
    }
    cmds.push(Box::new(SetRangeCommand::new(&canonical, edits)));
    if net_delta < 0 {
        // GroupOutlineCommand sets r0..=new_end_row cleanly; ShiftRowsBelowCommand drops
        // (new_end_row + 1)..=r1 and shifts rows >= r1 + 1 upward with their outline levels intact.
        cmds.push(Box::new(ShiftRowsBelowCommand::new(
            &canonical,
            r1 + 1,
            net_delta,
        )));
    }
    cmds.push(Box::new(GroupOutlineCommand::set_row_levels(
        &canonical,
        level_targets,
        summary_below,
    )));

    hist.execute(
        Box::new(crate::commands::BatchCommand::new("Subtotal", cmds)),
        wb,
    )?;
    wb.eval_if_auto();

    Ok(SubtotalResult {
        groups_inserted,
        total_rows_inserted,
        new_end_row,
    })
}

// ============================================================================
// What-If Analysis (Data Tables, Scenarios) & Consolidate
// ============================================================================

/// Specification for an Excel 1-variable or 2-variable What-If Data Table (`TABLE(...)`).
#[derive(Debug, Clone, PartialEq, Eq, serde::Serialize, serde::Deserialize)]
pub struct DataTableSpec {
    /// Top-left cell of the interior computed output range (`ref` start in OOXML).
    pub result_tl: CellCoord,
    /// Bottom-right cell of the interior computed output range (`ref` end in OOXML).
    pub result_br: CellCoord,
    /// Optional row input cell (`RowInput` in Excel / `r1` when `dtr="1"` or `dt2D="1"`).
    pub row_input: Option<CellCoord>,
    /// Optional column input cell (`ColumnInput` in Excel / `r1` when `dt2D="0",dtr="0"` or `r2` when `dt2D="1"`).
    pub col_input: Option<CellCoord>,
}

impl DataTableSpec {
    pub fn contains_result(&self, coord: CellCoord) -> bool {
        coord.row >= self.result_tl.row
            && coord.row <= self.result_br.row
            && coord.col >= self.result_tl.col
            && coord.col <= self.result_br.col
    }

    pub fn result_ref_str(&self) -> String {
        if self.result_tl == self.result_br {
            self.result_tl.to_a1()
        } else {
            format!("{}:{}", self.result_tl.to_a1(), self.result_br.to_a1())
        }
    }

    pub fn to_table_formula(&self) -> String {
        match (self.row_input, self.col_input) {
            (Some(r), Some(c)) => format!("=TABLE({},{})", r.to_a1(), c.to_a1()),
            (Some(r), None) => format!("=TABLE({},)", r.to_a1()),
            (None, Some(c)) => format!("=TABLE(,{})", c.to_a1()),
            (None, None) => "=TABLE(,)".to_string(),
        }
    }

    pub fn to_table_formula_braced(&self) -> String {
        format!("{{{}}}", self.to_table_formula())
    }
}

/// Single changing cell assignment inside a What-If Scenario.
#[derive(Debug, Clone, PartialEq, Eq, serde::Serialize, serde::Deserialize)]
pub struct ScenarioInputCell {
    pub coord: CellCoord,
    pub value: String,
}

/// Named What-If Scenario attached to a worksheet (`<scenario>` in OOXML).
#[derive(Debug, Clone, PartialEq, Eq, serde::Serialize, serde::Deserialize)]
pub struct ScenarioSpec {
    pub name: String,
    pub changing_cells: Vec<ScenarioInputCell>,
    pub comment: String,
    pub user: String,
    pub locked: bool,
    pub hidden: bool,
}

/// Summary returned after creating a formatted `"Scenario Summary"` report sheet.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ScenarioSummaryResult {
    pub sheet_name: String,
    pub scenario_count: usize,
    pub changing_count: usize,
    pub result_count: usize,
}

/// Summary returned after running `Data -> Consolidate`.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ConsolidateResult {
    pub dest_sheet: String,
    pub dest_tl: CellCoord,
    pub dest_br: CellCoord,
    pub rows_written: u32,
    pub cols_written: u16,
    pub linked_formulas: usize,
}

/// Formats a worksheet cell reference like `Sheet1!$A$1` or `'My Sheet'!$A$1`.
pub fn format_sheet_cell_ref(
    sheet: &str,
    coord: CellCoord,
    abs_row: bool,
    abs_col: bool,
) -> String {
    let needs_quote = sheet.is_empty()
        || sheet.starts_with('\'')
        || sheet.chars().next().is_some_and(|ch| ch.is_ascii_digit())
        || sheet
            .chars()
            .any(|ch| !(ch.is_ascii_alphanumeric() || ch == '_'));
    let prefix = if needs_quote {
        format!("'{}'", sheet.replace('\'', "''"))
    } else {
        sheet.to_string()
    };
    let col_str = col_to_letters(coord.col);
    let col_part = if abs_col {
        format!("${col_str}")
    } else {
        col_str
    };
    let row_num = coord.row + 1;
    let row_part = if abs_row {
        format!("${row_num}")
    } else {
        row_num.to_string()
    };
    format!("{prefix}!{col_part}{row_part}")
}

fn stored_value_for_scratch_input(
    wb: &Workbook,
    sheet_idx: usize,
    coord: CellCoord,
) -> crate::grid::StoredValue {
    let val = wb
        .sheet_by_index(sheet_idx)
        .get_record(coord)
        .map(|r| wb.resolve_value(&r.value))
        .unwrap_or(crate::grid::CellValue::Empty);
    wb.value_to_stored(val)
}

/// Evaluates all interior cells of `dt` on `sheet_idx` using scratch substitution of
/// `row_input` / `col_input`, then restores original input cell records before returning.
pub(crate) fn eval_data_table_on_workbook(
    wb: &mut Workbook,
    sheet_idx: usize,
    dt: &DataTableSpec,
) -> Result<Vec<(CellCoord, crate::grid::StoredValue)>, GridError> {
    if dt.row_input.is_none() && dt.col_input.is_none() {
        return Err(GridError::InvalidDataTool(
            "Data Table requires at least one Row Input or Column Input cell".to_string(),
        ));
    }
    if dt.result_tl.row == 0 || dt.result_tl.col == 0 {
        return Err(GridError::InvalidDataTool(
            "Data Table interior range must leave room for header row and column".to_string(),
        ));
    }
    let dt_rows = (dt.result_br.row - dt.result_tl.row + 1) as u64;
    let dt_cols = (dt.result_br.col - dt.result_tl.col + 1) as u64;
    if dt_rows.saturating_mul(dt_cols) > 100_000 {
        return Err(GridError::InvalidDataTool(
            "Data Table interior range exceeds maximum allowed 100,000 cells".to_string(),
        ));
    }
    let r0 = dt.result_tl.row - 1;
    let c0 = dt.result_tl.col - 1;
    let mut results = Vec::new();

    let s_name = wb.sheet_by_index(sheet_idx).name().to_string();
    let orig_row_rec = dt
        .row_input
        .and_then(|c| wb.sheet_by_index(sheet_idx).get_record(c).cloned());
    let orig_col_rec = dt
        .col_input
        .and_then(|c| wb.sheet_by_index(sheet_idx).get_record(c).cloned());

    let set_scratch_input =
        |wb_ref: &mut Workbook, coord: CellCoord, val: crate::grid::StoredValue| {
            let style_id = wb_ref
                .sheet_by_index(sheet_idx)
                .get_record(coord)
                .map(|r| r.style_id)
                .unwrap_or(0);
            let rec = crate::grid::CellRecord {
                value: val,
                formula: None,
                style_id,
                array: Default::default(),
            };
            if rec.is_empty() {
                wb_ref.sheet_by_index_mut(sheet_idx).set_record(coord, None);
            } else {
                wb_ref
                    .sheet_by_index_mut(sheet_idx)
                    .set_record(coord, Some(rec));
            }
            wb_ref.formula_state_mut().mark_cell_dirty(&s_name, coord);
        };

    for r in dt.result_tl.row..=dt.result_br.row {
        let col_hdr_coord = CellCoord { row: r, col: c0 };
        let col_val = if dt.col_input.is_some() {
            Some(stored_value_for_scratch_input(wb, sheet_idx, col_hdr_coord))
        } else {
            None
        };
        for c in dt.result_tl.col..=dt.result_br.col {
            if let (Some(ri), Some(v)) = (
                dt.row_input,
                dt.row_input.map(|_| {
                    stored_value_for_scratch_input(wb, sheet_idx, CellCoord { row: r0, col: c })
                }),
            ) {
                set_scratch_input(wb, ri, v);
            }
            if let (Some(ci), Some(ref cv)) = (dt.col_input, &col_val) {
                set_scratch_input(wb, ci, cv.clone());
            }
            crate::formula::eval_workbook_dirty(wb);
            let model_coord = match (dt.row_input, dt.col_input) {
                (Some(_), Some(_)) => CellCoord { row: r0, col: c0 },
                (Some(_), None) => CellCoord { row: r, col: c0 },
                (None, Some(_)) => CellCoord { row: r0, col: c },
                (None, None) => unreachable!(),
            };
            let out_val = stored_value_for_scratch_input(wb, sheet_idx, model_coord);
            results.push((CellCoord { row: r, col: c }, out_val));
        }
    }

    // Restore original input cells strictly (avoid colliding if row_input == col_input).
    if let Some(ri) = dt.row_input {
        wb.sheet_by_index_mut(sheet_idx)
            .set_record(ri, orig_row_rec);
        wb.formula_state_mut().mark_cell_dirty(&s_name, ri);
    }
    if let Some(ci) = dt.col_input {
        if dt.row_input != Some(ci) {
            wb.sheet_by_index_mut(sheet_idx)
                .set_record(ci, orig_col_rec);
            wb.formula_state_mut().mark_cell_dirty(&s_name, ci);
        }
    }
    crate::formula::eval_workbook_dirty(wb);
    Ok(results)
}

/// Applies an undoable 1-variable or 2-variable What-If Data Table on `full_tl..=full_br`.
pub fn set_data_table(
    wb: &mut Workbook,
    hist: &mut CommandHistory,
    sheet: &str,
    full_tl: CellCoord,
    full_br: CellCoord,
    row_input: Option<CellCoord>,
    col_input: Option<CellCoord>,
) -> Result<DataTableSpec, GridError> {
    let r0 = full_tl.row.min(full_br.row);
    let c0 = full_tl.col.min(full_br.col);
    let r1 = full_tl.row.max(full_br.row);
    let c1 = full_tl.col.max(full_br.col);
    if r1 <= r0 || c1 <= c0 {
        return Err(GridError::InvalidDataTool(
            "Data Table range must contain at least 2 rows and 2 columns".to_string(),
        ));
    }
    if row_input.is_none() && col_input.is_none() {
        return Err(GridError::InvalidDataTool(
            "Specify a Row Input cell, Column Input cell, or both".to_string(),
        ));
    }
    let spec = DataTableSpec {
        result_tl: CellCoord {
            row: r0 + 1,
            col: c0 + 1,
        },
        result_br: CellCoord { row: r1, col: c1 },
        row_input,
        col_input,
    };
    hist.execute(
        Box::new(crate::commands::SetDataTableCommand::new(
            sheet,
            spec.clone(),
        )),
        wb,
    )?;
    Ok(spec)
}

/// Saves or updates a named What-If Scenario on `sheet` with undo/redo support.
pub fn save_scenario(
    wb: &mut Workbook,
    hist: &mut CommandHistory,
    sheet: &str,
    scenario: ScenarioSpec,
) -> Result<(), GridError> {
    hist.execute(
        Box::new(crate::commands::SaveScenarioCommand::new(sheet, scenario)),
        wb,
    )
}

/// Deletes a named What-If Scenario from `sheet` with undo/redo support.
pub fn delete_scenario(
    wb: &mut Workbook,
    hist: &mut CommandHistory,
    sheet: &str,
    name: &str,
) -> Result<(), GridError> {
    hist.execute(
        Box::new(crate::commands::DeleteScenarioCommand::new(sheet, name)),
        wb,
    )
}

/// Shows (applies) a named What-If Scenario's input cell values onto `sheet` with undo/redo support.
pub fn show_scenario(
    wb: &mut Workbook,
    hist: &mut CommandHistory,
    sheet: &str,
    name: &str,
) -> Result<(), GridError> {
    hist.execute(
        Box::new(crate::commands::ShowScenarioCommand::new(sheet, name)),
        wb,
    )
}

fn next_unique_sheet_name(wb: &Workbook, base: &str) -> String {
    if wb.sheet_index(base).is_none() {
        return base.to_string();
    }
    let mut i = 2usize;
    loop {
        let candidate = format!("{base} {i}");
        if wb.sheet_index(&candidate).is_none() {
            return candidate;
        }
        i += 1;
    }
}

fn cell_value_to_input_str(
    wb: &Workbook,
    sheet: &str,
    coord: CellCoord,
) -> Result<String, GridError> {
    let val = wb.get_cell_value(sheet, coord.row, coord.col)?;
    Ok(match val {
        crate::grid::CellValue::Empty => String::new(),
        crate::grid::CellValue::Number(n) => crate::format::eval::format_general_number(n),
        crate::grid::CellValue::Text(s) => s,
        crate::grid::CellValue::Bool(true) => "TRUE".to_string(),
        crate::grid::CellValue::Bool(false) => "FALSE".to_string(),
        crate::grid::CellValue::Error(e) => e.as_str().to_string(),
    })
}

/// Creates a formatted `"Scenario Summary"` report sheet comparing current values and every
/// saved scenario on `source_sheet` across changing cells and optional `result_coords`.
pub fn create_scenario_summary_sheet(
    wb: &mut Workbook,
    hist: &mut CommandHistory,
    source_sheet: &str,
    result_coords: &[CellCoord],
) -> Result<ScenarioSummaryResult, GridError> {
    let canon_src = wb.sheet(source_sheet)?.name().to_string();
    let scenarios = wb.sheet(&canon_src)?.scenarios().to_vec();
    if scenarios.is_empty() {
        return Err(GridError::InvalidDataTool(
            "No scenarios defined on worksheet".to_string(),
        ));
    }

    let mut all_changing: Vec<CellCoord> = Vec::new();
    for sc in &scenarios {
        for ic in &sc.changing_cells {
            if !all_changing.contains(&ic.coord) {
                all_changing.push(ic.coord);
            }
        }
    }

    // Current baseline column
    let current_changing: Vec<String> = all_changing
        .iter()
        .map(|&c| cell_value_to_input_str(wb, &canon_src, c))
        .collect::<Result<Vec<_>, _>>()?;
    let current_results: Vec<String> = result_coords
        .iter()
        .map(|&c| cell_value_to_input_str(wb, &canon_src, c))
        .collect::<Result<Vec<_>, _>>()?;

    // Scratch-evaluate each scenario cleanly and restore original cell records afterward
    let orig_records: Vec<(CellCoord, Option<crate::grid::CellRecord>)> = all_changing
        .iter()
        .map(|&c| Ok((c, wb.sheet(&canon_src)?.get_record(c).cloned())))
        .collect::<Result<Vec<_>, GridError>>()?;

    let mut scen_changing_cols: Vec<Vec<String>> = Vec::with_capacity(scenarios.len());
    let mut scen_result_cols: Vec<Vec<String>> = Vec::with_capacity(scenarios.len());

    let s_idx = wb.sheet_index(&canon_src).expect("canonical sheet exists");
    for sc in &scenarios {
        // Reset baseline first, then overlay this scenario's cells
        for (coord, orig) in &orig_records {
            wb.sheet_by_index_mut(s_idx)
                .set_record(*coord, orig.clone());
            wb.formula_state_mut().mark_cell_dirty(&canon_src, *coord);
        }
        for ic in &sc.changing_cells {
            let sid = wb
                .sheet_by_index(s_idx)
                .get_record(ic.coord)
                .map(|r| r.style_id)
                .unwrap_or(0);
            let parsed = wb.parse_input_preserving_style(&ic.value, sid);
            wb.sheet_by_index_mut(s_idx).set_record(ic.coord, parsed);
            wb.formula_state_mut().mark_cell_dirty(&canon_src, ic.coord);
        }
        crate::formula::eval_workbook_dirty(wb);
        wb.recalc_data_tables_if_any();

        let ch_vals = all_changing
            .iter()
            .map(|&c| cell_value_to_input_str(wb, &canon_src, c))
            .collect::<Result<Vec<_>, _>>()?;
        let res_vals = result_coords
            .iter()
            .map(|&c| cell_value_to_input_str(wb, &canon_src, c))
            .collect::<Result<Vec<_>, _>>()?;
        scen_changing_cols.push(ch_vals);
        scen_result_cols.push(res_vals);
    }

    // Restore original cell records unconditionally
    for (coord, orig) in orig_records {
        wb.sheet_by_index_mut(s_idx).set_record(coord, orig);
        wb.formula_state_mut().mark_cell_dirty(&canon_src, coord);
    }
    crate::formula::eval_workbook_dirty(wb);
    wb.recalc_data_tables_if_any();

    let summary_name = next_unique_sheet_name(wb, "Scenario Summary");
    let mut edits: Vec<(CellCoord, String)> = Vec::new();
    edits.push((CellCoord { row: 1, col: 1 }, "Scenario Summary".to_string()));
    edits.push((CellCoord { row: 2, col: 2 }, "Current Values:".to_string()));
    for (i, sc) in scenarios.iter().enumerate() {
        edits.push((
            CellCoord {
                row: 2,
                col: 3 + i as u16,
            },
            sc.name.clone(),
        ));
    }

    let mut cur_row: u32 = 4;
    edits.push((
        CellCoord {
            row: cur_row,
            col: 1,
        },
        "Changing Cells:".to_string(),
    ));
    cur_row += 1;
    let first_ch_row = cur_row;
    for (ci, coord) in all_changing.iter().enumerate() {
        edits.push((
            CellCoord {
                row: cur_row,
                col: 1,
            },
            format!("${}${}", col_to_letters(coord.col), coord.row + 1),
        ));
        edits.push((
            CellCoord {
                row: cur_row,
                col: 2,
            },
            current_changing[ci].clone(),
        ));
        for (si, col_vals) in scen_changing_cols.iter().enumerate() {
            edits.push((
                CellCoord {
                    row: cur_row,
                    col: 3 + si as u16,
                },
                col_vals[ci].clone(),
            ));
        }
        cur_row += 1;
    }
    let last_ch_row = cur_row.saturating_sub(1);

    let mut first_res_row = 0u32;
    let mut last_res_row = 0u32;
    if !result_coords.is_empty() {
        cur_row += 1;
        edits.push((
            CellCoord {
                row: cur_row,
                col: 1,
            },
            "Result Cells:".to_string(),
        ));
        cur_row += 1;
        first_res_row = cur_row;
        for (ri, coord) in result_coords.iter().enumerate() {
            edits.push((
                CellCoord {
                    row: cur_row,
                    col: 1,
                },
                format!("${}${}", col_to_letters(coord.col), coord.row + 1),
            ));
            edits.push((
                CellCoord {
                    row: cur_row,
                    col: 2,
                },
                current_results[ri].clone(),
            ));
            for (si, col_vals) in scen_result_cols.iter().enumerate() {
                edits.push((
                    CellCoord {
                        row: cur_row,
                        col: 3 + si as u16,
                    },
                    col_vals[ri].clone(),
                ));
            }
            cur_row += 1;
        }
        last_res_row = cur_row.saturating_sub(1);
    }

    let last_col = 2 + scenarios.len() as u16;
    let mut cmds: Vec<Box<dyn Command>> = Vec::new();
    cmds.push(Box::new(crate::commands::SheetMutCommand::add(
        &summary_name,
    )));
    cmds.push(Box::new(SetRangeCommand::new(&summary_name, edits)));

    let title_patch = crate::grid::StylePatch {
        font: Some(Some(crate::grid::style::FontPatch {
            bold: Some(true),
            size: Some(13.0),
            color_rgb: Some(Some(0x1F4E78)),
            ..Default::default()
        })),
        ..Default::default()
    };
    cmds.push(Box::new(crate::commands::SetStyleCommand::range(
        &summary_name,
        CellCoord { row: 1, col: 1 },
        CellCoord { row: 1, col: 1 },
        title_patch,
    )));

    let hdr_patch = crate::grid::StylePatch {
        font: Some(Some(crate::grid::style::FontPatch {
            bold: Some(true),
            ..Default::default()
        })),
        fill: Some(Some(crate::grid::style::FillPatch {
            fg_rgb: Some(Some(0xD9E1F2)),
            ..Default::default()
        })),
        ..Default::default()
    };
    cmds.push(Box::new(crate::commands::SetStyleCommand::range(
        &summary_name,
        CellCoord { row: 2, col: 1 },
        CellCoord {
            row: 2,
            col: last_col,
        },
        hdr_patch,
    )));

    let bold_patch = crate::grid::StylePatch {
        font: Some(Some(crate::grid::style::FontPatch {
            bold: Some(true),
            ..Default::default()
        })),
        ..Default::default()
    };
    cmds.push(Box::new(crate::commands::SetStyleCommand::range(
        &summary_name,
        CellCoord { row: 4, col: 1 },
        CellCoord { row: 4, col: 1 },
        bold_patch.clone(),
    )));

    let mut outline_targets: Vec<(u32, u8)> = Vec::new();
    for r in first_ch_row..=last_ch_row {
        outline_targets.push((r, 1));
    }
    if !result_coords.is_empty() && first_res_row <= last_res_row {
        cmds.push(Box::new(crate::commands::SetStyleCommand::range(
            &summary_name,
            CellCoord {
                row: first_res_row - 1,
                col: 1,
            },
            CellCoord {
                row: first_res_row - 1,
                col: 1,
            },
            bold_patch,
        )));
        for r in first_res_row..=last_res_row {
            outline_targets.push((r, 1));
        }
    }
    if !outline_targets.is_empty() {
        cmds.push(Box::new(GroupOutlineCommand::set_row_levels(
            &summary_name,
            outline_targets,
            false,
        )));
    }

    hist.execute(
        Box::new(crate::commands::BatchCommand::new("Scenario Summary", cmds)),
        wb,
    )?;
    wb.eval_if_auto();

    Ok(ScenarioSummaryResult {
        sheet_name: summary_name,
        scenario_count: scenarios.len(),
        changing_count: all_changing.len(),
        result_count: result_coords.len(),
    })
}

fn consolidation_formula_name(func: crate::grid::pivot::ConsolidationFunction) -> &'static str {
    use crate::grid::pivot::ConsolidationFunction;
    match func {
        ConsolidationFunction::Sum => "SUM",
        ConsolidationFunction::Count => "COUNTA",
        ConsolidationFunction::Average => "AVERAGE",
        ConsolidationFunction::Max => "MAX",
        ConsolidationFunction::Min => "MIN",
        ConsolidationFunction::Product => "PRODUCT",
        ConsolidationFunction::CountNums => "COUNT",
        ConsolidationFunction::Median => "MEDIAN",
        ConsolidationFunction::StDev => "STDEV.S",
        ConsolidationFunction::StDevP => "STDEV.P",
        ConsolidationFunction::Var => "VAR.S",
        ConsolidationFunction::VarP => "VAR.P",
        ConsolidationFunction::DistinctCount => "COUNTA",
    }
}

fn cell_label_string(val: &crate::grid::CellValue) -> String {
    match val {
        crate::grid::CellValue::Empty => String::new(),
        crate::grid::CellValue::Text(s) => s.clone(),
        crate::grid::CellValue::Number(n) => crate::format::eval::format_general_number(*n),
        crate::grid::CellValue::Bool(true) => "TRUE".to_string(),
        crate::grid::CellValue::Bool(false) => "FALSE".to_string(),
        crate::grid::CellValue::Error(e) => e.as_str().to_string(),
    }
}

/// Consolidates multiple source ranges onto `dest_sheet` starting at `dest_tl`,
/// optionally matching Top Row / Left Column labels and creating outline-grouped link formulas.
#[allow(clippy::too_many_arguments)]
pub fn consolidate_ranges(
    wb: &mut Workbook,
    hist: &mut CommandHistory,
    dest_sheet: &str,
    dest_tl: CellCoord,
    sources: &[(String, CellCoord, CellCoord)],
    function: crate::grid::pivot::ConsolidationFunction,
    use_top_row: bool,
    use_left_col: bool,
    create_links: bool,
) -> Result<ConsolidateResult, GridError> {
    use crate::grid::pivot::ConsolidationFunction;
    use crate::grid::CellValue;
    use std::collections::HashMap;

    if sources.is_empty() {
        return Err(GridError::InvalidDataTool(
            "Consolidate requires at least one source range".to_string(),
        ));
    }
    let canon_dest = wb.sheet(dest_sheet)?.name().to_string();

    struct NormSource {
        sheet: String,
        r0: u32,
        c0: u16,
        r1: u32,
        c1: u16,
    }
    let mut norm_sources: Vec<NormSource> = Vec::with_capacity(sources.len());
    for (s_name, tl, br) in sources {
        let canon = wb.sheet(s_name)?.name().to_string();
        norm_sources.push(NormSource {
            sheet: canon,
            r0: tl.row.min(br.row),
            c0: tl.col.min(br.col),
            r1: tl.row.max(br.row),
            c1: tl.col.max(br.col),
        });
    }

    let data_r_off: u32 = u32::from(use_top_row);
    let data_c_off: u16 = u16::from(use_left_col);

    // Collect ordered row keys and col keys
    let mut row_labels: Vec<String> = Vec::new();
    let mut row_key_to_idx: HashMap<String, usize> = HashMap::new();
    let mut col_labels: Vec<String> = Vec::new();
    let mut col_key_to_idx: HashMap<String, usize> = HashMap::new();

    if use_left_col {
        let mut seen = std::collections::HashSet::new();
        for ns in &norm_sources {
            for r in (ns.r0 + data_r_off)..=ns.r1 {
                let lbl = cell_label_string(&wb.get_cell_value(&ns.sheet, r, ns.c0)?);
                if lbl.is_empty() {
                    continue;
                }
                let key = lbl.to_lowercase();
                if seen.insert(key.clone()) {
                    let idx = row_labels.len();
                    row_labels.push(lbl);
                    row_key_to_idx.insert(key, idx);
                }
            }
        }
    } else {
        let max_data_rows = norm_sources
            .iter()
            .map(|ns| (ns.r1 + 1).saturating_sub(ns.r0 + data_r_off))
            .max()
            .unwrap_or(0);
        for i in 0..max_data_rows {
            row_labels.push(String::new());
            row_key_to_idx.insert(format!("#pos:{i}"), i as usize);
        }
    }

    if use_top_row {
        for ns in &norm_sources {
            for c in (ns.c0 + data_c_off)..=ns.c1 {
                let lbl = cell_label_string(&wb.get_cell_value(&ns.sheet, ns.r0, c)?);
                if lbl.is_empty() {
                    continue;
                }
                let key = lbl.to_lowercase();
                col_key_to_idx.entry(key).or_insert_with(|| {
                    let idx = col_labels.len();
                    col_labels.push(lbl);
                    idx
                });
            }
        }
    } else {
        let max_data_cols = norm_sources
            .iter()
            .map(|ns| (ns.c1 + 1).saturating_sub(ns.c0 + data_c_off))
            .max()
            .unwrap_or(0);
        for i in 0..max_data_cols {
            col_labels.push(String::new());
            col_key_to_idx.insert(format!("#pos:{i}"), i as usize);
        }
    }

    let n_rows = row_labels.len();
    let n_cols = col_labels.len();
    if n_rows == 0 || n_cols == 0 {
        return Err(GridError::InvalidDataTool(
            "Consolidate found no data rows or columns to aggregate".to_string(),
        ));
    }
    if dest_tl.col as usize + data_c_off as usize + n_cols > crate::MAX_COLS as usize {
        return Err(GridError::InvalidDataTool(
            "Consolidate destination columns exceed worksheet column limit".to_string(),
        ));
    }
    let Some(bucket_cap) = n_rows.checked_mul(n_cols) else {
        return Err(GridError::InvalidDataTool(
            "Consolidate output matrix exceeds maximum cell capacity".to_string(),
        ));
    };
    if bucket_cap > 250_000 {
        return Err(GridError::InvalidDataTool(
            "Consolidate output matrix exceeds maximum 250,000 cells".to_string(),
        ));
    }
    if !create_links
        && dest_tl.row as usize + usize::from(use_top_row) + n_rows > crate::MAX_ROWS as usize
    {
        return Err(GridError::InvalidDataTool(
            "Consolidate destination rows exceed worksheet row limit".to_string(),
        ));
    }

    // Gather values and source coordinates per (row_idx, col_idx)
    let mut cell_buckets: Vec<Vec<(String, CellCoord, CellValue)>> = vec![Vec::new(); bucket_cap];
    for ns in &norm_sources {
        let mut local_cols: Vec<(u16, usize)> = Vec::new();
        for c in (ns.c0 + data_c_off)..=ns.c1 {
            let key = if use_top_row {
                cell_label_string(&wb.get_cell_value(&ns.sheet, ns.r0, c)?).to_lowercase()
            } else {
                format!("#pos:{}", c - (ns.c0 + data_c_off))
            };
            if let Some(&c_idx) = col_key_to_idx.get(&key) {
                local_cols.push((c, c_idx));
            }
        }
        for r in (ns.r0 + data_r_off)..=ns.r1 {
            let r_key = if use_left_col {
                cell_label_string(&wb.get_cell_value(&ns.sheet, r, ns.c0)?).to_lowercase()
            } else {
                format!("#pos:{}", r - (ns.r0 + data_r_off))
            };
            let Some(&r_idx) = row_key_to_idx.get(&r_key) else {
                continue;
            };
            for &(src_c, c_idx) in &local_cols {
                let v = wb.get_cell_value(&ns.sheet, r, src_c)?;
                if !matches!(v, CellValue::Empty) {
                    cell_buckets[r_idx * n_cols + c_idx].push((
                        ns.sheet.clone(),
                        CellCoord { row: r, col: src_c },
                        v,
                    ));
                }
            }
        }
    }

    if dest_tl.col as usize + data_c_off as usize + n_cols > crate::MAX_COLS as usize {
        return Err(GridError::InvalidDataTool(
            "Consolidate destination columns exceed worksheet column limit".to_string(),
        ));
    }

    let mut edits: Vec<(CellCoord, String)> = Vec::new();
    let mut outline_targets: Vec<(u32, u8)> = Vec::new();
    let mut linked_formulas = 0usize;
    let mut cur_r = dest_tl.row;

    if use_top_row {
        if cur_r >= crate::MAX_ROWS {
            return Err(GridError::InvalidDataTool(
                "Consolidate destination rows exceed worksheet row limit".to_string(),
            ));
        }
        for (c_idx, lbl) in col_labels.iter().enumerate() {
            let dc = dest_tl.col + data_c_off + c_idx as u16;
            edits.push((
                CellCoord {
                    row: cur_r,
                    col: dc,
                },
                lbl.clone(),
            ));
        }
        if create_links {
            outline_targets.push((cur_r, 0));
        }
        cur_r += 1;
    }

    if create_links {
        let fn_name = consolidation_formula_name(function);
        for (r_idx, r_lbl) in row_labels.iter().enumerate() {
            // Collect per-source-row detail rows (preserve source order)
            let mut detail_rows: Vec<Vec<(usize, String, CellCoord)>> = Vec::new();
            let mut key_to_drow: HashMap<(String, u32), usize> = HashMap::new();
            for c_idx in 0..n_cols {
                for (src_s, src_c, _) in &cell_buckets[r_idx * n_cols + c_idx] {
                    let dk = (src_s.clone(), src_c.row);
                    let d_idx = *key_to_drow.entry(dk).or_insert_with(|| {
                        let i = detail_rows.len();
                        detail_rows.push(Vec::new());
                        i
                    });
                    detail_rows[d_idx].push((c_idx, src_s.clone(), *src_c));
                }
            }
            let detail_start_r = cur_r;
            if !detail_rows.is_empty() {
                for drow in &detail_rows {
                    if cur_r >= crate::MAX_ROWS {
                        return Err(GridError::InvalidDataTool(
                            "Consolidate destination rows exceed worksheet row limit".to_string(),
                        ));
                    }
                    let mut by_col: HashMap<usize, Vec<(String, CellCoord)>> = HashMap::new();
                    for (c_idx, src_s, src_c) in drow {
                        by_col
                            .entry(*c_idx)
                            .or_default()
                            .push((src_s.clone(), *src_c));
                    }
                    for (c_idx, refs) in by_col {
                        let dc = dest_tl.col + data_c_off + c_idx as u16;
                        if let Some((src_s, sc)) = refs.first() {
                            let f = if refs.len() == 1 {
                                format!("={}", format_sheet_cell_ref(src_s, *sc, true, true))
                            } else {
                                let parts: Vec<String> = refs
                                    .iter()
                                    .map(|(s, c)| format_sheet_cell_ref(s, *c, true, true))
                                    .collect();
                                format!("={fn_name}({})", parts.join(","))
                            };
                            linked_formulas += 1;
                            edits.push((
                                CellCoord {
                                    row: cur_r,
                                    col: dc,
                                },
                                f,
                            ));
                        }
                    }
                    outline_targets.push((cur_r, 1));
                    cur_r += 1;
                }
            }
            if cur_r >= crate::MAX_ROWS {
                return Err(GridError::InvalidDataTool(
                    "Consolidate destination rows exceed worksheet row limit".to_string(),
                ));
            }
            let detail_end_r = cur_r.saturating_sub(1);
            if use_left_col {
                edits.push((
                    CellCoord {
                        row: cur_r,
                        col: dest_tl.col,
                    },
                    r_lbl.clone(),
                ));
            }
            for c_idx in 0..n_cols {
                if detail_rows.is_empty() {
                    continue;
                }
                let dc = dest_tl.col + data_c_off + c_idx as u16;
                let col_ltr = col_to_letters(dc);
                let formula = if function == ConsolidationFunction::DistinctCount {
                    format!(
                        "=COUNTA(UNIQUE({col_ltr}{}:{col_ltr}{}))",
                        detail_start_r + 1,
                        detail_end_r + 1
                    )
                } else {
                    format!(
                        "={fn_name}({col_ltr}{}:{col_ltr}{})",
                        detail_start_r + 1,
                        detail_end_r + 1
                    )
                };
                edits.push((
                    CellCoord {
                        row: cur_r,
                        col: dc,
                    },
                    formula,
                ));
            }
            outline_targets.push((cur_r, 0));
            cur_r += 1;
        }
    } else {
        for (r_idx, r_lbl) in row_labels.iter().enumerate() {
            if cur_r >= crate::MAX_ROWS {
                return Err(GridError::InvalidDataTool(
                    "Consolidate destination rows exceed worksheet row limit".to_string(),
                ));
            }
            if use_left_col {
                edits.push((
                    CellCoord {
                        row: cur_r,
                        col: dest_tl.col,
                    },
                    r_lbl.clone(),
                ));
            }
            for c_idx in 0..n_cols {
                let dc = dest_tl.col + data_c_off + c_idx as u16;
                let vals: Vec<CellValue> = cell_buckets[r_idx * n_cols + c_idx]
                    .iter()
                    .map(|(_, _, v)| v.clone())
                    .collect();
                if vals.is_empty() {
                    continue;
                }
                let agg = crate::grid::pivot::aggregate_consolidation_values(function, &vals);
                if !matches!(agg, CellValue::Empty) {
                    edits.push((
                        CellCoord {
                            row: cur_r,
                            col: dc,
                        },
                        cell_label_string(&agg),
                    ));
                }
            }
            cur_r += 1;
        }
    }

    let max_row = cur_r.saturating_sub(1).max(dest_tl.row);
    let max_col = dest_tl.col + data_c_off + (n_cols as u16).saturating_sub(1);
    let mut cmds: Vec<Box<dyn Command>> = Vec::new();
    cmds.push(Box::new(SetRangeCommand::new(&canon_dest, edits)));
    if create_links && !outline_targets.is_empty() {
        cmds.push(Box::new(GroupOutlineCommand::set_row_levels(
            &canon_dest,
            outline_targets,
            true,
        )));
    }
    hist.execute(
        Box::new(crate::commands::BatchCommand::new("Consolidate", cmds)),
        wb,
    )?;
    wb.eval_if_auto();

    Ok(ConsolidateResult {
        dest_sheet: canon_dest,
        dest_tl,
        dest_br: CellCoord {
            row: max_row,
            col: max_col,
        },
        rows_written: max_row - dest_tl.row + 1,
        cols_written: max_col - dest_tl.col + 1,
        linked_formulas,
    })
}

/// Cached external workbook reference (`[Book.xlsx]Sheet1!A1` / `xl/externalLinks/externalLink*.xml`).
#[derive(Debug, Clone, PartialEq, serde::Serialize, serde::Deserialize)]
pub struct ExternalWorkbookLink {
    pub name: String,
    pub target: String,
    pub sheet_names: Vec<String>,
    pub cached_cells: std::collections::HashMap<
        String,
        std::collections::HashMap<CellCoord, crate::grid::CellValue>,
    >,
}

/// Breaks all formula references to `book_name` across the workbook, replacing them with their
/// currently cached static values with full undo/redo support.
pub fn break_external_link(
    wb: &mut Workbook,
    hist: &mut CommandHistory,
    book_name: &str,
) -> Result<usize, GridError> {
    let sink = std::sync::Arc::new(std::sync::Mutex::new(0usize));
    hist.execute(
        Box::new(
            crate::commands::BreakExternalLinkCommand::new(book_name)
                .with_count_sink(std::sync::Arc::clone(&sink)),
        ),
        wb,
    )?;
    Ok(sink.lock().map(|g| *g).unwrap_or(0))
}
