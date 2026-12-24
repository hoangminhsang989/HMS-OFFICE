use std::collections::HashSet;
use std::ops::ControlFlow;

use serde::{Deserialize, Serialize};

use crate::commands::{CommandHistory, ReplaceAllCommand, SetRangeCommand};
use crate::{MAX_COLS, MAX_ROWS};

use super::cell::CellRecord;
use super::coord::CellCoord;
use super::workbook::Workbook;
use super::GridError;

const MAX_SPECIAL_CELLS: usize = 100_000;

/// Search target mode matching Excel `XlFindLookIn`.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default, Serialize, Deserialize)]
pub enum FindLookIn {
    Formulas,
    #[default]
    Values,
    Comments,
}

impl FindLookIn {
    pub const fn as_str(self) -> &'static str {
        match self {
            Self::Formulas => "formulas",
            Self::Values => "values",
            Self::Comments => "comments",
        }
    }

    pub const fn typelib_name(self) -> &'static str {
        match self {
            Self::Formulas => "xlFormulas",
            Self::Values => "xlValues",
            Self::Comments => "xlComments",
        }
    }

    pub const fn to_typelib_i32(self) -> i32 {
        match self {
            Self::Formulas => -4123,
            Self::Values => -4163,
            Self::Comments => -4144,
        }
    }

    pub fn from_typelib_i32(code: i32) -> Option<Self> {
        match code {
            -4123 => Some(Self::Formulas),
            -4163 => Some(Self::Values),
            -4144 => Some(Self::Comments),
            _ => None,
        }
    }

    pub fn parse_str(s: &str) -> Result<Self, GridError> {
        let norm = s.trim();
        if norm.eq_ignore_ascii_case("formulas")
            || norm.eq_ignore_ascii_case("xlformulas")
            || norm == "-4123"
        {
            return Ok(Self::Formulas);
        }
        if norm.eq_ignore_ascii_case("values")
            || norm.eq_ignore_ascii_case("xlvalues")
            || norm == "-4163"
        {
            return Ok(Self::Values);
        }
        if norm.eq_ignore_ascii_case("comments")
            || norm.eq_ignore_ascii_case("xlcomments")
            || norm == "-4144"
        {
            return Ok(Self::Comments);
        }
        Err(GridError::InvalidSearchOption(format!(
            "unknown FindLookIn '{s}'"
        )))
    }
}

/// Go To Special target category matching Excel `XlCellType`.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Serialize, Deserialize)]
pub enum XlCellType {
    Constants,
    Blanks,
    Formulas,
    LastCell,
    Visible,
}

impl XlCellType {
    pub const fn as_str(self) -> &'static str {
        match self {
            Self::Constants => "constants",
            Self::Blanks => "blanks",
            Self::Formulas => "formulas",
            Self::LastCell => "last_cell",
            Self::Visible => "visible",
        }
    }

    pub const fn typelib_name(self) -> &'static str {
        match self {
            Self::Constants => "xlCellTypeConstants",
            Self::Blanks => "xlCellTypeBlanks",
            Self::Formulas => "xlCellTypeFormulas",
            Self::LastCell => "xlCellTypeLastCell",
            Self::Visible => "xlCellTypeVisible",
        }
    }

    pub const fn to_typelib_i32(self) -> i32 {
        match self {
            Self::Constants => 2,
            Self::Blanks => 4,
            Self::Formulas => -4123,
            Self::LastCell => 11,
            Self::Visible => 12,
        }
    }

    pub fn from_typelib_i32(code: i32) -> Option<Self> {
        match code {
            2 => Some(Self::Constants),
            4 => Some(Self::Blanks),
            -4123 => Some(Self::Formulas),
            11 => Some(Self::LastCell),
            12 => Some(Self::Visible),
            _ => None,
        }
    }

    pub fn parse_str(s: &str) -> Result<Self, GridError> {
        let norm = s.trim();
        if norm.eq_ignore_ascii_case("constants")
            || norm.eq_ignore_ascii_case("xlcelltypeconstants")
            || norm == "2"
        {
            return Ok(Self::Constants);
        }
        if norm.eq_ignore_ascii_case("blanks")
            || norm.eq_ignore_ascii_case("xlcelltypeblanks")
            || norm == "4"
        {
            return Ok(Self::Blanks);
        }
        if norm.eq_ignore_ascii_case("formulas")
            || norm.eq_ignore_ascii_case("xlcelltypeformulas")
            || norm == "-4123"
        {
            return Ok(Self::Formulas);
        }
        if norm.eq_ignore_ascii_case("last_cell")
            || norm.eq_ignore_ascii_case("lastcell")
            || norm.eq_ignore_ascii_case("xlcelltypelastcell")
            || norm == "11"
        {
            return Ok(Self::LastCell);
        }
        if norm.eq_ignore_ascii_case("visible")
            || norm.eq_ignore_ascii_case("xlcelltypevisible")
            || norm == "12"
        {
            return Ok(Self::Visible);
        }
        Err(GridError::InvalidSearchOption(format!(
            "unknown XlCellType '{s}'"
        )))
    }
}

/// Configuration for sparse worksheet/workbook Find & Replace operations.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct FindOptions {
    pub query: String,
    pub match_case: bool,
    pub match_entire_cell: bool,
    pub look_in: FindLookIn,
    pub by_columns: bool,
    pub whole_workbook: bool,
}

impl Default for FindOptions {
    fn default() -> Self {
        Self {
            query: String::new(),
            match_case: false,
            match_entire_cell: false,
            look_in: FindLookIn::Values,
            by_columns: false,
            whole_workbook: false,
        }
    }
}

/// Single matched cell entry returned by `Workbook::find_cells`.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct FindMatch {
    pub sheet: String,
    pub coord: CellCoord,
    pub display: String,
    pub raw: String,
    pub formula: Option<String>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum PatToken {
    Literal(char),
    AnyOne,
    AnyMany,
}

fn compile_wildcard_pattern(query: &str) -> Vec<PatToken> {
    let mut tokens = Vec::with_capacity(query.len());
    let mut chars = query.chars();
    while let Some(ch) = chars.next() {
        let tok = match ch {
            '~' => match chars.next() {
                Some(escaped) => PatToken::Literal(escaped),
                None => PatToken::Literal('~'),
            },
            '*' => PatToken::AnyMany,
            '?' => PatToken::AnyOne,
            other => PatToken::Literal(other),
        };
        if tok == PatToken::AnyMany && tokens.last() == Some(&PatToken::AnyMany) {
            continue;
        }
        tokens.push(tok);
    }
    tokens
}

#[inline]
fn chars_equal(a: char, b: char, match_case: bool) -> bool {
    if match_case {
        a == b
    } else if a.is_ascii() && b.is_ascii() {
        a.eq_ignore_ascii_case(&b)
    } else {
        a.to_lowercase().eq(b.to_lowercase())
    }
}

fn chars_with_byte_starts(text: &str) -> (Vec<char>, Vec<usize>) {
    let mut chars = Vec::with_capacity(text.len());
    let mut byte_starts = Vec::with_capacity(text.len() + 1);
    for (idx, ch) in text.char_indices() {
        chars.push(ch);
        byte_starts.push(idx);
    }
    byte_starts.push(text.len());
    (chars, byte_starts)
}

fn match_exact_tokens(pat: &[PatToken], chars: &[char], match_case: bool) -> bool {
    let mut ti = 0usize;
    let mut pi = 0usize;
    let mut star_pi: Option<usize> = None;
    let mut match_ti = 0usize;

    while ti < chars.len() {
        if pi < pat.len() {
            match pat[pi] {
                PatToken::Literal(pc) if chars_equal(chars[ti], pc, match_case) => {
                    ti += 1;
                    pi += 1;
                    continue;
                }
                PatToken::AnyOne => {
                    ti += 1;
                    pi += 1;
                    continue;
                }
                PatToken::AnyMany => {
                    star_pi = Some(pi);
                    match_ti = ti;
                    pi += 1;
                    continue;
                }
                _ => {}
            }
        }
        if let Some(sp) = star_pi {
            pi = sp + 1;
            match_ti += 1;
            ti = match_ti;
        } else {
            return false;
        }
    }

    while pi < pat.len() && pat[pi] == PatToken::AnyMany {
        pi += 1;
    }
    pi == pat.len()
}

fn match_longest_from(
    pat: &[PatToken],
    chars: &[char],
    start: usize,
    match_case: bool,
) -> Option<usize> {
    let m = pat.len();
    let mut reach = vec![false; m + 1];
    reach[0] = true;
    for j in 0..m {
        if reach[j] && pat[j] == PatToken::AnyMany {
            reach[j + 1] = true;
        }
    }

    let mut best_end = reach[m].then_some(start);
    let mut next = vec![false; m + 1];

    for (offset, &ch) in chars[start..].iter().enumerate() {
        next.fill(false);
        for j in 0..m {
            if !reach[j] {
                continue;
            }
            match pat[j] {
                PatToken::AnyMany => {
                    next[j] = true;
                }
                PatToken::AnyOne => {
                    next[j + 1] = true;
                }
                PatToken::Literal(pc) if chars_equal(ch, pc, match_case) => {
                    next[j + 1] = true;
                }
                PatToken::Literal(_) => {}
            }
        }
        for j in 0..m {
            if next[j] && pat[j] == PatToken::AnyMany {
                next[j + 1] = true;
            }
        }
        std::mem::swap(&mut reach, &mut next);
        if reach[m] {
            best_end = Some(start + offset + 1);
        }
        if !reach.iter().any(|&b| b) {
            break;
        }
    }

    best_end
}

fn matches_tokens(
    pat: &[PatToken],
    chars: &[char],
    match_case: bool,
    match_entire_cell: bool,
) -> bool {
    if match_entire_cell {
        return match_exact_tokens(pat, chars, match_case);
    }
    if chars.is_empty() {
        return match_exact_tokens(pat, chars, match_case);
    }
    for start in 0..chars.len() {
        if match_longest_from(pat, chars, start, match_case).is_some() {
            return true;
        }
    }
    false
}

/// Tests whether `text` matches an Excel wildcard `query` (`*`, `?`, `~*`, `~?`, `~~`).
pub fn wildcard_matches(
    text: &str,
    query: &str,
    match_case: bool,
    match_entire_cell: bool,
) -> bool {
    if query.is_empty() {
        return false;
    }
    let pat = compile_wildcard_pattern(query);
    let (chars, _) = chars_with_byte_starts(text);
    matches_tokens(&pat, &chars, match_case, match_entire_cell)
}

/// Replaces Excel wildcard matches in `text`, returning `None` if `query` did not match.
pub fn wildcard_replace(
    text: &str,
    query: &str,
    replacement: &str,
    match_case: bool,
    match_entire_cell: bool,
) -> Option<String> {
    if query.is_empty() {
        return None;
    }
    let pat = compile_wildcard_pattern(query);
    let (chars, byte_starts) = chars_with_byte_starts(text);

    if match_entire_cell {
        return match_exact_tokens(&pat, &chars, match_case).then(|| replacement.to_string());
    }
    if chars.is_empty() {
        return match_exact_tokens(&pat, &chars, match_case).then(|| replacement.to_string());
    }

    let mut out = String::with_capacity(text.len());
    let mut last_copied = 0usize;
    let mut pos = 0usize;
    let mut matched = false;

    while pos < chars.len() {
        if let Some(end) = match_longest_from(&pat, &chars, pos, match_case) {
            if end > pos {
                out.push_str(&text[byte_starts[last_copied]..byte_starts[pos]]);
                out.push_str(replacement);
                last_copied = end;
                pos = end;
                matched = true;
                continue;
            }
        }
        pos += 1;
    }

    if !matched {
        return None;
    }
    out.push_str(&text[byte_starts[last_copied]..text.len()]);
    Some(out)
}

fn target_sheet_indices(
    wb: &Workbook,
    active_sheet: &str,
    whole_workbook: bool,
) -> Result<Vec<usize>, GridError> {
    let active_idx = wb
        .sheet_index(active_sheet)
        .ok_or_else(|| GridError::SheetNotFound(active_sheet.to_string()))?;
    if !whole_workbook {
        return Ok(vec![active_idx]);
    }
    let count = wb.sheet_count();
    Ok((0..count)
        .map(|offset| (active_idx + offset) % count)
        .collect())
}

fn is_coord_formula_hidden(wb: &Workbook, ws: &super::sheet::Worksheet, coord: CellCoord) -> bool {
    ws.sheet_protection().is_some_and(|sp| sp.sheet)
        && wb
            .styles()
            .get(ws.effective_style_id(coord))
            .protection
            .hidden
}

fn cell_search_text(
    wb: &Workbook,
    ws: &super::sheet::Worksheet,
    coord: CellCoord,
    rec: &CellRecord,
    look_in: FindLookIn,
) -> Option<String> {
    match look_in {
        FindLookIn::Values => Some(wb.record_display_and_color_at(ws, coord, rec).0),
        FindLookIn::Formulas => {
            if rec.formula.is_some() && is_coord_formula_hidden(wb, ws, coord) {
                None
            } else {
                Some(wb.record_raw(rec))
            }
        }
        FindLookIn::Comments => None,
    }
}

fn compute_replaced_raw(
    wb: &Workbook,
    ws: &super::sheet::Worksheet,
    coord: CellCoord,
    rec: &CellRecord,
    pat: &[PatToken],
    opts: &FindOptions,
    replacement: &str,
) -> Option<String> {
    if opts.look_in == FindLookIn::Comments {
        return None;
    }
    if opts.look_in == FindLookIn::Values && rec.formula.is_some() {
        return None;
    }
    if ws.is_spill_ghost(coord) {
        return None;
    }
    let source = cell_search_text(wb, ws, coord, rec, opts.look_in)?;
    let (chars, byte_starts) = chars_with_byte_starts(&source);

    let next_raw = if opts.match_entire_cell {
        match_exact_tokens(pat, &chars, opts.match_case).then(|| replacement.to_string())?
    } else if chars.is_empty() {
        match_exact_tokens(pat, &chars, opts.match_case).then(|| replacement.to_string())?
    } else {
        let mut out = String::with_capacity(source.len());
        let mut last_copied = 0usize;
        let mut pos = 0usize;
        let mut matched = false;
        while pos < chars.len() {
            if let Some(end) = match_longest_from(pat, &chars, pos, opts.match_case) {
                if end > pos {
                    out.push_str(&source[byte_starts[last_copied]..byte_starts[pos]]);
                    out.push_str(replacement);
                    last_copied = end;
                    pos = end;
                    matched = true;
                    continue;
                }
            }
            pos += 1;
        }
        if !matched {
            return None;
        }
        out.push_str(&source[byte_starts[last_copied]..source.len()]);
        out
    };

    let current_raw = wb.record_raw(rec);
    (next_raw != current_raw).then_some(next_raw)
}

fn clip_special_rect(
    tl: CellCoord,
    br: CellCoord,
    used: Option<((u32, u16), (u32, u16))>,
) -> Option<(CellCoord, CellCoord)> {
    let is_full_row = tl.col == 0 && br.col == MAX_COLS - 1;
    let is_full_col = tl.row == 0 && br.row == MAX_ROWS - 1;
    let area = (br.row - tl.row + 1) as u64 * (br.col - tl.col + 1) as u64;
    if !(is_full_row || is_full_col || area > MAX_SPECIAL_CELLS as u64) {
        return Some((tl, br));
    }
    let ((ur0, uc0), (ur1, uc1)) = used?;
    let r0 = tl.row.max(ur0);
    let r1 = br.row.min(ur1);
    let c0 = tl.col.max(uc0);
    let c1 = br.col.min(uc1);
    if r0 > r1 || c0 > c1 {
        None
    } else {
        Some((
            CellCoord { row: r0, col: c0 },
            CellCoord { row: r1, col: c1 },
        ))
    }
}

fn cell_special_value_bit(val: &super::cell::StoredValue) -> u32 {
    match val {
        super::cell::StoredValue::Number(_) => 1,
        super::cell::StoredValue::SharedText(_) | super::cell::StoredValue::InlineText(_) => 2,
        super::cell::StoredValue::Bool(_) => 4,
        super::cell::StoredValue::Error(_) => 16,
        super::cell::StoredValue::Empty => 0,
    }
}

impl Workbook {
    /// Finds all populated cells matching `opts` using sparse tile iteration (`O(populated cells)`).
    pub fn find_cells(
        &self,
        active_sheet: &str,
        opts: &FindOptions,
    ) -> Result<Vec<FindMatch>, GridError> {
        let sheet_indices = target_sheet_indices(self, active_sheet, opts.whole_workbook)?;
        if opts.query.is_empty() {
            return Ok(Vec::new());
        }

        let pat = compile_wildcard_pattern(&opts.query);
        let mut results = Vec::new();

        if opts.look_in == FindLookIn::Comments {
            for idx in sheet_indices {
                let ws = self.sheet_by_index(idx);
                let sheet_name = ws.name().to_string();
                let mut sheet_matches = Vec::new();

                for (&coord, comment) in ws.comments() {
                    let (chars, _) = chars_with_byte_starts(&comment.text);
                    if matches_tokens(&pat, &chars, opts.match_case, opts.match_entire_cell) {
                        let (display, raw, formula) = match ws.get_record(coord) {
                            Some(rec) => {
                                let hide = rec.formula.is_some()
                                    && is_coord_formula_hidden(self, ws, coord);
                                (
                                    self.record_display_and_color_at(ws, coord, rec).0,
                                    if hide {
                                        String::new()
                                    } else {
                                        self.record_raw(rec)
                                    },
                                    if hide { None } else { rec.formula.clone() },
                                )
                            }
                            None => (String::new(), String::new(), None),
                        };
                        sheet_matches.push(FindMatch {
                            sheet: sheet_name.clone(),
                            coord,
                            display,
                            raw,
                            formula,
                        });
                    }
                }

                if opts.by_columns {
                    sheet_matches.sort_by_key(|m| (m.coord.col, m.coord.row));
                } else {
                    sheet_matches.sort_by_key(|m| (m.coord.row, m.coord.col));
                }
                results.extend(sheet_matches);
            }

            return Ok(results);
        }

        for idx in sheet_indices {
            let ws = self.sheet_by_index(idx);
            let sheet_name = ws.name().to_string();
            let mut sheet_matches = Vec::new();

            let _ = ws.visit_range_non_empty(0, MAX_ROWS - 1, 0, MAX_COLS - 1, |coord, rec| {
                if let Some(haystack) = cell_search_text(self, ws, coord, rec, opts.look_in) {
                    let (chars, _) = chars_with_byte_starts(&haystack);
                    if matches_tokens(&pat, &chars, opts.match_case, opts.match_entire_cell) {
                        let (display, _) = self.record_display_and_color_at(ws, coord, rec);
                        let hide =
                            rec.formula.is_some() && is_coord_formula_hidden(self, ws, coord);
                        let raw = if hide {
                            String::new()
                        } else {
                            self.record_raw(rec)
                        };
                        sheet_matches.push(FindMatch {
                            sheet: sheet_name.clone(),
                            coord,
                            display,
                            raw,
                            formula: if hide { None } else { rec.formula.clone() },
                        });
                    }
                }
                ControlFlow::<()>::Continue(())
            });

            if opts.by_columns {
                sheet_matches.sort_by_key(|m| (m.coord.col, m.coord.row));
            }
            results.extend(sheet_matches);
        }

        Ok(results)
    }

    /// Returns the next matching cell after `from_coord` on `active_sheet` (wrapping around).
    pub fn find_next(
        &self,
        active_sheet: &str,
        from_coord: CellCoord,
        opts: &FindOptions,
    ) -> Result<Option<FindMatch>, GridError> {
        let matches = self.find_cells(active_sheet, opts)?;
        if matches.is_empty() {
            return Ok(None);
        }

        let canonical_active = self.sheet(active_sheet)?.name();
        let after = matches.iter().find(|m| {
            if m.sheet != canonical_active {
                return true;
            }
            if opts.by_columns {
                (m.coord.col, m.coord.row) > (from_coord.col, from_coord.row)
            } else {
                (m.coord.row, m.coord.col) > (from_coord.row, from_coord.col)
            }
        });

        Ok(after.or_else(|| matches.first()).cloned())
    }

    /// Computes an atomic `ReplaceAllCommand` across target sheet(s) plus total modified cell count.
    pub fn prepare_replace_all(
        &self,
        active_sheet: &str,
        opts: &FindOptions,
        replacement: &str,
    ) -> Result<(Option<ReplaceAllCommand>, usize), GridError> {
        let sheet_indices = target_sheet_indices(self, active_sheet, opts.whole_workbook)?;
        if opts.query.is_empty() || opts.look_in == FindLookIn::Comments {
            return Ok((None, 0));
        }

        let pat = compile_wildcard_pattern(&opts.query);
        let mut edits_by_sheet: Vec<(String, Vec<(CellCoord, String)>)> = Vec::new();
        let mut total_count = 0usize;

        for idx in sheet_indices {
            let ws = self.sheet_by_index(idx);
            let mut edits: Vec<(CellCoord, String)> = Vec::new();

            let _ = ws.visit_range_non_empty(0, MAX_ROWS - 1, 0, MAX_COLS - 1, |coord, rec| {
                if let Some(new_raw) =
                    compute_replaced_raw(self, ws, coord, rec, &pat, opts, replacement)
                {
                    edits.push((coord, new_raw));
                }
                ControlFlow::<()>::Continue(())
            });

            if !edits.is_empty() {
                if opts.by_columns {
                    edits.sort_by_key(|(coord, _)| (coord.col, coord.row));
                }
                total_count += edits.len();
                edits_by_sheet.push((ws.name().to_string(), edits));
            }
        }

        if total_count == 0 {
            return Ok((None, 0));
        }
        Ok((Some(ReplaceAllCommand::new(edits_by_sheet)), total_count))
    }

    /// Replaces all matching cells across target sheet(s) directly and runs `eval_if_auto()`.
    pub fn replace_all(
        &mut self,
        active_sheet: &str,
        opts: &FindOptions,
        replacement: &str,
    ) -> Result<usize, GridError> {
        let (cmd_opt, count) = self.prepare_replace_all(active_sheet, opts, replacement)?;
        if let Some(mut cmd) = cmd_opt {
            use crate::commands::Command;
            cmd.execute(self)?;
            self.eval_if_auto();
        }
        Ok(count)
    }

    /// Atomically replaces all matching cells via `history` as ONE undoable `ReplaceAllCommand`.
    pub fn replace_all_with_history(
        &mut self,
        history: &mut CommandHistory,
        active_sheet: &str,
        opts: &FindOptions,
        replacement: &str,
    ) -> Result<usize, GridError> {
        let (cmd_opt, count) = self.prepare_replace_all(active_sheet, opts, replacement)?;
        if let Some(cmd) = cmd_opt {
            history.execute(Box::new(cmd), self)?;
            self.eval_if_auto();
        }
        Ok(count)
    }

    fn plan_replace_one(
        &self,
        sheet: &str,
        coord: CellCoord,
        opts: &FindOptions,
        replacement: &str,
    ) -> Result<Option<(String, String)>, GridError> {
        let ws = self.sheet(sheet)?;
        if opts.query.is_empty() || opts.look_in == FindLookIn::Comments {
            return Ok(None);
        }
        let Some(rec) = ws.get_record(coord).filter(|r| r.has_content()) else {
            return Ok(None);
        };
        let pat = compile_wildcard_pattern(&opts.query);
        let Some(new_raw) = compute_replaced_raw(self, ws, coord, rec, &pat, opts, replacement)
        else {
            return Ok(None);
        };
        Ok(Some((ws.name().to_string(), new_raw)))
    }

    /// Replaces a single cell at `(sheet, coord)` if it matches `opts`, preserving `style_id`.
    pub fn replace_one(
        &mut self,
        sheet: &str,
        coord: CellCoord,
        opts: &FindOptions,
        replacement: &str,
    ) -> Result<bool, GridError> {
        let Some((canonical, new_raw)) = self.plan_replace_one(sheet, coord, opts, replacement)?
        else {
            return Ok(false);
        };
        use crate::commands::Command;
        let mut cmd = SetRangeCommand::single(canonical, coord, new_raw);
        cmd.execute(self)?;
        self.eval_if_auto();
        Ok(true)
    }

    /// Replaces a single cell at `(sheet, coord)` via `history` if it matches `opts`.
    pub fn replace_one_with_history(
        &mut self,
        history: &mut CommandHistory,
        sheet: &str,
        coord: CellCoord,
        opts: &FindOptions,
        replacement: &str,
    ) -> Result<bool, GridError> {
        let Some((canonical, new_raw)) = self.plan_replace_one(sheet, coord, opts, replacement)?
        else {
            return Ok(false);
        };
        history.execute(
            Box::new(SetRangeCommand::single(canonical, coord, new_raw)),
            self,
        )?;
        self.eval_if_auto();
        Ok(true)
    }

    /// Locates cells matching `cell_type` within `ranges` (or `used_range` when `None`).
    pub fn go_to_special(
        &self,
        sheet: &str,
        ranges: Option<&[(CellCoord, CellCoord)]>,
        cell_type: XlCellType,
    ) -> Result<Vec<CellCoord>, GridError> {
        self.go_to_special_filtered(sheet, ranges, cell_type, None)
    }

    /// Locates cells matching `cell_type` and optional Excel `XlSpecialCellsValue` bitmask
    /// (`1 = Numbers`, `2 = TextValues`, `4 = Logical`, `16 = Errors`).
    pub fn go_to_special_filtered(
        &self,
        sheet: &str,
        ranges: Option<&[(CellCoord, CellCoord)]>,
        cell_type: XlCellType,
        value_mask: Option<u32>,
    ) -> Result<Vec<CellCoord>, GridError> {
        let ws = self.sheet(sheet)?;
        let used = ws.used_range();

        if cell_type == XlCellType::LastCell {
            let coord = match used {
                Some((_, (r, c))) => CellCoord { row: r, col: c },
                None => CellCoord { row: 0, col: 0 },
            };
            return Ok(vec![coord]);
        }

        let target_rects: Vec<(CellCoord, CellCoord)> = match ranges {
            None => match used {
                Some(((r0, c0), (r1, c1))) => {
                    vec![(
                        CellCoord { row: r0, col: c0 },
                        CellCoord { row: r1, col: c1 },
                    )]
                }
                None => return Ok(Vec::new()),
            },
            Some([]) => return Ok(Vec::new()),
            Some(list) => list
                .iter()
                .map(|&(a, b)| {
                    (
                        CellCoord {
                            row: a.row.min(b.row),
                            col: a.col.min(b.col),
                        },
                        CellCoord {
                            row: a.row.max(b.row),
                            col: a.col.max(b.col),
                        },
                    )
                })
                .collect(),
        };

        let mut seen = HashSet::new();
        let mut out = Vec::new();

        match cell_type {
            XlCellType::Constants | XlCellType::Formulas => {
                let want_formula = cell_type == XlCellType::Formulas;
                for (tl, br) in target_rects {
                    let _ =
                        ws.visit_range_non_empty(tl.row, br.row, tl.col, br.col, |coord, rec| {
                            let kind_ok = if want_formula {
                                rec.formula.is_some()
                            } else {
                                rec.formula.is_none() && !ws.is_spill_ghost(coord)
                            };
                            let val_ok = match value_mask {
                                Some(mask) => (cell_special_value_bit(&rec.value) & mask) != 0,
                                None => true,
                            };
                            if kind_ok && val_ok && seen.insert(coord) {
                                out.push(coord);
                            }
                            ControlFlow::<()>::Continue(())
                        });
                }
            }
            XlCellType::Blanks => {
                'rects: for (tl, br) in target_rects {
                    let Some((ctl, cbr)) = clip_special_rect(tl, br, used) else {
                        continue;
                    };
                    let mut populated = HashSet::new();
                    let _ =
                        ws.visit_range_non_empty(ctl.row, cbr.row, ctl.col, cbr.col, |coord, _| {
                            populated.insert(coord);
                            ControlFlow::<()>::Continue(())
                        });
                    for r in ctl.row..=cbr.row {
                        for c in ctl.col..=cbr.col {
                            let coord = CellCoord { row: r, col: c };
                            if !populated.contains(&coord) && seen.insert(coord) {
                                out.push(coord);
                                if out.len() >= MAX_SPECIAL_CELLS {
                                    break 'rects;
                                }
                            }
                        }
                    }
                }
            }
            XlCellType::Visible => {
                'rects: for (tl, br) in target_rects {
                    let Some((ctl, cbr)) = clip_special_rect(tl, br, used) else {
                        continue;
                    };
                    for r in ctl.row..=cbr.row {
                        if ws.is_row_hidden(r).unwrap_or(false) {
                            continue;
                        }
                        for c in ctl.col..=cbr.col {
                            if ws.is_col_hidden(c).unwrap_or(false) {
                                continue;
                            }
                            let coord = CellCoord { row: r, col: c };
                            if seen.insert(coord) {
                                out.push(coord);
                                if out.len() >= MAX_SPECIAL_CELLS {
                                    break 'rects;
                                }
                            }
                        }
                    }
                }
            }
            XlCellType::LastCell => unreachable!(),
        }

        out.sort_unstable();
        Ok(out)
    }
}
