use crate::grid::{col_to_letters, letters_to_col, ExcelError};
use crate::{MAX_COLS, MAX_ROWS};

use super::ast::{
    BinaryOp, Expr, PostfixOp, R1C1Axis as AstR1C1Axis, R1C1Coord, RefCoord, SheetRefTarget,
    StructuredRefSection, StructuredRefSpec, UnaryOp,
};
use super::lexer::{tokenize, Span, Token, TokenKind};
use super::FormulaError;

/// Parses an Excel formula string (with or without leading `=`) into an AST `Expr`.
///
/// P46-T02 (`EXCEL.EXE 20468` `0x010cb09b`, `0x02dd4404`, `0x017ecf11`, `0x017ecd92`, `0x00bc00f9`,
/// `ev_b103cedbf33ed8230d711a29ab05b8cf36765c514e507122352f6e8f0af0222f`,
/// `ev_fbb2476865f35f2038683667b8fa990ce51d1a651ea73685fb62ec4114940dc4`,
/// `ev_57d898548762c1e375ed9053b54e46cdd32f5545238ebfcd17041180b3fb736a`,
/// `ev_c2643ec63a453e690ebdb52493d2b609527ebf704d0bb1bf054acdb62a19a932`,
/// `ev_38af7ac111f490d8abcb3dc8891eec44f5c4854cfbdd6715a6e9fd7701b6c3af`):
/// Excel parses A1 mode first (`r1c1_fallback = false`); if a `LET`/`LAMBDA` parameter collides
/// with an A1 cell reference (`a1`, `u46`, `p46`, `xfd1048576`), COM `Range.Formula` retries
/// parsing the formula in R1C1 fallback mode (`r1c1_fallback = true`).
pub fn parse_formula(input: &str) -> Result<Expr, FormulaError> {
    parse_formula_with_ooxml_mode(input, false)
}

/// Parses an OOXML `<f>` / `<definedName>` formula string (`ooxml_mode = true`),
/// where `_xlpm.` parameter/variable prefixes are stripped per `EXCEL.EXE 20468`
/// `0x010caea8` -> `0x010cb09b` (`cmp dword ptr [ebp + 0x20], 1`,
/// `ev_1485b2de5a94cb59aeb9102a2dfca8c8692122da0f18e9a69a5792cde54a641b`).
pub fn parse_ooxml_formula(input: &str) -> Result<Expr, FormulaError> {
    parse_formula_with_ooxml_mode(input, true)
}

/// Strips OOXML-only `_xlpm.` prefixes from identifier tokens and rewrites OOXML-internal
/// `_xlfn.ANCHORARRAY(arg)` calls to `arg#` and `_xlfn.SINGLE(arg)` to `@arg` when loading `.xlsx` `<f>` or `<definedName>` text
/// into workbook storage (`ooxml_mode = true`), leaving string literals, quoted sheet names,
/// and structured-reference brackets untouched.
pub fn normalize_ooxml_xlpm_formula(raw: &str) -> String {
    let has_xlpm = raw
        .as_bytes()
        .windows(6)
        .any(|w| w.eq_ignore_ascii_case(b"_xlpm."));
    let has_anchor = raw
        .as_bytes()
        .windows(11)
        .any(|w| w.eq_ignore_ascii_case(b"anchorarray"))
        || raw
            .as_bytes()
            .windows(12)
            .any(|w| w.eq_ignore_ascii_case(b"_xlfn.single"));
    if !has_xlpm && !has_anchor {
        return raw.to_string();
    }
    let trimmed = raw.trim_start();
    let has_eq = trimmed.starts_with('=');
    let body = if has_eq { &trimmed[1..] } else { raw };
    let mut cur_body = body.to_string();
    if has_xlpm {
        if let Ok(tokens) = tokenize(&cur_body) {
            let mut edits: Vec<(usize, usize, String)> = Vec::new();
            for tok in &tokens {
                if let TokenKind::Ident(ident) = &tok.kind {
                    if ident.len() > 6
                        && ident.is_char_boundary(6)
                        && ident[..6].eq_ignore_ascii_case("_xlpm.")
                    {
                        edits.push((tok.span.start, tok.span.end, ident[6..].to_string()));
                    }
                }
            }
            if !edits.is_empty() {
                cur_body = apply_span_edits_raw(&cur_body, edits, false);
            }
        }
    }
    if has_anchor {
        while let Ok(tokens) = tokenize(&cur_body) {
            let mut anchor_edit: Option<(usize, usize, String)> = None;
            for (idx, tok) in tokens.iter().enumerate() {
                let TokenKind::Ident(ident) = &tok.kind else {
                    continue;
                };
                let is_single = match normalize_call_name(ident, true).as_str() {
                    "ANCHORARRAY" => false,
                    "SINGLE" => true,
                    _ => continue,
                };
                let prev_is_bang = (0..idx)
                    .rev()
                    .find(|&k| !matches!(tokens[k].kind, TokenKind::Whitespace))
                    .is_some_and(|k| matches!(tokens[k].kind, TokenKind::Bang));
                if prev_is_bang {
                    continue;
                }
                let Some(lp_idx) = next_non_ws(&tokens, idx + 1) else {
                    continue;
                };
                if !matches!(tokens[lp_idx].kind, TokenKind::LParen) {
                    continue;
                }
                let mut depth = 1usize;
                let mut rp_idx: Option<usize> = None;
                let mut has_top_comma = false;
                for (k, tk) in tokens.iter().enumerate().skip(lp_idx + 1) {
                    match tk.kind {
                        TokenKind::LParen => depth += 1,
                        TokenKind::RParen => {
                            depth -= 1;
                            if depth == 0 {
                                rp_idx = Some(k);
                                break;
                            }
                        }
                        TokenKind::Comma if depth == 1 => {
                            has_top_comma = true;
                        }
                        _ => {}
                    }
                }
                if let Some(rp) = rp_idx.filter(|_| !has_top_comma) {
                    let inner = cur_body[tokens[lp_idx].span.end..tokens[rp].span.start].trim();
                    if !inner.is_empty() {
                        let non_ws_count = tokens[(lp_idx + 1)..rp]
                            .iter()
                            .filter(|t| !matches!(t.kind, TokenKind::Whitespace))
                            .count();
                        let repl = if is_single {
                            if crate::formula::array_class::is_single_operand(inner) {
                                format!("@{inner}")
                            } else {
                                format!("@({inner})")
                            }
                        } else if non_ws_count <= 3 && !inner.contains(':') {
                            format!("{inner}#")
                        } else {
                            format!("({inner})#")
                        };
                        anchor_edit = Some((tok.span.start, tokens[rp].span.end, repl));
                        break;
                    }
                }
            }
            if let Some(ed) = anchor_edit {
                cur_body = apply_span_edits_raw(&cur_body, vec![ed], false);
            } else {
                break;
            }
        }
    }
    if has_eq {
        format!("={cur_body}")
    } else {
        cur_body
    }
}

/// P48-T04 (`EXCEL.EXE 20468` `0x0147fa2f`,
/// `ev_9abd8cf7ea048767ea4811aa52dbf78c33961955384b96be904db6f7e2fab5df`):
/// Decompiles a formula that entered R1C1 fallback (`Pass 1 -> LetA1ParamCollision`, `Pass 2 -> Ok`)
/// into its A1 display string anchored at `(anchor_row0, anchor_col0)`, preserving normal A1 formulas
/// verbatim (with leading `'='`).
pub fn decompile_r1c1_fallback_to_a1(formula: &str, anchor_row0: u32, anchor_col0: u16) -> String {
    let trimmed = formula.trim_start();
    let body = trimmed.strip_prefix('=').unwrap_or(trimmed);
    let fallback_verbatim = || {
        if formula.starts_with('=') {
            formula.to_string()
        } else {
            format!("={formula}")
        }
    };
    if body.trim().is_empty() {
        return fallback_verbatim();
    }
    let Ok(tokens) = tokenize(body) else {
        return fallback_verbatim();
    };
    let r1c1_mode = matches!(
        parse_formula_tokens(&tokens, false, false),
        Err(FormulaError::LetA1ParamCollision(_))
    );
    let mut parser =
        Parser::new_with_decompile(&tokens, r1c1_mode, false, Some((anchor_row0, anchor_col0)));
    let Ok(_) = parser.parse_expr(0) else {
        return fallback_verbatim();
    };
    parser.skip_ws();
    if !parser.is_eof() || parser.decompile_edits.is_empty() {
        return fallback_verbatim();
    }
    apply_span_edits_raw(body, parser.decompile_edits, true)
}

fn parse_formula_with_ooxml_mode(input: &str, ooxml_mode: bool) -> Result<Expr, FormulaError> {
    let trimmed = input.trim_start();
    let body = trimmed.strip_prefix('=').unwrap_or(trimmed);
    if body.trim().is_empty() {
        return Err(FormulaError::EmptyFormula);
    }
    let tokens = tokenize(body)?;
    match parse_formula_tokens(&tokens, false, ooxml_mode) {
        Err(FormulaError::LetA1ParamCollision(_)) => {
            parse_formula_tokens(&tokens, true, ooxml_mode)
        }
        other => other,
    }
}

fn parse_formula_tokens(
    tokens: &[Token],
    r1c1_fallback: bool,
    ooxml_mode: bool,
) -> Result<Expr, FormulaError> {
    let mut parser = Parser::new_with_mode(tokens, r1c1_fallback, ooxml_mode);
    let expr = parser.parse_expr(0)?;
    parser.skip_ws();
    if !parser.is_eof() {
        return Err(FormulaError::UnexpectedToken(format!(
            "{:?}",
            parser.peek().map(|t| &t.kind)
        )));
    }
    Ok(expr)
}

/// Parses a Defined Name formula or range union (supporting unparenthesized `,` area lists
/// such as `_xlnm.Print_Area` and `_xlnm.Print_Titles`).
pub fn parse_defined_name_formula(input: &str) -> Result<Expr, FormulaError> {
    let trimmed = input.trim_start();
    let body = trimmed.strip_prefix('=').unwrap_or(trimmed);
    if body.trim().is_empty() {
        return Err(FormulaError::EmptyFormula);
    }
    let tokens = tokenize(body)?;
    match parse_defined_name_tokens(&tokens, false) {
        Err(FormulaError::LetA1ParamCollision(_)) => parse_defined_name_tokens(&tokens, true),
        other => other,
    }
}

fn parse_defined_name_tokens(tokens: &[Token], r1c1_fallback: bool) -> Result<Expr, FormulaError> {
    let mut parser = Parser::new_with_mode(tokens, r1c1_fallback, false);
    let first = parser.parse_expr(0)?;
    parser.skip_ws();
    let expr = if matches!(parser.peek().map(|t| &t.kind), Some(TokenKind::Comma)) {
        let mut items = vec![first];
        while matches!(parser.peek().map(|t| &t.kind), Some(TokenKind::Comma)) {
            parser.pos += 1;
            items.push(parser.parse_expr(0)?);
            parser.skip_ws();
        }
        Expr::Union(items)
    } else {
        first
    };
    parser.skip_ws();
    if !parser.is_eof() {
        return Err(FormulaError::UnexpectedToken(format!(
            "{:?}",
            parser.peek().map(|t| &t.kind)
        )));
    }
    Ok(expr)
}

#[derive(Debug, Clone, Copy)]
struct ShiftTargetCtx<'a> {
    formula_sheet: &'a str,
    target_sheet: &'a str,
    del_start: Option<u32>,
    band: Option<(u32, u32)>,
}

/// Which references a structural shift changes.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct ShiftScope {
    /// First row or column taken away when something is deleted.
    pub del_start: Option<u32>,
    /// Only these columns (rows, when cells go sideways) are shifted. A reference follows when all
    /// of it lies in there, as in Excel.
    pub band: Option<(u32, u32)>,
}

impl From<Option<u32>> for ShiftScope {
    fn from(del_start: Option<u32>) -> Self {
        Self {
            del_start,
            band: None,
        }
    }
}

#[derive(Debug, Clone, Copy, Default)]
struct ShiftAxisOpts<'a> {
    min_row: Option<u32>,
    force_abs_rows: bool,
    min_col: Option<u16>,
    force_abs_cols: bool,
    target: Option<ShiftTargetCtx<'a>>,
}

/// Shifts relative A1/row/col references in `formula` by `(dr, dc)` rows/columns,
/// preserving `$` absolute anchors and replacing out-of-bounds references with `#REF!`.
pub fn shift_formula(formula: &str, dr: i32, dc: i32) -> String {
    shift_formula_impl(formula, dr, dc, ShiftAxisOpts::default())
}

/// Shifts local-sheet A1/row references whose 0-based row `>= min_row` by `dr` rows
/// (used when inserting or removing rows structurally on a sheet).
pub fn shift_formula_rows_ge(formula: &str, min_row: u32, dr: i32) -> String {
    if dr == 0 {
        return formula.to_string();
    }
    shift_formula_impl(
        formula,
        dr,
        0,
        ShiftAxisOpts {
            min_row: Some(min_row),
            force_abs_rows: true,
            ..ShiftAxisOpts::default()
        },
    )
}

/// Shifts local-sheet A1/column references whose 0-based col `>= min_col` by `dc` columns
/// (used when inserting or removing columns structurally on a sheet).
pub fn shift_formula_cols_ge(formula: &str, min_col: u16, dc: i32) -> String {
    if dc == 0 {
        return formula.to_string();
    }
    shift_formula_impl(
        formula,
        0,
        dc,
        ShiftAxisOpts {
            min_col: Some(min_col),
            force_abs_cols: true,
            ..ShiftAxisOpts::default()
        },
    )
}

/// Shifts references targeting `target_sheet` (including explicit `Sheet!` qualifiers on any sheet)
/// across structural row/column insert (`delta > 0`) or delete (`delta < 0`, `del_start = Some(start + delta)`),
/// turning deleted cell or whole-deleted-range references into `#REF!` and shrinking partial deleted ranges.
pub fn shift_formula_structural(
    formula: &str,
    formula_sheet: &str,
    target_sheet: &str,
    min_row: Option<u32>,
    min_col: Option<u16>,
    delta: i32,
    scope: impl Into<ShiftScope>,
) -> String {
    if delta == 0 {
        return formula.to_string();
    }
    let ShiftScope { del_start, band } = scope.into();
    let (dr, dc) = if min_row.is_some() {
        (delta, 0)
    } else if min_col.is_some() {
        (0, delta)
    } else {
        return formula.to_string();
    };
    shift_formula_impl(
        formula,
        dr,
        dc,
        ShiftAxisOpts {
            min_row,
            force_abs_rows: min_row.is_some(),
            min_col,
            force_abs_cols: min_col.is_some(),
            target: Some(ShiftTargetCtx {
                formula_sheet,
                target_sheet,
                del_start,
                band,
            }),
        },
    )
}

fn single_sheet_name_from_token(body: &str, tok: &Token) -> Option<String> {
    match &tok.kind {
        TokenKind::Ident(s) | TokenKind::QuotedIdent(s) => Some(s.clone()),
        TokenKind::Number {
            is_plain_int: true, ..
        } => Some(body[tok.span.start..tok.span.end].to_string()),
        _ => None,
    }
}

fn shift_row_with_opts(
    row: u32,
    abs: bool,
    dr: i32,
    min_row: Option<u32>,
    force_abs: bool,
    del_start: Option<u32>,
) -> Option<u32> {
    if let Some(mr) = min_row {
        if let Some(ds) = del_start.filter(|_| dr < 0) {
            if row < ds {
                return Some(row);
            }
            if row < mr {
                return None;
            }
        } else if row < mr {
            return Some(row);
        }
    }
    shift_row(row, if force_abs { false } else { abs }, dr)
}

fn shift_col_with_opts(
    col: u16,
    abs: bool,
    dc: i32,
    min_col: Option<u16>,
    force_abs: bool,
    del_start: Option<u32>,
) -> Option<u16> {
    if let Some(mc) = min_col {
        if let Some(ds) = del_start.filter(|_| dc < 0) {
            if (col as u32) < ds {
                return Some(col);
            }
            if col < mc {
                return None;
            }
        } else if col < mc {
            return Some(col);
        }
    }
    shift_col(col, if force_abs { false } else { abs }, dc)
}

#[derive(Clone, Copy)]
struct AxisShiftSpec {
    a1: u32,
    a2: u32,
    abs1: bool,
    abs2: bool,
    min_idx: Option<u32>,
    delta: i32,
    force_abs: bool,
    del_start: Option<u32>,
    max_extent: u32,
}

fn shift_range_axis_u32(spec: AxisShiftSpec) -> Option<(u32, u32)> {
    let AxisShiftSpec {
        a1,
        a2,
        abs1,
        abs2,
        min_idx,
        delta,
        force_abs,
        del_start,
        max_extent,
    } = spec;
    let shift_single = |v: u32, abs: bool| -> Option<u32> {
        if let Some(mr) = min_idx {
            if v < mr {
                return Some(v);
            }
        }
        let eff_abs = if force_abs { false } else { abs };
        if eff_abs {
            return Some(v);
        }
        let next = v as i64 + delta as i64;
        if next < 0 || next >= max_extent as i64 {
            None
        } else {
            Some(next as u32)
        }
    };
    if let (Some(mr), Some(ds)) = (min_idx, del_start.filter(|_| delta < 0)) {
        let lo = a1.min(a2);
        let hi = a1.max(a2);
        if lo >= ds && hi < mr {
            return None;
        }
        let nlo = if lo >= mr {
            shift_single(lo, abs1)?
        } else if lo >= ds {
            ds
        } else {
            lo
        };
        let nhi = if hi >= mr {
            shift_single(hi, abs2)?
        } else if hi >= ds {
            ds.saturating_sub(1)
        } else {
            hi
        };
        return Some(if a1 <= a2 { (nlo, nhi) } else { (nhi, nlo) });
    }
    Some((shift_single(a1, abs1)?, shift_single(a2, abs2)?))
}

/// True when the reference lies in the columns (or rows) whose cells are shifted.
fn is_in_band(c1: RefCoord, c2: RefCoord, opts: ShiftAxisOpts<'_>) -> bool {
    let Some((lo, hi)) = opts.target.and_then(|t| t.band) else {
        return true;
    };
    let across = |c: RefCoord| {
        if opts.min_row.is_some() {
            c.col as u32
        } else {
            c.row
        }
    };
    (lo..=hi).contains(&across(c1)) && (lo..=hi).contains(&across(c2))
}

fn shift_ref_coord_with_opts(
    coord: RefCoord,
    dr: i32,
    dc: i32,
    opts: ShiftAxisOpts<'_>,
) -> Option<RefCoord> {
    if !is_in_band(coord, coord, opts) {
        return Some(coord);
    }
    let del_row = if opts.min_row.is_some() {
        opts.target.and_then(|t| t.del_start)
    } else {
        None
    };
    let del_col = if opts.min_col.is_some() {
        opts.target.and_then(|t| t.del_start)
    } else {
        None
    };
    let row = shift_row_with_opts(
        coord.row,
        coord.abs_row,
        dr,
        opts.min_row,
        opts.force_abs_rows,
        del_row,
    )?;
    let col = shift_col_with_opts(
        coord.col,
        coord.abs_col,
        dc,
        opts.min_col,
        opts.force_abs_cols,
        del_col,
    )?;
    Some(RefCoord {
        row,
        col,
        abs_row: coord.abs_row,
        abs_col: coord.abs_col,
    })
}

fn shift_range_coords_with_opts(
    c1: RefCoord,
    c2: RefCoord,
    dr: i32,
    dc: i32,
    opts: ShiftAxisOpts<'_>,
) -> Option<(RefCoord, RefCoord)> {
    if !is_in_band(c1, c2, opts) {
        return Some((c1, c2));
    }
    let del_row = if opts.min_row.is_some() {
        opts.target.and_then(|t| t.del_start)
    } else {
        None
    };
    let del_col = if opts.min_col.is_some() {
        opts.target.and_then(|t| t.del_start)
    } else {
        None
    };
    let (r1, r2) = shift_range_axis_u32(AxisShiftSpec {
        a1: c1.row,
        a2: c2.row,
        abs1: c1.abs_row,
        abs2: c2.abs_row,
        min_idx: opts.min_row,
        delta: dr,
        force_abs: opts.force_abs_rows,
        del_start: del_row,
        max_extent: MAX_ROWS,
    })?;
    let (k1, k2) = shift_range_axis_u32(AxisShiftSpec {
        a1: c1.col as u32,
        a2: c2.col as u32,
        abs1: c1.abs_col,
        abs2: c2.abs_col,
        min_idx: opts.min_col.map(u32::from),
        delta: dc,
        force_abs: opts.force_abs_cols,
        del_start: del_col,
        max_extent: MAX_COLS as u32,
    })?;
    Some((
        RefCoord {
            row: r1,
            col: k1 as u16,
            abs_row: c1.abs_row,
            abs_col: c1.abs_col,
        },
        RefCoord {
            row: r2,
            col: k2 as u16,
            abs_row: c2.abs_row,
            abs_col: c2.abs_col,
        },
    ))
}

fn shift_formula_impl(formula: &str, dr: i32, dc: i32, opts: ShiftAxisOpts<'_>) -> String {
    if !formula.starts_with('=') {
        return formula.to_string();
    }
    let body = &formula[1..];
    let Ok(tokens) = tokenize(body) else {
        return formula.to_string();
    };

    let mut edits: Vec<(usize, usize, String)> = Vec::new();
    let mut idx = 0usize;
    let n = tokens.len();

    while idx < n {
        let prefix_start = tokens[idx].span.start;
        let mut ref_idx = idx;
        let mut has_sheet_prefix = false;
        let mut is_single_sheet_prefix = false;

        if idx + 2 < n
            && matches!(tokens[idx].kind, TokenKind::BracketGroup(_))
            && is_sheet_name_token(&tokens[idx + 1].kind)
            && matches!(tokens[idx + 2].kind, TokenKind::Bang)
        {
            if opts.target.is_some() || opts.min_row.is_some() || opts.min_col.is_some() {
                let after = next_non_ws(&tokens, idx + 3).unwrap_or(idx + 3);
                idx = if let Some((_, rhs_idx)) = match_colon_pair(&tokens, after) {
                    (rhs_idx + 1).min(n)
                } else {
                    (after + 1).min(n)
                };
            } else {
                idx += 3;
            }
            continue;
        }

        if let Some(after_sheet) = match_sheet_prefix(&tokens, idx) {
            has_sheet_prefix = true;
            is_single_sheet_prefix = after_sheet == idx + 2;
            ref_idx = after_sheet;
        }

        if ref_idx >= n {
            idx += 1;
            continue;
        }

        // Case 1: Function call `NAME(` or structured table ref `Table[...]` -> never shift
        if !has_sheet_prefix
            && matches!(tokens[ref_idx].kind, TokenKind::Ident(_))
            && next_non_ws(&tokens, ref_idx + 1)
                .is_some_and(|j| matches!(tokens[j].kind, TokenKind::LParen))
        {
            idx = ref_idx + 1;
            continue;
        }
        if matches!(tokens[ref_idx].kind, TokenKind::Ident(_))
            && matches!(
                tokens.get(ref_idx + 1).map(|t| &t.kind),
                Some(TokenKind::BracketGroup(_))
            )
        {
            idx = ref_idx + 2;
            continue;
        }

        let targets_sheet = if let Some(ctx) = opts.target {
            if has_sheet_prefix {
                is_single_sheet_prefix
                    && single_sheet_name_from_token(body, &tokens[idx])
                        .is_some_and(|s| s.eq_ignore_ascii_case(ctx.target_sheet))
            } else {
                ctx.formula_sheet.eq_ignore_ascii_case(ctx.target_sheet)
            }
        } else {
            !(has_sheet_prefix && (opts.min_row.is_some() || opts.min_col.is_some()))
        };

        if !targets_sheet {
            let mut skip_to = ref_idx + 1;
            if let Some((_, mut rhs_idx)) = match_colon_pair(&tokens, ref_idx) {
                if let Some(after_rhs_sheet) = match_sheet_prefix(&tokens, rhs_idx) {
                    rhs_idx = after_rhs_sheet;
                }
                if matches!(
                    tokens.get(rhs_idx + 1).map(|t| &t.kind),
                    Some(TokenKind::BracketGroup(_))
                ) {
                    rhs_idx += 1;
                }
                if let Some(hash_idx) = next_non_ws(&tokens, rhs_idx + 1)
                    .filter(|&j| matches!(tokens[j].kind, TokenKind::Hash))
                {
                    rhs_idx = hash_idx;
                }
                skip_to = rhs_idx + 1;
            } else if let Some(hash_idx) = next_non_ws(&tokens, ref_idx + 1)
                .filter(|&j| matches!(tokens[j].kind, TokenKind::Hash))
            {
                skip_to = hash_idx + 1;
            }
            idx = skip_to;
            continue;
        }

        // Case 2: Range `<ref1> : <ref2>` (CellRef:CellRef, Col:Col, or Row:Row)
        if let Some((_, rhs_raw_idx)) = match_colon_pair(&tokens, ref_idx) {
            let mut rhs_idx = rhs_raw_idx;
            let mut rhs_prefix_ok = true;
            if let Some(after_rhs_sheet) = match_sheet_prefix(&tokens, rhs_raw_idx) {
                rhs_idx = after_rhs_sheet;
                rhs_prefix_ok = if let Some(ctx) = opts.target {
                    has_sheet_prefix
                        && after_rhs_sheet == rhs_raw_idx + 2
                        && single_sheet_name_from_token(body, &tokens[rhs_raw_idx])
                            .is_some_and(|s| s.eq_ignore_ascii_case(ctx.target_sheet))
                } else {
                    !has_sheet_prefix && (opts.min_row.is_none() && opts.min_col.is_none())
                };
            }
            if rhs_idx >= n || !rhs_prefix_ok {
                let mut skip_to = rhs_idx.min(n - 1) + 1;
                if let Some(hash_idx) = next_non_ws(&tokens, rhs_idx + 1)
                    .filter(|&j| matches!(tokens[j].kind, TokenKind::Hash))
                {
                    skip_to = hash_idx + 1;
                }
                idx = skip_to;
                continue;
            }

            let del_row = if opts.min_row.is_some() {
                opts.target.and_then(|t| t.del_start)
            } else {
                None
            };
            let del_col = if opts.min_col.is_some() {
                opts.target.and_then(|t| t.del_start)
            } else {
                None
            };

            if let (Some(c1), Some(c2)) = (
                parse_ref_coord_from_token(&tokens[ref_idx]),
                parse_ref_coord_from_token(&tokens[rhs_idx]),
            ) {
                let replace_start = if has_sheet_prefix {
                    prefix_start
                } else {
                    tokens[ref_idx].span.start
                };
                match shift_range_coords_with_opts(c1, c2, dr, dc, opts) {
                    Some((n1, n2)) => {
                        edits.push((
                            tokens[ref_idx].span.start,
                            tokens[ref_idx].span.end,
                            format_ref_coord(n1),
                        ));
                        edits.push((
                            tokens[rhs_idx].span.start,
                            tokens[rhs_idx].span.end,
                            format_ref_coord(n2),
                        ));
                        idx = rhs_idx + 1;
                    }
                    None => {
                        if let Some(hash_idx) = next_non_ws(&tokens, rhs_idx + 1)
                            .filter(|&j| matches!(tokens[j].kind, TokenKind::Hash))
                        {
                            edits.push((
                                replace_start,
                                tokens[hash_idx].span.end,
                                "#REF!".to_string(),
                            ));
                            idx = hash_idx + 1;
                        } else {
                            edits.push((
                                replace_start,
                                tokens[rhs_idx].span.end,
                                "#REF!".to_string(),
                            ));
                            idx = rhs_idx + 1;
                        }
                    }
                }
                continue;
            }

            if let (Some((col1, abs1)), Some((col2, abs2))) = (
                parse_col_token(&tokens[ref_idx]),
                parse_col_token(&tokens[rhs_idx]),
            ) {
                if opts.target.is_some_and(|t| t.band.is_some()) {
                    idx = rhs_idx + 1;
                    continue;
                }
                // Ensure rhs isn't followed by `(` or `!`
                let rhs_next = next_non_ws(&tokens, rhs_idx + 1);
                let rhs_is_plain = !rhs_next
                    .is_some_and(|j| matches!(tokens[j].kind, TokenKind::LParen | TokenKind::Bang));
                if rhs_is_plain {
                    let replace_start = if has_sheet_prefix {
                        prefix_start
                    } else {
                        tokens[ref_idx].span.start
                    };
                    match shift_range_axis_u32(AxisShiftSpec {
                        a1: col1 as u32,
                        a2: col2 as u32,
                        abs1,
                        abs2,
                        min_idx: opts.min_col.map(u32::from),
                        delta: dc,
                        force_abs: opts.force_abs_cols,
                        del_start: del_col,
                        max_extent: MAX_COLS as u32,
                    }) {
                        Some((nc1, nc2)) => {
                            edits.push((
                                tokens[ref_idx].span.start,
                                tokens[ref_idx].span.end,
                                format_col(nc1 as u16, abs1),
                            ));
                            edits.push((
                                tokens[rhs_idx].span.start,
                                tokens[rhs_idx].span.end,
                                format_col(nc2 as u16, abs2),
                            ));
                            idx = rhs_idx + 1;
                        }
                        None => {
                            if let Some(hash_idx) =
                                rhs_next.filter(|&j| matches!(tokens[j].kind, TokenKind::Hash))
                            {
                                edits.push((
                                    replace_start,
                                    tokens[hash_idx].span.end,
                                    "#REF!".to_string(),
                                ));
                                idx = hash_idx + 1;
                            } else {
                                edits.push((
                                    replace_start,
                                    tokens[rhs_idx].span.end,
                                    "#REF!".to_string(),
                                ));
                                idx = rhs_idx + 1;
                            }
                        }
                    }
                    continue;
                }
            }

            if let (Some((row1, abs1)), Some((row2, abs2))) = (
                parse_row_token(&tokens[ref_idx]),
                parse_row_token(&tokens[rhs_idx]),
            ) {
                if opts.target.is_some_and(|t| t.band.is_some()) {
                    idx = rhs_idx + 1;
                    continue;
                }
                let replace_start = if has_sheet_prefix {
                    prefix_start
                } else {
                    tokens[ref_idx].span.start
                };
                match shift_range_axis_u32(AxisShiftSpec {
                    a1: row1,
                    a2: row2,
                    abs1,
                    abs2,
                    min_idx: opts.min_row,
                    delta: dr,
                    force_abs: opts.force_abs_rows,
                    del_start: del_row,
                    max_extent: MAX_ROWS,
                }) {
                    Some((nr1, nr2)) => {
                        edits.push((
                            tokens[ref_idx].span.start,
                            tokens[ref_idx].span.end,
                            format_row(nr1, abs1),
                        ));
                        edits.push((
                            tokens[rhs_idx].span.start,
                            tokens[rhs_idx].span.end,
                            format_row(nr2, abs2),
                        ));
                        idx = rhs_idx + 1;
                    }
                    None => {
                        if let Some(hash_idx) = next_non_ws(&tokens, rhs_idx + 1)
                            .filter(|&j| matches!(tokens[j].kind, TokenKind::Hash))
                        {
                            edits.push((
                                replace_start,
                                tokens[hash_idx].span.end,
                                "#REF!".to_string(),
                            ));
                            idx = hash_idx + 1;
                        } else {
                            edits.push((
                                replace_start,
                                tokens[rhs_idx].span.end,
                                "#REF!".to_string(),
                            ));
                            idx = rhs_idx + 1;
                        }
                    }
                }
                continue;
            }
        }

        // Case 3: Single CellRef (not followed by `(` or `!`)
        if let Some(coord) = parse_ref_coord_from_token(&tokens[ref_idx]) {
            let next = next_non_ws(&tokens, ref_idx + 1);
            let is_call_or_sheet =
                next.is_some_and(|j| matches!(tokens[j].kind, TokenKind::LParen | TokenKind::Bang));
            if !is_call_or_sheet {
                let replace_start = if has_sheet_prefix {
                    prefix_start
                } else {
                    tokens[ref_idx].span.start
                };
                match shift_ref_coord_with_opts(coord, dr, dc, opts) {
                    Some(shifted) => {
                        edits.push((
                            tokens[ref_idx].span.start,
                            tokens[ref_idx].span.end,
                            format_ref_coord(shifted),
                        ));
                    }
                    None => {
                        if let Some(hash_idx) =
                            next.filter(|&j| matches!(tokens[j].kind, TokenKind::Hash))
                        {
                            edits.push((
                                replace_start,
                                tokens[hash_idx].span.end,
                                "#REF!".to_string(),
                            ));
                            idx = hash_idx + 1;
                            continue;
                        }
                        edits.push((replace_start, tokens[ref_idx].span.end, "#REF!".to_string()));
                    }
                }
                idx = ref_idx + 1;
                continue;
            }
        }

        idx += 1;
    }

    if edits.is_empty() {
        return formula.to_string();
    }

    edits.sort_by_key(|e| (e.0, e.1));
    let mut out = String::with_capacity(formula.len() + 8);
    out.push('=');
    let mut cursor = 0usize;
    for (start, end, replacement) in edits {
        if start < cursor {
            continue;
        }
        out.push_str(&body[cursor..start]);
        out.push_str(&replacement);
        cursor = end;
    }
    out.push_str(&body[cursor..]);
    out
}

/// Cells cut from `src_sheet` (`rows`, `cols`, inclusive) and pasted `(dr, dc)` further on `dst_sheet`.
#[derive(Debug, Clone, Copy)]
pub struct MovedBlock<'a> {
    pub src_sheet: &'a str,
    pub rows: (u32, u32),
    pub cols: (u16, u16),
    pub dst_sheet: &'a str,
    pub dr: i32,
    pub dc: i32,
}

/// Makes a formula follow moved cells, as Excel does after Cut and Paste: a reference that lies
/// wholly in the block points to its new place, `$` or not; every other one keeps its target.
/// `sheet` is the sheet the formula was on and `new_sheet` the one it is on after the move.
pub fn move_formula_refs(
    formula: &str,
    sheet: &str,
    new_sheet: &str,
    block: MovedBlock<'_>,
) -> String {
    let Some(body) = formula.strip_prefix('=') else {
        return formula.to_string();
    };
    let Ok(tokens) = tokenize(body) else {
        return formula.to_string();
    };
    let row_in = |r: u32| (block.rows.0..=block.rows.1).contains(&r);
    let col_in = |c: u16| (block.cols.0..=block.cols.1).contains(&c);
    let move_row = |r: u32| (r as i64 + block.dr as i64) as u32;
    let move_col = |c: u16| (c as i64 + block.dc as i64) as u16;
    let move_ref = |c: RefCoord| RefCoord {
        row: move_row(c.row),
        col: move_col(c.col),
        ..c
    };

    let mut out = String::from("=");
    let mut cursor = 0usize;
    let mut idx = 0usize;
    while idx < tokens.len() {
        // `[Book]Sheet!A1` is in another file.
        if matches!(tokens[idx].kind, TokenKind::BracketGroup(_)) {
            idx += 1;
            if tokens
                .get(idx)
                .is_some_and(|t| is_sheet_name_token(&t.kind))
            {
                if let Some(after) = match_sheet_prefix(&tokens, idx) {
                    idx = after + 1;
                }
            }
            continue;
        }
        let first = idx;
        let mut at = idx;
        let mut named = None;
        if let Some(after) = match_sheet_prefix(&tokens, idx) {
            named = (after == idx + 2)
                .then(|| single_sheet_name_from_token(body, &tokens[idx]))
                .flatten();
            at = after;
            if named.is_none() || at >= tokens.len() {
                idx = after + 1;
                continue;
            }
        }
        let from = named.as_deref().unwrap_or(sheet);
        let pair = match_colon_pair(&tokens, at).map(|(_, rhs)| rhs);
        let on_src = from.eq_ignore_ascii_case(block.src_sheet);
        // `(last token, first corner, second corner, moved)`
        let mut found: Option<(usize, String, Option<String>, bool)> = None;
        if let Some(rhs) = pair {
            let (a, b) = (&tokens[at], &tokens[rhs]);
            if let (Some(c1), Some(c2)) =
                (parse_ref_coord_from_token(a), parse_ref_coord_from_token(b))
            {
                let moved =
                    on_src && row_in(c1.row) && row_in(c2.row) && col_in(c1.col) && col_in(c2.col);
                let (c1, c2) = if moved {
                    (move_ref(c1), move_ref(c2))
                } else {
                    (c1, c2)
                };
                found = Some((rhs, format_ref_coord(c1), Some(format_ref_coord(c2)), moved));
            } else if let (Some((c1, a1)), Some((c2, a2))) =
                (parse_col_token(a), parse_col_token(b))
            {
                let moved = on_src && block.rows == (0, MAX_ROWS - 1) && col_in(c1) && col_in(c2);
                let (c1, c2) = if moved {
                    (move_col(c1), move_col(c2))
                } else {
                    (c1, c2)
                };
                found = Some((rhs, format_col(c1, a1), Some(format_col(c2, a2)), moved));
            } else if let (Some((r1, a1)), Some((r2, a2))) =
                (parse_row_token(a), parse_row_token(b))
            {
                let moved = on_src && block.cols == (0, MAX_COLS - 1) && row_in(r1) && row_in(r2);
                let (r1, r2) = if moved {
                    (move_row(r1), move_row(r2))
                } else {
                    (r1, r2)
                };
                found = Some((rhs, format_row(r1, a1), Some(format_row(r2, a2)), moved));
            }
        } else if let Some(c) = parse_ref_coord_from_token(&tokens[at]) {
            let called = next_non_ws(&tokens, at + 1)
                .is_some_and(|j| matches!(tokens[j].kind, TokenKind::LParen | TokenKind::Bang));
            if !called {
                let moved = on_src && row_in(c.row) && col_in(c.col);
                let c = if moved { move_ref(c) } else { c };
                found = Some((at, format_ref_coord(c), None, moved));
            }
        }
        let Some((last, a, b, moved)) = found else {
            idx = at + 1;
            continue;
        };
        idx = last + 1;
        let to = if moved { block.dst_sheet } else { from };
        let same_place = named.is_some() || to.eq_ignore_ascii_case(new_sheet);
        if !moved && same_place {
            continue;
        }
        let (start, end) = (tokens[first].span.start, tokens[last].span.end);
        out.push_str(&body[cursor..start]);
        if named.is_some() || !to.eq_ignore_ascii_case(new_sheet) {
            out.push_str(&quoted_sheet_name(to));
            out.push('!');
        }
        out.push_str(&a);
        if let Some(b) = b {
            out.push(':');
            out.push_str(&b);
        }
        cursor = end;
    }
    out.push_str(&body[cursor..]);
    out
}

fn quoted_sheet_name(name: &str) -> String {
    let letters = name.chars().take_while(char::is_ascii_alphabetic).count();
    let rest_is_digits = name[letters..].bytes().all(|b| b.is_ascii_digit());
    let plain = name.chars().all(|c| c.is_alphanumeric() || c == '_')
        && !name.starts_with(|c: char| c.is_numeric())
        && !(letters <= 3 && rest_is_digits);
    if plain {
        name.to_string()
    } else {
        format!("'{}'", name.replace('\'', "''"))
    }
}

fn next_non_ws(tokens: &[Token], mut i: usize) -> Option<usize> {
    while i < tokens.len() {
        if !matches!(tokens[i].kind, TokenKind::Whitespace) {
            return Some(i);
        }
        i += 1;
    }
    None
}

fn match_sheet_prefix(tokens: &[Token], i: usize) -> Option<usize> {
    if !is_sheet_name_token(&tokens[i].kind) {
        return None;
    }
    if i + 1 < tokens.len() && matches!(tokens[i + 1].kind, TokenKind::Bang) {
        return Some(i + 2);
    }
    if i + 3 < tokens.len()
        && matches!(tokens[i + 1].kind, TokenKind::Colon)
        && is_sheet_name_token(&tokens[i + 2].kind)
        && matches!(tokens[i + 3].kind, TokenKind::Bang)
    {
        return Some(i + 4);
    }
    None
}

fn match_colon_pair(tokens: &[Token], ref_idx: usize) -> Option<(usize, usize)> {
    let colon_idx = next_non_ws(tokens, ref_idx + 1)?;
    if !matches!(tokens[colon_idx].kind, TokenKind::Colon) {
        return None;
    }
    let rhs_idx = next_non_ws(tokens, colon_idx + 1)?;
    Some((colon_idx, rhs_idx))
}

fn is_sheet_name_token(kind: &TokenKind) -> bool {
    matches!(
        kind,
        TokenKind::Ident(_)
            | TokenKind::QuotedIdent(_)
            | TokenKind::Number {
                is_plain_int: true,
                ..
            }
    )
}

fn shift_col(col: u16, abs: bool, dc: i32) -> Option<u16> {
    if abs {
        return Some(col);
    }
    let next = col as i64 + dc as i64;
    if next < 0 || next >= MAX_COLS as i64 {
        None
    } else {
        Some(next as u16)
    }
}

fn shift_row(row: u32, abs: bool, dr: i32) -> Option<u32> {
    if abs {
        return Some(row);
    }
    let next = row as i64 + dr as i64;
    if next < 0 || next >= MAX_ROWS as i64 {
        None
    } else {
        Some(next as u32)
    }
}

fn format_col(col: u16, abs: bool) -> String {
    if abs {
        format!("${}", col_to_letters(col))
    } else {
        col_to_letters(col)
    }
}

fn format_row(row: u32, abs: bool) -> String {
    if abs {
        format!("${}", row + 1)
    } else {
        (row + 1).to_string()
    }
}

fn format_ref_coord(c: RefCoord) -> String {
    let col_prefix = if c.abs_col { "$" } else { "" };
    let row_prefix = if c.abs_row { "$" } else { "" };
    format!(
        "{}{}{}{}",
        col_prefix,
        col_to_letters(c.col),
        row_prefix,
        c.row + 1
    )
}

struct Parser<'a> {
    tokens: &'a [Token],
    pos: usize,
    r1c1_fallback: bool,
    ooxml_mode: bool,
    bound_params: std::collections::BTreeSet<String>,
    decompile_anchor: Option<(u32, u16)>,
    decompile_edits: Vec<(usize, usize, String)>,
}

impl<'a> Parser<'a> {
    fn new_with_mode(tokens: &'a [Token], r1c1_fallback: bool, ooxml_mode: bool) -> Self {
        Self::new_with_decompile(tokens, r1c1_fallback, ooxml_mode, None)
    }

    fn new_with_decompile(
        tokens: &'a [Token],
        r1c1_fallback: bool,
        ooxml_mode: bool,
        decompile_anchor: Option<(u32, u16)>,
    ) -> Self {
        Self {
            tokens,
            pos: 0,
            r1c1_fallback,
            ooxml_mode,
            bound_params: std::collections::BTreeSet::new(),
            decompile_anchor,
            decompile_edits: Vec::new(),
        }
    }

    fn is_eof(&self) -> bool {
        self.pos >= self.tokens.len()
    }

    fn peek(&self) -> Option<&Token> {
        self.tokens.get(self.pos)
    }

    fn peek_at(&self, offset: usize) -> Option<&Token> {
        self.tokens.get(self.pos + offset)
    }

    fn skip_ws(&mut self) {
        while let Some(tok) = self.peek() {
            if matches!(tok.kind, TokenKind::Whitespace) {
                self.pos += 1;
            } else {
                break;
            }
        }
    }

    fn peek_non_ws_offset(&self) -> Option<(usize, &Token)> {
        let mut off = 0usize;
        while let Some(tok) = self.peek_at(off) {
            if !matches!(tok.kind, TokenKind::Whitespace) {
                return Some((off, tok));
            }
            off += 1;
        }
        None
    }

    fn next(&mut self) -> Option<&Token> {
        let tok = self.tokens.get(self.pos)?;
        self.pos += 1;
        Some(tok)
    }

    fn parse_expr(&mut self, min_bp: u8) -> Result<Expr, FormulaError> {
        self.skip_ws();
        let mut lhs = self.parse_prefix()?;

        loop {
            let had_ws = matches!(self.peek().map(|t| &t.kind), Some(TokenKind::Whitespace));
            let Some((off, next_tok)) = self.peek_non_ws_offset() else {
                break;
            };

            // Check postfix `#` (spill range operator) — binds tighter than `:` so
            // `AA3#:AA4#` parses as `(AA3#):(AA4#)` and `INDEX(...):AA4#` as `INDEX(...):(AA4#)`,
            // while atomic `CellRef:CellRef` literals (e.g. `AA1:AA4#`) are folded in `parse_prefix`
            // so `AA1:AA4#` remains `(AA1:AA4)#` (`#REF!`), matching live Excel 16.
            if matches!(next_tok.kind, TokenKind::Hash) {
                let l_bp = 97;
                if l_bp < min_bp {
                    break;
                }
                self.pos += off + 1;
                lhs = Expr::Postfix {
                    op: PostfixOp::SpillRange,
                    expr: Box::new(lhs),
                };
                continue;
            }

            // Check dynamic invocation `expr(args...)` (no whitespace between callee and `(`)
            if !had_ws && matches!(next_tok.kind, TokenKind::LParen) {
                let l_bp = 98;
                if l_bp < min_bp {
                    break;
                }
                self.pos += off + 1;
                let args = self.parse_call_args()?;
                lhs = Expr::DynamicCall {
                    callee: Box::new(lhs),
                    args,
                };
                continue;
            }

            // Check postfix `%`
            if matches!(next_tok.kind, TokenKind::Percent) {
                let l_bp = 65;
                if l_bp < min_bp {
                    break;
                }
                self.pos += off + 1;
                lhs = Expr::Postfix {
                    op: PostfixOp::Percent,
                    expr: Box::new(lhs),
                };
                continue;
            }

            // Range operator `:` (left-associative at precedence 95 alongside postfix `#`,
            // so `AA4#:AA6` -> `(AA4#):AA6`, `AA1:AA4#` -> `(AA1:AA4)#`, `AA1:(AA4#)` -> `AA1:(AA4#)`).
            if matches!(next_tok.kind, TokenKind::Colon) {
                let (l_bp, r_bp) = (95, 96);
                if l_bp < min_bp {
                    break;
                }
                self.pos += off + 1;
                let rhs = self.parse_expr(r_bp)?;
                lhs = combine_range(lhs, rhs)?;
                continue;
            }

            // Space intersection operator (only if whitespace precedes an expression starter)
            if had_ws && can_start_primary(&next_tok.kind) {
                let (l_bp, r_bp) = (85, 86);
                if l_bp < min_bp {
                    break;
                }
                self.pos += off; // consume whitespace only
                let rhs = self.parse_expr(r_bp)?;
                lhs = Expr::Intersect(Box::new(lhs), Box::new(rhs));
                continue;
            }

            let Some((op, l_bp, r_bp)) = infix_binary_op(&next_tok.kind) else {
                break;
            };
            if l_bp < min_bp {
                break;
            }
            self.pos += off + 1;
            let rhs = self.parse_expr(r_bp)?;
            lhs = Expr::Binary {
                op,
                left: Box::new(lhs),
                right: Box::new(rhs),
            };
        }

        Ok(lhs)
    }

    fn parse_prefix(&mut self) -> Result<Expr, FormulaError> {
        self.skip_ws();
        let tok = self.peek().ok_or(FormulaError::UnexpectedEof)?;

        match &tok.kind {
            TokenKind::Plus => {
                self.pos += 1;
                let inner = self.parse_expr(75)?;
                Ok(Expr::Unary {
                    op: UnaryOp::Plus,
                    expr: Box::new(inner),
                })
            }
            TokenKind::Minus => {
                self.pos += 1;
                let inner = self.parse_expr(75)?;
                Ok(Expr::Unary {
                    op: UnaryOp::Minus,
                    expr: Box::new(inner),
                })
            }
            TokenKind::At => {
                self.pos += 1;
                let inner = self.parse_expr(75)?;
                Ok(Expr::Unary {
                    op: UnaryOp::ImplicitIntersect,
                    expr: Box::new(inner),
                })
            }
            TokenKind::LBrace => self.parse_array_literal(),
            TokenKind::LParen => {
                self.pos += 1;
                self.skip_ws();
                if matches!(self.peek().map(|t| &t.kind), Some(TokenKind::RParen)) {
                    return Err(FormulaError::UnexpectedToken(
                        "empty parentheses".to_string(),
                    ));
                }
                let first = self.parse_expr(0)?;
                self.skip_ws();
                if matches!(self.peek().map(|t| &t.kind), Some(TokenKind::Comma)) {
                    let mut items = vec![first];
                    while matches!(self.peek().map(|t| &t.kind), Some(TokenKind::Comma)) {
                        self.pos += 1;
                        items.push(self.parse_expr(0)?);
                        self.skip_ws();
                    }
                    self.expect_rparen()?;
                    Ok(Expr::Union(items))
                } else {
                    self.expect_rparen()?;
                    Ok(Expr::Paren(Box::new(first)))
                }
            }
            TokenKind::StringLit(s) => {
                let s = s.clone();
                self.pos += 1;
                Ok(Expr::Text(s))
            }
            TokenKind::Error(e) => {
                let e = *e;
                self.pos += 1;
                Ok(Expr::Error(e))
            }
            TokenKind::Number {
                value,
                is_plain_int,
            } => {
                let value = *value;
                let is_plain_int = *is_plain_int;

                // Numeric sheet prefix e.g. `2025!A1` or `2025:2026!A1`
                if is_plain_int {
                    if let Some(res) = self.try_consume_split_quoted_3d_ref() {
                        return res;
                    }
                    if let Some((target, next_pos)) = self.try_parse_sheet_target_at(self.pos) {
                        self.pos = next_pos;
                        return self.parse_sheet_qualified_ref(target);
                    }
                    // Whole-row range `1:5` or `1:$5` (A1 mode only)
                    if !self.r1c1_fallback {
                        if let Some(row_expr) = self.try_parse_row_range(SheetRefTarget::Current) {
                            return Ok(row_expr);
                        }
                    }
                }

                self.pos += 1;
                Ok(Expr::Number(value))
            }
            TokenKind::QuotedIdent(_) => {
                if let Some(res) = self.try_consume_split_quoted_3d_ref() {
                    return res;
                }
                if let Some((target, next_pos)) = self.try_parse_sheet_target_at(self.pos) {
                    self.pos = next_pos;
                    return self.parse_sheet_qualified_ref(target);
                }
                Err(FormulaError::InvalidReference(
                    "quoted sheet name must be followed by '!'".to_string(),
                ))
            }
            TokenKind::RefIdent(_) => {
                if self.r1c1_fallback {
                    return Err(FormulaError::InvalidReference(
                        "'$' A1 reference is invalid in R1C1 fallback mode".to_string(),
                    ));
                }
                if let Some(row_expr) = self.try_parse_row_range(SheetRefTarget::Current) {
                    return Ok(row_expr);
                }
                if let Some(col_expr) = self.try_parse_col_range(SheetRefTarget::Current) {
                    return Ok(col_expr);
                }
                let Some(tok) = self.next() else {
                    return Err(FormulaError::InvalidReference(
                        "unexpected end of formula".to_string(),
                    ));
                };
                let tok_span = tok.span;
                if let Some(coord) = parse_ref_coord_from_token(tok) {
                    return Ok(self.finish_atomic_cell_or_range(
                        SheetRefTarget::Current,
                        coord,
                        tok_span,
                    ));
                }
                Err(FormulaError::InvalidReference(format!("{:?}", tok.kind)))
            }
            TokenKind::BracketGroup(raw) => {
                let raw_clone = raw.clone();
                if let Some((target, next_pos)) = self.try_parse_sheet_target_at(self.pos) {
                    self.pos = next_pos;
                    return self.parse_sheet_qualified_ref(target);
                }
                let spec = parse_structured_ref_spec(&raw_clone)?;
                self.pos += 1;
                Ok(Expr::StructuredRef {
                    sheet: SheetRefTarget::Current,
                    table: None,
                    spec,
                })
            }
            TokenKind::Ident(ident) => {
                let ident_clone = ident.clone();
                // 1. Sheet prefix `Sheet1!A1` or `Sheet1:Sheet3!A1` (reject split-quoted 3D refs)
                if let Some(res) = self.try_consume_split_quoted_3d_ref() {
                    return res;
                }
                if let Some((target, next_pos)) = self.try_parse_sheet_target_at(self.pos) {
                    self.pos = next_pos;
                    return self.parse_sheet_qualified_ref(target);
                }

                // 1a. In R1C1 fallback mode (`0x008232b1` -> `0x00821b4d`), relative R1C1
                // references (`R[-1]C[-8]`, `R[-1]`, `C[-8]`, `RC[-1]`, `R2C[-1]`) AND invalid
                // trailing-bracket absolute R1C1 tokens (`R1C1[1]`, `C1[1]`, `R1[1]`, `P48-T03`)
                // are intercepted BEFORE `Table1[...]` structured references!
                let has_adj_bracket = self.peek_at(1).is_some_and(|t1| {
                    matches!(t1.kind, TokenKind::BracketGroup(_))
                        && self.peek().is_some_and(|t0| t1.span.start == t0.span.end)
                });
                if self.r1c1_fallback && has_adj_bracket {
                    if let Some(res) = self.try_consume_r1c1_ref(SheetRefTarget::Current) {
                        return res;
                    }
                }
                // P48-T01 (`EXCEL.EXE 20468` `0x008664b8`, `0x008232b1`,
                // `ev_e57236e3865ed7473e7ca5b347bd48bbb2e7fbbd5341e25b0a4cc1b7fe49b931`,
                // `ev_e5ade99c0a2806c459b9bdbaaeabf9cf302517665f2318f5022d9414b5d5b1b5`):
                // In non-OOXML Pass 1 (`!r1c1_fallback && !ooxml_mode`), an unbound adjacent-bracket
                // R1C1 reference token (`R[...]`, `C[...]`, `RC[...]`, `R2C[...]`, `R1C1[1]`, ...)
                // switches `Range.Formula` to Pass 2 (`r1c1_fallback = true`).
                if !self.r1c1_fallback
                    && !self.ooxml_mode
                    && has_adj_bracket
                    && !self.bound_params.contains(&ident_clone.to_lowercase())
                    && (is_r1c1_bracket_starter(&ident_clone)
                        || parse_r1c1_atom_at(self.tokens, self.pos).is_some())
                {
                    return Err(FormulaError::LetA1ParamCollision(ident_clone));
                }

                // 1b. Table-qualified structured reference `Table1[...]` (no whitespace before `[`)
                if let Some(Token {
                    kind: TokenKind::BracketGroup(raw),
                    ..
                }) = self.peek_at(1)
                {
                    let spec = parse_structured_ref_spec(raw)?;
                    self.pos += 2;
                    return Ok(Expr::StructuredRef {
                        sheet: SheetRefTarget::Current,
                        table: Some(ident_clone),
                        spec,
                    });
                }

                // 2. Function call `NAME(...)`
                let saved = self.pos;
                self.pos += 1;
                self.skip_ws();
                if matches!(self.peek().map(|t| &t.kind), Some(TokenKind::LParen)) {
                    self.pos += 1; // consume '('
                    let norm_name = normalize_call_name(&ident_clone, self.ooxml_mode);
                    // P48-T06 (`EXCEL.EXE 20468` `0x0147df6b`,
                    // `ev_d509c7d29ad53054150878e6d2ea6a0afed91ed1e6e5f3e57a460f5bce250c51`):
                    // `ANCHORARRAY` / `_xlfn.ANCHORARRAY` is an OOXML/BIFF12-internal token for `#`
                    // and is rejected by Excel's user-facing formula parser (`!ooxml_mode`).
                    if !self.ooxml_mode && norm_name == "ANCHORARRAY" {
                        return Err(FormulaError::UnexpectedToken(
                            "ANCHORARRAY is not accepted in user formula syntax".to_string(),
                        ));
                    }
                    let allow_xlpm_prefix = self.ooxml_mode;
                    let mut args = if norm_name == "LET" {
                        let a = self.parse_let_call(allow_xlpm_prefix)?;
                        if a.len() > 254 {
                            return Err(FormulaError::UnexpectedToken(
                                "LET exceeds 254 arguments".to_string(),
                            ));
                        }
                        a
                    } else if norm_name == "LAMBDA" {
                        let a = self.parse_lambda_call(allow_xlpm_prefix)?;
                        if a.len() > 254 {
                            return Err(FormulaError::UnexpectedToken(
                                "LAMBDA exceeds 254 arguments".to_string(),
                            ));
                        }
                        a
                    } else {
                        let a = self.parse_call_args()?;
                        validate_builtin_call_arity(&norm_name, a.len())?;
                        validate_builtin_ref_args(&norm_name, &a)?;
                        a
                    };
                    if norm_name == "SINGLE" && args.len() == 1 {
                        if let Some(inner) = args.pop().flatten() {
                            return Ok(Expr::Unary {
                                op: UnaryOp::ImplicitIntersect,
                                expr: Box::new(inner),
                            });
                        }
                    }
                    return Ok(Expr::Call {
                        name: norm_name,
                        args,
                    });
                }
                self.pos = saved;

                // 3. Whole-column range `A:C` (A1 mode only)
                if !self.r1c1_fallback {
                    if let Some(col_expr) = self.try_parse_col_range(SheetRefTarget::Current) {
                        return Ok(col_expr);
                    }
                }

                // 4. Boolean literal `TRUE` / `FALSE`
                if ident_clone.eq_ignore_ascii_case("TRUE") {
                    self.pos += 1;
                    return Ok(Expr::Bool(true));
                }
                if ident_clone.eq_ignore_ascii_case("FALSE") {
                    self.pos += 1;
                    return Ok(Expr::Bool(false));
                }

                // 5. Cell / axis reference (`A1..XFD1048576` in A1 mode; full R1C1 grammar in R1C1 fallback)
                if self.r1c1_fallback {
                    if !self.bound_params.contains(&ident_clone.to_lowercase()) {
                        if let Some(res) = self.try_consume_r1c1_ref(SheetRefTarget::Current) {
                            return res;
                        }
                    }
                } else if !self.ooxml_mode
                    && !self.bound_params.contains(&ident_clone.to_lowercase())
                    && is_a1_unambiguous_r1c1_ident(&ident_clone)
                    && !self.is_r1c1_cell_before_colon_a1_r_cell(&ident_clone)
                {
                    // P48-T01 & P50-T03: Unbound R1C1-exclusive token (`R2C1`, `R2C`, `RC`,
                    // `R1C0`, `R`, `C`) switches `Range.Formula` to Pass 2 (`r1c1_fallback = true`),
                    // except standalone `R<d>C<d>:R<d>` (`R5C2:R1`, `R5C2:R2`) which stays in A1
                    // Pass 1 as `Range(Name("R5C2"), CellRef(R1))` (`#NAME?`, `'R5C2':R1`).
                    return Err(FormulaError::LetA1ParamCollision(ident_clone));
                }
                let r1c1_fallback = self.r1c1_fallback;
                let ooxml_mode = self.ooxml_mode;
                let Some(tok) = self.next() else {
                    return Err(FormulaError::InvalidReference(
                        "unexpected end of formula".to_string(),
                    ));
                };
                let tok_span = tok.span;
                if !r1c1_fallback {
                    if let Some(coord) = parse_ref_coord_from_token(tok) {
                        return Ok(self.finish_atomic_cell_or_range(
                            SheetRefTarget::Current,
                            coord,
                            tok_span,
                        ));
                    }
                }

                // 6. Named reference or local variable -> strip `_xlpm.` ONLY in `ooxml_mode` (`P47-T02`)
                let clean_name = if ooxml_mode {
                    strip_xlpm_prefix(&ident_clone)
                } else {
                    ident_clone
                };
                if self.decompile_anchor.is_some()
                    && !self.bound_params.contains(&clean_name.to_lowercase())
                    && ((r1c1_fallback && is_a1_param_collision(&clean_name))
                        || (!r1c1_fallback && is_a1_unambiguous_r1c1_ident(&clean_name)))
                {
                    self.decompile_edits.push((
                        tok_span.start,
                        tok_span.end,
                        format!("'{clean_name}'"),
                    ));
                }
                Ok(Expr::Name(clean_name))
            }
            other => Err(FormulaError::UnexpectedToken(format!("{:?}", other))),
        }
    }

    /// P45-T12 & P46-T02 (`EXCEL.EXE 20468` `0x008664b8`, `0x00f65319`, `0x00ea06e0`, `0x00ea07ea`,
    /// `0x010cb09b`, `0x02dd4404`, `0x017ecf11`, `0x017ecd92`, `0x00bc00f9`,
    /// `ev_e57236e3865ed7473e7ca5b347bd48bbb2e7fbbd5341e25b0a4cc1b7fe49b931`,
    /// `ev_5988977d464a6282874f46719435572e5ce8a0a5612c5f83747be3b1221ba2d3`,
    /// `ev_246322711bb66b93e120699e031723283a38543a2e59b88f6a46e01b4a1850b1`,
    /// `ev_52560afb74db66c0e04737eabffb6a07605f1e3ed2ee408aa20f063eb43723ce`,
    /// `ev_b103cedbf33ed8230d711a29ab05b8cf36765c514e507122352f6e8f0af0222f`,
    /// `ev_fbb2476865f35f2038683667b8fa990ce51d1a651ea73685fb62ec4114940dc4`,
    /// `ev_57d898548762c1e375ed9053b54e46cdd32f5545238ebfcd17041180b3fb736a`,
    /// `ev_c2643ec63a453e690ebdb52493d2b609527ebf704d0bb1bf054acdb62a19a932`,
    /// `ev_38af7ac111f490d8abcb3dc8891eec44f5c4854cfbdd6715a6e9fd7701b6c3af`):
    /// Specialized `LET((param, val)+, body)` parser enforcing `Excel_LetParamLex` (`0x010cb09b`)
    /// and `Excel_LetParamDuplicateCheck` (`0x00ea06e0`).
    fn parse_let_call(
        &mut self,
        allow_xlpm_prefix: bool,
    ) -> Result<Vec<Option<Expr>>, FormulaError> {
        let saved_bound = self.bound_params.clone();
        let res = self.parse_let_call_inner(allow_xlpm_prefix);
        self.bound_params = saved_bound;
        res
    }

    fn parse_let_call_inner(
        &mut self,
        allow_xlpm_prefix: bool,
    ) -> Result<Vec<Option<Expr>>, FormulaError> {
        self.skip_ws();
        if matches!(self.peek().map(|t| &t.kind), Some(TokenKind::RParen)) {
            return Err(FormulaError::UnexpectedToken(
                "LET requires at least 3 arguments".to_string(),
            ));
        }
        let mut args: Vec<Option<Expr>> = Vec::new();
        let mut seen_params = std::collections::BTreeSet::new();
        loop {
            self.skip_ws();
            if args.len() >= 2 && matches!(self.peek().map(|t| &t.kind), Some(TokenKind::RParen)) {
                args.push(None);
                self.pos += 1;
                return Ok(args);
            }
            let is_ident_followed_by_comma =
                matches!(self.peek().map(|t| &t.kind), Some(TokenKind::Ident(_)))
                    && matches!(
                        self.peek_after_ws(1).map(|(_, t)| &t.kind),
                        Some(TokenKind::Comma)
                    );
            if is_ident_followed_by_comma {
                let raw_ident = match self.next().map(|t| &t.kind) {
                    Some(TokenKind::Ident(s)) => s.clone(),
                    other => {
                        return Err(FormulaError::UnexpectedToken(format!(
                            "expected LET parameter identifier, found {other:?}"
                        )));
                    }
                };
                self.skip_ws();
                self.pos += 1; // consume ',' after parameter name
                let clean_param = self.validate_let_lambda_param(
                    &raw_ident,
                    allow_xlpm_prefix,
                    &mut seen_params,
                )?;
                let param_lower = clean_param.to_lowercase();
                args.push(Some(Expr::Name(clean_param)));

                self.skip_ws();
                match self.peek().map(|t| &t.kind) {
                    Some(TokenKind::Comma) => {
                        args.push(None);
                        self.pos += 1; // consume ',' after omitted value
                    }
                    Some(TokenKind::RParen) => {
                        return Err(FormulaError::UnexpectedToken(
                            "LET requires an odd number of arguments >= 3".to_string(),
                        ));
                    }
                    _ => {
                        let val_expr = self.parse_expr(0)?;
                        args.push(Some(val_expr));
                        self.skip_ws();
                        match self.peek().map(|t| &t.kind) {
                            Some(TokenKind::Comma) => {
                                self.pos += 1; // consume ',' after value
                            }
                            other => {
                                return Err(FormulaError::UnexpectedToken(format!(
                                    "LET missing body expression after value, found {other:?}"
                                )));
                            }
                        }
                    }
                }
                self.bound_params.insert(param_lower);
            } else {
                if args.is_empty() {
                    return Err(FormulaError::UnexpectedToken(
                        "LET first argument must be a bare parameter identifier followed by ','"
                            .to_string(),
                    ));
                }
                let body_expr = self.parse_expr(0)?;
                self.skip_ws();
                match self.peek().map(|t| &t.kind) {
                    Some(TokenKind::RParen) => {
                        self.pos += 1;
                        args.push(Some(body_expr));
                        return Ok(args);
                    }
                    Some(TokenKind::Comma) => {
                        return Err(FormulaError::UnexpectedToken(
                            "LET parameter must be a bare identifier".to_string(),
                        ));
                    }
                    other => {
                        return Err(FormulaError::UnexpectedToken(format!(
                            "expected ')' closing LET, found {other:?}"
                        )));
                    }
                }
            }
        }
    }

    /// Specialized `LAMBDA(param*, body)` parser sharing `Excel_LetParamLex` (`0x010cb09b`)
    /// and `Excel_LetParamDuplicateCheck` (`0x00ea06e0`).
    fn parse_lambda_call(
        &mut self,
        allow_xlpm_prefix: bool,
    ) -> Result<Vec<Option<Expr>>, FormulaError> {
        let saved_bound = self.bound_params.clone();
        let res = self.parse_lambda_call_inner(allow_xlpm_prefix);
        self.bound_params = saved_bound;
        res
    }

    fn parse_lambda_call_inner(
        &mut self,
        allow_xlpm_prefix: bool,
    ) -> Result<Vec<Option<Expr>>, FormulaError> {
        self.skip_ws();
        if matches!(self.peek().map(|t| &t.kind), Some(TokenKind::RParen)) {
            return Err(FormulaError::UnexpectedToken(
                "LAMBDA requires at least 1 argument".to_string(),
            ));
        }
        let mut args: Vec<Option<Expr>> = Vec::new();
        let mut seen_params = std::collections::BTreeSet::new();
        loop {
            self.skip_ws();
            if matches!(self.peek().map(|t| &t.kind), Some(TokenKind::RParen)) {
                return Err(FormulaError::UnexpectedToken(
                    "LAMBDA body cannot be omitted".to_string(),
                ));
            }
            let is_ident_followed_by_comma =
                matches!(self.peek().map(|t| &t.kind), Some(TokenKind::Ident(_)))
                    && matches!(
                        self.peek_after_ws(1).map(|(_, t)| &t.kind),
                        Some(TokenKind::Comma)
                    );
            if is_ident_followed_by_comma {
                let raw_ident = match self.next().map(|t| &t.kind) {
                    Some(TokenKind::Ident(s)) => s.clone(),
                    other => {
                        return Err(FormulaError::UnexpectedToken(format!(
                            "expected LAMBDA parameter identifier, found {other:?}"
                        )));
                    }
                };
                self.skip_ws();
                self.pos += 1; // consume ',' after parameter name
                let clean_param = self.validate_let_lambda_param(
                    &raw_ident,
                    allow_xlpm_prefix,
                    &mut seen_params,
                )?;
                self.bound_params.insert(clean_param.to_lowercase());
                args.push(Some(Expr::Name(clean_param)));
            } else {
                let body_expr = self.parse_expr(0)?;
                self.skip_ws();
                match self.peek().map(|t| &t.kind) {
                    Some(TokenKind::RParen) => {
                        self.pos += 1;
                        args.push(Some(body_expr));
                        return Ok(args);
                    }
                    Some(TokenKind::Comma) => {
                        return Err(FormulaError::UnexpectedToken(
                            "LAMBDA parameter must be a bare identifier".to_string(),
                        ));
                    }
                    other => {
                        return Err(FormulaError::UnexpectedToken(format!(
                            "expected ')' closing LAMBDA, found {other:?}"
                        )));
                    }
                }
            }
        }
    }

    fn validate_let_lambda_param(
        &self,
        raw_ident: &str,
        allow_xlpm_prefix: bool,
        seen_params: &mut std::collections::BTreeSet<String>,
    ) -> Result<String, FormulaError> {
        let clean = if allow_xlpm_prefix {
            strip_prefix_ci(raw_ident, "_xlpm.")
        } else {
            raw_ident
        };
        let utf16_len = clean.encode_utf16().count();
        if utf16_len == 0 || utf16_len > 255 {
            return Err(FormulaError::UnexpectedToken(format!(
                "invalid LET/LAMBDA parameter length: {raw_ident}"
            )));
        }
        // P47-T03 (`EXCEL.EXE 20468` `0x017ecf11`, `0x00822608`): `'.'` is forbidden anywhere in a
        // `LET`/`LAMBDA` parameter, whereas `'?'` is forbidden only as the leading character and
        // allowed as a continuation character (`val?`).
        if clean.contains('.') || clean.starts_with('?') {
            return Err(FormulaError::UnexpectedToken(format!(
                "invalid character in LET/LAMBDA parameter: {raw_ident}"
            )));
        }
        if clean.eq_ignore_ascii_case("TRUE") || clean.eq_ignore_ascii_case("FALSE") {
            return Err(FormulaError::UnexpectedToken(format!(
                "boolean literal cannot be LET/LAMBDA parameter: {raw_ident}"
            )));
        }
        if !self.r1c1_fallback {
            if is_a1_param_collision(clean) {
                return Err(FormulaError::LetA1ParamCollision(clean.to_string()));
            }
        } else if is_r1c1_param_collision(clean) {
            return Err(FormulaError::UnexpectedToken(format!(
                "R1C1 collision in LET/LAMBDA parameter: {raw_ident}"
            )));
        }
        if !seen_params.insert(clean.to_lowercase()) {
            return Err(FormulaError::UnexpectedToken(format!(
                "duplicate LET/LAMBDA parameter: {raw_ident}"
            )));
        }
        Ok(clean.to_string())
    }

    fn try_consume_r1c1_ref(
        &mut self,
        sheet: SheetRefTarget,
    ) -> Option<Result<Expr, FormulaError>> {
        let start_pos = self.pos;
        let (first_atom, next_pos) = match parse_r1c1_atom_at(self.tokens, self.pos)? {
            Ok(pair) => pair,
            Err(e) => return Some(Err(e)),
        };
        // Do not consume if followed immediately by `(` or `!` (e.g. sheet prefix or UDF call).
        if let Some(after) = self.tokens.get(next_pos) {
            if matches!(after.kind, TokenKind::LParen | TokenKind::Bang) {
                return None;
            }
        }
        self.pos = next_pos;
        if let Some((off_colon, colon_tok)) = self.peek_after_ws(0) {
            if matches!(colon_tok.kind, TokenKind::Colon) {
                let colon_idx = self.pos + off_colon;
                if let Some((off_rhs, _)) = self.peek_after_ws(off_colon + 1) {
                    let rhs_idx = colon_idx + 1 + off_rhs;
                    if let Some(rhs_res) = parse_r1c1_atom_at(self.tokens, rhs_idx) {
                        let (rhs_atom, rhs_end) = match rhs_res {
                            Ok(pair) => pair,
                            Err(e) => return Some(Err(e)),
                        };
                        let blocked_after =
                            self.peek_after_ws(rhs_end - self.pos)
                                .is_some_and(|(_, t)| {
                                    matches!(t.kind, TokenKind::Bang | TokenKind::LParen)
                                });
                        if !blocked_after {
                            match (first_atom, rhs_atom) {
                                (R1C1ParsedAtom::Cell(start), R1C1ParsedAtom::Cell(end)) => {
                                    if let Some((ar, ac)) = self.decompile_anchor {
                                        let (r1, r_abs1) = resolve_r1c1_row_mod(start.row, ar);
                                        let (c1, c_abs1) = resolve_r1c1_col_mod(start.col, ac);
                                        let (r2, r_abs2) = resolve_r1c1_row_mod(end.row, ar);
                                        let (c2, c_abs2) = resolve_r1c1_col_mod(end.col, ac);
                                        let ((lo_r, lo_ra), (hi_r, hi_ra)) = if r1 <= r2 {
                                            ((r1, r_abs1), (r2, r_abs2))
                                        } else {
                                            ((r2, r_abs2), (r1, r_abs1))
                                        };
                                        let ((lo_c, lo_ca), (hi_c, hi_ca)) = if c1 <= c2 {
                                            ((c1, c_abs1), (c2, c_abs2))
                                        } else {
                                            ((c2, c_abs2), (c1, c_abs1))
                                        };
                                        self.decompile_edits.push((
                                            self.tokens[start_pos].span.start,
                                            self.tokens[next_pos - 1].span.end,
                                            format!(
                                                "{}{}",
                                                format_col(lo_c, lo_ca),
                                                format_row(lo_r, lo_ra)
                                            ),
                                        ));
                                        self.decompile_edits.push((
                                            self.tokens[rhs_idx].span.start,
                                            self.tokens[rhs_end - 1].span.end,
                                            format!(
                                                "{}{}",
                                                format_col(hi_c, hi_ca),
                                                format_row(hi_r, hi_ra)
                                            ),
                                        ));
                                    }
                                    self.pos = rhs_end;
                                    return Some(Ok(Expr::R1C1Range { sheet, start, end }));
                                }
                                (R1C1ParsedAtom::Cell(start), R1C1ParsedAtom::Col(end_col))
                                    if matches!(start.col, AstR1C1Axis::Abs(_))
                                        && matches!(end_col, AstR1C1Axis::Abs(_)) =>
                                {
                                    // P49-T04 & P50-T03: Excel folds `Cell:Col` ONLY when BOTH
                                    // column axes are absolute (`R1C1:C2 -> $A$1:$B$1`,
                                    // `R[1]C1:C2 -> $A12:$B12`); relative col axes stay separate
                                    // (`R[1]C[1]:C[-1] -> AH3702:AF:AF`, `R3C[-1]:C2 -> AF$3:$B:$B`).
                                    let end = R1C1Coord {
                                        row: start.row,
                                        col: end_col,
                                    };
                                    if let Some((ar, ac)) = self.decompile_anchor {
                                        let (r, r_abs) = resolve_r1c1_row_mod(start.row, ar);
                                        let (c1, c_abs1) = resolve_r1c1_col_mod(start.col, ac);
                                        let (c2, c_abs2) = resolve_r1c1_col_mod(end_col, ac);
                                        let ((lo_c, lo_ca), (hi_c, hi_ca)) = if c1 <= c2 {
                                            ((c1, c_abs1), (c2, c_abs2))
                                        } else {
                                            ((c2, c_abs2), (c1, c_abs1))
                                        };
                                        let fr = format_row(r, r_abs);
                                        self.decompile_edits.push((
                                            self.tokens[start_pos].span.start,
                                            self.tokens[next_pos - 1].span.end,
                                            format!("{}{fr}", format_col(lo_c, lo_ca)),
                                        ));
                                        self.decompile_edits.push((
                                            self.tokens[rhs_idx].span.start,
                                            self.tokens[rhs_end - 1].span.end,
                                            format!("{}{fr}", format_col(hi_c, hi_ca)),
                                        ));
                                    }
                                    self.pos = rhs_end;
                                    return Some(Ok(Expr::R1C1Range { sheet, start, end }));
                                }
                                (R1C1ParsedAtom::Row(start_row), R1C1ParsedAtom::Cell(end))
                                    if matches!(start_row, AstR1C1Axis::Abs(_))
                                        && matches!(end.row, AstR1C1Axis::Abs(_)) =>
                                {
                                    // P49-T04 & P50-T03: Excel folds `Row:Cell` ONLY when BOTH
                                    // row axes are absolute (`R3:R1C1 -> $A$1:$A$3`,
                                    // `R3:R1C[1] -> AH$1:AH$3`); relative row axes stay separate
                                    // (`R[2]:R[-1]C2 -> 3863:3863:$B3860`, `R[-1]:R3C[1] -> 3880:3880:AH$3`).
                                    let start = R1C1Coord {
                                        row: start_row,
                                        col: end.col,
                                    };
                                    if let Some((ar, ac)) = self.decompile_anchor {
                                        let (r1, r_abs1) = resolve_r1c1_row_mod(start_row, ar);
                                        let (r2, r_abs2) = resolve_r1c1_row_mod(end.row, ar);
                                        let (c, c_abs) = resolve_r1c1_col_mod(end.col, ac);
                                        let ((lo_r, lo_ra), (hi_r, hi_ra)) = if r1 <= r2 {
                                            ((r1, r_abs1), (r2, r_abs2))
                                        } else {
                                            ((r2, r_abs2), (r1, r_abs1))
                                        };
                                        let fc = format_col(c, c_abs);
                                        self.decompile_edits.push((
                                            self.tokens[start_pos].span.start,
                                            self.tokens[next_pos - 1].span.end,
                                            format!("{fc}{}", format_row(lo_r, lo_ra)),
                                        ));
                                        self.decompile_edits.push((
                                            self.tokens[rhs_idx].span.start,
                                            self.tokens[rhs_end - 1].span.end,
                                            format!("{fc}{}", format_row(hi_r, hi_ra)),
                                        ));
                                    }
                                    self.pos = rhs_end;
                                    return Some(Ok(Expr::R1C1Range { sheet, start, end }));
                                }
                                (R1C1ParsedAtom::Col(start), R1C1ParsedAtom::Col(end)) => {
                                    if let Some((_, ac)) = self.decompile_anchor {
                                        let (c1, abs1) = resolve_r1c1_col_mod(start, ac);
                                        let (c2, abs2) = resolve_r1c1_col_mod(end, ac);
                                        let ((lo_c, lo_a), (hi_c, hi_a)) = if c1 <= c2 {
                                            ((c1, abs1), (c2, abs2))
                                        } else {
                                            ((c2, abs2), (c1, abs1))
                                        };
                                        self.decompile_edits.push((
                                            self.tokens[start_pos].span.start,
                                            self.tokens[next_pos - 1].span.end,
                                            format_col(lo_c, lo_a),
                                        ));
                                        self.decompile_edits.push((
                                            self.tokens[rhs_idx].span.start,
                                            self.tokens[rhs_end - 1].span.end,
                                            format_col(hi_c, hi_a),
                                        ));
                                    }
                                    self.pos = rhs_end;
                                    return Some(Ok(Expr::R1C1ColRange { sheet, start, end }));
                                }
                                (R1C1ParsedAtom::Row(start), R1C1ParsedAtom::Row(end)) => {
                                    if let Some((ar, _)) = self.decompile_anchor {
                                        let (r1, abs1) = resolve_r1c1_row_mod(start, ar);
                                        let (r2, abs2) = resolve_r1c1_row_mod(end, ar);
                                        let ((lo_r, lo_a), (hi_r, hi_a)) = if r1 <= r2 {
                                            ((r1, abs1), (r2, abs2))
                                        } else {
                                            ((r2, abs2), (r1, abs1))
                                        };
                                        self.decompile_edits.push((
                                            self.tokens[start_pos].span.start,
                                            self.tokens[next_pos - 1].span.end,
                                            format_row(lo_r, lo_a),
                                        ));
                                        self.decompile_edits.push((
                                            self.tokens[rhs_idx].span.start,
                                            self.tokens[rhs_end - 1].span.end,
                                            format_row(hi_r, hi_a),
                                        ));
                                    }
                                    self.pos = rhs_end;
                                    return Some(Ok(Expr::R1C1RowRange { sheet, start, end }));
                                }
                                _ => {}
                            }
                        }
                    }
                }
            }
        }
        if let Some((ar, ac)) = self.decompile_anchor {
            let repl = match first_atom {
                R1C1ParsedAtom::Cell(coord) => decompile_r1c1_cell_atom(coord, ar, ac),
                R1C1ParsedAtom::Col(axis) => {
                    let (c, abs) = resolve_r1c1_col_mod(axis, ac);
                    let fc = format_col(c, abs);
                    format!("{fc}:{fc}")
                }
                R1C1ParsedAtom::Row(axis) => {
                    let (r, abs) = resolve_r1c1_row_mod(axis, ar);
                    let fr = format_row(r, abs);
                    format!("{fr}:{fr}")
                }
            };
            self.decompile_edits.push((
                self.tokens[start_pos].span.start,
                self.tokens[next_pos - 1].span.end,
                repl,
            ));
        }
        Some(Ok(match first_atom {
            R1C1ParsedAtom::Cell(coord) => Expr::R1C1Ref { sheet, coord },
            R1C1ParsedAtom::Col(axis) => Expr::R1C1ColRange {
                sheet,
                start: axis,
                end: axis,
            },
            R1C1ParsedAtom::Row(axis) => Expr::R1C1RowRange {
                sheet,
                start: axis,
                end: axis,
            },
        }))
    }

    fn expect_rparen(&mut self) -> Result<(), FormulaError> {
        self.skip_ws();
        match self.next().map(|t| &t.kind) {
            Some(TokenKind::RParen) => Ok(()),
            other => Err(FormulaError::UnexpectedToken(format!(
                "expected ')', found {:?}",
                other
            ))),
        }
    }

    fn parse_call_args(&mut self) -> Result<Vec<Option<Expr>>, FormulaError> {
        let mut args = Vec::new();
        self.skip_ws();
        if matches!(self.peek().map(|t| &t.kind), Some(TokenKind::RParen)) {
            self.pos += 1;
            return Ok(args);
        }

        loop {
            self.skip_ws();
            match self.peek().map(|t| &t.kind) {
                Some(TokenKind::Comma) => {
                    args.push(None);
                    self.pos += 1;
                    self.skip_ws();
                    if matches!(self.peek().map(|t| &t.kind), Some(TokenKind::RParen)) {
                        args.push(None);
                        self.pos += 1;
                        break;
                    }
                }
                Some(TokenKind::RParen) => {
                    self.pos += 1;
                    break;
                }
                _ => {
                    let expr = self.parse_expr(0)?;
                    args.push(Some(expr));
                    self.skip_ws();
                    match self.peek().map(|t| &t.kind) {
                        Some(TokenKind::Comma) => {
                            self.pos += 1;
                            self.skip_ws();
                            if matches!(self.peek().map(|t| &t.kind), Some(TokenKind::RParen)) {
                                args.push(None);
                                self.pos += 1;
                                break;
                            }
                        }
                        Some(TokenKind::RParen) => {
                            self.pos += 1;
                            break;
                        }
                        other => {
                            return Err(FormulaError::UnexpectedToken(format!(
                                "expected ',' or ')', found {:?}",
                                other
                            )));
                        }
                    }
                }
            }
        }

        Ok(args)
    }

    fn is_r1c1_cell_before_colon_a1_r_cell(&self, ident: &str) -> bool {
        let bytes = ident.as_bytes();
        if bytes.len() < 4 || !bytes[0].eq_ignore_ascii_case(&b'R') {
            return false;
        }
        let mut i = 1usize;
        let r_start = i;
        while i < bytes.len() && bytes[i].is_ascii_digit() {
            i += 1;
        }
        if i == r_start || i >= bytes.len() || !bytes[i].eq_ignore_ascii_case(&b'C') {
            return false;
        }
        i += 1;
        let c_start = i;
        while i < bytes.len() && bytes[i].is_ascii_digit() {
            i += 1;
        }
        if i == c_start || i != bytes.len() {
            return false;
        }
        let Some((off_colon, colon_tok)) = self.peek_after_ws(1) else {
            return false;
        };
        if !matches!(colon_tok.kind, TokenKind::Colon) {
            return false;
        }
        let Some((_, rhs_tok)) = self.peek_after_ws(1 + off_colon + 1) else {
            return false;
        };
        let TokenKind::Ident(rhs) = &rhs_tok.kind else {
            return false;
        };
        let rb = rhs.as_bytes();
        rb.len() >= 2
            && rb[0].eq_ignore_ascii_case(&b'R')
            && rb[1..].iter().all(|b| b.is_ascii_digit())
            && parse_ref_coord_from_token(rhs_tok).is_some()
    }

    /// Folds an atomic `CellRef : bare_CellRef` range literal (Excel `ptgArea`) directly inside
    /// `parse_prefix` before postfix `#` runs, so `AA1:AA4#` evaluates as `(AA1:AA4)#` (`#REF!`)
    /// while `AA3#:AA4#`, `INDEX(...):AA4#`, `(AA1):AA4#`, and `AA1:AA3:AA4#` keep `#` tighter
    /// than `:` on the RHS.
    fn finish_atomic_cell_or_range(
        &mut self,
        sheet: SheetRefTarget,
        start: RefCoord,
        start_span: Span,
    ) -> Expr {
        if let Some((off_colon, colon_tok)) = self.peek_after_ws(0) {
            if matches!(colon_tok.kind, TokenKind::Colon) {
                if let Some((off_rhs, rhs_tok)) = self.peek_after_ws(off_colon + 1) {
                    if let Some(end) = parse_ref_coord_from_token(rhs_tok) {
                        let rhs_span = rhs_tok.span;
                        let next_rel = off_colon + 1 + off_rhs + 1;
                        let blocked_after = self.peek_after_ws(next_rel).is_some_and(|(_, t)| {
                            matches!(t.kind, TokenKind::Bang | TokenKind::LParen)
                        });
                        if !blocked_after {
                            if self.decompile_anchor.is_some()
                                && (start.row > end.row || start.col > end.col)
                            {
                                let ((lo_r, lo_ra), (hi_r, hi_ra)) = if start.row <= end.row {
                                    ((start.row, start.abs_row), (end.row, end.abs_row))
                                } else {
                                    ((end.row, end.abs_row), (start.row, start.abs_row))
                                };
                                let ((lo_c, lo_ca), (hi_c, hi_ca)) = if start.col <= end.col {
                                    ((start.col, start.abs_col), (end.col, end.abs_col))
                                } else {
                                    ((end.col, end.abs_col), (start.col, start.abs_col))
                                };
                                self.decompile_edits.push((
                                    start_span.start,
                                    start_span.end,
                                    format!(
                                        "{}{}",
                                        format_col(lo_c, lo_ca),
                                        format_row(lo_r, lo_ra)
                                    ),
                                ));
                                self.decompile_edits.push((
                                    rhs_span.start,
                                    rhs_span.end,
                                    format!(
                                        "{}{}",
                                        format_col(hi_c, hi_ca),
                                        format_row(hi_r, hi_ra)
                                    ),
                                ));
                            }
                            self.pos += next_rel;
                            return Expr::RangeRef { sheet, start, end };
                        }
                    }
                }
            }
        }
        Expr::CellRef {
            sheet,
            coord: start,
        }
    }

    /// Excel 16 rejects split-quoted 3D sheet prefixes with a quoted RHS (`Sheet1:'Data Sheet'!B2:B4`,
    /// `'Data Sheet':'O''Brien 34'!B1:B4`) with `#NAME?`, while accepting single-quoted
    /// `'Sheet1:Data Sheet'!`, unquoted `Ident:Ident!`, and quoted-LHS `QuotedIdent:Ident!`
    /// (e.g. `'Data Sheet':Sheet1!B2:B4`) when LHS is not an A1 cell ref.
    fn try_consume_split_quoted_3d_ref(&mut self) -> Option<Result<Expr, FormulaError>> {
        let i = self.pos;
        let tok0 = self.tokens.get(i)?;
        let is_cell_coord = if !self.r1c1_fallback {
            parse_ref_coord_from_token(tok0).is_some()
        } else {
            is_r1c1_single_token_atom(tok0)
        };
        if token_as_sheet_name(tok0).is_none() || is_cell_coord {
            return None;
        }
        let tok1 = self.tokens.get(i + 1)?;
        if !matches!(tok1.kind, TokenKind::Colon) {
            return None;
        }
        let tok2 = self.tokens.get(i + 2)?;
        let _ = token_as_sheet_name(tok2)?;
        let tok3 = self.tokens.get(i + 3)?;
        if !matches!(tok3.kind, TokenKind::Bang) {
            return None;
        }
        if !matches!(tok2.kind, TokenKind::QuotedIdent(_)) {
            return None;
        }
        self.pos = i + 4;
        if let Err(err) = self.parse_sheet_qualified_ref(SheetRefTarget::Current) {
            return Some(Err(err));
        }
        // Excel 16 parses split-quoted 3D refs (`Sheet1:'Data Sheet'!B1`,
        // `'Data Sheet':'O''Brien 34'!B1`) as a `ptgRange` (`Ref`-capable at compile time) that
        // evaluates to `#NAME?`, distinct from an error literal `#NAME?` (which strict-Ref `0x08`
        // builtins reject at compile time).
        Some(Ok(Expr::Range(
            Box::new(Expr::Error(ExcelError::Name)),
            Box::new(Expr::Error(ExcelError::Name)),
        )))
    }

    fn try_parse_sheet_target_at(&self, i: usize) -> Option<(SheetRefTarget, usize)> {
        if let Some(Token {
            kind: TokenKind::BracketGroup(book),
            ..
        }) = self.tokens.get(i)
        {
            if let Some(tok1) = self.tokens.get(i + 1) {
                if let Some(sheet) = token_as_sheet_name(tok1) {
                    if let Some(tok2) = self.tokens.get(i + 2) {
                        if matches!(tok2.kind, TokenKind::Bang) {
                            return Some((
                                SheetRefTarget::External {
                                    workbook: book.clone(),
                                    sheet,
                                },
                                i + 3,
                            ));
                        }
                    }
                }
            }
        }
        let tok0 = self.tokens.get(i)?;
        let s1 = token_as_sheet_name(tok0)?;
        if let Some(tok1) = self.tokens.get(i + 1) {
            if matches!(tok1.kind, TokenKind::Bang) {
                if let Some((book, sh)) = split_quoted_external_sheet(&tok0.kind, &s1) {
                    return Some((
                        SheetRefTarget::External {
                            workbook: book,
                            sheet: sh,
                        },
                        i + 2,
                    ));
                }
                if let Some((a, b)) = split_quoted_3d_sheet(&tok0.kind, &s1) {
                    return Some((SheetRefTarget::SheetRange(a, b), i + 2));
                }
                return Some((SheetRefTarget::Sheet(s1), i + 2));
            }
            let is_cell_coord = if !self.r1c1_fallback {
                parse_ref_coord_from_token(tok0).is_some()
            } else {
                is_r1c1_single_token_atom(tok0)
            };
            if matches!(tok1.kind, TokenKind::Colon) && !is_cell_coord {
                if let Some(tok2) = self.tokens.get(i + 2) {
                    if !matches!(tok2.kind, TokenKind::QuotedIdent(_)) {
                        if let Some(s2) = token_as_sheet_name(tok2) {
                            if let Some(tok3) = self.tokens.get(i + 3) {
                                if matches!(tok3.kind, TokenKind::Bang) {
                                    return Some((SheetRefTarget::SheetRange(s1, s2), i + 4));
                                }
                            }
                        }
                    }
                }
            }
        }
        None
    }

    fn parse_sheet_qualified_ref(&mut self, target: SheetRefTarget) -> Result<Expr, FormulaError> {
        self.skip_ws();
        if !self.r1c1_fallback {
            if let Some(row_expr) = self.try_parse_row_range(target.clone()) {
                return Ok(row_expr);
            }
            if let Some(col_expr) = self.try_parse_col_range(target.clone()) {
                return Ok(col_expr);
            }
            if !self.ooxml_mode {
                if let Some(Token {
                    kind: TokenKind::Ident(ref raw_ident),
                    span: t0_span,
                }) = self.peek()
                {
                    let has_adj_bracket = self.peek_at(1).is_some_and(|t1| {
                        matches!(t1.kind, TokenKind::BracketGroup(_))
                            && t1.span.start == t0_span.end
                    });
                    if (has_adj_bracket
                        && (is_r1c1_bracket_starter(raw_ident)
                            || parse_r1c1_atom_at(self.tokens, self.pos).is_some()))
                        || (!has_adj_bracket
                            && is_a1_unambiguous_r1c1_ident(raw_ident)
                            && !self.is_r1c1_cell_before_colon_a1_r_cell(raw_ident))
                    {
                        return Err(FormulaError::LetA1ParamCollision(raw_ident.clone()));
                    }
                }
            }
        } else if let Some(res) = self.try_consume_r1c1_ref(target.clone()) {
            return res;
        }
        let r1c1_fallback = self.r1c1_fallback;
        let ooxml_mode = self.ooxml_mode;
        let tok = self.next().ok_or(FormulaError::UnexpectedEof)?;
        let tok_span = tok.span;
        if !r1c1_fallback {
            if let Some(coord) = parse_ref_coord_from_token(tok) {
                return Ok(self.finish_atomic_cell_or_range(target, coord, tok_span));
            }
        }
        if let TokenKind::Error(e) = &tok.kind {
            return Ok(Expr::Error(*e));
        }
        if let TokenKind::Ident(name) = &tok.kind {
            let ident_name = name.clone();
            if let Some(Token {
                kind: TokenKind::BracketGroup(raw),
                ..
            }) = self.peek()
            {
                let spec = parse_structured_ref_spec(raw)?;
                self.pos += 1;
                return Ok(Expr::StructuredRef {
                    sheet: target,
                    table: Some(ident_name),
                    spec,
                });
            }
            let clean = if ooxml_mode {
                strip_xlpm_prefix(&ident_name)
            } else {
                ident_name
            };
            if self.decompile_anchor.is_some()
                && ((r1c1_fallback && is_a1_param_collision(&clean))
                    || (!r1c1_fallback && is_a1_unambiguous_r1c1_ident(&clean)))
            {
                self.decompile_edits
                    .push((tok_span.start, tok_span.end, format!("'{clean}'")));
            }
            return Ok(match target {
                SheetRefTarget::Current => Expr::Name(clean),
                other => Expr::ScopedName {
                    sheet: other,
                    name: clean,
                },
            });
        }
        Err(FormulaError::InvalidReference(format!("{:?}", tok.kind)))
    }

    fn parse_array_literal(&mut self) -> Result<Expr, FormulaError> {
        self.pos += 1; // consume '{'
        self.skip_ws();
        if matches!(self.peek().map(|t| &t.kind), Some(TokenKind::RBrace)) {
            return Err(FormulaError::UnexpectedToken(
                "empty array literal".to_string(),
            ));
        }

        let mut rows: Vec<Vec<Expr>> = Vec::new();
        let mut current_row: Vec<Expr> = Vec::new();
        let mut expected_cols: Option<usize> = None;

        loop {
            let elem = self.parse_array_elem()?;
            current_row.push(elem);
            self.skip_ws();
            match self.peek().map(|t| &t.kind) {
                Some(TokenKind::Comma) => {
                    self.pos += 1;
                }
                Some(TokenKind::Semicolon) => {
                    self.pos += 1;
                    if let Some(cols) = expected_cols {
                        if current_row.len() != cols {
                            return Err(FormulaError::UnexpectedToken(
                                "ragged array literal".to_string(),
                            ));
                        }
                    } else {
                        expected_cols = Some(current_row.len());
                    }
                    rows.push(std::mem::take(&mut current_row));
                }
                Some(TokenKind::RBrace) => {
                    self.pos += 1;
                    if let Some(cols) = expected_cols {
                        if current_row.len() != cols {
                            return Err(FormulaError::UnexpectedToken(
                                "ragged array literal".to_string(),
                            ));
                        }
                    }
                    rows.push(current_row);
                    break;
                }
                other => {
                    return Err(FormulaError::UnexpectedToken(format!(
                        "expected ',', ';', or '}}' in array literal, found {:?}",
                        other
                    )));
                }
            }
        }

        Ok(Expr::ArrayLit(rows))
    }

    fn parse_array_elem(&mut self) -> Result<Expr, FormulaError> {
        self.skip_ws();
        let tok = self.peek().ok_or(FormulaError::UnexpectedEof)?;
        match &tok.kind {
            TokenKind::Plus => {
                self.pos += 1;
                self.skip_ws();
                match self.next().map(|t| &t.kind) {
                    Some(TokenKind::Number { value, .. }) => Ok(Expr::Unary {
                        op: UnaryOp::Plus,
                        expr: Box::new(Expr::Number(*value)),
                    }),
                    other => Err(FormulaError::UnexpectedToken(format!(
                        "expected number after '+' in array literal, found {:?}",
                        other
                    ))),
                }
            }
            TokenKind::Minus => {
                self.pos += 1;
                self.skip_ws();
                match self.next().map(|t| &t.kind) {
                    Some(TokenKind::Number { value, .. }) => Ok(Expr::Unary {
                        op: UnaryOp::Minus,
                        expr: Box::new(Expr::Number(*value)),
                    }),
                    other => Err(FormulaError::UnexpectedToken(format!(
                        "expected number after '-' in array literal, found {:?}",
                        other
                    ))),
                }
            }
            TokenKind::Number { value, .. } => {
                let v = *value;
                self.pos += 1;
                Ok(Expr::Number(v))
            }
            TokenKind::StringLit(s) => {
                let s = s.clone();
                self.pos += 1;
                Ok(Expr::Text(s))
            }
            TokenKind::Error(e) => {
                let e = *e;
                self.pos += 1;
                Ok(Expr::Error(e))
            }
            TokenKind::Ident(ident) if ident.eq_ignore_ascii_case("TRUE") => {
                self.pos += 1;
                Ok(Expr::Bool(true))
            }
            TokenKind::Ident(ident) if ident.eq_ignore_ascii_case("FALSE") => {
                self.pos += 1;
                Ok(Expr::Bool(false))
            }
            other => Err(FormulaError::UnexpectedToken(format!(
                "invalid array literal element: {:?}",
                other
            ))),
        }
    }

    fn try_parse_col_range(&mut self, sheet: SheetRefTarget) -> Option<Expr> {
        let t1 = self.peek()?;
        let t1_span = t1.span;
        let (col1, abs1) = parse_col_token(t1)?;
        let (off_colon, colon_tok) = self.peek_after_ws(1)?;
        if !matches!(colon_tok.kind, TokenKind::Colon) {
            return None;
        }
        let (off_rhs, rhs_tok) = self.peek_after_ws(1 + off_colon + 1)?;
        let rhs_span = rhs_tok.span;
        let (col2, abs2) = parse_col_token(rhs_tok)?;
        // Reject if rhs is followed immediately by `(` or `!`
        if let Some((_, after)) = self.peek_after_ws(1 + off_colon + 1 + off_rhs + 1) {
            if matches!(after.kind, TokenKind::LParen | TokenKind::Bang) {
                return None;
            }
        }
        if self.decompile_anchor.is_some() && col1 > col2 {
            self.decompile_edits
                .push((t1_span.start, t1_span.end, format_col(col2, abs2)));
            self.decompile_edits
                .push((rhs_span.start, rhs_span.end, format_col(col1, abs1)));
        }
        self.pos += 1 + off_colon + 1 + off_rhs + 1;
        Some(Expr::ColRange {
            sheet,
            start_col: col1,
            end_col: col2,
            abs_start: abs1,
            abs_end: abs2,
        })
    }

    fn try_parse_row_range(&mut self, sheet: SheetRefTarget) -> Option<Expr> {
        let t1 = self.peek()?;
        let t1_span = t1.span;
        let (row1, abs1) = parse_row_token(t1)?;
        let (off_colon, colon_tok) = self.peek_after_ws(1)?;
        if !matches!(colon_tok.kind, TokenKind::Colon) {
            return None;
        }
        let (off_rhs, rhs_tok) = self.peek_after_ws(1 + off_colon + 1)?;
        let rhs_span = rhs_tok.span;
        let (row2, abs2) = parse_row_token(rhs_tok)?;
        if self.decompile_anchor.is_some() && row1 > row2 {
            self.decompile_edits
                .push((t1_span.start, t1_span.end, format_row(row2, abs2)));
            self.decompile_edits
                .push((rhs_span.start, rhs_span.end, format_row(row1, abs1)));
        }
        self.pos += 1 + off_colon + 1 + off_rhs + 1;
        Some(Expr::RowRange {
            sheet,
            start_row: row1,
            end_row: row2,
            abs_start: abs1,
            abs_end: abs2,
        })
    }

    fn peek_after_ws(&self, mut rel_offset: usize) -> Option<(usize, &Token)> {
        let mut skipped = 0usize;
        while let Some(tok) = self.peek_at(rel_offset) {
            if matches!(tok.kind, TokenKind::Whitespace) {
                rel_offset += 1;
                skipped += 1;
            } else {
                return Some((skipped, tok));
            }
        }
        None
    }
}

fn split_quoted_external_sheet(kind: &TokenKind, name: &str) -> Option<(String, String)> {
    if matches!(kind, TokenKind::QuotedIdent(_)) && name.starts_with('[') {
        if let Some(close) = name[1..].find(']') {
            let book = &name[1..1 + close];
            let sheet = &name[1 + close + 1..];
            if !book.is_empty() && !sheet.is_empty() {
                return Some((book.to_string(), sheet.to_string()));
            }
        }
    }
    None
}

fn split_quoted_3d_sheet(kind: &TokenKind, name: &str) -> Option<(String, String)> {
    if matches!(kind, TokenKind::QuotedIdent(_)) {
        if let Some((a, b)) = name.split_once(':') {
            if !a.is_empty() && !b.is_empty() {
                return Some((a.to_string(), b.to_string()));
            }
        }
    }
    None
}

fn token_as_sheet_name(tok: &Token) -> Option<String> {
    match &tok.kind {
        TokenKind::Ident(s) | TokenKind::QuotedIdent(s) => Some(s.clone()),
        TokenKind::Number {
            value,
            is_plain_int: true,
        } => {
            if *value >= 0.0 && value.fract() == 0.0 {
                Some((*value as u64).to_string())
            } else {
                None
            }
        }
        _ => None,
    }
}

fn can_start_primary(kind: &TokenKind) -> bool {
    matches!(
        kind,
        TokenKind::Ident(_)
            | TokenKind::RefIdent(_)
            | TokenKind::QuotedIdent(_)
            | TokenKind::BracketGroup(_)
            | TokenKind::LParen
    )
}

fn infix_binary_op(kind: &TokenKind) -> Option<(BinaryOp, u8, u8)> {
    Some(match kind {
        TokenKind::Eq => (BinaryOp::Eq, 10, 11),
        TokenKind::Ne => (BinaryOp::Ne, 10, 11),
        TokenKind::Lt => (BinaryOp::Lt, 10, 11),
        TokenKind::Le => (BinaryOp::Le, 10, 11),
        TokenKind::Gt => (BinaryOp::Gt, 10, 11),
        TokenKind::Ge => (BinaryOp::Ge, 10, 11),
        TokenKind::Amp => (BinaryOp::Concat, 20, 21),
        TokenKind::Plus => (BinaryOp::Add, 30, 31),
        TokenKind::Minus => (BinaryOp::Sub, 30, 31),
        TokenKind::Star => (BinaryOp::Mul, 40, 41),
        TokenKind::Slash => (BinaryOp::Div, 40, 41),
        TokenKind::Caret => (BinaryOp::Power, 50, 51),
        _ => return None,
    })
}

fn combine_range(lhs: Expr, rhs: Expr) -> Result<Expr, FormulaError> {
    match (lhs, rhs) {
        (
            Expr::CellRef {
                sheet: s1,
                coord: start,
            },
            Expr::CellRef {
                sheet: s2,
                coord: end,
            },
        ) => {
            let sheet = match (s1, s2) {
                (s, SheetRefTarget::Current) => s,
                // P58-T04B: Explicit `Sheet!A1:Sheet!C3` (both sides explicitly qualified) compiles
                // in Excel 16 as a runtime `ptgRange` (`:`) between two `CellRef`s so missing
                // sheets (`NoSuch!A1:NoSuch!C3`) evaluate to `#REF!` (`ISREF=FALSE`) while valid
                // sheets evaluate to the bounding `SheetArea`.
                (SheetRefTarget::Sheet(a), SheetRefTarget::Sheet(b)) => {
                    return Ok(Expr::Range(
                        Box::new(Expr::CellRef {
                            sheet: SheetRefTarget::Sheet(a),
                            coord: start,
                        }),
                        Box::new(Expr::CellRef {
                            sheet: SheetRefTarget::Sheet(b),
                            coord: end,
                        }),
                    ));
                }
                (
                    SheetRefTarget::External {
                        workbook: w1,
                        sheet: s1,
                    },
                    SheetRefTarget::External {
                        workbook: w2,
                        sheet: s2,
                    },
                ) if w1.eq_ignore_ascii_case(&w2) && s1.eq_ignore_ascii_case(&s2) => {
                    SheetRefTarget::External {
                        workbook: w1,
                        sheet: s1,
                    }
                }
                (SheetRefTarget::Current, other) => {
                    return Ok(Expr::Range(
                        Box::new(Expr::CellRef {
                            sheet: SheetRefTarget::Current,
                            coord: start,
                        }),
                        Box::new(Expr::CellRef {
                            sheet: other,
                            coord: end,
                        }),
                    ));
                }
                _ => return Ok(Expr::Error(ExcelError::Value)),
            };
            Ok(Expr::RangeRef { sheet, start, end })
        }
        (
            Expr::R1C1Ref {
                sheet: s1,
                coord: start,
            },
            Expr::R1C1Ref {
                sheet: s2,
                coord: end,
            },
        ) => {
            let sheet = match (s1, s2) {
                (s, SheetRefTarget::Current) => s,
                (SheetRefTarget::Sheet(a), SheetRefTarget::Sheet(b)) => {
                    return Ok(Expr::Range(
                        Box::new(Expr::R1C1Ref {
                            sheet: SheetRefTarget::Sheet(a),
                            coord: start,
                        }),
                        Box::new(Expr::R1C1Ref {
                            sheet: SheetRefTarget::Sheet(b),
                            coord: end,
                        }),
                    ));
                }
                (
                    SheetRefTarget::External {
                        workbook: w1,
                        sheet: s1,
                    },
                    SheetRefTarget::External {
                        workbook: w2,
                        sheet: s2,
                    },
                ) if w1.eq_ignore_ascii_case(&w2) && s1.eq_ignore_ascii_case(&s2) => {
                    SheetRefTarget::External {
                        workbook: w1,
                        sheet: s1,
                    }
                }
                (SheetRefTarget::Current, other) => {
                    return Ok(Expr::Range(
                        Box::new(Expr::R1C1Ref {
                            sheet: SheetRefTarget::Current,
                            coord: start,
                        }),
                        Box::new(Expr::R1C1Ref {
                            sheet: other,
                            coord: end,
                        }),
                    ));
                }
                _ => return Ok(Expr::Error(ExcelError::Value)),
            };
            Ok(Expr::R1C1Range { sheet, start, end })
        }
        (Expr::Error(e), _) | (_, Expr::Error(e)) => Ok(Expr::Error(e)),
        (l, r) => Ok(Expr::Range(Box::new(l), Box::new(r))),
    }
}

pub(crate) fn parse_ref_coord_from_token(tok: &Token) -> Option<RefCoord> {
    let raw = match &tok.kind {
        TokenKind::Ident(s) | TokenKind::RefIdent(s) => s.as_str(),
        _ => return None,
    };
    parse_a1_ref(raw)
}

pub(crate) fn parse_a1_ref(raw: &str) -> Option<RefCoord> {
    let mut s = raw;
    let abs_col = if let Some(rest) = s.strip_prefix('$') {
        s = rest;
        true
    } else {
        false
    };

    let alpha_end = s.bytes().position(|b| !b.is_ascii_alphabetic())?;
    if alpha_end == 0 || alpha_end > 3 {
        return None;
    }
    let col_part = &s[..alpha_end];
    let mut row_part = &s[alpha_end..];
    let abs_row = if let Some(rest) = row_part.strip_prefix('$') {
        row_part = rest;
        true
    } else {
        false
    };

    if row_part.is_empty()
        || row_part.starts_with('0')
        || !row_part.bytes().all(|b| b.is_ascii_digit())
    {
        return None;
    }

    let col = letters_to_col(col_part).ok()?;
    let row_1based: u32 = row_part.parse().ok()?;
    if row_1based == 0 || row_1based > MAX_ROWS {
        return None;
    }

    Some(RefCoord {
        row: row_1based - 1,
        col,
        abs_row,
        abs_col,
    })
}

fn parse_col_token(tok: &Token) -> Option<(u16, bool)> {
    let raw = match &tok.kind {
        TokenKind::Ident(s) | TokenKind::RefIdent(s) => s.as_str(),
        _ => return None,
    };
    let (letters, abs) = if let Some(rest) = raw.strip_prefix('$') {
        (rest, true)
    } else {
        (raw, false)
    };
    if letters.is_empty() || letters.len() > 3 || !letters.bytes().all(|b| b.is_ascii_alphabetic())
    {
        return None;
    }
    let col = letters_to_col(letters).ok()?;
    Some((col, abs))
}

fn parse_row_token(tok: &Token) -> Option<(u32, bool)> {
    match &tok.kind {
        TokenKind::Number {
            value,
            is_plain_int: true,
        } => {
            if *value >= 1.0 && *value <= MAX_ROWS as f64 && value.fract() == 0.0 {
                Some((*value as u32 - 1, false))
            } else {
                None
            }
        }
        TokenKind::RefIdent(raw) => {
            let digits = raw.strip_prefix('$')?;
            if digits.is_empty()
                || digits.starts_with('0')
                || !digits.bytes().all(|b| b.is_ascii_digit())
            {
                return None;
            }
            let r1: u32 = digits.parse().ok()?;
            if r1 == 0 || r1 > MAX_ROWS {
                return None;
            }
            Some((r1 - 1, true))
        }
        _ => None,
    }
}

fn parse_bounded_nz_digits(digits: &[u8], max_val: u32) -> Option<u32> {
    if digits.is_empty() || !digits.iter().all(u8::is_ascii_digit) {
        return None;
    }
    let nz_idx = digits.iter().position(|&c| c != b'0')?;
    let s = std::str::from_utf8(&digits[nz_idx..]).ok()?;
    let v = s.parse::<u32>().ok()?;
    if v >= 1 && v <= max_val {
        Some(v)
    } else {
        None
    }
}

fn is_a1_param_collision(name: &str) -> bool {
    if name.is_empty() || !name.is_ascii() {
        return false;
    }
    let Some(alpha_end) = name.bytes().position(|b| !b.is_ascii_alphabetic()) else {
        return false;
    };
    if alpha_end == 0 || alpha_end > 3 {
        return false;
    }
    let col_part = &name[..alpha_end];
    let row_part = &name.as_bytes()[alpha_end..];
    letters_to_col(col_part).is_ok() && parse_bounded_nz_digits(row_part, MAX_ROWS).is_some()
}

fn is_r1c1_param_collision(name: &str) -> bool {
    if name.is_empty() || !name.is_ascii() {
        return false;
    }
    let b = name.as_bytes();
    match b[0] {
        b'C' | b'c' => b.len() == 1 || parse_bounded_nz_digits(&b[1..], MAX_COLS as u32).is_some(),
        b'R' | b'r' => {
            if b.len() == 1 {
                return true;
            }
            if let Some(c_rel) = b[1..].iter().position(|&ch| ch == b'C' || ch == b'c') {
                let row_digits = &b[1..1 + c_rel];
                let col_digits = &b[1 + c_rel + 1..];
                let row_ok = row_digits.is_empty()
                    || parse_bounded_nz_digits(row_digits, MAX_ROWS).is_some();
                let col_ok = col_digits.is_empty()
                    || parse_bounded_nz_digits(col_digits, MAX_COLS as u32).is_some();
                row_ok && col_ok
            } else {
                parse_bounded_nz_digits(&b[1..], MAX_ROWS).is_some()
            }
        }
        _ => false,
    }
}

#[derive(Debug, Clone, Copy)]
enum R1C1ParsedAtom {
    Cell(R1C1Coord),
    Col(AstR1C1Axis),
    Row(AstR1C1Axis),
}

#[inline]
fn resolve_r1c1_row_mod(axis: AstR1C1Axis, anchor_row0: u32) -> (u32, bool) {
    match axis {
        AstR1C1Axis::Abs(r) => (r, true),
        AstR1C1Axis::Rel(dr) => (
            ((anchor_row0 as i64 + dr as i64) as u32) & (MAX_ROWS - 1),
            false,
        ),
    }
}

#[inline]
fn resolve_r1c1_col_mod(axis: AstR1C1Axis, anchor_col0: u16) -> (u16, bool) {
    match axis {
        AstR1C1Axis::Abs(c) => (c as u16, true),
        AstR1C1Axis::Rel(dc) => (
            (((anchor_col0 as i64 + dc as i64) as u32) & (MAX_COLS as u32 - 1)) as u16,
            false,
        ),
    }
}

#[inline]
fn decompile_r1c1_cell_atom(coord: R1C1Coord, anchor_row0: u32, anchor_col0: u16) -> String {
    let (row, abs_row) = resolve_r1c1_row_mod(coord.row, anchor_row0);
    let (col, abs_col) = resolve_r1c1_col_mod(coord.col, anchor_col0);
    format_ref_coord(RefCoord {
        row,
        col,
        abs_row,
        abs_col,
    })
}

/// P48-T01 (`EXCEL.EXE 20468` `0x008664b8`, `0x008232b1`): returns `true` for single-token R1C1
/// designators that cannot be valid A1 cell coordinates (`C`, `R`, `RC`, `R<1..=MAX_ROWS>C<digits>`),
/// while keeping `RC1..RC1048576` (`row_digits.is_empty() && !col_digits.is_empty()`) in A1 mode.
fn is_a1_unambiguous_r1c1_ident(raw: &str) -> bool {
    if raw.is_empty() || !raw.is_ascii() {
        return false;
    }
    let b = raw.as_bytes();
    match b[0] {
        b'C' | b'c' => b.len() == 1,
        b'R' | b'r' => {
            if b.len() == 1 {
                return true;
            }
            if let Some(c_rel) = b[1..].iter().position(|&ch| ch == b'C' || ch == b'c') {
                let row_digits = &b[1..1 + c_rel];
                let col_digits = &b[1 + c_rel + 1..];
                if !row_digits.iter().all(u8::is_ascii_digit)
                    || !col_digits.iter().all(u8::is_ascii_digit)
                {
                    return false;
                }
                (row_digits.is_empty() && col_digits.is_empty())
                    || parse_bounded_nz_digits(row_digits, MAX_ROWS).is_some()
            } else {
                false
            }
        }
        _ => false,
    }
}

fn is_r1c1_bracket_starter(raw: &str) -> bool {
    if raw.is_empty() || !raw.is_ascii() {
        return false;
    }
    let b = raw.as_bytes();
    match b[0] {
        b'C' | b'c' => b.len() == 1,
        b'R' | b'r' => {
            if b.len() == 1 {
                return true;
            }
            if matches!(b[b.len() - 1], b'C' | b'c') {
                b[1..b.len() - 1].iter().all(u8::is_ascii_digit)
            } else {
                false
            }
        }
        _ => false,
    }
}

fn is_r1c1_single_token_atom(tok: &Token) -> bool {
    let TokenKind::Ident(raw) = &tok.kind else {
        return false;
    };
    is_r1c1_param_collision(raw)
}

/// Parses `[+|-][<digits>]` with no internal whitespace and `|delta| <= max_abs`
/// (`P48-T02`, `EXCEL.EXE 20468` `0x00821ce5..0x00821d38` + `0x00827809`,
/// `ev_2e2292e90f1e84b69c34fa9f3984c5373598248eb8975e2d55d780ccf27e88f8`,
/// `ev_cbcbf5170b842bd8beff6e83b8ac5b24f0e3946b54eddaf77a8e4feba12e618a`,
/// `ev_3de7739564127d748c410c80c45f9d54cad4473eff121183b0e8ff6adb70e91d`):
/// empty `[]`, `[+]`, and `[-]` all evaluate to relative offset `0`.
fn parse_r1c1_rel_offset_strict(raw: &str, max_abs: i32) -> Option<i32> {
    let b = raw.as_bytes();
    if b.is_empty() {
        return Some(0);
    }
    let (sign, digits) = match b[0] {
        b'-' => (-1i64, &b[1..]),
        b'+' => (1i64, &b[1..]),
        _ => (1i64, b),
    };
    if digits.is_empty() {
        return Some(0);
    }
    if !digits.iter().all(u8::is_ascii_digit) {
        return None;
    }
    let mut acc: i64 = 0;
    let lim = max_abs as i64;
    for &d in digits {
        acc = acc * 10 + (d - b'0') as i64;
        if acc > lim {
            return None;
        }
    }
    Some((sign * acc) as i32)
}

#[inline]
fn is_adjacent_token(tokens: &[Token], prev_idx: usize, next_idx: usize) -> bool {
    match (tokens.get(prev_idx), tokens.get(next_idx)) {
        (Some(a), Some(b)) => b.span.start == a.span.end,
        _ => false,
    }
}

/// Parses a full R1C1 cell, column, or row reference starting at `tokens[i]` (`P47-T01` & `P48-T03`,
/// `EXCEL.EXE 20468` `0x008232b1` -> `0x00821b4d..0x00821de5` -> `0x00827809`,
/// `ev_e5ade99c0a2806c459b9bdbaaeabf9cf302517665f2318f5022d9414b5d5b1b5`).
fn parse_r1c1_atom_at(
    tokens: &[Token],
    i: usize,
) -> Option<Result<(R1C1ParsedAtom, usize), FormulaError>> {
    let tok0 = tokens.get(i)?;
    let TokenKind::Ident(raw) = &tok0.kind else {
        return None;
    };
    if raw.is_empty() || !raw.is_ascii() {
        return None;
    };
    let b = raw.as_bytes();
    match b[0] {
        b'C' | b'c' => {
            if b.len() == 1 {
                if is_adjacent_token(tokens, i, i + 1) {
                    if let Some(Token {
                        kind: TokenKind::BracketGroup(dc_str),
                        ..
                    }) = tokens.get(i + 1)
                    {
                        let Some(dc) = parse_r1c1_rel_offset_strict(dc_str, (MAX_COLS - 1) as i32)
                        else {
                            return Some(Err(FormulaError::InvalidReference(format!(
                                "invalid R1C1 column offset 'C[{dc_str}]'"
                            ))));
                        };
                        if is_adjacent_token(tokens, i + 1, i + 2)
                            && matches!(
                                tokens.get(i + 2).map(|t| &t.kind),
                                Some(TokenKind::Ident(_) | TokenKind::BracketGroup(_))
                            )
                        {
                            return Some(Err(FormulaError::InvalidReference(format!(
                                "unexpected trailing token after 'C[{dc_str}]'"
                            ))));
                        }
                        return Some(Ok((R1C1ParsedAtom::Col(AstR1C1Axis::Rel(dc)), i + 2)));
                    }
                }
                return Some(Ok((R1C1ParsedAtom::Col(AstR1C1Axis::Rel(0)), i + 1)));
            }
            if !b[1..].iter().all(u8::is_ascii_digit) {
                return None;
            }
            let has_adj_br = is_adjacent_token(tokens, i, i + 1)
                && matches!(
                    tokens.get(i + 1).map(|t| &t.kind),
                    Some(TokenKind::BracketGroup(_))
                );
            let Some(c1) = parse_bounded_nz_digits(&b[1..], MAX_COLS as u32) else {
                // P49-T03: OOB absolute R1C1 column followed by `[...]` (`C0[1]`, `C16385[1]`)
                // is a compile-time syntax error rather than a structured reference.
                if has_adj_br {
                    return Some(Err(FormulaError::InvalidReference(format!(
                        "out-of-bounds R1C1 column with bracket '{raw}'"
                    ))));
                }
                return None;
            };
            if has_adj_br {
                return Some(Err(FormulaError::InvalidReference(format!(
                    "invalid bracket after absolute R1C1 column '{raw}'"
                ))));
            }
            Some(Ok((R1C1ParsedAtom::Col(AstR1C1Axis::Abs(c1 - 1)), i + 1)))
        }
        b'R' | b'r' => {
            if b.len() == 1 {
                if is_adjacent_token(tokens, i, i + 1) {
                    if let Some(Token {
                        kind: TokenKind::BracketGroup(dr_str),
                        ..
                    }) = tokens.get(i + 1)
                    {
                        let Some(dr) = parse_r1c1_rel_offset_strict(dr_str, (MAX_ROWS - 1) as i32)
                        else {
                            return Some(Err(FormulaError::InvalidReference(format!(
                                "invalid R1C1 row offset 'R[{dr_str}]'"
                            ))));
                        };
                        let row_axis = AstR1C1Axis::Rel(dr);
                        if is_adjacent_token(tokens, i + 1, i + 2) {
                            match tokens.get(i + 2).map(|t| &t.kind) {
                                Some(TokenKind::Ident(c_ident)) => {
                                    let cb = c_ident.as_bytes();
                                    if cb.is_empty() || !matches!(cb[0], b'C' | b'c') {
                                        return Some(Err(FormulaError::InvalidReference(format!(
                                            "invalid R1C1 column tail '{c_ident}' after 'R[{dr_str}]'"
                                        ))));
                                    }
                                    if cb.len() == 1 {
                                        if is_adjacent_token(tokens, i + 2, i + 3) {
                                            if let Some(Token {
                                                kind: TokenKind::BracketGroup(dc_str),
                                                ..
                                            }) = tokens.get(i + 3)
                                            {
                                                let Some(dc) = parse_r1c1_rel_offset_strict(
                                                    dc_str,
                                                    (MAX_COLS - 1) as i32,
                                                ) else {
                                                    return Some(Err(
                                                        FormulaError::InvalidReference(format!(
                                                            "invalid R1C1 column offset 'C[{dc_str}]'"
                                                        )),
                                                    ));
                                                };
                                                if is_adjacent_token(tokens, i + 3, i + 4)
                                                    && matches!(
                                                        tokens.get(i + 4).map(|t| &t.kind),
                                                        Some(
                                                            TokenKind::Ident(_)
                                                                | TokenKind::BracketGroup(_)
                                                        )
                                                    )
                                                {
                                                    return Some(Err(
                                                        FormulaError::InvalidReference(
                                                            "unexpected trailing R1C1 token"
                                                                .to_string(),
                                                        ),
                                                    ));
                                                }
                                                return Some(Ok((
                                                    R1C1ParsedAtom::Cell(R1C1Coord {
                                                        row: row_axis,
                                                        col: AstR1C1Axis::Rel(dc),
                                                    }),
                                                    i + 4,
                                                )));
                                            }
                                        }
                                        return Some(Ok((
                                            R1C1ParsedAtom::Cell(R1C1Coord {
                                                row: row_axis,
                                                col: AstR1C1Axis::Rel(0),
                                            }),
                                            i + 3,
                                        )));
                                    }
                                    let Some(c1) =
                                        parse_bounded_nz_digits(&cb[1..], MAX_COLS as u32)
                                    else {
                                        return Some(Err(FormulaError::InvalidReference(format!(
                                            "invalid R1C1 column '{c_ident}'"
                                        ))));
                                    };
                                    if is_adjacent_token(tokens, i + 2, i + 3)
                                        && matches!(
                                            tokens.get(i + 3).map(|t| &t.kind),
                                            Some(TokenKind::BracketGroup(_))
                                        )
                                    {
                                        return Some(Err(FormulaError::InvalidReference(
                                            "invalid bracket after absolute R1C1 column"
                                                .to_string(),
                                        )));
                                    }
                                    return Some(Ok((
                                        R1C1ParsedAtom::Cell(R1C1Coord {
                                            row: row_axis,
                                            col: AstR1C1Axis::Abs(c1 - 1),
                                        }),
                                        i + 3,
                                    )));
                                }
                                Some(TokenKind::BracketGroup(_)) => {
                                    return Some(Err(FormulaError::InvalidReference(
                                        "unexpected second bracket after R[...]".to_string(),
                                    )));
                                }
                                _ => {}
                            }
                        }
                        return Some(Ok((R1C1ParsedAtom::Row(row_axis), i + 2)));
                    }
                }
                return Some(Ok((R1C1ParsedAtom::Row(AstR1C1Axis::Rel(0)), i + 1)));
            }

            if let Some(c_rel) = b[1..].iter().position(|&ch| ch == b'C' || ch == b'c') {
                let row_digits = &b[1..1 + c_rel];
                let col_digits = &b[1 + c_rel + 1..];
                if !row_digits.iter().all(u8::is_ascii_digit)
                    || !col_digits.iter().all(u8::is_ascii_digit)
                {
                    return None;
                }
                let has_explicit_row = !row_digits.is_empty();
                let row_axis = if !has_explicit_row {
                    AstR1C1Axis::Rel(0)
                } else if let Some(r1) = parse_bounded_nz_digits(row_digits, MAX_ROWS) {
                    AstR1C1Axis::Abs(r1 - 1)
                } else if is_adjacent_token(tokens, i, i + 1)
                    && matches!(
                        tokens.get(i + 1).map(|t| &t.kind),
                        Some(TokenKind::BracketGroup(_))
                    )
                {
                    // P49-T03: OOB `R0C1[1]`, `R0C[1]`, `R1048577C1[1]` are compile-time syntax errors.
                    return Some(Err(FormulaError::InvalidReference(format!(
                        "out-of-bounds R1C1 row in '{raw}'"
                    ))));
                } else {
                    return None;
                };
                if col_digits.is_empty() {
                    if is_adjacent_token(tokens, i, i + 1) {
                        if let Some(Token {
                            kind: TokenKind::BracketGroup(dc_str),
                            ..
                        }) = tokens.get(i + 1)
                        {
                            let Some(dc) =
                                parse_r1c1_rel_offset_strict(dc_str, (MAX_COLS - 1) as i32)
                            else {
                                return Some(Err(FormulaError::InvalidReference(format!(
                                    "invalid R1C1 column offset 'C[{dc_str}]'"
                                ))));
                            };
                            if is_adjacent_token(tokens, i + 1, i + 2)
                                && matches!(
                                    tokens.get(i + 2).map(|t| &t.kind),
                                    Some(TokenKind::Ident(_) | TokenKind::BracketGroup(_))
                                )
                            {
                                return Some(Err(FormulaError::InvalidReference(
                                    "unexpected trailing R1C1 token".to_string(),
                                )));
                            }
                            return Some(Ok((
                                R1C1ParsedAtom::Cell(R1C1Coord {
                                    row: row_axis,
                                    col: AstR1C1Axis::Rel(dc),
                                }),
                                i + 2,
                            )));
                        }
                    }
                    return Some(Ok((
                        R1C1ParsedAtom::Cell(R1C1Coord {
                            row: row_axis,
                            col: AstR1C1Axis::Rel(0),
                        }),
                        i + 1,
                    )));
                }
                let has_adj_br = is_adjacent_token(tokens, i, i + 1)
                    && matches!(
                        tokens.get(i + 1).map(|t| &t.kind),
                        Some(TokenKind::BracketGroup(_))
                    );
                let Some(c1) = parse_bounded_nz_digits(col_digits, MAX_COLS as u32) else {
                    if has_explicit_row || has_adj_br {
                        return Some(Err(FormulaError::InvalidReference(format!(
                            "out-of-bounds R1C1 column in '{raw}'"
                        ))));
                    }
                    return None;
                };
                if has_adj_br {
                    return Some(Err(FormulaError::InvalidReference(format!(
                        "invalid bracket after absolute R1C1 cell '{raw}'"
                    ))));
                }
                Some(Ok((
                    R1C1ParsedAtom::Cell(R1C1Coord {
                        row: row_axis,
                        col: AstR1C1Axis::Abs(c1 - 1),
                    }),
                    i + 1,
                )))
            } else {
                if !b[1..].iter().all(u8::is_ascii_digit) {
                    return None;
                }
                let has_adj_br = is_adjacent_token(tokens, i, i + 1)
                    && matches!(
                        tokens.get(i + 1).map(|t| &t.kind),
                        Some(TokenKind::BracketGroup(_))
                    );
                let Some(r1) = parse_bounded_nz_digits(&b[1..], MAX_ROWS) else {
                    // P49-T03: OOB absolute R1C1 row followed by `[...]` (`R0[1]`, `R1048577[1]`)
                    // is a compile-time syntax error rather than a structured reference.
                    if has_adj_br {
                        return Some(Err(FormulaError::InvalidReference(format!(
                            "out-of-bounds R1C1 row with bracket '{raw}'"
                        ))));
                    }
                    return None;
                };
                if has_adj_br {
                    return Some(Err(FormulaError::InvalidReference(format!(
                        "invalid bracket after absolute R1C1 row '{raw}'"
                    ))));
                }
                Some(Ok((R1C1ParsedAtom::Row(AstR1C1Axis::Abs(r1 - 1)), i + 1)))
            }
        }
        _ => None,
    }
}

fn strip_prefix_ci<'a>(s: &'a str, prefix: &str) -> &'a str {
    if s.len() > prefix.len()
        && s.is_char_boundary(prefix.len())
        && s[..prefix.len()].eq_ignore_ascii_case(prefix)
    {
        &s[prefix.len()..]
    } else {
        s
    }
}

fn strip_xlpm_prefix(raw: &str) -> String {
    strip_prefix_ci(raw, "_xlpm.").to_string()
}

fn normalize_call_name(raw: &str, ooxml_mode: bool) -> String {
    let s = strip_prefix_ci(raw, "_xlfn.");
    let s = strip_prefix_ci(s, "_xlws.");
    let s = strip_prefix_ci(s, "_xleta.");
    let s = if ooxml_mode {
        strip_prefix_ci(s, "_xlpm.")
    } else {
        s
    };
    s.to_ascii_uppercase()
}

/// P47-T07 (`EXCEL.EXE 20468` `rgfn @ 0x02c8e460` / `0x02c908c0`, `0x0041cfe0`, `0x00934687`,
/// `0x0086219c`, `0x00934d16..0x00934ef5`,
/// `ev_47472d40b6d6c6cb1290f0ae429c70f3486256066c816c3e946a0bc144e1cb67`,
/// `ev_15b1118b41c8f78fa50d337e78148bf85e83466935bbbb16b909e7ef7ea7da72`,
/// `ev_79c71d8b06dbac662e3c8fc25f45a9fedd6b8b51bc2519fb44fe1ed3d763fd8f`,
/// `ev_48540a41014906c4d56f1b6b0ee11abaeb0aed9b664cacf4bf254b6bf5d2a486`,
/// `ev_f61cc812b39ce8de5192d94b3aa8252cad08e587e68e3d996bf5e9f62bd706e7`,
/// `ev_63440e7910726cd58ff561fa03c2e0fdfb08fe0fcece4211ea3fa2d9c50ec36c`):
/// Exact parse-time `(name, min_args, max_args, step_byte_17, trail_opt_bit2_18)` table extracted
/// directly from `EXCEL.EXE 20468` `rgfn` descriptors.
const EXCEL_RGFN_ARITY_TABLE: &[(&str, u8, u8, u8, bool)] = &[
    ("ABS", 1, 1, 0x00, false),
    ("ACCRINT", 6, 8, 0x00, false),
    ("ACCRINTM", 4, 5, 0x00, false),
    ("ACOS", 1, 1, 0x00, false),
    ("ACOSH", 1, 1, 0x00, false),
    ("ACOT", 1, 1, 0x00, false),
    ("ACOTH", 1, 1, 0x00, false),
    ("ADDRESS", 2, 5, 0x00, false),
    ("AGGREGATE", 3, 254, 0x21, false),
    ("AMORDEGRC", 6, 7, 0x00, false),
    ("AMORLINC", 6, 7, 0x00, false),
    ("ANCHORARRAY", 1, 1, 0x00, false),
    ("AND", 1, 255, 0x01, false),
    ("ARABIC", 1, 1, 0x00, false),
    ("AREAS", 1, 1, 0x00, false),
    ("ARRAYTOTEXT", 1, 2, 0x00, false),
    ("ASC", 1, 1, 0x00, false),
    ("ASIN", 1, 1, 0x00, false),
    ("ASINH", 1, 1, 0x00, false),
    ("ATAN", 1, 1, 0x00, false),
    ("ATAN2", 2, 2, 0x00, false),
    ("ATANH", 1, 1, 0x00, false),
    ("AVEDEV", 1, 255, 0x01, false),
    ("AVERAGE", 1, 255, 0x01, false),
    ("AVERAGE.WEIGHTED", 2, 254, 0x02, false),
    ("AVERAGEA", 1, 255, 0x01, false),
    ("AVERAGEIF", 2, 3, 0x00, false),
    ("AVERAGEIFS", 3, 255, 0x02, false),
    ("BAHTTEXT", 1, 1, 0x00, false),
    ("BASE", 2, 3, 0x00, false),
    ("BESSELI", 2, 2, 0x00, false),
    ("BESSELJ", 2, 2, 0x00, false),
    ("BESSELK", 2, 2, 0x00, false),
    ("BESSELY", 2, 2, 0x00, false),
    ("BETA.DIST", 4, 6, 0x00, false),
    ("BETA.INV", 3, 5, 0x00, false),
    ("BETADIST", 3, 5, 0x00, false),
    ("BETAINV", 3, 5, 0x00, false),
    ("BIN2DEC", 1, 1, 0x00, false),
    ("BIN2HEX", 1, 2, 0x00, false),
    ("BIN2OCT", 1, 2, 0x00, false),
    ("BINOM.DIST", 4, 4, 0x00, false),
    ("BINOM.DIST.RANGE", 3, 4, 0x00, false),
    ("BINOM.INV", 3, 3, 0x00, false),
    ("BINOMDIST", 4, 4, 0x00, false),
    ("BITAND", 2, 2, 0x00, false),
    ("BITLSHIFT", 2, 2, 0x00, false),
    ("BITOR", 2, 2, 0x00, false),
    ("BITRSHIFT", 2, 2, 0x00, false),
    ("BITXOR", 2, 2, 0x00, false),
    ("BYCOL", 1, 2, 0x00, false),
    ("BYROW", 1, 2, 0x00, false),
    ("CEILING", 2, 2, 0x00, false),
    ("CEILING.MATH", 1, 3, 0x00, false),
    ("CEILING.PRECISE", 1, 2, 0x00, false),
    ("CELL", 1, 2, 0x00, false),
    ("CHAR", 1, 1, 0x00, false),
    ("CHIDIST", 2, 2, 0x00, false),
    ("CHIINV", 2, 2, 0x00, false),
    ("CHISQ.DIST", 3, 3, 0x00, false),
    ("CHISQ.DIST.RT", 2, 2, 0x00, false),
    ("CHISQ.INV", 2, 2, 0x00, false),
    ("CHISQ.INV.RT", 2, 2, 0x00, false),
    ("CHISQ.TEST", 2, 2, 0x00, false),
    ("CHITEST", 2, 2, 0x00, false),
    ("CHOOSE", 2, 255, 0x01, false),
    ("CHOOSECOLS", 2, 254, 0x01, false),
    ("CHOOSEROWS", 2, 254, 0x01, false),
    ("CLEAN", 1, 1, 0x00, false),
    ("CODE", 1, 1, 0x00, false),
    ("COLUMN", 0, 1, 0x00, false),
    ("COLUMNS", 1, 1, 0x00, false),
    ("COMBIN", 2, 2, 0x00, false),
    ("COMBINA", 2, 2, 0x00, false),
    ("COMPLEX", 2, 3, 0x00, false),
    ("CONCAT", 1, 254, 0x01, false),
    ("CONCATENATE", 1, 255, 0x01, false),
    ("CONFIDENCE", 3, 3, 0x00, false),
    ("CONFIDENCE.NORM", 3, 3, 0x00, false),
    ("CONFIDENCE.T", 3, 3, 0x00, false),
    ("CONVERT", 3, 3, 0x00, false),
    ("CORREL", 2, 2, 0x00, false),
    ("COS", 1, 1, 0x00, false),
    ("COSH", 1, 1, 0x00, false),
    ("COT", 1, 1, 0x00, false),
    ("COTH", 1, 1, 0x00, false),
    ("COUNT", 1, 255, 0x01, false),
    ("COUNTA", 1, 255, 0x01, false),
    ("COUNTBLANK", 1, 1, 0x00, false),
    ("COUNTIF", 2, 2, 0x00, false),
    ("COUNTIFS", 2, 255, 0x02, false),
    ("COUPDAYBS", 3, 4, 0x00, false),
    ("COUPDAYS", 3, 4, 0x00, false),
    ("COUPDAYSNC", 3, 4, 0x00, false),
    ("COUPNCD", 3, 4, 0x00, false),
    ("COUPNUM", 3, 4, 0x00, false),
    ("COUPPCD", 3, 4, 0x00, false),
    ("COVAR", 2, 2, 0x00, false),
    ("COVARIANCE.P", 2, 2, 0x00, false),
    ("COVARIANCE.S", 2, 2, 0x00, false),
    ("CRITBINOM", 3, 3, 0x00, false),
    ("CSC", 1, 1, 0x00, false),
    ("CSCH", 1, 1, 0x00, false),
    ("CUMIPMT", 6, 6, 0x00, false),
    ("CUMPRINC", 6, 6, 0x00, false),
    ("DATE", 3, 3, 0x00, false),
    ("DATEDIF", 3, 3, 0x00, false),
    ("DATESTRING", 1, 1, 0x00, false),
    ("DATEVALUE", 1, 1, 0x00, false),
    ("DAVERAGE", 3, 3, 0x00, false),
    ("DAY", 1, 1, 0x00, false),
    ("DAYS", 2, 2, 0x00, false),
    ("DAYS360", 2, 3, 0x00, false),
    ("DB", 4, 5, 0x00, false),
    ("DBCS", 1, 1, 0x00, false),
    ("DCOUNT", 3, 3, 0x00, false),
    ("DCOUNTA", 3, 3, 0x00, false),
    ("DDB", 4, 5, 0x00, false),
    ("DEC2BIN", 1, 2, 0x00, false),
    ("DEC2HEX", 1, 2, 0x00, false),
    ("DEC2OCT", 1, 2, 0x00, false),
    ("DECIMAL", 2, 2, 0x00, false),
    ("DEGREES", 1, 1, 0x00, false),
    ("DELTA", 1, 2, 0x00, false),
    ("DEVSQ", 1, 255, 0x01, false),
    ("DGET", 3, 3, 0x00, false),
    ("DISC", 4, 5, 0x00, false),
    ("DMAX", 3, 3, 0x00, false),
    ("DMIN", 3, 3, 0x00, false),
    ("DOLLAR", 1, 2, 0x00, false),
    ("DOLLARDE", 2, 2, 0x00, false),
    ("DOLLARFR", 2, 2, 0x00, false),
    ("DPRODUCT", 3, 3, 0x00, false),
    ("DROP", 2, 3, 0x00, false),
    ("DSTDEV", 3, 3, 0x00, false),
    ("DSTDEVP", 3, 3, 0x00, false),
    ("DSUM", 3, 3, 0x00, false),
    ("DURATION", 5, 6, 0x00, false),
    ("DVAR", 3, 3, 0x00, false),
    ("DVARP", 3, 3, 0x00, false),
    ("ECMA.CEILING", 2, 2, 0x00, false),
    ("EDATE", 2, 2, 0x00, false),
    ("EFFECT", 2, 2, 0x00, false),
    ("ENCODEURL", 1, 1, 0x00, false),
    ("EOMONTH", 2, 2, 0x00, false),
    ("ERF", 1, 2, 0x00, false),
    ("ERF.PRECISE", 1, 1, 0x00, false),
    ("ERFC", 1, 1, 0x00, false),
    ("ERFC.PRECISE", 1, 1, 0x00, false),
    ("ERROR.TYPE", 1, 1, 0x00, false),
    ("EVEN", 1, 1, 0x00, false),
    ("EXACT", 2, 2, 0x00, false),
    ("EXP", 1, 1, 0x00, false),
    ("EXPAND", 2, 4, 0x00, false),
    ("EXPON.DIST", 3, 3, 0x00, false),
    ("EXPONDIST", 3, 3, 0x00, false),
    ("F.DIST", 4, 4, 0x00, false),
    ("F.DIST.RT", 3, 3, 0x00, false),
    ("F.INV", 3, 3, 0x00, false),
    ("F.INV.RT", 3, 3, 0x00, false),
    ("F.TEST", 2, 2, 0x00, false),
    ("FACT", 1, 1, 0x00, false),
    ("FACTDOUBLE", 1, 1, 0x00, false),
    ("FALSE", 0, 0, 0x00, false),
    ("FDIST", 3, 3, 0x00, false),
    ("FILTER", 2, 3, 0x00, false),
    ("FILTERXML", 2, 2, 0x00, false),
    ("FIND", 2, 3, 0x00, false),
    ("FINDB", 2, 3, 0x00, false),
    ("FINV", 3, 3, 0x00, false),
    ("FISHER", 1, 1, 0x00, false),
    ("FISHERINV", 1, 1, 0x00, false),
    ("FIXED", 1, 3, 0x00, false),
    ("FLOOR", 2, 2, 0x00, false),
    ("FLOOR.MATH", 1, 3, 0x00, false),
    ("FLOOR.PRECISE", 1, 2, 0x00, false),
    ("FORECAST", 3, 3, 0x00, false),
    ("FORECAST.ETS", 3, 6, 0x00, false),
    ("FORECAST.ETS.CONFINT", 3, 7, 0x00, false),
    ("FORECAST.ETS.SEASONALITY", 2, 4, 0x00, false),
    ("FORECAST.ETS.STAT", 3, 6, 0x00, false),
    ("FORECAST.LINEAR", 3, 3, 0x00, false),
    ("FORMULATEXT", 1, 1, 0x00, false),
    ("FREQUENCY", 2, 2, 0x00, false),
    ("FTEST", 2, 2, 0x00, false),
    ("FV", 3, 5, 0x00, false),
    ("FVSCHEDULE", 2, 2, 0x00, false),
    ("GAMMA", 1, 1, 0x00, false),
    ("GAMMA.DIST", 4, 4, 0x00, false),
    ("GAMMA.INV", 3, 3, 0x00, false),
    ("GAMMADIST", 4, 4, 0x00, false),
    ("GAMMAINV", 3, 3, 0x00, false),
    ("GAMMALN", 1, 1, 0x00, false),
    ("GAMMALN.PRECISE", 1, 1, 0x00, false),
    ("GAUSS", 1, 1, 0x00, false),
    ("GCD", 1, 255, 0x01, false),
    ("GEOMEAN", 1, 255, 0x01, false),
    ("GESTEP", 1, 2, 0x00, false),
    ("GETPIVOTDATA", 2, 255, 0x22, false),
    ("GROUPBY", 3, 8, 0x00, false),
    ("GROWTH", 1, 4, 0x00, false),
    ("HARMEAN", 1, 255, 0x01, false),
    ("HEX2BIN", 1, 2, 0x00, false),
    ("HEX2DEC", 1, 1, 0x00, false),
    ("HEX2OCT", 1, 2, 0x00, false),
    ("HLOOKUP", 3, 4, 0x00, false),
    ("HOUR", 1, 1, 0x00, false),
    ("HSTACK", 1, 254, 0x01, false),
    ("HYPERLINK", 1, 2, 0x00, false),
    ("HYPGEOM.DIST", 5, 5, 0x00, false),
    ("HYPGEOMDIST", 4, 4, 0x00, false),
    ("IF", 2, 3, 0x00, false),
    ("IFERROR", 2, 2, 0x00, false),
    ("IFNA", 2, 2, 0x00, false),
    ("IFS", 2, 254, 0x02, false),
    ("IMABS", 1, 1, 0x00, false),
    ("IMAGE", 1, 5, 0x00, false),
    ("IMAGINARY", 1, 1, 0x00, false),
    ("IMARGUMENT", 1, 1, 0x00, false),
    ("IMCONJUGATE", 1, 1, 0x00, false),
    ("IMCOS", 1, 1, 0x00, false),
    ("IMCOSH", 1, 1, 0x00, false),
    ("IMCOT", 1, 1, 0x00, false),
    ("IMCSC", 1, 1, 0x00, false),
    ("IMCSCH", 1, 1, 0x00, false),
    ("IMDIV", 2, 2, 0x00, false),
    ("IMEXP", 1, 1, 0x00, false),
    ("IMLN", 1, 1, 0x00, false),
    ("IMLOG10", 1, 1, 0x00, false),
    ("IMLOG2", 1, 1, 0x00, false),
    ("IMPOWER", 2, 2, 0x00, false),
    ("IMPRODUCT", 1, 255, 0x01, false),
    ("IMREAL", 1, 1, 0x00, false),
    ("IMSEC", 1, 1, 0x00, false),
    ("IMSECH", 1, 1, 0x00, false),
    ("IMSIN", 1, 1, 0x00, false),
    ("IMSINH", 1, 1, 0x00, false),
    ("IMSQRT", 1, 1, 0x00, false),
    ("IMSUB", 2, 2, 0x00, false),
    ("IMSUM", 1, 255, 0x01, false),
    ("IMTAN", 1, 1, 0x00, false),
    ("INDEX", 2, 4, 0x00, false),
    ("INDIRECT", 1, 2, 0x00, false),
    ("INFO", 1, 1, 0x00, false),
    ("INT", 1, 1, 0x00, false),
    ("INTERCEPT", 2, 2, 0x00, false),
    ("INTRATE", 4, 5, 0x00, false),
    ("IPMT", 4, 6, 0x00, false),
    ("IRR", 1, 2, 0x00, false),
    ("ISBLANK", 1, 1, 0x00, false),
    ("ISERR", 1, 1, 0x00, false),
    ("ISERROR", 1, 1, 0x00, false),
    ("ISEVEN", 1, 1, 0x00, false),
    ("ISFORMULA", 1, 1, 0x00, false),
    ("ISLOGICAL", 1, 1, 0x00, false),
    ("ISNA", 1, 1, 0x00, false),
    ("ISNONTEXT", 1, 1, 0x00, false),
    ("ISNUMBER", 1, 1, 0x00, false),
    ("ISO.CEILING", 1, 2, 0x00, false),
    ("ISODD", 1, 1, 0x00, false),
    ("ISOMITTED", 1, 1, 0x00, false),
    ("ISOWEEKNUM", 1, 1, 0x00, false),
    ("ISPMT", 4, 4, 0x00, false),
    ("ISREF", 1, 1, 0x00, false),
    ("ISTEXT", 1, 1, 0x00, false),
    ("KURT", 1, 255, 0x01, false),
    ("LAMBDA", 1, 254, 0x01, false),
    ("LARGE", 2, 2, 0x00, false),
    ("LCM", 1, 255, 0x01, false),
    ("LEFT", 1, 2, 0x00, false),
    ("LEFTB", 1, 2, 0x00, false),
    ("LEN", 1, 1, 0x00, false),
    ("LENB", 1, 1, 0x00, false),
    ("LET", 3, 254, 0x02, true),
    ("LINEST", 1, 4, 0x00, false),
    ("LN", 1, 1, 0x00, false),
    ("LOG", 1, 2, 0x00, false),
    ("LOG10", 1, 1, 0x00, false),
    ("LOGEST", 1, 4, 0x00, false),
    ("LOGINV", 3, 3, 0x00, false),
    ("LOGNORM.DIST", 4, 4, 0x00, false),
    ("LOGNORM.INV", 3, 3, 0x00, false),
    ("LOGNORMDIST", 3, 3, 0x00, false),
    ("LOOKUP", 2, 3, 0x00, false),
    ("LOWER", 1, 1, 0x00, false),
    ("MAKEARRAY", 3, 3, 0x00, false),
    ("MAP", 2, 254, 0x01, false),
    ("MATCH", 2, 3, 0x00, false),
    ("MAX", 1, 255, 0x01, false),
    ("MAXA", 1, 255, 0x01, false),
    ("MAXIFS", 3, 254, 0x02, false),
    ("MDETERM", 1, 1, 0x00, false),
    ("MDURATION", 5, 6, 0x00, false),
    ("MEDIAN", 1, 255, 0x01, false),
    ("MID", 3, 3, 0x00, false),
    ("MIDB", 3, 3, 0x00, false),
    ("MIN", 1, 255, 0x01, false),
    ("MINA", 1, 255, 0x01, false),
    ("MINIFS", 3, 254, 0x02, false),
    ("MINUTE", 1, 1, 0x00, false),
    ("MINVERSE", 1, 1, 0x00, false),
    ("MIRR", 3, 3, 0x00, false),
    ("MMULT", 2, 2, 0x00, false),
    ("MOD", 2, 2, 0x00, false),
    ("MODE", 1, 255, 0x01, false),
    ("MODE.MULT", 1, 254, 0x01, false),
    ("MODE.SNGL", 1, 254, 0x01, false),
    ("MONTH", 1, 1, 0x00, false),
    ("MROUND", 2, 2, 0x00, false),
    ("MULTINOMIAL", 1, 255, 0x01, false),
    ("MUNIT", 1, 1, 0x00, false),
    ("N", 1, 1, 0x00, false),
    ("NA", 0, 0, 0x00, false),
    ("NEGBINOM.DIST", 4, 4, 0x00, false),
    ("NEGBINOMDIST", 3, 3, 0x00, false),
    ("NETWORKDAYS", 2, 3, 0x00, false),
    ("NETWORKDAYS.INTL", 2, 4, 0x00, false),
    ("NOMINAL", 2, 2, 0x00, false),
    ("NORM.DIST", 4, 4, 0x00, false),
    ("NORM.INV", 3, 3, 0x00, false),
    ("NORM.S.DIST", 2, 2, 0x00, false),
    ("NORM.S.INV", 1, 1, 0x00, false),
    ("NORMDIST", 4, 4, 0x00, false),
    ("NORMINV", 3, 3, 0x00, false),
    ("NORMSDIST", 1, 1, 0x00, false),
    ("NORMSINV", 1, 1, 0x00, false),
    ("NOT", 1, 1, 0x00, false),
    ("NOW", 0, 0, 0x00, false),
    ("NPER", 3, 5, 0x00, false),
    ("NPV", 2, 255, 0x01, false),
    ("NUMBERSTRING", 2, 2, 0x00, false),
    ("NUMBERVALUE", 1, 3, 0x00, false),
    ("OCT2BIN", 1, 2, 0x00, false),
    ("OCT2DEC", 1, 1, 0x00, false),
    ("OCT2HEX", 1, 2, 0x00, false),
    ("ODD", 1, 1, 0x00, false),
    ("ODDFPRICE", 8, 9, 0x00, false),
    ("ODDFYIELD", 8, 9, 0x00, false),
    ("ODDLPRICE", 7, 8, 0x00, false),
    ("ODDLYIELD", 7, 8, 0x00, false),
    ("OFFSET", 3, 5, 0x00, false),
    ("OR", 1, 255, 0x01, false),
    ("PDURATION", 3, 3, 0x00, false),
    ("PEARSON", 2, 2, 0x00, false),
    ("PERCENTILE", 2, 2, 0x00, false),
    ("PERCENTILE.EXC", 2, 2, 0x00, false),
    ("PERCENTILE.INC", 2, 2, 0x00, false),
    ("PERCENTOF", 2, 2, 0x00, false),
    ("PERCENTRANK", 2, 3, 0x00, false),
    ("PERCENTRANK.EXC", 2, 3, 0x00, false),
    ("PERCENTRANK.INC", 2, 3, 0x00, false),
    ("PERMUT", 2, 2, 0x00, false),
    ("PERMUTATIONA", 2, 2, 0x00, false),
    ("PHI", 1, 1, 0x00, false),
    ("PHONETIC", 1, 1, 0x00, false),
    ("PI", 0, 0, 0x00, false),
    ("PIVOTBY", 4, 11, 0x00, false),
    ("PMT", 3, 5, 0x00, false),
    ("POISSON", 3, 3, 0x00, false),
    ("POISSON.DIST", 3, 3, 0x00, false),
    ("POWER", 2, 2, 0x00, false),
    ("PPMT", 4, 6, 0x00, false),
    ("PRICE", 6, 7, 0x00, false),
    ("PRICEDISC", 4, 5, 0x00, false),
    ("PRICEMAT", 5, 6, 0x00, false),
    ("PROB", 3, 4, 0x00, false),
    ("PRODUCT", 1, 255, 0x01, false),
    ("PROPER", 1, 1, 0x00, false),
    ("PV", 3, 5, 0x00, false),
    ("QUARTILE", 2, 2, 0x00, false),
    ("QUARTILE.EXC", 2, 2, 0x00, false),
    ("QUARTILE.INC", 2, 2, 0x00, false),
    ("QUOTIENT", 2, 2, 0x00, false),
    ("RADIANS", 1, 1, 0x00, false),
    ("RAND", 0, 0, 0x00, false),
    ("RANDARRAY", 0, 5, 0x00, false),
    ("RANDBETWEEN", 2, 2, 0x00, false),
    ("RANK", 2, 3, 0x00, false),
    ("RANK.AVG", 2, 3, 0x00, false),
    ("RANK.EQ", 2, 3, 0x00, false),
    ("RATE", 3, 6, 0x00, false),
    ("RECEIVED", 4, 5, 0x00, false),
    ("REDUCE", 3, 3, 0x00, false),
    ("REGEXEXTRACT", 2, 4, 0x00, false),
    ("REGEXREPLACE", 3, 5, 0x00, false),
    ("REGEXTEST", 2, 3, 0x00, false),
    ("REPLACE", 4, 4, 0x00, false),
    ("REPLACEB", 4, 4, 0x00, false),
    ("REPT", 2, 2, 0x00, false),
    ("RIGHT", 1, 2, 0x00, false),
    ("RIGHTB", 1, 2, 0x00, false),
    ("ROMAN", 1, 2, 0x00, false),
    ("ROUND", 2, 2, 0x00, false),
    ("ROUNDBAHTDOWN", 1, 1, 0x00, false),
    ("ROUNDBAHTUP", 1, 1, 0x00, false),
    ("ROUNDDOWN", 2, 2, 0x00, false),
    ("ROUNDUP", 2, 2, 0x00, false),
    ("ROW", 0, 1, 0x00, false),
    ("ROWS", 1, 1, 0x00, false),
    ("RRI", 3, 3, 0x00, false),
    ("RSQ", 2, 2, 0x00, false),
    ("RTD", 3, 255, 0x01, false),
    ("SCAN", 3, 3, 0x00, false),
    ("SEARCH", 2, 3, 0x00, false),
    ("SEARCHB", 2, 3, 0x00, false),
    ("SEC", 1, 1, 0x00, false),
    ("SECH", 1, 1, 0x00, false),
    ("SECOND", 1, 1, 0x00, false),
    ("SEQUENCE", 1, 4, 0x00, false),
    ("SERIESSUM", 4, 4, 0x00, false),
    ("SHEET", 0, 1, 0x00, false),
    ("SHEETS", 0, 1, 0x00, false),
    ("SIGN", 1, 1, 0x00, false),
    ("SIN", 1, 1, 0x00, false),
    ("SINGLE", 1, 1, 0x00, false),
    ("SINH", 1, 1, 0x00, false),
    ("SKEW", 1, 255, 0x01, false),
    ("SKEW.P", 1, 254, 0x01, false),
    ("SLN", 3, 3, 0x00, false),
    ("SLOPE", 2, 2, 0x00, false),
    ("SMALL", 2, 2, 0x00, false),
    ("SORT", 1, 4, 0x00, false),
    ("SORTBY", 2, 254, 0x12, false),
    ("SQRT", 1, 1, 0x00, false),
    ("SQRTPI", 1, 1, 0x00, false),
    ("STANDARDIZE", 3, 3, 0x00, false),
    ("STDEV", 1, 255, 0x01, false),
    ("STDEV.P", 1, 254, 0x01, false),
    ("STDEV.S", 1, 254, 0x01, false),
    ("STDEVA", 1, 255, 0x01, false),
    ("STDEVP", 1, 255, 0x01, false),
    ("STDEVPA", 1, 255, 0x01, false),
    ("STEYX", 2, 2, 0x00, false),
    ("STOCKHISTORY", 2, 254, 0x41, false),
    ("SUBSTITUTE", 3, 4, 0x00, false),
    ("SUBTOTAL", 2, 255, 0x01, false),
    ("SUM", 1, 255, 0x01, false),
    ("SUMIF", 2, 3, 0x00, false),
    ("SUMIFS", 3, 255, 0x02, false),
    ("SUMPRODUCT", 1, 255, 0x01, false),
    ("SUMSQ", 1, 255, 0x01, false),
    ("SUMX2MY2", 2, 2, 0x00, false),
    ("SUMX2PY2", 2, 2, 0x00, false),
    ("SUMXMY2", 2, 2, 0x00, false),
    ("SWITCH", 3, 254, 0x02, true),
    ("SYD", 4, 4, 0x00, false),
    ("T", 1, 1, 0x00, false),
    ("T.DIST", 3, 3, 0x00, false),
    ("T.DIST.2T", 2, 2, 0x00, false),
    ("T.DIST.RT", 2, 2, 0x00, false),
    ("T.INV", 2, 2, 0x00, false),
    ("T.INV.2T", 2, 2, 0x00, false),
    ("T.TEST", 4, 4, 0x00, false),
    ("TAKE", 2, 3, 0x00, false),
    ("TAN", 1, 1, 0x00, false),
    ("TANH", 1, 1, 0x00, false),
    ("TBILLEQ", 3, 3, 0x00, false),
    ("TBILLPRICE", 3, 3, 0x00, false),
    ("TBILLYIELD", 3, 3, 0x00, false),
    ("TDIST", 3, 3, 0x00, false),
    ("TEXT", 2, 2, 0x00, false),
    ("TEXTAFTER", 2, 6, 0x00, false),
    ("TEXTBEFORE", 2, 6, 0x00, false),
    ("TEXTJOIN", 3, 254, 0x01, false),
    ("TEXTSPLIT", 2, 6, 0x00, false),
    ("THAIDAYOFWEEK", 1, 1, 0x00, false),
    ("THAIDIGIT", 1, 1, 0x00, false),
    ("THAIMONTHOFYEAR", 1, 1, 0x00, false),
    ("THAINUMSOUND", 1, 1, 0x00, false),
    ("THAINUMSTRING", 1, 1, 0x00, false),
    ("THAISTRINGLENGTH", 1, 1, 0x00, false),
    ("THAIYEAR", 1, 1, 0x00, false),
    ("TIME", 3, 3, 0x00, false),
    ("TIMEVALUE", 1, 1, 0x00, false),
    ("TINV", 2, 2, 0x00, false),
    ("TOCOL", 1, 3, 0x00, false),
    ("TODAY", 0, 0, 0x00, false),
    ("TOROW", 1, 3, 0x00, false),
    ("TRANSPOSE", 1, 1, 0x00, false),
    ("TREND", 1, 4, 0x00, false),
    ("TRIM", 1, 1, 0x00, false),
    ("TRIMMEAN", 2, 2, 0x00, false),
    ("TRIMRANGE", 1, 3, 0x00, false),
    ("TRUE", 0, 0, 0x00, false),
    ("TRUNC", 1, 2, 0x00, false),
    ("TTEST", 4, 4, 0x00, false),
    ("TYPE", 1, 1, 0x00, false),
    ("UNICHAR", 1, 1, 0x00, false),
    ("UNICODE", 1, 1, 0x00, false),
    ("UNIQUE", 1, 3, 0x00, false),
    ("UPPER", 1, 1, 0x00, false),
    ("USDOLLAR", 1, 2, 0x00, false),
    ("VALUE", 1, 1, 0x00, false),
    ("VALUETOTEXT", 1, 2, 0x00, false),
    ("VAR", 1, 255, 0x01, false),
    ("VAR.P", 1, 254, 0x01, false),
    ("VAR.S", 1, 254, 0x01, false),
    ("VARA", 1, 255, 0x01, false),
    ("VARP", 1, 255, 0x01, false),
    ("VARPA", 1, 255, 0x01, false),
    ("VDB", 5, 7, 0x00, false),
    ("VLOOKUP", 3, 4, 0x00, false),
    ("VSTACK", 1, 254, 0x01, false),
    ("WEBSERVICE", 1, 1, 0x00, false),
    ("WEEKDAY", 1, 2, 0x00, false),
    ("WEEKNUM", 1, 2, 0x00, false),
    ("WEIBULL", 4, 4, 0x00, false),
    ("WEIBULL.DIST", 4, 4, 0x00, false),
    ("WORKDAY", 2, 3, 0x00, false),
    ("WORKDAY.INTL", 2, 4, 0x00, false),
    ("WRAPCOLS", 2, 3, 0x00, false),
    ("WRAPROWS", 2, 3, 0x00, false),
    ("XIRR", 2, 3, 0x00, false),
    ("XLOOKUP", 3, 6, 0x00, false),
    ("XMATCH", 2, 4, 0x00, false),
    ("XNPV", 3, 3, 0x00, false),
    ("XOR", 1, 254, 0x01, false),
    ("YEAR", 1, 1, 0x00, false),
    ("YEARFRAC", 2, 3, 0x00, false),
    ("YIELD", 6, 7, 0x00, false),
    ("YIELDDISC", 4, 5, 0x00, false),
    ("YIELDMAT", 5, 6, 0x00, false),
    ("Z.TEST", 2, 3, 0x00, false),
    ("ZTEST", 2, 3, 0x00, false),
];

fn validate_builtin_call_arity(norm_name: &str, argc: usize) -> Result<(), FormulaError> {
    let Ok(idx) = EXCEL_RGFN_ARITY_TABLE.binary_search_by_key(&norm_name, |&(k, _, _, _, _)| k)
    else {
        return Ok(());
    };
    let (_, min_a, max_a, r17, trail_opt) = EXCEL_RGFN_ARITY_TABLE[idx];
    let min_u = min_a as usize;
    let max_u = max_a as usize;
    if argc < min_u || argc > max_u {
        return Err(FormulaError::UnexpectedToken(format!(
            "invalid argument count {argc} for {norm_name} (expected {min_u}..={max_u})"
        )));
    }
    let step = (r17 & 0x0f) as usize;
    let hn = (r17 >> 4) as usize;
    if step == 2 && !trail_opt {
        let valid_step = match hn {
            0 => (argc - min_u).is_multiple_of(2),
            1 => argc == min_u || (argc - (min_u + 1)).is_multiple_of(2),
            2 => argc == min_u + 1 || (argc - min_u).is_multiple_of(2),
            _ => true,
        };
        if !valid_step {
            return Err(FormulaError::UnexpectedToken(format!(
                "invalid paired argument count {argc} for {norm_name}"
            )));
        }
    }
    Ok(())
}

/// P49-T09 (`EXCEL.EXE 20468` `rgfn` `0x02cce7dc`, arg-spec table `0x02cd2b08` `[0x01,0x01,0x48,0x09,0x08]`,
/// parser ref-check `0x008622bc`, `IsRefPtg` `0x006b0bde`;
/// `ev_2a1af6e5987dbcea33b97a3c7bfd13fc030527d77135c929dc973c01e6d688a9`,
/// `ev_555f2fe0d69e9ec8e9a42da3e1f4df2d317405d64548abeb54afbde2840ee44a`,
/// `ev_f59673e2256b3257eba71bced5d852f49427173c3547a4f24b15f9ddd247a3fa`,
/// `ev_90dc14bbbecfc911604d4cb524832ac48109048be4c0d5675a396fa957ed3dc0`):
/// For `AGGREGATE` with `argc >= 5`, argument index `>= 4` (`args[4..]`) has strict `0x08` (`Ref`-only)
/// specification — non-reference expressions (`2`, omitted `,`, `A1+1`, `{1,2}`) fail at compile time.
fn expr_is_ref_capable(expr: &Expr) -> bool {
    match expr {
        Expr::CellRef { .. }
        | Expr::RangeRef { .. }
        | Expr::ColRange { .. }
        | Expr::RowRange { .. }
        | Expr::R1C1Ref { .. }
        | Expr::R1C1Range { .. }
        | Expr::R1C1ColRange { .. }
        | Expr::R1C1RowRange { .. }
        | Expr::StructuredRef { .. }
        | Expr::Name(_)
        | Expr::ScopedName { .. }
        | Expr::Error(ExcelError::Ref)
        | Expr::Union(_)
        | Expr::Intersect(_, _)
        | Expr::Range(_, _)
        | Expr::DynamicCall { .. } => true,
        Expr::Paren(inner) => expr_is_ref_capable(inner),
        Expr::Unary {
            op: UnaryOp::ImplicitIntersect,
            ..
        }
        | Expr::Postfix {
            op: PostfixOp::SpillRange,
            ..
        } => true,
        Expr::Call { name, .. } => {
            matches!(
                name.as_str(),
                "INDEX"
                    | "OFFSET"
                    | "INDIRECT"
                    | "IF"
                    | "CHOOSE"
                    | "IFS"
                    | "SWITCH"
                    | "XLOOKUP"
                    | "LET"
                    | "LAMBDA"
                    | "SINGLE"
                    | "ANCHORARRAY"
                    | "DROP"
                    | "TAKE"
                    | "CHOOSEROWS"
                    | "CHOOSECOLS"
                    | "TRIMRANGE"
            ) || !super::functions::is_builtin_function(name)
        }
        _ => false,
    }
}

fn validate_builtin_ref_args(norm_name: &str, args: &[Option<Expr>]) -> Result<(), FormulaError> {
    if norm_name == "AGGREGATE" && args.len() >= 5 {
        for (idx, arg) in args.iter().enumerate().skip(4) {
            match arg {
                Some(e) if expr_is_ref_capable(e) => {}
                _ => {
                    return Err(FormulaError::UnexpectedToken(format!(
                        "AGGREGATE argument {} requires a reference expression",
                        idx + 1
                    )));
                }
            }
        }
    }
    // P50-T07 (`EXCEL.EXE 20468` `0x02cccb38`, `0x02304177`,
    // `ev_470ee02a1540d551257d80f4e5dce024fa8f9de4ab91b1ccaefd464a8bf1f926`,
    // `ev_10fd20da76de142c9526befcedb767b2136ef7f44d33b46bfbf7f402296ce025`):
    // `SUBTOTAL` `rgfn` enforces `0x08` strict-Ref arg spec on `args[1..]` at compile time,
    // rejecting literals, array literals, `IFERROR(...)`, and non-`#REF!` errors (`#DIV/0!`).
    if norm_name == "SUBTOTAL" && args.len() >= 2 {
        for (idx, arg) in args.iter().enumerate().skip(1) {
            match arg {
                Some(e) if expr_is_ref_capable(e) => {}
                _ => {
                    return Err(FormulaError::UnexpectedToken(format!(
                        "SUBTOTAL argument {} requires a reference expression",
                        idx + 1
                    )));
                }
            }
        }
    }
    // P56-T03, P62-T09 & P63-T07 (`EXCEL.EXE 20468` `rgfn 0x02cc8d78..0x02ccb514`,
    // `0x02cd1b60`/`0x02cd1b6c`): enforce compile-time `0x08` strict-Ref arg specs across all 12
    // Database `D*` functions and strict-Ref worksheet builtins (`PHONETIC`, `FORMULATEXT`,
    // `ISFORMULA`, `AREAS`, `COUNTBLANK`, `OFFSET`, `SUMIF`, `COUNTIF`, `AVERAGEIF`, `COUNTIFS`,
    // `SUMIFS`, `AVERAGEIFS`, `MAXIFS`, `MINIFS`, `RANK`, `RANK.EQ`, `RANK.AVG`, `ROW`, `COLUMN`,
    // `CELL`). Optional Ref slots may be omitted by passing fewer args, NOT passed as an explicit
    // empty trailing-comma slot (`CELL("col",)`, `SUMIF(r,c,)`, `AVERAGEIF(r,c,)`).
    let require_ref = |idx: usize| -> Result<(), FormulaError> {
        match args.get(idx).and_then(|o| o.as_ref()) {
            Some(e) if expr_is_ref_capable(e) => Ok(()),
            _ => Err(FormulaError::UnexpectedToken(format!(
                "{norm_name} argument {} requires a reference expression",
                idx + 1
            ))),
        }
    };
    if matches!(
        norm_name,
        "DCOUNT"
            | "DCOUNTA"
            | "DSUM"
            | "DAVERAGE"
            | "DMIN"
            | "DMAX"
            | "DPRODUCT"
            | "DSTDEV"
            | "DSTDEVP"
            | "DVAR"
            | "DVARP"
            | "DGET"
            | "PHONETIC"
            | "FORMULATEXT"
            | "ISFORMULA"
            | "AREAS"
            | "COUNTBLANK"
            | "OFFSET"
            | "COUNTIF"
    ) && !args.is_empty()
    {
        require_ref(0)?;
    }
    if matches!(norm_name, "ROW" | "COLUMN") && !args.is_empty() {
        require_ref(0)?;
    }
    if norm_name == "CELL" && args.len() >= 2 {
        require_ref(1)?;
    }
    if matches!(norm_name, "RANK" | "RANK.EQ" | "RANK.AVG") && args.len() >= 2 {
        require_ref(1)?;
    }
    if matches!(norm_name, "SUMIF" | "AVERAGEIF") && !args.is_empty() {
        require_ref(0)?;
        if args.len() >= 3 {
            require_ref(2)?;
        }
    }
    if norm_name == "COUNTIFS" && !args.is_empty() {
        for idx in (0..args.len()).step_by(2) {
            require_ref(idx)?;
        }
    }
    if matches!(norm_name, "SUMIFS" | "AVERAGEIFS" | "MAXIFS" | "MINIFS") && !args.is_empty() {
        require_ref(0)?;
        for idx in (1..args.len()).step_by(2) {
            require_ref(idx)?;
        }
    }
    Ok(())
}

/// Unescapes Excel structured reference column name escapes (`''`, `'#`, `'[`, `']`, `'@`).
pub fn unescape_structured_ref_name(raw: &str) -> String {
    if !raw.contains('\'') {
        return raw.to_string();
    }
    let mut out = String::with_capacity(raw.len());
    let mut chars = raw.chars().peekable();
    while let Some(ch) = chars.next() {
        if ch == '\'' {
            if let Some(&next) = chars.peek() {
                if matches!(next, '\'' | '#' | '[' | ']' | '@') {
                    out.push(next);
                    chars.next();
                    continue;
                }
            }
        }
        out.push(ch);
    }
    out
}

/// Escapes `'`, `#`, `[`, `]`, `@` inside an Excel structured reference column name.
pub fn escape_structured_ref_name(name: &str) -> String {
    let mut out = String::with_capacity(name.len());
    for ch in name.chars() {
        if matches!(ch, '\'' | '#' | '[' | ']' | '@') {
            out.push('\'');
        }
        out.push(ch);
    }
    out
}

fn has_unescaped_open_bracket(s: &str) -> bool {
    let bytes = s.as_bytes();
    let mut i = 0usize;
    while i < bytes.len() {
        if bytes[i] == b'\'' {
            if i + 1 < bytes.len() && matches!(bytes[i + 1], b'\'' | b'#' | b'[' | b']' | b'@') {
                i += 2;
            } else {
                i += 1;
            }
            continue;
        }
        if bytes[i] == b'[' {
            return true;
        }
        i += 1;
    }
    false
}

fn scan_bracket_atom(s: &str) -> Result<(&str, &str), FormulaError> {
    if !s.starts_with('[') {
        return Err(FormulaError::InvalidReference(format!(
            "expected '[' in structured reference: '{s}'"
        )));
    }
    let bytes = s.as_bytes();
    let mut i = 1usize;
    let mut depth = 1usize;
    while i < bytes.len() {
        if bytes[i] == b'\'' {
            if i + 1 < bytes.len() && matches!(bytes[i + 1], b'\'' | b'#' | b'[' | b']' | b'@') {
                i += 2;
            } else {
                i += 1;
            }
            continue;
        }
        let Some(ch) = s[i..].chars().next() else {
            break;
        };
        if ch == '[' {
            depth += 1;
        } else if ch == ']' {
            depth -= 1;
            if depth == 0 {
                return Ok((&s[1..i], &s[i + 1..]));
            }
        }
        i += ch.len_utf8();
    }
    Err(FormulaError::UnterminatedBracket)
}

fn parse_section_tag(raw: &str) -> Result<StructuredRefSection, FormulaError> {
    match raw.trim().to_ascii_lowercase().as_str() {
        "#all" => Ok(StructuredRefSection::All),
        "#data" => Ok(StructuredRefSection::Data),
        "#headers" => Ok(StructuredRefSection::Headers),
        "#totals" => Ok(StructuredRefSection::Totals),
        "#this row" => Ok(StructuredRefSection::ThisRow),
        _ => Err(FormulaError::InvalidReference(format!(
            "unknown structured reference specifier '{raw}'"
        ))),
    }
}

fn validate_section_combo(sections: &mut Vec<StructuredRefSection>) -> Result<(), FormulaError> {
    if sections.is_empty() {
        sections.push(StructuredRefSection::Data);
        return Ok(());
    }
    if sections.len() == 1 {
        return Ok(());
    }
    if sections.len() == 2 {
        let a = sections[0];
        let b = sections[1];
        let valid_pair = matches!(
            (a, b),
            (StructuredRefSection::Headers, StructuredRefSection::Data)
                | (StructuredRefSection::Data, StructuredRefSection::Headers)
                | (StructuredRefSection::Data, StructuredRefSection::Totals)
                | (StructuredRefSection::Totals, StructuredRefSection::Data)
        );
        if valid_pair {
            return Ok(());
        }
    }
    Err(FormulaError::InvalidReference(
        "invalid combination of structured reference specifiers".to_string(),
    ))
}

pub(crate) fn parse_structured_ref_spec(raw: &str) -> Result<StructuredRefSpec, FormulaError> {
    let trimmed = raw.trim();
    if trimmed.is_empty() {
        return Ok(StructuredRefSpec {
            sections: vec![StructuredRefSection::Data],
            col_start: None,
            col_end: None,
        });
    }

    if !has_unescaped_open_bracket(raw) {
        if let Some(rest) = raw.strip_prefix('@') {
            let col_start = (!rest.is_empty()).then(|| unescape_structured_ref_name(rest));
            return Ok(StructuredRefSpec {
                sections: vec![StructuredRefSection::ThisRow],
                col_start,
                col_end: None,
            });
        }
        if raw.starts_with('#') {
            let sec = parse_section_tag(raw)?;
            return Ok(StructuredRefSpec {
                sections: vec![sec],
                col_start: None,
                col_end: None,
            });
        }
        return Ok(StructuredRefSpec {
            sections: vec![StructuredRefSection::Data],
            col_start: Some(unescape_structured_ref_name(raw)),
            col_end: None,
        });
    }

    let mut sections: Vec<StructuredRefSection> = Vec::new();
    let mut col_start: Option<String> = None;
    let mut col_end: Option<String> = None;
    let mut rest = raw.trim_start();

    if let Some(after_at) = rest.strip_prefix('@') {
        sections.push(StructuredRefSection::ThisRow);
        rest = after_at.trim_start();
    }

    while !rest.is_empty() {
        let (atom1, after1) = scan_bracket_atom(rest)?;
        rest = after1.trim_start();

        if let Some(after_colon) = rest.strip_prefix(':') {
            let (atom2, after2) = scan_bracket_atom(after_colon.trim_start())?;
            if atom1.starts_with('#') || atom2.starts_with('#') || col_start.is_some() {
                return Err(FormulaError::InvalidReference(format!(
                    "invalid column range in structured reference: '{raw}'"
                )));
            }
            col_start = Some(unescape_structured_ref_name(atom1));
            col_end = Some(unescape_structured_ref_name(atom2));
            rest = after2.trim_start();
        } else if atom1.starts_with('#') {
            sections.push(parse_section_tag(atom1)?);
        } else if let Some(after_inner_at) = atom1.strip_prefix('@') {
            sections.push(StructuredRefSection::ThisRow);
            if !after_inner_at.is_empty() {
                if col_start.is_some() {
                    return Err(FormulaError::InvalidReference(format!(
                        "multiple column specifiers in structured reference: '{raw}'"
                    )));
                }
                col_start = Some(unescape_structured_ref_name(after_inner_at));
            }
        } else {
            if col_start.is_some() {
                return Err(FormulaError::InvalidReference(format!(
                    "multiple column specifiers in structured reference: '{raw}'"
                )));
            }
            col_start = Some(unescape_structured_ref_name(atom1));
        }

        if rest.is_empty() {
            break;
        }
        if let Some(after_comma) = rest.strip_prefix(',') {
            rest = after_comma.trim_start();
            if rest.is_empty() {
                return Err(FormulaError::InvalidReference(format!(
                    "trailing comma in structured reference: '{raw}'"
                )));
            }
        } else {
            return Err(FormulaError::InvalidReference(format!(
                "unexpected trailing tokens in structured reference: '{raw}'"
            )));
        }
    }

    validate_section_combo(&mut sections)?;
    Ok(StructuredRefSpec {
        sections,
        col_start,
        col_end,
    })
}

fn section_tag_str(sec: StructuredRefSection) -> &'static str {
    match sec {
        StructuredRefSection::All => "#All",
        StructuredRefSection::Data => "#Data",
        StructuredRefSection::Headers => "#Headers",
        StructuredRefSection::Totals => "#Totals",
        StructuredRefSection::ThisRow => "#This Row",
    }
}

/// Formats a `StructuredRefSpec` back to canonical Excel `[...]` syntax.
pub fn format_structured_ref_spec(spec: &StructuredRefSpec) -> String {
    format_structured_ref_spec_inner(spec, false)
}

fn format_structured_ref_spec_inner(spec: &StructuredRefSpec, ooxml_form: bool) -> String {
    if !ooxml_form && spec.sections == [StructuredRefSection::ThisRow] && spec.col_end.is_none() {
        return match &spec.col_start {
            None => "[@]".to_string(),
            Some(c) => {
                let esc = escape_structured_ref_name(c);
                let needs_inner_brackets = c.is_empty()
                    || !c
                        .chars()
                        .all(|ch| ch.is_ascii_alphanumeric() || ch == '_' || ch == '.');
                if needs_inner_brackets {
                    format!("[@[{esc}]]")
                } else {
                    format!("[@{esc}]")
                }
            }
        };
    }

    if spec.sections == [StructuredRefSection::Data] {
        if let (Some(c1), None) = (&spec.col_start, &spec.col_end) {
            return format!("[{}]", escape_structured_ref_name(c1));
        }
        if let (Some(c1), Some(c2)) = (&spec.col_start, &spec.col_end) {
            return format!(
                "[[{}]:[{}]]",
                escape_structured_ref_name(c1),
                escape_structured_ref_name(c2)
            );
        }
    }

    if spec.col_start.is_none() && spec.col_end.is_none() && spec.sections.len() == 1 {
        return format!("[{}]", section_tag_str(spec.sections[0]));
    }

    let mut parts: Vec<String> = spec
        .sections
        .iter()
        .map(|&s| format!("[{}]", section_tag_str(s)))
        .collect();
    match (&spec.col_start, &spec.col_end) {
        (Some(c1), Some(c2)) => {
            parts.push(format!(
                "[{}]:[{}]",
                escape_structured_ref_name(c1),
                escape_structured_ref_name(c2)
            ));
        }
        (Some(c1), None) => {
            parts.push(format!("[{}]", escape_structured_ref_name(c1)));
        }
        (None, _) => {}
    }
    format!("[{}]", parts.join(","))
}

fn format_ooxml_structured_ref_spec(spec: &StructuredRefSpec) -> String {
    format_structured_ref_spec_inner(spec, true)
}

/// Formats a full structured reference (sheet prefix + table name + `[...]`).
pub fn format_structured_ref(
    sheet: &SheetRefTarget,
    table: Option<&str>,
    spec: &StructuredRefSpec,
) -> String {
    let sheet_prefix = match sheet {
        SheetRefTarget::Current => String::new(),
        SheetRefTarget::Sheet(s) => {
            let needs_q = s.is_empty()
                || s.chars().next().is_some_and(|c| c.is_ascii_digit())
                || !s
                    .chars()
                    .all(|c| c.is_alphanumeric() || c == '_' || c == '.')
                || parse_a1_ref(s).is_some();
            if needs_q {
                format!("'{}'!", s.replace('\'', "''"))
            } else {
                format!("{s}!")
            }
        }
        SheetRefTarget::SheetRange(a, b) => format!("'{a}:{b}'!"),
        SheetRefTarget::External { workbook, sheet } => {
            format!("'[{workbook}]{}'!", sheet.replace('\'', "''"))
        }
    };
    let tbl = table.unwrap_or("");
    format!("{sheet_prefix}{tbl}{}", format_structured_ref_spec(spec))
}

fn apply_span_edits_raw(
    body: &str,
    mut edits: Vec<(usize, usize, String)>,
    prefix_eq: bool,
) -> String {
    if edits.is_empty() {
        return if prefix_eq {
            format!("={body}")
        } else {
            body.to_string()
        };
    }
    edits.sort_by_key(|e| (e.0, e.1));
    let mut out = String::with_capacity(body.len() + 16);
    if prefix_eq {
        out.push('=');
    }
    let mut cursor = 0usize;
    for (start, end, replacement) in edits {
        if start < cursor {
            continue;
        }
        out.push_str(&body[cursor..start]);
        out.push_str(&replacement);
        cursor = end;
    }
    out.push_str(&body[cursor..]);
    out
}

fn apply_span_edits(body: &str, edits: Vec<(usize, usize, String)>) -> String {
    apply_span_edits_raw(body, edits, true)
}

/// Rewrites table-qualified structured references from `old_table` to `new_table` in `formula`.
pub fn rewrite_structured_ref_table_name(
    formula: &str,
    old_table: &str,
    new_table: &str,
) -> String {
    if !formula.starts_with('=') {
        return formula.to_string();
    }
    let body = &formula[1..];
    let Ok(tokens) = tokenize(body) else {
        return formula.to_string();
    };
    let mut edits = Vec::new();
    for idx in 0..tokens.len() {
        if let TokenKind::Ident(ref name) = tokens[idx].kind {
            if name.eq_ignore_ascii_case(old_table)
                && matches!(
                    tokens.get(idx + 1).map(|t| &t.kind),
                    Some(TokenKind::BracketGroup(_))
                )
            {
                edits.push((
                    tokens[idx].span.start,
                    tokens[idx].span.end,
                    new_table.to_string(),
                ));
            }
        }
    }
    apply_span_edits(body, edits)
}

fn format_sheet_prefix_for_a1(sheet: &str) -> String {
    let needs_q = sheet.is_empty()
        || sheet.chars().next().is_some_and(|c| c.is_ascii_digit())
        || !sheet
            .chars()
            .all(|c| c.is_alphanumeric() || c == '_' || c == '.')
        || parse_a1_ref(sheet).is_some();
    if needs_q {
        format!("'{}'!", sheet.replace('\'', "''"))
    } else {
        format!("{sheet}!")
    }
}

fn format_abs_area_a1(
    table_sheet: &str,
    origin_sheet: &str,
    force_sheet_prefix: bool,
    min_row: u32,
    max_row: u32,
    min_col: u16,
    max_col: u16,
) -> String {
    let prefix = if !force_sheet_prefix && table_sheet.eq_ignore_ascii_case(origin_sheet) {
        String::new()
    } else {
        format_sheet_prefix_for_a1(table_sheet)
    };
    let c0 = crate::grid::col_to_letters(min_col);
    let r0 = min_row + 1;
    if min_row == max_row && min_col == max_col {
        format!("{prefix}${c0}${r0}")
    } else {
        let c1 = crate::grid::col_to_letters(max_col);
        let r1 = max_row + 1;
        format!("{prefix}${c0}${r0}:${c1}${r1}")
    }
}

/// Options controlling how `unlist_table_refs_in_formula` rewrites table references.
#[derive(Debug, Clone, Copy)]
pub struct UnlistTableOptions {
    pub allow_bare_table_ref: bool,
    pub force_sheet_prefix: bool,
}

/// P59-T07C & P60-T06B/6C: Converts all structured and bare references targeting `tbl` inside
/// `formula` into explicit absolute A1 cell/range references (mirroring Excel 16
/// `ListObject.Unlist()`). Returns `Some(rewritten_formula)` if at least one reference changed.
pub fn unlist_table_refs_in_formula(
    formula: &str,
    origin_sheet: &str,
    origin_coord: Option<crate::grid::CellCoord>,
    table_sheet: &str,
    tbl: &crate::grid::ExcelTable,
    wb: &crate::grid::Workbook,
    opts: UnlistTableOptions,
) -> Option<String> {
    if !formula.starts_with('=') {
        return None;
    }
    let body = &formula[1..];
    let Ok(tokens) = tokenize(body) else {
        return None;
    };
    let origin_sheet_idx = wb.sheet_index(origin_sheet)?;
    let in_target_table = origin_sheet.eq_ignore_ascii_case(table_sheet)
        && origin_coord.is_some_and(|c| {
            c.row >= tbl.range.0.row
                && c.row <= tbl.range.1.row
                && c.col >= tbl.range.0.col
                && c.col <= tbl.range.1.col
        });

    let mut edits: Vec<(usize, usize, String)> = Vec::new();
    let mut idx = 0usize;
    while idx < tokens.len() {
        // Optional `Sheet!` prefix before `Table[...]` or bare `Table`
        let (target_idx, span_start, has_sheet_prefix, sheet_target) =
            if let Some((after_bang, _)) = match_any_sheet_prefix(&tokens, idx) {
                let st = if after_bang == idx + 2 {
                    match &tokens[idx].kind {
                        TokenKind::Ident(s) => SheetRefTarget::Sheet(s.clone()),
                        TokenKind::QuotedIdent(s) if !s.contains(':') && !s.starts_with('[') => {
                            SheetRefTarget::Sheet(s.clone())
                        }
                        TokenKind::Number {
                            is_plain_int: true, ..
                        } => SheetRefTarget::Sheet(
                            body[tokens[idx].span.start..tokens[idx].span.end].to_string(),
                        ),
                        _ => SheetRefTarget::SheetRange(String::new(), String::new()),
                    }
                } else {
                    SheetRefTarget::SheetRange(String::new(), String::new())
                };
                (after_bang, tokens[idx].span.start, true, st)
            } else {
                (idx, tokens[idx].span.start, false, SheetRefTarget::Current)
            };

        if target_idx >= tokens.len() {
            idx += 1;
            continue;
        }

        match &tokens[target_idx].kind {
            TokenKind::Ident(name) if name.eq_ignore_ascii_case(&tbl.name) => {
                // Case 1: `Table[...]` or `Sheet!Table[...]`
                if let Some(TokenKind::BracketGroup(raw_spec)) =
                    tokens.get(target_idx + 1).map(|t| &t.kind)
                {
                    if let Ok(spec) = parse_structured_ref_spec(raw_spec.as_str()) {
                        if let Ok(area) = crate::formula::eval::resolve_structured_ref_area(
                            &sheet_target,
                            Some(&tbl.name),
                            &spec,
                            origin_sheet_idx,
                            origin_coord,
                            wb,
                        ) {
                            let repl = format_abs_area_a1(
                                table_sheet,
                                origin_sheet,
                                opts.force_sheet_prefix,
                                area.min_row,
                                area.max_row,
                                area.min_col,
                                area.max_col,
                            );
                            edits.push((span_start, tokens[target_idx + 1].span.end, repl));
                            idx = target_idx + 2;
                            continue;
                        }
                    }
                }
                // Case 2: Bare `Table` or `Sheet!Table` (not a function call `Table(`).
                // P60-T06B: Any existing workbook sheet prefix (`Sheet3!UnlistTbl60`) resolves
                // workbook-globally to `tbl` and rewrites to `table_sheet!$A$2:$C$4`.
                let next_is_lparen = matches!(
                    next_non_ws(&tokens, target_idx + 1).map(|j| &tokens[j].kind),
                    Some(TokenKind::LParen)
                );
                let sheet_ok = match &sheet_target {
                    SheetRefTarget::Current => true,
                    SheetRefTarget::Sheet(s) => wb.sheet_index(s).is_some(),
                    _ => false,
                };
                if opts.allow_bare_table_ref && !next_is_lparen && sheet_ok {
                    // Only rewrite when this name token actually resolves to the table (not a
                    // defined name shadowing it).
                    let check_sheet = match &sheet_target {
                        SheetRefTarget::Sheet(s) => s.as_str(),
                        _ => origin_sheet,
                    };
                    if wb.lookup_defined_name(name.as_str(), check_sheet).is_none() {
                        let repl = if let Some((r0, r1)) = tbl.data_row_range() {
                            format_abs_area_a1(
                                table_sheet,
                                origin_sheet,
                                opts.force_sheet_prefix,
                                r0,
                                r1,
                                tbl.range.0.col,
                                tbl.range.1.col,
                            )
                        } else {
                            "#REF!".to_string()
                        };
                        edits.push((span_start, tokens[target_idx].span.end, repl));
                        idx = target_idx + 1;
                        continue;
                    }
                }
            }
            // Case 3: Unqualified `[@Col]` / `[Col]` inside the table itself
            TokenKind::BracketGroup(raw_spec) if !has_sheet_prefix && in_target_table => {
                let prev_is_ident_or_bang = idx > 0
                    && matches!(tokens[idx - 1].kind, TokenKind::Ident(_) | TokenKind::Bang);
                if !prev_is_ident_or_bang {
                    if let Ok(spec) = parse_structured_ref_spec(raw_spec.as_str()) {
                        if let Ok(area) = crate::formula::eval::resolve_structured_ref_area(
                            &SheetRefTarget::Current,
                            None,
                            &spec,
                            origin_sheet_idx,
                            origin_coord,
                            wb,
                        ) {
                            let repl = format_abs_area_a1(
                                table_sheet,
                                origin_sheet,
                                opts.force_sheet_prefix,
                                area.min_row,
                                area.max_row,
                                area.min_col,
                                area.max_col,
                            );
                            edits.push((tokens[idx].span.start, tokens[idx].span.end, repl));
                            idx += 1;
                            continue;
                        }
                    }
                }
            }
            _ => {}
        }
        idx += 1;
    }

    if edits.is_empty() {
        None
    } else {
        Some(apply_span_edits(body, edits))
    }
}

/// Rewrites structured-reference column names matching `old_col` -> `new_col` for `target_table`
/// (including unqualified `[Col]` / `[@Col]` when `in_target_table_context` is true).
pub fn rewrite_structured_ref_column_name(
    formula: &str,
    in_target_table_context: bool,
    target_table: &str,
    old_col: &str,
    new_col: &str,
) -> String {
    if !formula.starts_with('=') {
        return formula.to_string();
    }
    let body = &formula[1..];
    let Ok(tokens) = tokenize(body) else {
        return formula.to_string();
    };
    let mut edits = Vec::new();
    for idx in 0..tokens.len() {
        let TokenKind::BracketGroup(ref raw) = tokens[idx].kind else {
            continue;
        };
        let is_target = if idx > 0 {
            if let TokenKind::Ident(ref tname) = tokens[idx - 1].kind {
                tname.eq_ignore_ascii_case(target_table)
            } else {
                in_target_table_context && !matches!(tokens[idx - 1].kind, TokenKind::Bang)
            }
        } else {
            in_target_table_context
        };
        if !is_target {
            continue;
        }
        let Ok(mut spec) = parse_structured_ref_spec(raw) else {
            continue;
        };
        let mut changed = false;
        if let Some(ref mut c1) = spec.col_start {
            if c1.eq_ignore_ascii_case(old_col) {
                *c1 = new_col.to_string();
                changed = true;
            }
        }
        if let Some(ref mut c2) = spec.col_end {
            if c2.eq_ignore_ascii_case(old_col) {
                *c2 = new_col.to_string();
                changed = true;
            }
        }
        if changed {
            edits.push((
                tokens[idx].span.start,
                tokens[idx].span.end,
                format_structured_ref_spec(&spec),
            ));
        }
    }
    apply_span_edits(body, edits)
}

/// Qualifies structured references for OOXML persistence (`Table[[#This Row],[Col]]` instead of
/// `[@Col]` or `Table[@Col]`). Preserves leading `=` when present.
pub fn qualify_structured_refs_for_ooxml(formula: &str, context_table: Option<&str>) -> String {
    let has_eq = formula.starts_with('=');
    let body = if has_eq { &formula[1..] } else { formula };
    let Ok(tokens) = tokenize(body) else {
        return formula.to_string();
    };
    let mut edits = Vec::new();
    for idx in 0..tokens.len() {
        let TokenKind::BracketGroup(ref raw) = tokens[idx].kind else {
            continue;
        };
        let has_adjacent_table = idx > 0
            && tokens[idx - 1].span.end == tokens[idx].span.start
            && matches!(tokens[idx - 1].kind, TokenKind::Ident(_));
        let prev_non_ws_is_bang = tokens[..idx]
            .iter()
            .rev()
            .find(|t| !matches!(t.kind, TokenKind::Whitespace))
            .is_some_and(|t| matches!(t.kind, TokenKind::Bang));
        if prev_non_ws_is_bang && !has_adjacent_table {
            continue;
        }
        let Ok(spec) = parse_structured_ref_spec(raw) else {
            continue;
        };
        let ooxml_spec = format_ooxml_structured_ref_spec(&spec);
        if has_adjacent_table {
            if ooxml_spec
                .strip_prefix('[')
                .and_then(|s| s.strip_suffix(']'))
                != Some(raw.as_str())
            {
                edits.push((tokens[idx].span.start, tokens[idx].span.end, ooxml_spec));
            }
        } else if let Some(tbl) = context_table {
            edits.push((
                tokens[idx].span.start,
                tokens[idx].span.end,
                format!("{tbl}{ooxml_spec}"),
            ));
        }
    }
    apply_span_edits_raw(body, edits, has_eq)
}

pub(crate) fn ooxml_future_function_prefix(ident: &str) -> Option<&'static str> {
    let lower = ident.to_ascii_lowercase();
    if lower.starts_with("_xlfn.")
        || lower.starts_with("_xlws.")
        || lower.starts_with("_xleta.")
        || lower.starts_with("_xlpm.")
    {
        return None;
    }
    match lower.as_str() {
        "filter" | "sort" => Some("_xlfn._xlws."),
        "forecast.ets"
        | "forecast.ets.confint"
        | "forecast.ets.seasonality"
        | "forecast.ets.stat"
        | "forecast.linear"
        | "regextest"
        | "regexextract"
        | "regexreplace"
        | "groupby"
        | "pivotby"
        | "percentof"
        | "trimrange"
        | "image"
        | "stockhistory"
        | "fieldvalue"
        | "webservice"
        | "filterxml"
        | "encodeurl"
        | "numbervalue"
        | "ifs"
        | "switch"
        | "maxifs"
        | "minifs"
        | "concat"
        | "textjoin"
        | "xlookup"
        | "xmatch"
        | "unique"
        | "sequence"
        | "randarray"
        | "sortby"
        | "let"
        | "lambda"
        | "map"
        | "reduce"
        | "scan"
        | "byrow"
        | "bycol"
        | "makearray"
        | "isomitted"
        | "textsplit"
        | "textbefore"
        | "textafter"
        | "arraytotext"
        | "valuetotext"
        | "take"
        | "drop"
        | "choosecols"
        | "chooserows"
        | "wraprows"
        | "wrapcols"
        | "vstack"
        | "hstack"
        | "expand"
        | "tocol"
        | "torow"
        | "single" => Some("_xlfn."),
        _ => None,
    }
}

/// Names declared by `LET` and `LAMBDA` get the prefix `_xlpm.` in files; Excel refuses a
/// workbook with a single name that lacks it.
fn let_lambda_name_edits(tokens: &[Token]) -> Vec<(usize, usize, String)> {
    let mut marked = std::collections::BTreeSet::new();
    for open in 1..tokens.len() {
        if !matches!(tokens[open].kind, TokenKind::LParen) {
            continue;
        }
        let Some(TokenKind::Ident(function)) = tokens[..open]
            .iter()
            .rev()
            .map(|t| &t.kind)
            .find(|k| !matches!(k, TokenKind::Whitespace))
        else {
            continue;
        };
        let step = match normalize_call_name(function, true).as_str() {
            "LET" => 2,
            "LAMBDA" => 1,
            _ => continue,
        };
        // First token of every argument, and the end of the call
        let mut starts = vec![open + 1];
        let mut depth = 0usize;
        let mut close = tokens.len();
        for (k, tok) in tokens.iter().enumerate().skip(open + 1) {
            match tok.kind {
                TokenKind::LParen | TokenKind::LBrace => depth += 1,
                TokenKind::RParen if depth == 0 => {
                    close = k;
                    break;
                }
                TokenKind::RParen | TokenKind::RBrace => depth = depth.saturating_sub(1),
                TokenKind::Comma if depth == 0 => starts.push(k + 1),
                _ => {}
            }
        }
        starts.pop(); // the last argument is the result
        let names: Vec<String> = starts
            .iter()
            .step_by(step)
            .filter_map(|&s| {
                tokens[s..close]
                    .iter()
                    .map(|t| &t.kind)
                    .find(|k| !matches!(k, TokenKind::Whitespace))
            })
            .filter_map(|k| match k {
                TokenKind::Ident(n) => Some(n.to_lowercase()),
                _ => None,
            })
            .collect();
        for k in open + 1..close {
            let TokenKind::Ident(ident) = &tokens[k].kind else {
                continue;
            };
            let by_sheet = matches!(tokens[k - 1].kind, TokenKind::Bang)
                || matches!(tokens.get(k + 1).map(|t| &t.kind), Some(TokenKind::Bang));
            if !by_sheet
                && names.contains(&ident.to_lowercase())
                && !ident.to_lowercase().starts_with("_xlpm.")
            {
                marked.insert(k);
            }
        }
    }
    marked
        .into_iter()
        .filter_map(|k| match &tokens[k].kind {
            TokenKind::Ident(n) => Some((
                tokens[k].span.start,
                tokens[k].span.end,
                format!("_xlpm.{n}"),
            )),
            _ => None,
        })
        .collect()
}

/// Qualifies Excel future-function calls (`FORECAST.ETS`, `XLOOKUP`, `REGEXTEST`, ...) with OOXML `_xlfn.` / `_xlfn._xlws.` prefixes.
pub fn qualify_ooxml_future_functions(formula: &str) -> String {
    let with_calls = super::array_class::signs_as_calls(formula);
    let formula = with_calls.as_ref();
    let trimmed = formula.trim_start();
    let has_eq = trimmed.starts_with('=');
    let body = if has_eq { &trimmed[1..] } else { formula };
    let Ok(tokens) = tokenize(body) else {
        return formula.to_string();
    };
    let mut edits = Vec::new();
    for idx in 0..tokens.len() {
        let TokenKind::Ident(ref raw) = tokens[idx].kind else {
            continue;
        };
        let next_idx =
            ((idx + 1)..tokens.len()).find(|&k| !matches!(tokens[k].kind, TokenKind::Whitespace));
        let Some(lp) = next_idx else {
            continue;
        };
        if !matches!(tokens[lp].kind, TokenKind::LParen) {
            continue;
        }
        let prev_is_bang = (0..idx)
            .rev()
            .find(|&k| !matches!(tokens[k].kind, TokenKind::Whitespace))
            .is_some_and(|k| matches!(tokens[k].kind, TokenKind::Bang));
        if prev_is_bang {
            continue;
        }
        if let Some(prefix) = ooxml_future_function_prefix(raw) {
            edits.push((
                tokens[idx].span.start,
                tokens[idx].span.end,
                format!("{prefix}{raw}"),
            ));
        }
    }
    edits.extend(let_lambda_name_edits(&tokens));
    apply_span_edits_raw(body, edits, has_eq)
}

#[derive(Debug, Clone, Copy)]
enum R1C1Axis {
    Abs(u32),
    Rel(i32),
}

impl R1C1Axis {
    fn resolve(self, anchor: u32, max_bound: u32) -> Option<(u32, bool)> {
        match self {
            Self::Abs(idx0) => (idx0 < max_bound).then_some((idx0, true)),
            Self::Rel(delta) => {
                let next = anchor as i64 + delta as i64;
                if next >= 0 && next < max_bound as i64 {
                    Some((next as u32, false))
                } else {
                    None
                }
            }
        }
    }
}

fn format_r1c1_part(prefix: char, idx0: u32, abs: bool, anchor0: u32) -> String {
    if abs {
        format!("{prefix}{}", idx0 + 1)
    } else {
        let delta = idx0 as i64 - anchor0 as i64;
        if delta == 0 {
            prefix.to_string()
        } else {
            format!("{prefix}[{delta}]")
        }
    }
}

fn format_ref_r1c1(c: RefCoord, anchor_row0: u32, anchor_col0: u16) -> String {
    format!(
        "{}{}",
        format_r1c1_part('R', c.row, c.abs_row, anchor_row0),
        format_r1c1_part('C', c.col as u32, c.abs_col, anchor_col0 as u32),
    )
}

fn parse_r1c1_bracket_offset(raw: &str) -> Option<i32> {
    let trimmed = raw.trim();
    if trimmed.is_empty() {
        return None;
    }
    trimmed
        .parse::<i64>()
        .ok()
        .and_then(|v| i32::try_from(v).ok())
}

fn try_parse_1based_u32(digits: &str) -> Option<u32> {
    if digits.is_empty() || !digits.bytes().all(|b| b.is_ascii_digit()) {
        return None;
    }
    digits.parse::<u32>().ok().and_then(|v| v.checked_sub(1))
}

fn match_any_sheet_prefix(tokens: &[Token], i: usize) -> Option<(usize, bool)> {
    if let Some(after) = match_sheet_prefix(tokens, i) {
        return Some((after, true));
    }
    // External workbook prefix `[Book.xlsx]Sheet1!` (unquoted)
    if i + 2 < tokens.len()
        && matches!(tokens[i].kind, TokenKind::BracketGroup(_))
        && is_sheet_name_token(&tokens[i + 1].kind)
        && matches!(tokens[i + 2].kind, TokenKind::Bang)
    {
        return Some((i + 3, true));
    }
    None
}

fn parse_r1c1_single_axis(
    tokens: &[Token],
    start: usize,
    axis_char: char,
) -> Option<(usize, R1C1Axis)> {
    let TokenKind::Ident(s0) = &tokens.get(start)?.kind else {
        return None;
    };
    let u0 = s0.to_ascii_uppercase();
    let rest = u0.strip_prefix(axis_char)?;
    if rest.is_empty() {
        if let Some(next_tok) = tokens.get(start + 1) {
            if next_tok.span.start == tokens[start].span.end {
                if let TokenKind::BracketGroup(ref bg) = next_tok.kind {
                    if let Some(delta) = parse_r1c1_bracket_offset(bg) {
                        return Some((start + 1, R1C1Axis::Rel(delta)));
                    }
                }
            }
        }
        return Some((start, R1C1Axis::Rel(0)));
    }
    let idx0 = try_parse_1based_u32(rest)?;
    if let Some(next_tok) = tokens.get(start + 1) {
        if next_tok.span.start == tokens[start].span.end
            && matches!(next_tok.kind, TokenKind::BracketGroup(_))
        {
            return None;
        }
    }
    Some((start, R1C1Axis::Abs(idx0)))
}

fn parse_r1c1_cell_span(tokens: &[Token], start: usize) -> Option<(usize, R1C1Axis, R1C1Axis)> {
    let TokenKind::Ident(s0) = &tokens.get(start)?.kind else {
        return None;
    };
    let u0 = s0.to_ascii_uppercase();
    let after_r = u0.strip_prefix('R')?;

    let (row_axis, col_tok_idx, col_tail) = if let Some(c_pos) = after_r.find('C') {
        let r_digits = &after_r[..c_pos];
        let c_digits = &after_r[c_pos + 1..];
        let r_axis = if r_digits.is_empty() {
            R1C1Axis::Rel(0)
        } else {
            R1C1Axis::Abs(try_parse_1based_u32(r_digits)?)
        };
        (r_axis, start, c_digits.to_string())
    } else if after_r.is_empty() {
        let bg_tok = tokens.get(start + 1)?;
        if bg_tok.span.start != tokens[start].span.end {
            return None;
        }
        let TokenKind::BracketGroup(ref bg_r) = bg_tok.kind else {
            return None;
        };
        let dr = parse_r1c1_bracket_offset(bg_r)?;
        let c_tok = tokens.get(start + 2)?;
        if c_tok.span.start != bg_tok.span.end {
            return None;
        }
        let TokenKind::Ident(ref sc) = c_tok.kind else {
            return None;
        };
        let uc = sc.to_ascii_uppercase();
        let tail = uc.strip_prefix('C')?.to_string();
        (R1C1Axis::Rel(dr), start + 2, tail)
    } else {
        return None;
    };

    if col_tail.is_empty() {
        if let Some(bg_tok) = tokens.get(col_tok_idx + 1) {
            if bg_tok.span.start == tokens[col_tok_idx].span.end {
                if let TokenKind::BracketGroup(ref bg_c) = bg_tok.kind {
                    if let Some(dc) = parse_r1c1_bracket_offset(bg_c) {
                        return Some((col_tok_idx + 1, row_axis, R1C1Axis::Rel(dc)));
                    }
                    return None;
                }
            }
        }
        return Some((col_tok_idx, row_axis, R1C1Axis::Rel(0)));
    }

    let c_abs = try_parse_1based_u32(&col_tail)?;
    if let Some(next_tok) = tokens.get(col_tok_idx + 1) {
        if next_tok.span.start == tokens[col_tok_idx].span.end
            && matches!(
                next_tok.kind,
                TokenKind::BracketGroup(_) | TokenKind::Ident(_)
            )
        {
            return None;
        }
    }
    Some((col_tok_idx, row_axis, R1C1Axis::Abs(c_abs)))
}

/// Converts an Excel A1 formula string anchored at `(anchor_row0, anchor_col0)` into R1C1 style.
/// Non-formula literals (not starting with `=`) and invalid/unparseable formulas are returned unchanged.
pub fn a1_formula_to_r1c1(formula: &str, anchor_row0: u32, anchor_col0: u16) -> String {
    let trimmed = formula.trim_start();
    let Some(body) = trimmed.strip_prefix('=') else {
        return formula.to_string();
    };
    let Ok(tokens) = tokenize(body) else {
        return formula.to_string();
    };
    let mut edits: Vec<(usize, usize, String)> = Vec::new();
    let mut idx = 0usize;
    let n = tokens.len();

    while idx < n {
        let prefix_start = tokens[idx].span.start;
        let mut ref_idx = idx;
        let mut has_sheet_prefix = false;
        if let Some((after_sheet, _)) = match_any_sheet_prefix(&tokens, idx) {
            has_sheet_prefix = true;
            ref_idx = after_sheet;
        }
        if ref_idx >= n {
            idx += 1;
            continue;
        }
        if !has_sheet_prefix
            && matches!(tokens[ref_idx].kind, TokenKind::Ident(_))
            && next_non_ws(&tokens, ref_idx + 1)
                .is_some_and(|j| matches!(tokens[j].kind, TokenKind::LParen))
        {
            idx = ref_idx + 1;
            continue;
        }
        if matches!(tokens[ref_idx].kind, TokenKind::Ident(_))
            && matches!(
                tokens.get(ref_idx + 1).map(|t| &t.kind),
                Some(TokenKind::BracketGroup(_))
            )
        {
            idx = ref_idx + 2;
            continue;
        }

        if let Some((_, rhs_raw_idx)) = match_colon_pair(&tokens, ref_idx) {
            let rhs_idx = match_any_sheet_prefix(&tokens, rhs_raw_idx)
                .map_or(rhs_raw_idx, |(after, _)| after);
            if rhs_idx < n {
                if let (Some(c1), Some(c2)) = (
                    parse_ref_coord_from_token(&tokens[ref_idx]),
                    parse_ref_coord_from_token(&tokens[rhs_idx]),
                ) {
                    edits.push((
                        tokens[ref_idx].span.start,
                        tokens[ref_idx].span.end,
                        format_ref_r1c1(c1, anchor_row0, anchor_col0),
                    ));
                    edits.push((
                        tokens[rhs_idx].span.start,
                        tokens[rhs_idx].span.end,
                        format_ref_r1c1(c2, anchor_row0, anchor_col0),
                    ));
                    idx = rhs_idx + 1;
                    continue;
                }
                if let (Some((col1, abs1)), Some((col2, abs2))) = (
                    parse_col_token(&tokens[ref_idx]),
                    parse_col_token(&tokens[rhs_idx]),
                ) {
                    edits.push((
                        tokens[ref_idx].span.start,
                        tokens[ref_idx].span.end,
                        format_r1c1_part('C', col1 as u32, abs1, anchor_col0 as u32),
                    ));
                    edits.push((
                        tokens[rhs_idx].span.start,
                        tokens[rhs_idx].span.end,
                        format_r1c1_part('C', col2 as u32, abs2, anchor_col0 as u32),
                    ));
                    idx = rhs_idx + 1;
                    continue;
                }
                if let (Some((row1, abs1)), Some((row2, abs2))) = (
                    parse_row_token(&tokens[ref_idx]),
                    parse_row_token(&tokens[rhs_idx]),
                ) {
                    edits.push((
                        tokens[ref_idx].span.start,
                        tokens[ref_idx].span.end,
                        format_r1c1_part('R', row1, abs1, anchor_row0),
                    ));
                    edits.push((
                        tokens[rhs_idx].span.start,
                        tokens[rhs_idx].span.end,
                        format_r1c1_part('R', row2, abs2, anchor_row0),
                    ));
                    idx = rhs_idx + 1;
                    continue;
                }
            }
        }

        if let Some(coord) = parse_ref_coord_from_token(&tokens[ref_idx]) {
            let next = next_non_ws(&tokens, ref_idx + 1);
            let is_call_or_sheet =
                next.is_some_and(|j| matches!(tokens[j].kind, TokenKind::LParen | TokenKind::Bang));
            if !is_call_or_sheet {
                let _ = prefix_start;
                edits.push((
                    tokens[ref_idx].span.start,
                    tokens[ref_idx].span.end,
                    format_ref_r1c1(coord, anchor_row0, anchor_col0),
                ));
                idx = ref_idx + 1;
                continue;
            }
        }
        idx += 1;
    }

    if edits.is_empty() {
        return formula.to_string();
    }
    apply_span_edits_raw(body, edits, true)
}

/// Converts an Excel R1C1 formula string anchored at `(anchor_row0, anchor_col0)` into A1 style.
/// Non-formula literals (not starting with `=`) and invalid/unparseable formulas are returned unchanged.
pub fn r1c1_formula_to_a1(formula: &str, anchor_row0: u32, anchor_col0: u16) -> String {
    let trimmed = formula.trim_start();
    let Some(body) = trimmed.strip_prefix('=') else {
        return formula.to_string();
    };
    let Ok(tokens) = tokenize(body) else {
        return formula.to_string();
    };
    let mut edits: Vec<(usize, usize, String)> = Vec::new();
    let mut idx = 0usize;
    let n = tokens.len();

    while idx < n {
        let prefix_start = tokens[idx].span.start;
        let mut ref_idx = idx;
        let mut has_sheet_prefix = false;
        if let Some((after_sheet, _)) = match_any_sheet_prefix(&tokens, idx) {
            has_sheet_prefix = true;
            ref_idx = after_sheet;
        }
        if ref_idx >= n {
            idx += 1;
            continue;
        }
        if !has_sheet_prefix
            && matches!(tokens[ref_idx].kind, TokenKind::Ident(_))
            && next_non_ws(&tokens, ref_idx + 1)
                .is_some_and(|j| matches!(tokens[j].kind, TokenKind::LParen))
        {
            idx = ref_idx + 1;
            continue;
        }

        if let Some((left_end, r1, c1)) = parse_r1c1_cell_span(&tokens, ref_idx) {
            let next_after_left = next_non_ws(&tokens, left_end + 1);
            if next_after_left.is_some_and(|j| matches!(tokens[j].kind, TokenKind::Bang)) {
                idx = ref_idx + 1;
                continue;
            }
            if let Some(colon_idx) =
                next_after_left.filter(|&j| matches!(tokens[j].kind, TokenKind::Colon))
            {
                if let Some(rhs_raw_idx) = next_non_ws(&tokens, colon_idx + 1) {
                    let rhs_idx = match_any_sheet_prefix(&tokens, rhs_raw_idx)
                        .map_or(rhs_raw_idx, |(after, _)| after);
                    if let Some((right_end, r2, c2)) = parse_r1c1_cell_span(&tokens, rhs_idx) {
                        let a1 = r1
                            .resolve(anchor_row0, MAX_ROWS)
                            .zip(c1.resolve(anchor_col0 as u32, MAX_COLS as u32));
                        let a2 = r2
                            .resolve(anchor_row0, MAX_ROWS)
                            .zip(c2.resolve(anchor_col0 as u32, MAX_COLS as u32));
                        let rhs_next = next_non_ws(&tokens, right_end + 1);
                        let replace_start = if has_sheet_prefix {
                            prefix_start
                        } else {
                            tokens[ref_idx].span.start
                        };
                        match (a1, a2) {
                            (Some(((nr1, ar1), (nc1, ac1))), Some(((nr2, ar2), (nc2, ac2)))) => {
                                edits.push((
                                    tokens[ref_idx].span.start,
                                    tokens[left_end].span.end,
                                    format_ref_coord(RefCoord {
                                        row: nr1,
                                        col: nc1 as u16,
                                        abs_row: ar1,
                                        abs_col: ac1,
                                    }),
                                ));
                                edits.push((
                                    tokens[rhs_idx].span.start,
                                    tokens[right_end].span.end,
                                    format_ref_coord(RefCoord {
                                        row: nr2,
                                        col: nc2 as u16,
                                        abs_row: ar2,
                                        abs_col: ac2,
                                    }),
                                ));
                            }
                            _ => {
                                let end_span = rhs_next
                                    .filter(|&j| matches!(tokens[j].kind, TokenKind::Hash))
                                    .map_or(tokens[right_end].span.end, |j| tokens[j].span.end);
                                edits.push((replace_start, end_span, "#REF!".to_string()));
                                idx = right_end + 1;
                                continue;
                            }
                        }
                        idx = right_end + 1;
                        continue;
                    }
                }
            }

            let resolved = r1
                .resolve(anchor_row0, MAX_ROWS)
                .zip(c1.resolve(anchor_col0 as u32, MAX_COLS as u32));
            let replace_start = if has_sheet_prefix {
                prefix_start
            } else {
                tokens[ref_idx].span.start
            };
            match resolved {
                Some(((nr, ar), (nc, ac))) => {
                    edits.push((
                        tokens[ref_idx].span.start,
                        tokens[left_end].span.end,
                        format_ref_coord(RefCoord {
                            row: nr,
                            col: nc as u16,
                            abs_row: ar,
                            abs_col: ac,
                        }),
                    ));
                }
                None => {
                    let end_span = next_after_left
                        .filter(|&j| matches!(tokens[j].kind, TokenKind::Hash))
                        .map_or(tokens[left_end].span.end, |j| tokens[j].span.end);
                    edits.push((replace_start, end_span, "#REF!".to_string()));
                    idx = left_end + 1;
                    continue;
                }
            }
            idx = left_end + 1;
            continue;
        }

        // R1C1 Row:Row (`R:R`, `R[-1]:R[1]`, `R1:R5`) or Col:Col (`C:C`, `C[-1]:C[1]`, `C1:C5`)
        if let Some((left_end, row1)) = parse_r1c1_single_axis(&tokens, ref_idx, 'R') {
            if let Some(colon_idx) = next_non_ws(&tokens, left_end + 1)
                .filter(|&j| matches!(tokens[j].kind, TokenKind::Colon))
            {
                if let Some(rhs_raw_idx) = next_non_ws(&tokens, colon_idx + 1) {
                    let rhs_idx = match_any_sheet_prefix(&tokens, rhs_raw_idx)
                        .map_or(rhs_raw_idx, |(after, _)| after);
                    if let Some((right_end, row2)) = parse_r1c1_single_axis(&tokens, rhs_idx, 'R') {
                        let replace_start = if has_sheet_prefix {
                            prefix_start
                        } else {
                            tokens[ref_idx].span.start
                        };
                        match (
                            row1.resolve(anchor_row0, MAX_ROWS),
                            row2.resolve(anchor_row0, MAX_ROWS),
                        ) {
                            (Some((nr1, ar1)), Some((nr2, ar2))) => {
                                edits.push((
                                    tokens[ref_idx].span.start,
                                    tokens[left_end].span.end,
                                    format_row(nr1, ar1),
                                ));
                                edits.push((
                                    tokens[rhs_idx].span.start,
                                    tokens[right_end].span.end,
                                    format_row(nr2, ar2),
                                ));
                            }
                            _ => {
                                edits.push((
                                    replace_start,
                                    tokens[right_end].span.end,
                                    "#REF!".to_string(),
                                ));
                            }
                        }
                        idx = right_end + 1;
                        continue;
                    }
                }
            }
        }
        if let Some((left_end, col1)) = parse_r1c1_single_axis(&tokens, ref_idx, 'C') {
            if let Some(colon_idx) = next_non_ws(&tokens, left_end + 1)
                .filter(|&j| matches!(tokens[j].kind, TokenKind::Colon))
            {
                if let Some(rhs_raw_idx) = next_non_ws(&tokens, colon_idx + 1) {
                    let rhs_idx = match_any_sheet_prefix(&tokens, rhs_raw_idx)
                        .map_or(rhs_raw_idx, |(after, _)| after);
                    if let Some((right_end, col2)) = parse_r1c1_single_axis(&tokens, rhs_idx, 'C') {
                        let replace_start = if has_sheet_prefix {
                            prefix_start
                        } else {
                            tokens[ref_idx].span.start
                        };
                        match (
                            col1.resolve(anchor_col0 as u32, MAX_COLS as u32),
                            col2.resolve(anchor_col0 as u32, MAX_COLS as u32),
                        ) {
                            (Some((nc1, ac1)), Some((nc2, ac2))) => {
                                edits.push((
                                    tokens[ref_idx].span.start,
                                    tokens[left_end].span.end,
                                    format_col(nc1 as u16, ac1),
                                ));
                                edits.push((
                                    tokens[rhs_idx].span.start,
                                    tokens[right_end].span.end,
                                    format_col(nc2 as u16, ac2),
                                ));
                            }
                            _ => {
                                edits.push((
                                    replace_start,
                                    tokens[right_end].span.end,
                                    "#REF!".to_string(),
                                ));
                            }
                        }
                        idx = right_end + 1;
                        continue;
                    }
                }
            }
        }

        idx += 1;
    }

    if edits.is_empty() {
        return formula.to_string();
    }
    apply_span_edits_raw(body, edits, true)
}

/// Returns `true` if `expr` contains any external workbook reference matching `matcher(book)`.
pub fn expr_references_external_book<F>(expr: &Expr, matcher: &mut F) -> bool
where
    F: FnMut(&str) -> bool,
{
    let target_matches = |sheet: &SheetRefTarget, m: &mut F| -> bool {
        matches!(sheet, SheetRefTarget::External { workbook, .. } if m(workbook))
    };
    match expr {
        Expr::ScopedName { sheet, .. }
        | Expr::CellRef { sheet, .. }
        | Expr::RangeRef { sheet, .. }
        | Expr::ColRange { sheet, .. }
        | Expr::RowRange { sheet, .. }
        | Expr::R1C1Ref { sheet, .. }
        | Expr::R1C1Range { sheet, .. }
        | Expr::R1C1ColRange { sheet, .. }
        | Expr::R1C1RowRange { sheet, .. }
        | Expr::StructuredRef { sheet, .. } => target_matches(sheet, matcher),
        Expr::ArrayLit(rows) => rows.iter().any(|row| {
            row.iter()
                .any(|e| expr_references_external_book(e, matcher))
        }),
        Expr::Unary { expr, .. } | Expr::Postfix { expr, .. } | Expr::Paren(expr) => {
            expr_references_external_book(expr, matcher)
        }
        Expr::Binary { left, right, .. }
        | Expr::Intersect(left, right)
        | Expr::Range(left, right) => {
            expr_references_external_book(left, matcher)
                || expr_references_external_book(right, matcher)
        }
        Expr::Union(items) => items
            .iter()
            .any(|e| expr_references_external_book(e, matcher)),
        Expr::Call { args, .. } => args.iter().any(|a| {
            a.as_ref()
                .is_some_and(|e| expr_references_external_book(e, matcher))
        }),
        Expr::DynamicCall { callee, args } => {
            expr_references_external_book(callee, matcher)
                || args.iter().any(|a| {
                    a.as_ref()
                        .is_some_and(|e| expr_references_external_book(e, matcher))
                })
        }
        _ => false,
    }
}

/// Rewrites external workbook brackets (`[Book.xlsx]Sheet1!` or `'[Book.xlsx]Sheet1'!`)
/// inside `formula` using `map_book`. Preserves string literals and unmatched references.
pub fn rewrite_external_workbook_refs<F>(formula: &str, mut map_book: F) -> String
where
    F: FnMut(&str) -> Option<String>,
{
    let trimmed = formula.trim_start();
    let has_eq = trimmed.starts_with('=');
    let body = if has_eq { &trimmed[1..] } else { formula };
    let Ok(tokens) = tokenize(body) else {
        return formula.to_string();
    };
    let mut edits: Vec<(usize, usize, String)> = Vec::new();
    let mut i = 0usize;
    let n = tokens.len();
    while i < n {
        if i + 2 < n {
            if let TokenKind::BracketGroup(book) = &tokens[i].kind {
                if is_sheet_name_token(&tokens[i + 1].kind)
                    && matches!(tokens[i + 2].kind, TokenKind::Bang)
                {
                    if let Some(mapped) = map_book(book) {
                        edits.push((
                            tokens[i].span.start,
                            tokens[i].span.end,
                            format!("[{mapped}]"),
                        ));
                    }
                    i += 3;
                    continue;
                }
            }
        }
        if i + 1 < n {
            if let TokenKind::QuotedIdent(q) = &tokens[i].kind {
                if matches!(tokens[i + 1].kind, TokenKind::Bang) && q.starts_with('[') {
                    if let Some(close) = q[1..].find(']') {
                        let book = &q[1..1 + close];
                        let sheet = &q[1 + close + 1..];
                        if !book.is_empty() && !sheet.is_empty() {
                            if let Some(mapped) = map_book(book) {
                                let repl = format!("'[{mapped}]{}'", sheet.replace('\'', "''"));
                                edits.push((tokens[i].span.start, tokens[i].span.end, repl));
                            }
                        }
                    }
                    i += 2;
                    continue;
                }
            }
        }
        i += 1;
    }
    if edits.is_empty() {
        return formula.to_string();
    }
    apply_span_edits_raw(body, edits, has_eq)
}
