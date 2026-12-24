use std::collections::{HashMap, HashSet};

use super::data_model::{DataModel, DataModelTable, DataModelValue};
use super::GridError;

const MAX_DAX_DEPTH: usize = 32;

#[derive(Debug, Clone, PartialEq)]
enum DaxToken {
    Number(f64),
    String(String),
    Bracket(String),
    Ident(String),
    Comma,
    LParen,
    RParen,
    Plus,
    Minus,
    Star,
    Slash,
    Amp,
    Eq,
    Neq,
    Lt,
    Lte,
    Gt,
    Gte,
    AndAnd,
    OrOr,
}

#[derive(Debug, Clone)]
pub enum DaxExpr {
    Literal(DataModelValue),
    Ref {
        table: Option<String>,
        name: String,
    },
    Unary {
        op: UnaryOp,
        expr: Box<DaxExpr>,
    },
    Binary {
        op: BinaryOp,
        left: Box<DaxExpr>,
        right: Box<DaxExpr>,
    },
    Call {
        name: String,
        args: Vec<DaxExpr>,
    },
    VarBlock {
        bindings: Vec<(String, DaxExpr)>,
        body: Box<DaxExpr>,
    },
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum UnaryOp {
    Neg,
    Pos,
    Not,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum BinaryOp {
    Add,
    Sub,
    Mul,
    Div,
    Concat,
    Eq,
    Neq,
    Lt,
    Lte,
    Gt,
    Gte,
    And,
    Or,
}

#[derive(Debug, Clone, Default)]
pub struct FilterContext {
    /// `(table_low, col_low) -> allowed canonical keys`.
    pub col_filters: HashMap<(String, String), HashSet<String>>,
    /// Arbitrary row-subset filters on `table_low` produced by `FILTER(Table, ...)`.
    pub row_subsets: HashMap<String, HashSet<usize>>,
    /// Active relationship overrides `(from_tbl_low, to_tbl_low) -> (from_col_low, to_col_low)`.
    pub active_rel_overrides: HashMap<(String, String), (String, String)>,
    /// Active grouping/hierarchy columns in scope `(table_low, col_low)`.
    pub scope_columns: HashSet<(String, String)>,
}

#[derive(Debug, Clone, Copy)]
pub struct RowContext<'a> {
    pub table: &'a str,
    pub row: usize,
}

pub struct DaxEvalEnv<'a> {
    pub model: &'a DataModel,
    pub vars: HashMap<String, DataModelValue>,
}

impl<'a> DaxEvalEnv<'a> {
    pub fn new(model: &'a DataModel) -> Self {
        Self {
            model,
            vars: HashMap::new(),
        }
    }

    fn with_var(&self, name: &str, val: DataModelValue) -> Self {
        let mut vars = self.vars.clone();
        vars.insert(name.to_ascii_lowercase(), val);
        Self {
            model: self.model,
            vars,
        }
    }
}

fn tokenize_dax(input: &str) -> Result<Vec<DaxToken>, GridError> {
    let chars: Vec<char> = input.chars().collect();
    let n = chars.len();
    let mut i = 0;
    let mut out = Vec::new();
    while i < n {
        let ch = chars[i];
        if ch.is_whitespace() {
            i += 1;
            continue;
        }
        // Quoted table names `'Table Name'[Col]` -> emit Ident("Table Name")
        if ch == '\'' {
            i += 1;
            let mut s = String::new();
            let mut closed = false;
            while i < n {
                if chars[i] == '\'' {
                    if i + 1 < n && chars[i + 1] == '\'' {
                        s.push('\'');
                        i += 2;
                        continue;
                    }
                    closed = true;
                    i += 1;
                    break;
                }
                s.push(chars[i]);
                i += 1;
            }
            if !closed {
                return Err(GridError::InvalidDataTool(
                    "unterminated quoted table identifier in DAX expression".into(),
                ));
            }
            out.push(DaxToken::Ident(s));
            continue;
        }
        if ch == '"' {
            i += 1;
            let mut s = String::new();
            let mut closed = false;
            while i < n {
                if chars[i] == '"' {
                    if i + 1 < n && chars[i + 1] == '"' {
                        s.push('"');
                        i += 2;
                        continue;
                    }
                    i += 1;
                    closed = true;
                    break;
                }
                s.push(chars[i]);
                i += 1;
            }
            if !closed {
                return Err(GridError::InvalidDataTool(
                    "unterminated DAX string literal".into(),
                ));
            }
            out.push(DaxToken::String(s));
            continue;
        }
        if ch == '[' {
            i += 1;
            let mut s = String::new();
            let mut closed = false;
            while i < n {
                if chars[i] == ']' {
                    if i + 1 < n && chars[i + 1] == ']' {
                        s.push(']');
                        i += 2;
                        continue;
                    }
                    i += 1;
                    closed = true;
                    break;
                }
                s.push(chars[i]);
                i += 1;
            }
            if !closed {
                return Err(GridError::InvalidDataTool(
                    "unterminated DAX `[...]` reference".into(),
                ));
            }
            out.push(DaxToken::Bracket(s.trim().to_string()));
            continue;
        }
        if ch.is_ascii_digit() || (ch == '.' && i + 1 < n && chars[i + 1].is_ascii_digit()) {
            let start = i;
            i += 1;
            while i < n && (chars[i].is_ascii_digit() || chars[i] == '.') {
                i += 1;
            }
            if i < n && (chars[i] == 'e' || chars[i] == 'E') {
                i += 1;
                if i < n && (chars[i] == '+' || chars[i] == '-') {
                    i += 1;
                }
                while i < n && chars[i].is_ascii_digit() {
                    i += 1;
                }
            }
            let raw: String = chars[start..i].iter().collect();
            let num: f64 = raw.parse().map_err(|_| {
                GridError::InvalidDataTool(format!("invalid DAX number literal '{raw}'"))
            })?;
            out.push(DaxToken::Number(num));
            continue;
        }
        if ch.is_alphabetic() || ch == '_' {
            let start = i;
            i += 1;
            while i < n && (chars[i].is_alphanumeric() || chars[i] == '_' || chars[i] == '.') {
                i += 1;
            }
            let ident: String = chars[start..i].iter().collect();
            out.push(DaxToken::Ident(ident));
            continue;
        }
        match ch {
            ',' => {
                out.push(DaxToken::Comma);
                i += 1;
            }
            '(' => {
                out.push(DaxToken::LParen);
                i += 1;
            }
            ')' => {
                out.push(DaxToken::RParen);
                i += 1;
            }
            '+' => {
                out.push(DaxToken::Plus);
                i += 1;
            }
            '-' => {
                out.push(DaxToken::Minus);
                i += 1;
            }
            '*' => {
                out.push(DaxToken::Star);
                i += 1;
            }
            '/' => {
                out.push(DaxToken::Slash);
                i += 1;
            }
            '&' => {
                if i + 1 < n && chars[i + 1] == '&' {
                    out.push(DaxToken::AndAnd);
                    i += 2;
                } else {
                    out.push(DaxToken::Amp);
                    i += 1;
                }
            }
            '|' if i + 1 < n && chars[i + 1] == '|' => {
                out.push(DaxToken::OrOr);
                i += 2;
            }
            '=' => {
                out.push(DaxToken::Eq);
                i += 1;
            }
            '<' => {
                if i + 1 < n && chars[i + 1] == '>' {
                    out.push(DaxToken::Neq);
                    i += 2;
                } else if i + 1 < n && chars[i + 1] == '=' {
                    out.push(DaxToken::Lte);
                    i += 2;
                } else {
                    out.push(DaxToken::Lt);
                    i += 1;
                }
            }
            '>' => {
                if i + 1 < n && chars[i + 1] == '=' {
                    out.push(DaxToken::Gte);
                    i += 2;
                } else {
                    out.push(DaxToken::Gt);
                    i += 1;
                }
            }
            other => {
                return Err(GridError::InvalidDataTool(format!(
                    "unexpected character '{other}' in DAX expression"
                )));
            }
        }
    }
    Ok(out)
}

struct Parser {
    tokens: Vec<DaxToken>,
    pos: usize,
}

impl Parser {
    fn peek(&self) -> Option<&DaxToken> {
        self.tokens.get(self.pos)
    }

    fn next(&mut self) -> Option<DaxToken> {
        let tok = self.tokens.get(self.pos).cloned();
        if tok.is_some() {
            self.pos += 1;
        }
        tok
    }

    fn parse_top(&mut self) -> Result<DaxExpr, GridError> {
        let mut bindings = Vec::new();
        while let Some(DaxToken::Ident(kw)) = self.peek() {
            if !kw.eq_ignore_ascii_case("VAR") {
                break;
            }
            self.next();
            let Some(DaxToken::Ident(var_name)) = self.next() else {
                return Err(GridError::InvalidDataTool(
                    "expected variable name after VAR".into(),
                ));
            };
            if !matches!(self.next(), Some(DaxToken::Eq)) {
                return Err(GridError::InvalidDataTool(format!(
                    "expected '=' after VAR {var_name}"
                )));
            }
            let init = self.parse_or()?;
            bindings.push((var_name, init));
        }
        if !bindings.is_empty() {
            let Some(DaxToken::Ident(ret_kw)) = self.next() else {
                return Err(GridError::InvalidDataTool(
                    "expected RETURN after VAR declarations".into(),
                ));
            };
            if !ret_kw.eq_ignore_ascii_case("RETURN") {
                return Err(GridError::InvalidDataTool(format!(
                    "expected RETURN after VAR, got '{ret_kw}'"
                )));
            }
            let body = self.parse_or()?;
            return Ok(DaxExpr::VarBlock {
                bindings,
                body: Box::new(body),
            });
        }
        self.parse_or()
    }

    fn parse_or(&mut self) -> Result<DaxExpr, GridError> {
        let mut left = self.parse_and()?;
        while matches!(self.peek(), Some(DaxToken::OrOr))
            || matches!(self.peek(), Some(DaxToken::Ident(s)) if s.eq_ignore_ascii_case("OR"))
        {
            self.next();
            let right = self.parse_and()?;
            left = DaxExpr::Binary {
                op: BinaryOp::Or,
                left: Box::new(left),
                right: Box::new(right),
            };
        }
        Ok(left)
    }

    fn parse_and(&mut self) -> Result<DaxExpr, GridError> {
        let mut left = self.parse_cmp()?;
        while matches!(self.peek(), Some(DaxToken::AndAnd))
            || matches!(self.peek(), Some(DaxToken::Ident(s)) if s.eq_ignore_ascii_case("AND"))
        {
            self.next();
            let right = self.parse_cmp()?;
            left = DaxExpr::Binary {
                op: BinaryOp::And,
                left: Box::new(left),
                right: Box::new(right),
            };
        }
        Ok(left)
    }

    fn parse_cmp(&mut self) -> Result<DaxExpr, GridError> {
        let mut left = self.parse_concat()?;
        loop {
            let op = match self.peek() {
                Some(DaxToken::Eq) => BinaryOp::Eq,
                Some(DaxToken::Neq) => BinaryOp::Neq,
                Some(DaxToken::Lt) => BinaryOp::Lt,
                Some(DaxToken::Lte) => BinaryOp::Lte,
                Some(DaxToken::Gt) => BinaryOp::Gt,
                Some(DaxToken::Gte) => BinaryOp::Gte,
                _ => break,
            };
            self.next();
            let right = self.parse_concat()?;
            left = DaxExpr::Binary {
                op,
                left: Box::new(left),
                right: Box::new(right),
            };
        }
        Ok(left)
    }

    fn parse_concat(&mut self) -> Result<DaxExpr, GridError> {
        let mut left = self.parse_add()?;
        while matches!(self.peek(), Some(DaxToken::Amp)) {
            self.next();
            let right = self.parse_add()?;
            left = DaxExpr::Binary {
                op: BinaryOp::Concat,
                left: Box::new(left),
                right: Box::new(right),
            };
        }
        Ok(left)
    }

    fn parse_add(&mut self) -> Result<DaxExpr, GridError> {
        let mut left = self.parse_mul()?;
        loop {
            let op = match self.peek() {
                Some(DaxToken::Plus) => BinaryOp::Add,
                Some(DaxToken::Minus) => BinaryOp::Sub,
                _ => break,
            };
            self.next();
            let right = self.parse_mul()?;
            left = DaxExpr::Binary {
                op,
                left: Box::new(left),
                right: Box::new(right),
            };
        }
        Ok(left)
    }

    fn parse_mul(&mut self) -> Result<DaxExpr, GridError> {
        let mut left = self.parse_unary()?;
        loop {
            let op = match self.peek() {
                Some(DaxToken::Star) => BinaryOp::Mul,
                Some(DaxToken::Slash) => BinaryOp::Div,
                _ => break,
            };
            self.next();
            let right = self.parse_unary()?;
            left = DaxExpr::Binary {
                op,
                left: Box::new(left),
                right: Box::new(right),
            };
        }
        Ok(left)
    }

    fn parse_unary(&mut self) -> Result<DaxExpr, GridError> {
        match self.peek() {
            Some(DaxToken::Minus) => {
                self.next();
                Ok(DaxExpr::Unary {
                    op: UnaryOp::Neg,
                    expr: Box::new(self.parse_unary()?),
                })
            }
            Some(DaxToken::Plus) => {
                self.next();
                Ok(DaxExpr::Unary {
                    op: UnaryOp::Pos,
                    expr: Box::new(self.parse_unary()?),
                })
            }
            Some(DaxToken::Ident(s)) if s.eq_ignore_ascii_case("NOT") => {
                // `NOT(x)` is parsed as function call if followed by '('
                if matches!(self.tokens.get(self.pos + 1), Some(DaxToken::LParen)) {
                    self.parse_primary()
                } else {
                    self.next();
                    Ok(DaxExpr::Unary {
                        op: UnaryOp::Not,
                        expr: Box::new(self.parse_unary()?),
                    })
                }
            }
            _ => self.parse_primary(),
        }
    }

    fn parse_primary(&mut self) -> Result<DaxExpr, GridError> {
        match self.next() {
            Some(DaxToken::Number(n)) => Ok(DaxExpr::Literal(DataModelValue::Number(n))),
            Some(DaxToken::String(s)) => Ok(DaxExpr::Literal(DataModelValue::Text(s))),
            Some(DaxToken::Bracket(col)) => Ok(DaxExpr::Ref {
                table: None,
                name: col,
            }),
            Some(DaxToken::Ident(ident)) => {
                if ident.eq_ignore_ascii_case("TRUE")
                    && !matches!(self.peek(), Some(DaxToken::LParen))
                {
                    return Ok(DaxExpr::Literal(DataModelValue::Bool(true)));
                }
                if ident.eq_ignore_ascii_case("FALSE")
                    && !matches!(self.peek(), Some(DaxToken::LParen))
                {
                    return Ok(DaxExpr::Literal(DataModelValue::Bool(false)));
                }
                if let Some(DaxToken::Bracket(col)) = self.peek().cloned() {
                    self.next();
                    return Ok(DaxExpr::Ref {
                        table: Some(ident),
                        name: col,
                    });
                }
                if matches!(self.peek(), Some(DaxToken::LParen)) {
                    self.next();
                    let mut args = Vec::new();
                    if !matches!(self.peek(), Some(DaxToken::RParen)) {
                        loop {
                            if matches!(self.peek(), Some(DaxToken::Comma | DaxToken::RParen)) {
                                args.push(DaxExpr::Literal(DataModelValue::Blank));
                            } else {
                                args.push(self.parse_top()?);
                            }
                            if matches!(self.peek(), Some(DaxToken::Comma)) {
                                self.next();
                            } else {
                                break;
                            }
                        }
                    }
                    if !matches!(self.next(), Some(DaxToken::RParen)) {
                        return Err(GridError::InvalidDataTool(format!(
                            "missing ')' in DAX call to {ident}"
                        )));
                    }
                    return Ok(DaxExpr::Call {
                        name: ident.to_ascii_uppercase(),
                        args,
                    });
                }
                Ok(DaxExpr::Ref {
                    table: None,
                    name: ident,
                })
            }
            Some(DaxToken::LParen) => {
                let inner = self.parse_top()?;
                if !matches!(self.next(), Some(DaxToken::RParen)) {
                    return Err(GridError::InvalidDataTool(
                        "missing closing ')' in DAX expression".into(),
                    ));
                }
                Ok(inner)
            }
            other => Err(GridError::InvalidDataTool(format!(
                "unexpected token in DAX expression: {other:?}"
            ))),
        }
    }
}

pub fn parse_dax(expr: &str) -> Result<DaxExpr, GridError> {
    let trimmed = expr.trim();
    if trimmed.is_empty() {
        return Err(GridError::InvalidDataTool(
            "DAX expression cannot be empty".into(),
        ));
    }
    let body = trimmed.strip_prefix('=').unwrap_or(trimmed);
    let tokens = tokenize_dax(body)?;
    let mut parser = Parser { tokens, pos: 0 };
    let ast = parser.parse_top()?;
    if parser.pos < parser.tokens.len() {
        return Err(GridError::InvalidDataTool(format!(
            "unexpected trailing DAX token: {:?}",
            parser.tokens[parser.pos]
        )));
    }
    Ok(ast)
}

#[derive(Debug, Clone)]
enum DaxTable<'a> {
    Model {
        table: &'a DataModelTable,
        rows: Vec<usize>,
    },
    Virtual {
        table: DataModelTable,
        col_origins: Vec<Option<(String, String)>>,
        rows: Vec<usize>,
    },
}

impl<'a> DaxTable<'a> {
    fn rows(&self) -> &[usize] {
        match self {
            Self::Model { rows, .. } | Self::Virtual { rows, .. } => rows,
        }
    }

    fn table_ref(&self) -> &DataModelTable {
        match self {
            Self::Model { table, .. } => table,
            Self::Virtual { table, .. } => table,
        }
    }

    fn col_origins(&self) -> Option<&[Option<(String, String)>]> {
        match self {
            Self::Model { .. } => None,
            Self::Virtual { col_origins, .. } => Some(col_origins.as_slice()),
        }
    }
}

#[derive(Clone, Copy)]
struct EvalRowFrame<'a> {
    table: &'a DataModelTable,
    col_origins: Option<&'a [Option<(String, String)>]>,
    row: usize,
}

fn resolve_frame_col(
    frame: &EvalRowFrame<'_>,
    table_opt: Option<&str>,
    col_name: &str,
) -> Option<DataModelValue> {
    if let Some(tname) = table_opt {
        if frame.col_origins.is_none() && frame.table.name.eq_ignore_ascii_case(tname) {
            return frame.table.get(frame.row, col_name).cloned();
        }
        if let Some(origins) = frame.col_origins {
            for (ci, origin) in origins.iter().enumerate() {
                if let Some((st, sc)) = origin {
                    if st.eq_ignore_ascii_case(tname) && sc.eq_ignore_ascii_case(col_name) {
                        return Some(
                            frame.table.columns[ci]
                                .values
                                .get(frame.row)
                                .cloned()
                                .unwrap_or(DataModelValue::Blank),
                        );
                    }
                }
            }
            if frame.table.name.eq_ignore_ascii_case(tname) {
                return frame.table.get(frame.row, col_name).cloned();
            }
        }
        None
    } else {
        frame.table.get(frame.row, col_name).cloned()
    }
}

fn resolve_table<'a>(model: &'a DataModel, name: &str) -> Result<&'a DataModelTable, GridError> {
    model
        .table(name)
        .ok_or_else(|| GridError::InvalidDataTool(format!("DAX table '{name}' not found")))
}

fn row_passes_direct_filters(tbl: &DataModelTable, row: usize, ctx: &FilterContext) -> bool {
    let t_low = tbl.name.to_ascii_lowercase();
    if let Some(sub) = ctx.row_subsets.get(&t_low) {
        if !sub.contains(&row) {
            return false;
        }
    }
    for col in &tbl.columns {
        if let Some(allowed) = ctx
            .col_filters
            .get(&(t_low.clone(), col.name.to_ascii_lowercase()))
        {
            let v = col.values.get(row).unwrap_or(&DataModelValue::Blank);
            if !allowed.contains(&v.canonical_key()) {
                return false;
            }
        }
    }
    true
}

fn filtered_row_indices(
    model: &DataModel,
    table_name: &str,
    ctx: &FilterContext,
) -> Result<Vec<usize>, GridError> {
    let tbl = resolve_table(model, table_name)?;
    let mut out = Vec::with_capacity(tbl.row_count);
    for r in 0..tbl.row_count {
        if !row_passes_direct_filters(tbl, r, ctx) {
            continue;
        }
        // Propagate active filters/subsets from reachable parent ("one") tables via active Many-to-One edges.
        let mut rel_ok = true;
        if !ctx.col_filters.is_empty() || !ctx.row_subsets.is_empty() {
            for rel in &model.relationships {
                if !DataModel::is_relationship_active(rel, &ctx.active_rel_overrides)
                    || !rel.from_table.eq_ignore_ascii_case(&tbl.name)
                {
                    continue;
                }
                let has_parent_filter =
                    has_any_ancestor_filter(model, &rel.to_table, ctx, &mut HashSet::new());
                if !has_parent_filter {
                    continue;
                }
                let fk = tbl
                    .get(r, &rel.from_column)
                    .unwrap_or(&DataModelValue::Blank);
                if fk.is_blank() {
                    rel_ok = false;
                    break;
                }
                let fk_key = fk.canonical_key();
                let parent_tbl = resolve_table(model, &rel.to_table)?;
                let p_ci = parent_tbl.column_index(&rel.to_column).ok_or_else(|| {
                    GridError::InvalidDataTool(format!("missing target col '{}'", rel.to_column))
                })?;
                let mut matched = false;
                for (pr, pv) in parent_tbl.columns[p_ci].values.iter().enumerate() {
                    if pv.canonical_key() == fk_key
                        && row_passes_direct_filters(parent_tbl, pr, ctx)
                        && ancestor_relationships_pass(
                            model,
                            parent_tbl,
                            pr,
                            ctx,
                            &mut HashSet::new(),
                        )?
                    {
                        matched = true;
                        break;
                    }
                }
                if !matched {
                    rel_ok = false;
                    break;
                }
            }
        }
        if rel_ok {
            out.push(r);
        }
    }
    Ok(out)
}

fn has_any_ancestor_filter(
    model: &DataModel,
    table_name: &str,
    ctx: &FilterContext,
    visited: &mut HashSet<String>,
) -> bool {
    let low = table_name.to_ascii_lowercase();
    if !visited.insert(low.clone()) {
        return false;
    }
    if ctx.row_subsets.contains_key(&low) || ctx.col_filters.keys().any(|(t, _)| t == &low) {
        return true;
    }
    model.relationships.iter().any(|r| {
        DataModel::is_relationship_active(r, &ctx.active_rel_overrides)
            && r.from_table.eq_ignore_ascii_case(table_name)
            && has_any_ancestor_filter(model, &r.to_table, ctx, visited)
    })
}

fn ancestor_relationships_pass(
    model: &DataModel,
    tbl: &DataModelTable,
    row: usize,
    ctx: &FilterContext,
    visited: &mut HashSet<String>,
) -> Result<bool, GridError> {
    let low = tbl.name.to_ascii_lowercase();
    if !visited.insert(low) {
        return Ok(true);
    }
    for rel in &model.relationships {
        if !DataModel::is_relationship_active(rel, &ctx.active_rel_overrides)
            || !rel.from_table.eq_ignore_ascii_case(&tbl.name)
        {
            continue;
        }
        if !has_any_ancestor_filter(model, &rel.to_table, ctx, &mut HashSet::new()) {
            continue;
        }
        let fk = tbl
            .get(row, &rel.from_column)
            .unwrap_or(&DataModelValue::Blank);
        if fk.is_blank() {
            return Ok(false);
        }
        let fk_key = fk.canonical_key();
        let parent_tbl = resolve_table(model, &rel.to_table)?;
        let Some(p_ci) = parent_tbl.column_index(&rel.to_column) else {
            return Ok(false);
        };
        let mut matched = false;
        for (pr, pv) in parent_tbl.columns[p_ci].values.iter().enumerate() {
            if pv.canonical_key() == fk_key
                && row_passes_direct_filters(parent_tbl, pr, ctx)
                && ancestor_relationships_pass(model, parent_tbl, pr, ctx, visited)?
            {
                matched = true;
                break;
            }
        }
        if !matched {
            return Ok(false);
        }
    }
    Ok(true)
}

fn days_in_month_cal(y: i32, m: u32) -> u32 {
    let (ny, nm) = if m == 12 { (y + 1, 1) } else { (y, m + 1) };
    if let (Ok(s1), Ok(s2)) = (
        crate::format::date_to_serial(y as i64, m as i64, 1, false),
        crate::format::date_to_serial(ny as i64, nm as i64, 1, false),
    ) {
        (s2 - s1).clamp(28, 31) as u32
    } else {
        30
    }
}

fn parse_dax_date_str(raw: &str) -> Option<(i32, u32, u32)> {
    let trimmed = raw.trim();
    if trimmed.is_empty() {
        return None;
    }
    let date_part = trimmed.split(['T', ' ']).next().unwrap_or(trimmed).trim();
    let sep = if date_part.contains('-') {
        '-'
    } else if date_part.contains('/') {
        '/'
    } else {
        return None;
    };
    let parts: Vec<&str> = date_part.split(sep).collect();
    if parts.len() != 3 {
        return None;
    }
    let a: i32 = parts[0].trim().parse().ok()?;
    let b: u32 = parts[1].trim().parse().ok()?;
    let c: i32 = parts[2].trim().parse().ok()?;
    let (y, m, d) = if a >= 1000 && (1..=12).contains(&b) && (1..=31).contains(&c) {
        (a, b, c as u32)
    } else if c >= 1000 && (1..=12).contains(&a) && (1..=31).contains(&b) {
        (c, a as u32, b)
    } else {
        return None;
    };
    crate::format::date_to_serial(y as i64, m as i64, d as i64, false).ok()?;
    Some((y, m, d))
}

fn value_to_date_ymd(v: &DataModelValue) -> Option<(i32, u32, u32)> {
    match v {
        DataModelValue::Number(n) if n.is_finite() && *n >= 1.0 && *n <= 2958465.0 => {
            crate::format::serial_to_date(n.floor() as i64, false).ok()
        }
        DataModelValue::Text(s) => parse_dax_date_str(s),
        _ => None,
    }
}

fn parse_year_end_arg(
    expr_opt: Option<&DaxExpr>,
    env: &DaxEvalEnv<'_>,
    ctx: &FilterContext,
    row_stack: &[EvalRowFrame<'_>],
    default_table: Option<&str>,
    depth: usize,
) -> Result<(u32, u32), GridError> {
    let Some(expr) = expr_opt else {
        return Ok((12, 31));
    };
    let val = eval_dax_expr_with_stack(expr, env, ctx, row_stack, default_table, depth + 1)?;
    if val.is_blank() {
        return Ok((12, 31));
    }
    if let Some((_, m, d)) = value_to_date_ymd(&val) {
        return Ok((m, d));
    }
    if let DataModelValue::Text(ref s) = val {
        let t = s.trim();
        let sep = if t.contains('/') {
            Some('/')
        } else if t.contains('-') {
            Some('-')
        } else {
            None
        };
        if let Some(ch) = sep {
            let parts: Vec<&str> = t.split(ch).collect();
            if parts.len() == 2 {
                if let (Ok(a), Ok(b)) = (
                    parts[0].trim().parse::<u32>(),
                    parts[1].trim().parse::<u32>(),
                ) {
                    if (1..=12).contains(&a) && (1..=31).contains(&b) {
                        return Ok((a, b));
                    }
                    if (1..=12).contains(&b) && (1..=31).contains(&a) {
                        return Ok((b, a));
                    }
                }
            }
        }
    }
    Err(GridError::InvalidDataTool(format!(
        "invalid year_end_date '{}' in DAX time intelligence",
        val.display_string()
    )))
}

fn shift_months_ymd(y: i32, m: u32, d: u32, delta_months: i32) -> (i32, u32, u32) {
    let total = y * 12 + (m as i32 - 1) + delta_months;
    let ny = total.div_euclid(12);
    let nm = (total.rem_euclid(12) + 1) as u32;
    let nd = d.min(days_in_month_cal(ny, nm));
    (ny, nm, nd)
}

fn extract_keyword(
    expr: &DaxExpr,
    env: &DaxEvalEnv<'_>,
    ctx: &FilterContext,
    row_stack: &[EvalRowFrame<'_>],
    default_table: Option<&str>,
    depth: usize,
) -> Result<String, GridError> {
    if let DaxExpr::Ref { table: None, name } = expr {
        if !env.vars.contains_key(&name.to_ascii_lowercase()) && env.model.measure(name).is_none() {
            return Ok(name.trim().to_ascii_uppercase());
        }
    }
    let val = eval_dax_expr_with_stack(expr, env, ctx, row_stack, default_table, depth + 1)?;
    Ok(val.display_string().trim().to_ascii_uppercase())
}

fn resolve_col_ref(
    expr: &DaxExpr,
    default_table: Option<&str>,
    fn_name: &str,
) -> Result<(String, String), GridError> {
    let DaxExpr::Ref { table, name: cname } = expr else {
        return Err(GridError::InvalidDataTool(format!(
            "{fn_name} expects a Table[Column] reference"
        )));
    };
    let tname = table.as_deref().or(default_table).ok_or_else(|| {
        GridError::InvalidDataTool(format!("{fn_name} requires qualified Table[{cname}]"))
    })?;
    Ok((tname.to_string(), cname.clone()))
}

type TimeIntelResult<'a> = (&'a DataModelTable, usize, Vec<usize>, HashSet<String>);
type DateEntry = (usize, i64, (i32, u32, u32), String);

fn compute_time_intel<'a>(
    fn_name: &str,
    args: &[DaxExpr],
    env: &DaxEvalEnv<'a>,
    ctx: &FilterContext,
    row_stack: &[EvalRowFrame<'_>],
    default_table: Option<&str>,
    depth: usize,
) -> Result<TimeIntelResult<'a>, GridError> {
    let min_args = match fn_name {
        "DATEADD" | "DATESBETWEEN" => 3,
        _ => 1,
    };
    if args.len() < min_args {
        return Err(GridError::InvalidDataTool(format!(
            "{fn_name} expects at least {min_args} arguments"
        )));
    }
    let (tname, cname) = resolve_col_ref(&args[0], default_table, fn_name)?;
    let tbl = resolve_table(env.model, &tname)?;
    let ci = tbl.column_index(&cname).ok_or_else(|| {
        GridError::InvalidDataTool(format!("date column '{cname}' not found in '{}'", tbl.name))
    })?;

    let mut all_entries: Vec<DateEntry> = Vec::new();
    let mut ymd_to_rows: HashMap<(i32, u32, u32), Vec<usize>> = HashMap::new();
    for (r, v) in tbl.columns[ci].values.iter().enumerate() {
        if let Some(ymd) = value_to_date_ymd(v) {
            if let Ok(serial) =
                crate::format::date_to_serial(ymd.0 as i64, ymd.1 as i64, ymd.2 as i64, false)
            {
                let key = v.canonical_key();
                all_entries.push((r, serial, ymd, key));
                ymd_to_rows.entry(ymd).or_default().push(r);
            }
        }
    }

    let active_rows = filtered_row_indices(env.model, &tbl.name, ctx)?;
    let mut active_entries: Vec<(i64, (i32, u32, u32))> = Vec::new();
    for r in &active_rows {
        if let Some(v) = tbl.columns[ci].values.get(*r) {
            if let Some(ymd) = value_to_date_ymd(v) {
                if let Ok(serial) =
                    crate::format::date_to_serial(ymd.0 as i64, ymd.1 as i64, ymd.2 as i64, false)
                {
                    active_entries.push((serial, ymd));
                }
            }
        }
    }
    if active_entries.is_empty() || all_entries.is_empty() {
        return Ok((tbl, ci, Vec::new(), HashSet::new()));
    }
    let max_entry = *active_entries.iter().max_by_key(|(s, _)| *s).unwrap();

    let mut matched_rows = Vec::new();
    let mut allowed_keys = HashSet::new();

    match fn_name {
        "DATESYTD" => {
            if args.len() > 2 {
                return Err(GridError::InvalidDataTool(
                    "DATESYTD expects 1 or 2 arguments".into(),
                ));
            }
            let (ey_m, ey_d) =
                parse_year_end_arg(args.get(1), env, ctx, row_stack, default_table, depth)?;
            let (ry, _, _) = max_entry.1;
            let ref_serial = max_entry.0;
            let ye_cur = crate::format::date_to_serial(
                ry as i64,
                ey_m as i64,
                ey_d.min(days_in_month_cal(ry, ey_m)) as i64,
                false,
            )
            .unwrap_or(ref_serial);
            let prev_ye = if ref_serial <= ye_cur {
                crate::format::date_to_serial(
                    (ry - 1) as i64,
                    ey_m as i64,
                    ey_d.min(days_in_month_cal(ry - 1, ey_m)) as i64,
                    false,
                )
                .unwrap_or(ref_serial - 365)
            } else {
                ye_cur
            };
            let start_serial = prev_ye + 1;
            for (r, s, _, key) in &all_entries {
                if *s >= start_serial && *s <= ref_serial {
                    matched_rows.push(*r);
                    allowed_keys.insert(key.clone());
                }
            }
        }
        "DATESQTD" => {
            if args.len() != 1 {
                return Err(GridError::InvalidDataTool(
                    "DATESQTD expects 1 argument".into(),
                ));
            }
            let (ry, rm, _) = max_entry.1;
            let ref_serial = max_entry.0;
            let q_start_m = ((rm - 1) / 3) * 3 + 1;
            let start_serial = crate::format::date_to_serial(ry as i64, q_start_m as i64, 1, false)
                .unwrap_or(ref_serial);
            for (r, s, _, key) in &all_entries {
                if *s >= start_serial && *s <= ref_serial {
                    matched_rows.push(*r);
                    allowed_keys.insert(key.clone());
                }
            }
        }
        "DATESMTD" => {
            if args.len() != 1 {
                return Err(GridError::InvalidDataTool(
                    "DATESMTD expects 1 argument".into(),
                ));
            }
            let (ry, rm, _) = max_entry.1;
            let ref_serial = max_entry.0;
            let start_serial =
                crate::format::date_to_serial(ry as i64, rm as i64, 1, false).unwrap_or(ref_serial);
            for (r, s, _, key) in &all_entries {
                if *s >= start_serial && *s <= ref_serial {
                    matched_rows.push(*r);
                    allowed_keys.insert(key.clone());
                }
            }
        }
        "DATESBETWEEN" => {
            if args.len() != 3 {
                return Err(GridError::InvalidDataTool(
                    "DATESBETWEEN expects (dates, start_date, end_date)".into(),
                ));
            }
            let sv =
                eval_dax_expr_with_stack(&args[1], env, ctx, row_stack, default_table, depth + 1)?;
            let ev =
                eval_dax_expr_with_stack(&args[2], env, ctx, row_stack, default_table, depth + 1)?;
            let start_serial = if sv.is_blank() {
                all_entries.iter().map(|(_, s, _, _)| *s).min().unwrap_or(0)
            } else {
                let Some(ymd) = value_to_date_ymd(&sv) else {
                    return Ok((tbl, ci, Vec::new(), HashSet::new()));
                };
                crate::format::date_to_serial(ymd.0 as i64, ymd.1 as i64, ymd.2 as i64, false)
                    .map_err(|_| {
                        GridError::InvalidDataTool("invalid start_date in DATESBETWEEN".into())
                    })?
            };
            let end_serial = if ev.is_blank() {
                all_entries.iter().map(|(_, s, _, _)| *s).max().unwrap_or(0)
            } else {
                let Some(ymd) = value_to_date_ymd(&ev) else {
                    return Ok((tbl, ci, Vec::new(), HashSet::new()));
                };
                crate::format::date_to_serial(ymd.0 as i64, ymd.1 as i64, ymd.2 as i64, false)
                    .map_err(|_| {
                        GridError::InvalidDataTool("invalid end_date in DATESBETWEEN".into())
                    })?
            };
            for (r, s, _, key) in &all_entries {
                if *s >= start_serial && *s <= end_serial {
                    matched_rows.push(*r);
                    allowed_keys.insert(key.clone());
                }
            }
        }
        "SAMEPERIODLASTYEAR" | "DATEADD" => {
            let (step, unit) = if fn_name == "SAMEPERIODLASTYEAR" {
                if args.len() != 1 {
                    return Err(GridError::InvalidDataTool(
                        "SAMEPERIODLASTYEAR expects 1 argument".into(),
                    ));
                }
                (-1i64, "YEAR".to_string())
            } else {
                if args.len() != 3 {
                    return Err(GridError::InvalidDataTool(
                        "DATEADD expects (dates, number_of_intervals, interval)".into(),
                    ));
                }
                let n_val = eval_dax_expr_with_stack(
                    &args[1],
                    env,
                    ctx,
                    row_stack,
                    default_table,
                    depth + 1,
                )?;
                let step = n_val
                    .as_f64()
                    .ok_or_else(|| {
                        GridError::InvalidDataTool("DATEADD expects numeric interval".into())
                    })?
                    .round() as i64;
                let unit = extract_keyword(&args[2], env, ctx, row_stack, default_table, depth)?;
                (step, unit)
            };

            let mut target_ymds: HashSet<(i32, u32, u32)> = HashSet::new();
            if unit == "DAY" {
                for (serial, _) in &active_entries {
                    if let Ok(ymd) = crate::format::serial_to_date(*serial + step, false) {
                        target_ymds.insert(ymd);
                    }
                }
            } else {
                let delta_m = match unit.as_str() {
                    "YEAR" => (step as i32).saturating_mul(12),
                    "QUARTER" => (step as i32).saturating_mul(3),
                    "MONTH" => step as i32,
                    other => {
                        return Err(GridError::InvalidDataTool(format!(
                            "invalid DATEADD interval '{other}'"
                        )));
                    }
                };
                let mut active_set: HashSet<(i32, u32, u32)> = HashSet::new();
                let mut active_months: HashSet<(i32, u32)> = HashSet::new();
                for (_, ymd) in &active_entries {
                    active_set.insert(*ymd);
                    active_months.insert((ymd.0, ymd.1));
                    target_ymds.insert(shift_months_ymd(ymd.0, ymd.1, ymd.2, delta_m));
                }
                for (y, m) in active_months {
                    let dim = days_in_month_cal(y, m);
                    if active_set.contains(&(y, m, 1)) && active_set.contains(&(y, m, dim)) {
                        let (ny, nm, _) = shift_months_ymd(y, m, 1, delta_m);
                        for d in 1..=days_in_month_cal(ny, nm) {
                            target_ymds.insert((ny, nm, d));
                        }
                    }
                }
            }
            let mut seen_rows = HashSet::new();
            for (r, _, ymd, key) in &all_entries {
                if target_ymds.contains(ymd) && seen_rows.insert(*r) {
                    matched_rows.push(*r);
                    allowed_keys.insert(key.clone());
                }
            }
        }
        _ => {}
    }

    Ok((tbl, ci, matched_rows, allowed_keys))
}

fn eval_table_expr_impl<'a>(
    expr: &DaxExpr,
    env: &DaxEvalEnv<'a>,
    ctx: &FilterContext,
    row_stack: &[EvalRowFrame<'_>],
    depth: usize,
) -> Result<DaxTable<'a>, GridError> {
    if depth > MAX_DAX_DEPTH {
        return Err(GridError::InvalidDataTool(
            "DAX recursion depth exceeded".into(),
        ));
    }
    match expr {
        DaxExpr::Ref { table: None, name } => {
            let tbl = resolve_table(env.model, name)?;
            let rows = filtered_row_indices(env.model, &tbl.name, ctx)?;
            Ok(DaxTable::Model { table: tbl, rows })
        }
        DaxExpr::Call { name, args } => match name.as_str() {
            "ALL" => {
                if args.len() != 1 {
                    return Err(GridError::InvalidDataTool("ALL expects 1 argument".into()));
                }
                match &args[0] {
                    DaxExpr::Ref {
                        table: None,
                        name: tname,
                    } => {
                        let tbl = resolve_table(env.model, tname)?;
                        let rows = (0..tbl.row_count).collect();
                        Ok(DaxTable::Model { table: tbl, rows })
                    }
                    DaxExpr::Ref {
                        table: Some(tname),
                        name: cname,
                    } => {
                        let tbl = resolve_table(env.model, tname)?;
                        let ci = tbl.column_index(cname).ok_or_else(|| {
                            GridError::InvalidDataTool(format!(
                                "column '{cname}' not found in '{}'",
                                tbl.name
                            ))
                        })?;
                        let mut seen = HashSet::new();
                        let mut vals = Vec::new();
                        for v in &tbl.columns[ci].values {
                            if seen.insert(v.canonical_key()) {
                                vals.push(v.clone());
                            }
                        }
                        let row_count = vals.len();
                        let vtbl = DataModelTable {
                            name: tbl.name.clone(),
                            columns: vec![super::data_model::DataModelColumn {
                                name: tbl.columns[ci].name.clone(),
                                values: vals,
                                calculated_expr: None,
                            }],
                            row_count,
                            source_sheet: None,
                            source_ref: None,
                        };
                        Ok(DaxTable::Virtual {
                            table: vtbl,
                            col_origins: vec![Some((
                                tbl.name.clone(),
                                tbl.columns[ci].name.clone(),
                            ))],
                            rows: (0..row_count).collect(),
                        })
                    }
                    _ => Err(GridError::InvalidDataTool(
                        "ALL requires a table or Table[Column] reference".into(),
                    )),
                }
            }
            "VALUES" | "DISTINCT" => {
                if args.len() != 1 {
                    return Err(GridError::InvalidDataTool(format!(
                        "{name} expects 1 argument"
                    )));
                }
                match &args[0] {
                    DaxExpr::Ref {
                        table: None,
                        name: tname,
                    } => {
                        let tbl = resolve_table(env.model, tname)?;
                        let rows = filtered_row_indices(env.model, &tbl.name, ctx)?;
                        Ok(DaxTable::Model { table: tbl, rows })
                    }
                    DaxExpr::Ref {
                        table: Some(tname),
                        name: cname,
                    } => {
                        let tbl = resolve_table(env.model, tname)?;
                        let ci = tbl.column_index(cname).ok_or_else(|| {
                            GridError::InvalidDataTool(format!(
                                "column '{cname}' not found in '{}'",
                                tbl.name
                            ))
                        })?;
                        let rows = filtered_row_indices(env.model, &tbl.name, ctx)?;
                        let mut seen = HashSet::new();
                        let mut vals = Vec::new();
                        for r in rows {
                            if let Some(v) = tbl.columns[ci].values.get(r) {
                                if seen.insert(v.canonical_key()) {
                                    vals.push(v.clone());
                                }
                            }
                        }
                        let row_count = vals.len();
                        let vtbl = DataModelTable {
                            name: tbl.name.clone(),
                            columns: vec![super::data_model::DataModelColumn {
                                name: tbl.columns[ci].name.clone(),
                                values: vals,
                                calculated_expr: None,
                            }],
                            row_count,
                            source_sheet: None,
                            source_ref: None,
                        };
                        Ok(DaxTable::Virtual {
                            table: vtbl,
                            col_origins: vec![Some((
                                tbl.name.clone(),
                                tbl.columns[ci].name.clone(),
                            ))],
                            rows: (0..row_count).collect(),
                        })
                    }
                    _ => Err(GridError::InvalidDataTool(format!(
                        "{name} requires a table or Table[Column] reference"
                    ))),
                }
            }
            "FILTER" => {
                if args.len() != 2 {
                    return Err(GridError::InvalidDataTool(
                        "FILTER expects (table, predicate)".into(),
                    ));
                }
                let base = eval_table_expr_impl(&args[0], env, ctx, row_stack, depth + 1)?;
                let tbl_ref = base.table_ref();
                let origins = base.col_origins();
                let mut kept = Vec::new();
                for &r in base.rows() {
                    let mut next_stack = row_stack.to_vec();
                    next_stack.push(EvalRowFrame {
                        table: tbl_ref,
                        col_origins: origins,
                        row: r,
                    });
                    let val = eval_dax_expr_with_stack(
                        &args[1],
                        env,
                        ctx,
                        &next_stack,
                        Some(&tbl_ref.name),
                        depth + 1,
                    )?;
                    if val.as_bool() {
                        kept.push(r);
                    }
                }
                match base {
                    DaxTable::Model { table, .. } => Ok(DaxTable::Model { table, rows: kept }),
                    DaxTable::Virtual {
                        table, col_origins, ..
                    } => Ok(DaxTable::Virtual {
                        table,
                        col_origins,
                        rows: kept,
                    }),
                }
            }
            "RELATEDTABLE" => {
                if args.len() != 1 {
                    return Err(GridError::InvalidDataTool(
                        "RELATEDTABLE expects 1 table argument".into(),
                    ));
                }
                let DaxExpr::Ref {
                    table: None,
                    name: child_name,
                } = &args[0]
                else {
                    return Err(GridError::InvalidDataTool(
                        "RELATEDTABLE expects a table name".into(),
                    ));
                };
                let child = resolve_table(env.model, child_name)?;
                if !row_stack.is_empty() {
                    let mut inner = ctx.clone();
                    apply_row_context_transition_stack(&mut inner, row_stack);
                    let rows = filtered_row_indices(env.model, &child.name, &inner)?;
                    Ok(DaxTable::Model { table: child, rows })
                } else {
                    let rows = filtered_row_indices(env.model, &child.name, ctx)?;
                    Ok(DaxTable::Model { table: child, rows })
                }
            }
            "DATESYTD" | "DATESQTD" | "DATESMTD" | "SAMEPERIODLASTYEAR" | "DATEADD"
            | "DATESBETWEEN" => {
                let (tbl, _, rows, _) =
                    compute_time_intel(name, args, env, ctx, row_stack, None, depth)?;
                Ok(DaxTable::Model { table: tbl, rows })
            }
            "SUMMARIZE" => {
                if args.is_empty() {
                    return Err(GridError::InvalidDataTool(
                        "SUMMARIZE expects (table, [col...], [name, expr...])".into(),
                    ));
                }
                let base = eval_table_expr_impl(&args[0], env, ctx, row_stack, depth + 1)?;
                let base_tbl = base.table_ref();
                let mut group_specs: Vec<(String, String)> = Vec::new();
                let mut idx = 1;
                while idx < args.len() {
                    match &args[idx] {
                        DaxExpr::Ref { table, name: cname } => {
                            let gt = table.clone().unwrap_or_else(|| base_tbl.name.clone());
                            group_specs.push((gt, cname.clone()));
                            idx += 1;
                        }
                        DaxExpr::Literal(DataModelValue::Text(_)) => break,
                        _ => {
                            return Err(GridError::InvalidDataTool(
                                "SUMMARIZE expects grouping Table[Column] followed by \"Name\", Expr pairs".into(),
                            ));
                        }
                    }
                }
                if (args.len() - idx) % 2 != 0 {
                    return Err(GridError::InvalidDataTool(
                        "SUMMARIZE summary columns must be (\"Name\", Expr) pairs".into(),
                    ));
                }
                let mut summary_specs: Vec<(String, &DaxExpr)> = Vec::new();
                while idx + 1 < args.len() {
                    let alias_val = eval_dax_expr_with_stack(
                        &args[idx],
                        env,
                        ctx,
                        row_stack,
                        Some(&base_tbl.name),
                        depth + 1,
                    )?;
                    summary_specs.push((alias_val.display_string(), &args[idx + 1]));
                    idx += 2;
                }

                // Resolve canonical table/column names for each group column
                let mut canonical_groups: Vec<(String, String)> =
                    Vec::with_capacity(group_specs.len());
                for (gt, gc) in &group_specs {
                    if let Ok(tbl) = resolve_table(env.model, gt) {
                        if let Some(ci) = tbl.column_index(gc) {
                            canonical_groups.push((tbl.name.clone(), tbl.columns[ci].name.clone()));
                            continue;
                        }
                    }
                    canonical_groups.push((gt.clone(), gc.clone()));
                }

                let mut group_order: Vec<(Vec<DataModelValue>, Vec<usize>)> = Vec::new();
                let mut key_to_idx: HashMap<Vec<String>, usize> = HashMap::new();
                for &r in base.rows() {
                    let mut gvals = Vec::with_capacity(canonical_groups.len());
                    let mut gkeys = Vec::with_capacity(canonical_groups.len());
                    for (gt, gc) in &canonical_groups {
                        let val = if base_tbl.name.eq_ignore_ascii_case(gt) {
                            base_tbl
                                .get(r, gc)
                                .cloned()
                                .unwrap_or(DataModelValue::Blank)
                        } else if let Some(origins) = base.col_origins() {
                            let mut found = None;
                            for (ci, org) in origins.iter().enumerate() {
                                if let Some((st, sc)) = org {
                                    if st.eq_ignore_ascii_case(gt) && sc.eq_ignore_ascii_case(gc) {
                                        found = base_tbl.columns[ci].values.get(r).cloned();
                                        break;
                                    }
                                }
                            }
                            match found {
                                Some(v) => v,
                                None => env
                                    .model
                                    .lookup_related_value_with_overrides(
                                        &base_tbl.name,
                                        r,
                                        gt,
                                        gc,
                                        &ctx.active_rel_overrides,
                                    )
                                    .unwrap_or(DataModelValue::Blank),
                            }
                        } else {
                            env.model
                                .lookup_related_value_with_overrides(
                                    &base_tbl.name,
                                    r,
                                    gt,
                                    gc,
                                    &ctx.active_rel_overrides,
                                )
                                .unwrap_or(DataModelValue::Blank)
                        };
                        gkeys.push(val.canonical_key());
                        gvals.push(val);
                    }
                    if let Some(&gidx) = key_to_idx.get(&gkeys) {
                        group_order[gidx].1.push(r);
                    } else {
                        let gidx = group_order.len();
                        key_to_idx.insert(gkeys, gidx);
                        group_order.push((gvals, vec![r]));
                    }
                }

                let row_count = group_order.len();
                let mut columns: Vec<super::data_model::DataModelColumn> = Vec::new();
                let mut col_origins: Vec<Option<(String, String)>> = Vec::new();
                for (gi, (gt, gc)) in canonical_groups.iter().enumerate() {
                    let vals = group_order.iter().map(|(gv, _)| gv[gi].clone()).collect();
                    columns.push(super::data_model::DataModelColumn {
                        name: gc.clone(),
                        values: vals,
                        calculated_expr: None,
                    });
                    col_origins.push(Some((gt.clone(), gc.clone())));
                }

                let base_was_filtered_call = !matches!(&args[0], DaxExpr::Ref { .. });
                let base_is_all = matches!(&args[0], DaxExpr::Call { name, .. } if name == "ALL");
                for (alias, agg_expr) in &summary_specs {
                    let mut col_vals = Vec::with_capacity(row_count);
                    for (gvals, grows) in &group_order {
                        let mut gctx = ctx.clone();
                        if base_is_all {
                            let blow = base_tbl.name.to_ascii_lowercase();
                            gctx.col_filters.retain(|(t, _), _| t != &blow);
                            gctx.row_subsets.remove(&blow);
                        } else if base_was_filtered_call {
                            if let Some(origins) = base.col_origins() {
                                for (ci, origin_opt) in origins.iter().enumerate() {
                                    let Some((ot, oc)) = origin_opt else {
                                        continue;
                                    };
                                    let Some(col) = base_tbl.columns.get(ci) else {
                                        continue;
                                    };
                                    let mut vals_set: HashSet<String> = HashSet::new();
                                    for &ri in grows {
                                        if let Some(v) = col.values.get(ri) {
                                            vals_set.insert(v.canonical_key());
                                        }
                                    }
                                    let tlow = ot.to_ascii_lowercase();
                                    let clow = oc.to_ascii_lowercase();
                                    gctx.col_filters
                                        .entry((tlow.clone(), clow.clone()))
                                        .and_modify(|prev| prev.retain(|k| vals_set.contains(k)))
                                        .or_insert(vals_set);
                                    gctx.scope_columns.insert((tlow, clow));
                                }
                            } else {
                                let blow = base_tbl.name.to_ascii_lowercase();
                                let rset: HashSet<usize> = grows.iter().copied().collect();
                                gctx.row_subsets
                                    .entry(blow)
                                    .and_modify(|prev| prev.retain(|x| rset.contains(x)))
                                    .or_insert(rset);
                            }
                        }
                        for ((gt, gc), gv) in canonical_groups.iter().zip(gvals.iter()) {
                            let tlow = gt.to_ascii_lowercase();
                            let clow = gc.to_ascii_lowercase();
                            let set = HashSet::from([gv.canonical_key()]);
                            gctx.col_filters
                                .entry((tlow.clone(), clow.clone()))
                                .and_modify(|prev| prev.retain(|k| set.contains(k)))
                                .or_insert(set);
                            gctx.scope_columns.insert((tlow, clow));
                        }
                        col_vals.push(eval_dax_expr_with_stack(
                            agg_expr,
                            env,
                            &gctx,
                            &[],
                            Some(&base_tbl.name),
                            depth + 1,
                        )?);
                    }
                    columns.push(super::data_model::DataModelColumn {
                        name: alias.clone(),
                        values: col_vals,
                        calculated_expr: None,
                    });
                    col_origins.push(None);
                }

                Ok(DaxTable::Virtual {
                    table: DataModelTable {
                        name: "__SUMMARIZE__".into(),
                        columns,
                        row_count,
                        source_sheet: None,
                        source_ref: None,
                    },
                    col_origins,
                    rows: (0..row_count).collect(),
                })
            }
            "ADDCOLUMNS" => {
                if args.len() < 3 || (args.len() - 1) % 2 != 0 {
                    return Err(GridError::InvalidDataTool(
                        "ADDCOLUMNS expects (table, name, expr, ...)".into(),
                    ));
                }
                let base = eval_table_expr_impl(&args[0], env, ctx, row_stack, depth + 1)?;
                let base_tbl = base.table_ref();
                let base_rows = base.rows();
                let row_count = base_rows.len();
                let mut columns: Vec<super::data_model::DataModelColumn> = base_tbl
                    .columns
                    .iter()
                    .map(|c| super::data_model::DataModelColumn {
                        name: c.name.clone(),
                        values: base_rows
                            .iter()
                            .map(|&r| c.values.get(r).cloned().unwrap_or(DataModelValue::Blank))
                            .collect(),
                        calculated_expr: None,
                    })
                    .collect();
                let mut col_origins: Vec<Option<(String, String)>> = match base.col_origins() {
                    Some(org) => org.to_vec(),
                    None => base_tbl
                        .columns
                        .iter()
                        .map(|c| Some((base_tbl.name.clone(), c.name.clone())))
                        .collect(),
                };

                let base_origins = base.col_origins();
                let mut idx = 1;
                while idx + 1 < args.len() {
                    let name_val = eval_dax_expr_with_stack(
                        &args[idx],
                        env,
                        ctx,
                        row_stack,
                        Some(&base_tbl.name),
                        depth + 1,
                    )?;
                    let alias = name_val.display_string();
                    let mut vals = Vec::with_capacity(row_count);
                    for &r in base_rows {
                        let mut next_stack = row_stack.to_vec();
                        next_stack.push(EvalRowFrame {
                            table: base_tbl,
                            col_origins: base_origins,
                            row: r,
                        });
                        vals.push(eval_dax_expr_with_stack(
                            &args[idx + 1],
                            env,
                            ctx,
                            &next_stack,
                            Some(&base_tbl.name),
                            depth + 1,
                        )?);
                    }
                    if let Some(pos) = columns
                        .iter()
                        .position(|c| c.name.eq_ignore_ascii_case(&alias))
                    {
                        columns.remove(pos);
                        if pos < col_origins.len() {
                            col_origins.remove(pos);
                        }
                    }
                    columns.push(super::data_model::DataModelColumn {
                        name: alias,
                        values: vals,
                        calculated_expr: None,
                    });
                    col_origins.push(None);
                    idx += 2;
                }

                Ok(DaxTable::Virtual {
                    table: DataModelTable {
                        name: base_tbl.name.clone(),
                        columns,
                        row_count,
                        source_sheet: None,
                        source_ref: None,
                    },
                    col_origins,
                    rows: (0..row_count).collect(),
                })
            }
            "TOPN" => {
                if args.len() < 3 {
                    return Err(GridError::InvalidDataTool(
                        "TOPN expects (n, table, orderBy_expr[, order]...)".into(),
                    ));
                }
                let n_val =
                    eval_dax_expr_with_stack(&args[0], env, ctx, row_stack, None, depth + 1)?;
                let n = n_val.as_f64().unwrap_or(0.0).floor().max(0.0) as usize;
                let base = eval_table_expr_impl(&args[1], env, ctx, row_stack, depth + 1)?;
                if n == 0 || base.rows().is_empty() {
                    return match base {
                        DaxTable::Model { table, .. } => Ok(DaxTable::Model {
                            table,
                            rows: Vec::new(),
                        }),
                        DaxTable::Virtual {
                            table, col_origins, ..
                        } => Ok(DaxTable::Virtual {
                            table,
                            col_origins,
                            rows: Vec::new(),
                        }),
                    };
                }

                let mut sort_specs: Vec<(&DaxExpr, bool)> = Vec::new();
                let mut idx = 2;
                while idx < args.len() {
                    let order_expr = &args[idx];
                    idx += 1;
                    let mut asc = false; // DESC is default in DAX TOPN
                    if idx < args.len() {
                        let is_order_kw = match &args[idx] {
                            DaxExpr::Ref { table: None, name } => {
                                name.eq_ignore_ascii_case("ASC")
                                    || name.eq_ignore_ascii_case("DESC")
                            }
                            DaxExpr::Literal(DataModelValue::Number(v)) => *v == 0.0 || *v == 1.0,
                            DaxExpr::Literal(DataModelValue::Bool(_)) => true,
                            _ => false,
                        };
                        if is_order_kw {
                            let kw = extract_keyword(
                                &args[idx],
                                env,
                                ctx,
                                row_stack,
                                Some(&base.table_ref().name),
                                depth,
                            )?;
                            asc = kw == "ASC" || kw == "1" || kw == "TRUE";
                            idx += 1;
                        }
                    }
                    sort_specs.push((order_expr, asc));
                }

                let tbl_ref = base.table_ref();
                let origins = base.col_origins();
                let mut keyed: Vec<(usize, Vec<DataModelValue>)> =
                    Vec::with_capacity(base.rows().len());
                for &r in base.rows() {
                    let mut next_stack = row_stack.to_vec();
                    next_stack.push(EvalRowFrame {
                        table: tbl_ref,
                        col_origins: origins,
                        row: r,
                    });
                    let mut keys = Vec::with_capacity(sort_specs.len());
                    for (se, _) in &sort_specs {
                        keys.push(eval_dax_expr_with_stack(
                            se,
                            env,
                            ctx,
                            &next_stack,
                            Some(&tbl_ref.name),
                            depth + 1,
                        )?);
                    }
                    keyed.push((r, keys));
                }

                keyed.sort_by(|a, b| {
                    for (si, (_, asc)) in sort_specs.iter().enumerate() {
                        let av = &a.1[si];
                        let bv = &b.1[si];
                        let ord = match (av.is_blank(), bv.is_blank()) {
                            (true, true) => std::cmp::Ordering::Equal,
                            (true, false) => std::cmp::Ordering::Greater, // Blanks last
                            (false, true) => std::cmp::Ordering::Less,
                            (false, false) => {
                                let base_ord = compare_values(av, bv);
                                if *asc {
                                    base_ord
                                } else {
                                    base_ord.reverse()
                                }
                            }
                        };
                        if ord != std::cmp::Ordering::Equal {
                            return ord;
                        }
                    }
                    std::cmp::Ordering::Equal
                });

                let mut kept = Vec::new();
                for (pos, (r, keys)) in keyed.iter().enumerate() {
                    if pos < n {
                        kept.push(*r);
                    } else if let Some((_, nth_keys)) = keyed.get(n - 1) {
                        if keys.len() == nth_keys.len()
                            && keys
                                .iter()
                                .zip(nth_keys.iter())
                                .all(|(x, y)| x.canonical_key() == y.canonical_key())
                        {
                            kept.push(*r);
                        } else {
                            break;
                        }
                    }
                }

                match base {
                    DaxTable::Model { table, .. } => Ok(DaxTable::Model { table, rows: kept }),
                    DaxTable::Virtual {
                        table, col_origins, ..
                    } => Ok(DaxTable::Virtual {
                        table,
                        col_origins,
                        rows: kept,
                    }),
                }
            }
            _ => Err(GridError::InvalidDataTool(format!(
                "'{name}' does not return a DAX table"
            ))),
        },
        _ => Err(GridError::InvalidDataTool(
            "expected DAX table expression".into(),
        )),
    }
}

fn apply_calculate_filter(
    expr: &DaxExpr,
    env: &DaxEvalEnv<'_>,
    outer_ctx: &FilterContext,
    target_ctx: &mut FilterContext,
    row_stack: &[EvalRowFrame<'_>],
    default_table: Option<&str>,
    depth: usize,
) -> Result<(), GridError> {
    match expr {
        DaxExpr::Literal(DataModelValue::Bool(true)) | DaxExpr::Literal(DataModelValue::Blank) => {
            Ok(())
        }
        DaxExpr::Call { name, args } if name == "USERELATIONSHIP" => {
            if args.len() != 2 {
                return Err(GridError::InvalidDataTool(
                    "USERELATIONSHIP expects 2 column arguments".into(),
                ));
            }
            let (t1, c1) = resolve_col_ref(&args[0], default_table, "USERELATIONSHIP")?;
            let (t2, c2) = resolve_col_ref(&args[1], default_table, "USERELATIONSHIP")?;
            let found = env.model.relationships.iter().find(|r| {
                (r.from_table.eq_ignore_ascii_case(&t1)
                    && r.from_column.eq_ignore_ascii_case(&c1)
                    && r.to_table.eq_ignore_ascii_case(&t2)
                    && r.to_column.eq_ignore_ascii_case(&c2))
                    || (r.from_table.eq_ignore_ascii_case(&t2)
                        && r.from_column.eq_ignore_ascii_case(&c2)
                        && r.to_table.eq_ignore_ascii_case(&t1)
                        && r.to_column.eq_ignore_ascii_case(&c1))
            });
            let Some(rel) = found else {
                return Err(GridError::InvalidDataTool(format!(
                    "USERELATIONSHIP could not find relationship between {t1}[{c1}] and {t2}[{c2}]"
                )));
            };
            target_ctx.active_rel_overrides.insert(
                (
                    rel.from_table.to_ascii_lowercase(),
                    rel.to_table.to_ascii_lowercase(),
                ),
                (
                    rel.from_column.to_ascii_lowercase(),
                    rel.to_column.to_ascii_lowercase(),
                ),
            );
            Ok(())
        }
        DaxExpr::Call { name, args } if name == "ALL" => {
            if args.len() != 1 {
                return Err(GridError::InvalidDataTool("ALL expects 1 argument".into()));
            }
            match &args[0] {
                DaxExpr::Ref {
                    table: None,
                    name: tname,
                } => {
                    let tbl = resolve_table(env.model, tname)?;
                    let tlow = tbl.name.to_ascii_lowercase();
                    target_ctx.col_filters.retain(|(t, _), _| t != &tlow);
                    target_ctx.row_subsets.remove(&tlow);
                }
                DaxExpr::Ref {
                    table: Some(tname),
                    name: cname,
                } => {
                    let tbl = resolve_table(env.model, tname)?;
                    target_ctx
                        .col_filters
                        .remove(&(tbl.name.to_ascii_lowercase(), cname.to_ascii_lowercase()));
                }
                _ => {
                    return Err(GridError::InvalidDataTool(
                        "ALL requires a table or Table[Column]".into(),
                    ))
                }
            }
            Ok(())
        }
        DaxExpr::Call { name, args } if name == "ALLEXCEPT" => {
            if args.is_empty() {
                return Err(GridError::InvalidDataTool(
                    "ALLEXCEPT requires at least a table".into(),
                ));
            }
            let DaxExpr::Ref {
                table: None,
                name: tname,
            } = &args[0]
            else {
                return Err(GridError::InvalidDataTool(
                    "ALLEXCEPT first argument must be a table".into(),
                ));
            };
            let tbl = resolve_table(env.model, tname)?;
            let tlow = tbl.name.to_ascii_lowercase();
            let mut keep_cols = HashSet::new();
            for k in &args[1..] {
                match k {
                    DaxExpr::Ref { name: cname, .. } => {
                        keep_cols.insert(cname.to_ascii_lowercase());
                    }
                    _ => {
                        return Err(GridError::InvalidDataTool(
                            "ALLEXCEPT extra arguments must be column references".into(),
                        ));
                    }
                }
            }
            target_ctx
                .col_filters
                .retain(|(t, c), _| t != &tlow || keep_cols.contains(c));
            target_ctx.row_subsets.remove(&tlow);
            Ok(())
        }
        DaxExpr::Call { name, args }
            if matches!(
                name.as_str(),
                "DATESYTD"
                    | "DATESQTD"
                    | "DATESMTD"
                    | "SAMEPERIODLASTYEAR"
                    | "DATEADD"
                    | "DATESBETWEEN"
            ) =>
        {
            let mut eval_ctx = outer_ctx.clone();
            eval_ctx.active_rel_overrides = target_ctx.active_rel_overrides.clone();
            let (dtbl, dci, _, allowed_keys) =
                compute_time_intel(name, args, env, &eval_ctx, row_stack, default_table, depth)?;
            let tlow = dtbl.name.to_ascii_lowercase();
            let clow = dtbl.columns[dci].name.to_ascii_lowercase();
            // Time-intelligence table filters replace existing filters across the calendar table.
            target_ctx.col_filters.retain(|(t, _), _| t != &tlow);
            target_ctx.row_subsets.remove(&tlow);
            target_ctx.col_filters.insert((tlow, clow), allowed_keys);
            Ok(())
        }
        DaxExpr::Call { name, .. } if name == "FILTER" => {
            let dt = eval_table_expr_impl(expr, env, outer_ctx, row_stack, depth + 1)?;
            let tlow = dt.table_ref().name.to_ascii_lowercase();
            let set: HashSet<usize> = dt.rows().iter().copied().collect();
            target_ctx
                .row_subsets
                .entry(tlow)
                .and_modify(|prev| prev.retain(|r| set.contains(r)))
                .or_insert(set);
            Ok(())
        }
        DaxExpr::Call { name, .. }
            if matches!(name.as_str(), "VALUES" | "DISTINCT" | "TOPN" | "SUMMARIZE") =>
        {
            let dt = eval_table_expr_impl(expr, env, outer_ctx, row_stack, depth + 1)?;
            let tbl_ref = dt.table_ref();
            let rows = dt.rows();
            if let Some(origins) = dt.col_origins() {
                for (ci, org) in origins.iter().enumerate() {
                    if let Some((st, sc)) = org {
                        let allowed: HashSet<String> = rows
                            .iter()
                            .filter_map(|&r| {
                                tbl_ref.columns[ci]
                                    .values
                                    .get(r)
                                    .map(DataModelValue::canonical_key)
                            })
                            .collect();
                        target_ctx
                            .col_filters
                            .entry((st.to_ascii_lowercase(), sc.to_ascii_lowercase()))
                            .and_modify(|prev| prev.retain(|k| allowed.contains(k)))
                            .or_insert(allowed);
                    }
                }
            } else {
                let tlow = tbl_ref.name.to_ascii_lowercase();
                let set: HashSet<usize> = rows.iter().copied().collect();
                target_ctx
                    .row_subsets
                    .entry(tlow)
                    .and_modify(|prev| prev.retain(|r| set.contains(r)))
                    .or_insert(set);
            }
            Ok(())
        }
        // Boolean column predicate shorthand in CALCULATE, e.g. Sales[Region] = "East" or Sales[Qty] > 10
        DaxExpr::Binary {
            op:
                BinaryOp::Eq
                | BinaryOp::Neq
                | BinaryOp::Lt
                | BinaryOp::Lte
                | BinaryOp::Gt
                | BinaryOp::Gte,
            left,
            right,
        } => {
            let col_ref = match (left.as_ref(), right.as_ref()) {
                (DaxExpr::Ref { table, name }, _) => Some((table.as_deref(), name.as_str())),
                (_, DaxExpr::Ref { table, name }) => Some((table.as_deref(), name.as_str())),
                _ => None,
            };
            if let Some((tbl_opt, col_name)) = col_ref {
                if let Some(tname) = tbl_opt.or(default_table) {
                    if let Ok(tbl) = resolve_table(env.model, tname) {
                        if let Some(ci) = tbl.column_index(col_name) {
                            // Evaluate predicate against all rows of `tbl` cleanly overriding outer filters on this column.
                            let mut matching_keys = HashSet::new();
                            for (r, v) in tbl.columns[ci].values.iter().enumerate() {
                                let frame = EvalRowFrame {
                                    table: tbl,
                                    col_origins: None,
                                    row: r,
                                };
                                let ev = eval_dax_expr_with_stack(
                                    expr,
                                    env,
                                    outer_ctx,
                                    &[frame],
                                    Some(&tbl.name),
                                    depth + 1,
                                )?;
                                if ev.as_bool() {
                                    matching_keys.insert(v.canonical_key());
                                }
                            }
                            target_ctx.col_filters.insert(
                                (
                                    tbl.name.to_ascii_lowercase(),
                                    tbl.columns[ci].name.to_ascii_lowercase(),
                                ),
                                matching_keys,
                            );
                            return Ok(());
                        }
                    }
                }
            }
            Err(GridError::InvalidDataTool(
                "CALCULATE predicate must filter a valid Table[Column]".into(),
            ))
        }
        _ => Err(GridError::InvalidDataTool(
            "unsupported filter expression in CALCULATE".into(),
        )),
    }
}

fn compare_values(a: &DataModelValue, b: &DataModelValue) -> std::cmp::Ordering {
    use std::cmp::Ordering;
    match (a.as_f64(), b.as_f64()) {
        (Some(x), Some(y)) => x.partial_cmp(&y).unwrap_or(Ordering::Equal),
        _ => a
            .display_string()
            .to_ascii_lowercase()
            .cmp(&b.display_string().to_ascii_lowercase()),
    }
}

pub fn apply_row_context_transition(
    model: &DataModel,
    inner: &mut FilterContext,
    row_ctx: Option<&RowContext<'_>>,
) {
    if let Some(rc) = row_ctx {
        if let Some(tbl) = model.table(rc.table) {
            let tlow = tbl.name.to_ascii_lowercase();
            for col in &tbl.columns {
                if let Some(v) = col.values.get(rc.row) {
                    inner.col_filters.insert(
                        (tlow.clone(), col.name.to_ascii_lowercase()),
                        HashSet::from([v.canonical_key()]),
                    );
                }
            }
        }
    }
}

fn apply_row_context_transition_stack(inner: &mut FilterContext, row_stack: &[EvalRowFrame<'_>]) {
    let mut cleared_tables: HashSet<String> = HashSet::new();
    for frame in row_stack {
        let tlow = frame.table.name.to_ascii_lowercase();
        for (ci, col) in frame.table.columns.iter().enumerate() {
            let v = col.values.get(frame.row).unwrap_or(&DataModelValue::Blank);
            if let Some(origins) = frame.col_origins {
                if let Some(Some((st, sc))) = origins.get(ci) {
                    let st_low = st.to_ascii_lowercase();
                    if cleared_tables.insert(st_low.clone()) {
                        inner.row_subsets.remove(&st_low);
                    }
                    inner.col_filters.insert(
                        (st_low, sc.to_ascii_lowercase()),
                        HashSet::from([v.canonical_key()]),
                    );
                }
            } else {
                if cleared_tables.insert(tlow.clone()) {
                    inner.row_subsets.remove(&tlow);
                }
                inner.col_filters.insert(
                    (tlow.clone(), col.name.to_ascii_lowercase()),
                    HashSet::from([v.canonical_key()]),
                );
            }
        }
    }
}

pub(super) fn eval_dax_expr<'a>(
    expr: &DaxExpr,
    env: &DaxEvalEnv<'a>,
    ctx: &FilterContext,
    row_ctx: Option<&RowContext<'_>>,
    default_table: Option<&str>,
    depth: usize,
) -> Result<DataModelValue, GridError> {
    if let Some(rc) = row_ctx {
        if let Some(tbl) = env.model.table(rc.table) {
            let frame = EvalRowFrame {
                table: tbl,
                col_origins: None,
                row: rc.row,
            };
            return eval_dax_expr_with_stack(expr, env, ctx, &[frame], default_table, depth);
        }
    }
    eval_dax_expr_with_stack(expr, env, ctx, &[], default_table, depth)
}

fn eval_dax_expr_with_stack<'a>(
    expr: &DaxExpr,
    env: &DaxEvalEnv<'a>,
    ctx: &FilterContext,
    row_stack: &[EvalRowFrame<'_>],
    default_table: Option<&str>,
    depth: usize,
) -> Result<DataModelValue, GridError> {
    if depth > MAX_DAX_DEPTH {
        return Err(GridError::InvalidDataTool(
            "DAX maximum evaluation depth exceeded".into(),
        ));
    }
    match expr {
        DaxExpr::Literal(v) => Ok(v.clone()),
        DaxExpr::VarBlock { bindings, body } => {
            let mut sub_env = DaxEvalEnv {
                model: env.model,
                vars: env.vars.clone(),
            };
            for (vname, vexpr) in bindings {
                let val = eval_dax_expr_with_stack(
                    vexpr,
                    &sub_env,
                    ctx,
                    row_stack,
                    default_table,
                    depth + 1,
                )?;
                sub_env = sub_env.with_var(vname, val);
            }
            eval_dax_expr_with_stack(body, &sub_env, ctx, row_stack, default_table, depth + 1)
        }
        DaxExpr::Ref { table: None, name } => {
            if let Some(v) = env.vars.get(&name.to_ascii_lowercase()) {
                return Ok(v.clone());
            }
            if let Some(m) = env.model.measure(name) {
                let parsed = parse_dax(&m.expression)?;
                if !row_stack.is_empty() {
                    let mut inner = ctx.clone();
                    apply_row_context_transition_stack(&mut inner, row_stack);
                    return eval_dax_expr_with_stack(
                        &parsed,
                        &DaxEvalEnv::new(env.model),
                        &inner,
                        &[],
                        Some(&m.table),
                        depth + 1,
                    );
                }
                return eval_dax_expr_with_stack(
                    &parsed,
                    &DaxEvalEnv::new(env.model),
                    ctx,
                    &[],
                    Some(&m.table),
                    depth + 1,
                );
            }
            if let Some(top) = row_stack.last() {
                if let Some(v) = resolve_frame_col(top, None, name) {
                    return Ok(v);
                }
            }
            Err(GridError::InvalidDataTool(format!(
                "unresolved DAX reference '[{name}]'"
            )))
        }
        DaxExpr::Ref {
            table: Some(tname),
            name,
        } => {
            for frame in row_stack.iter().rev() {
                if let Some(v) = resolve_frame_col(frame, Some(tname), name) {
                    return Ok(v);
                }
            }
            Err(GridError::InvalidDataTool(format!(
                "column '{tname}[{name}]' requires row context or aggregation function"
            )))
        }
        DaxExpr::Unary { op, expr } => {
            let v = eval_dax_expr_with_stack(expr, env, ctx, row_stack, default_table, depth + 1)?;
            match op {
                UnaryOp::Pos => Ok(v),
                UnaryOp::Neg => match v.as_f64() {
                    Some(n) => Ok(DataModelValue::Number(-n)),
                    None if v.is_blank() => Ok(DataModelValue::Number(0.0)),
                    None => Err(GridError::InvalidDataTool(
                        "unary '-' expects numeric value".into(),
                    )),
                },
                UnaryOp::Not => Ok(DataModelValue::Bool(!v.as_bool())),
            }
        }
        DaxExpr::Binary { op, left, right } => {
            if *op == BinaryOp::And {
                let l =
                    eval_dax_expr_with_stack(left, env, ctx, row_stack, default_table, depth + 1)?;
                if !l.as_bool() {
                    return Ok(DataModelValue::Bool(false));
                }
                let r =
                    eval_dax_expr_with_stack(right, env, ctx, row_stack, default_table, depth + 1)?;
                return Ok(DataModelValue::Bool(r.as_bool()));
            }
            if *op == BinaryOp::Or {
                let l =
                    eval_dax_expr_with_stack(left, env, ctx, row_stack, default_table, depth + 1)?;
                if l.as_bool() {
                    return Ok(DataModelValue::Bool(true));
                }
                let r =
                    eval_dax_expr_with_stack(right, env, ctx, row_stack, default_table, depth + 1)?;
                return Ok(DataModelValue::Bool(r.as_bool()));
            }
            let l = eval_dax_expr_with_stack(left, env, ctx, row_stack, default_table, depth + 1)?;
            let r = eval_dax_expr_with_stack(right, env, ctx, row_stack, default_table, depth + 1)?;
            if matches!(
                op,
                BinaryOp::Add | BinaryOp::Sub | BinaryOp::Mul | BinaryOp::Div
            ) {
                if let DataModelValue::Error(_) = l {
                    return Ok(l);
                }
                if let DataModelValue::Error(_) = r {
                    return Ok(r);
                }
            }
            let lnum = || {
                if l.is_blank() {
                    0.0
                } else {
                    l.as_f64().unwrap_or(0.0)
                }
            };
            let rnum = || {
                if r.is_blank() {
                    0.0
                } else {
                    r.as_f64().unwrap_or(0.0)
                }
            };
            match op {
                BinaryOp::Add => Ok(DataModelValue::Number(lnum() + rnum())),
                BinaryOp::Sub => Ok(DataModelValue::Number(lnum() - rnum())),
                BinaryOp::Mul => Ok(DataModelValue::Number(lnum() * rnum())),
                BinaryOp::Div => {
                    let d = rnum();
                    if d == 0.0 {
                        Ok(DataModelValue::Error("#DIV/0!".into()))
                    } else {
                        let out = lnum() / d;
                        if out.is_finite() {
                            Ok(DataModelValue::Number(out))
                        } else {
                            Ok(DataModelValue::Error("#NUM!".into()))
                        }
                    }
                }
                BinaryOp::Concat => Ok(DataModelValue::Text(format!(
                    "{}{}",
                    l.display_string(),
                    r.display_string()
                ))),
                BinaryOp::Eq => Ok(DataModelValue::Bool(l.canonical_key() == r.canonical_key())),
                BinaryOp::Neq => Ok(DataModelValue::Bool(l.canonical_key() != r.canonical_key())),
                BinaryOp::Lt => Ok(DataModelValue::Bool(compare_values(&l, &r).is_lt())),
                BinaryOp::Lte => Ok(DataModelValue::Bool(!compare_values(&l, &r).is_gt())),
                BinaryOp::Gt => Ok(DataModelValue::Bool(compare_values(&l, &r).is_gt())),
                BinaryOp::Gte => Ok(DataModelValue::Bool(!compare_values(&l, &r).is_lt())),
                BinaryOp::And | BinaryOp::Or => unreachable!(),
            }
        }
        DaxExpr::Call { name, args } => {
            eval_dax_call(name, args, env, ctx, row_stack, default_table, depth)
        }
    }
}

fn eval_dax_call<'a>(
    name: &str,
    args: &[DaxExpr],
    env: &DaxEvalEnv<'a>,
    ctx: &FilterContext,
    row_stack: &[EvalRowFrame<'_>],
    default_table: Option<&str>,
    depth: usize,
) -> Result<DataModelValue, GridError> {
    match name {
        "BLANK" => Ok(DataModelValue::Blank),
        "ISBLANK" => {
            if args.len() != 1 {
                return Err(GridError::InvalidDataTool(
                    "ISBLANK expects 1 argument".into(),
                ));
            }
            let v =
                eval_dax_expr_with_stack(&args[0], env, ctx, row_stack, default_table, depth + 1)?;
            Ok(DataModelValue::Bool(v.is_blank()))
        }
        "COALESCE" => {
            for a in args {
                let v = eval_dax_expr_with_stack(a, env, ctx, row_stack, default_table, depth + 1)?;
                if !v.is_blank() {
                    return Ok(v);
                }
            }
            Ok(DataModelValue::Blank)
        }
        "NOT" => {
            if args.len() != 1 {
                return Err(GridError::InvalidDataTool("NOT expects 1 argument".into()));
            }
            let v =
                eval_dax_expr_with_stack(&args[0], env, ctx, row_stack, default_table, depth + 1)?;
            Ok(DataModelValue::Bool(!v.as_bool()))
        }
        "AND" => {
            if args.len() != 2 {
                return Err(GridError::InvalidDataTool("AND expects 2 arguments".into()));
            }
            let a =
                eval_dax_expr_with_stack(&args[0], env, ctx, row_stack, default_table, depth + 1)?;
            let b =
                eval_dax_expr_with_stack(&args[1], env, ctx, row_stack, default_table, depth + 1)?;
            Ok(DataModelValue::Bool(a.as_bool() && b.as_bool()))
        }
        "OR" => {
            if args.len() != 2 {
                return Err(GridError::InvalidDataTool("OR expects 2 arguments".into()));
            }
            let a =
                eval_dax_expr_with_stack(&args[0], env, ctx, row_stack, default_table, depth + 1)?;
            let b =
                eval_dax_expr_with_stack(&args[1], env, ctx, row_stack, default_table, depth + 1)?;
            Ok(DataModelValue::Bool(a.as_bool() || b.as_bool()))
        }
        "IF" => {
            if !(2..=3).contains(&args.len()) {
                return Err(GridError::InvalidDataTool(
                    "IF expects 2 or 3 arguments".into(),
                ));
            }
            let cond =
                eval_dax_expr_with_stack(&args[0], env, ctx, row_stack, default_table, depth + 1)?;
            if cond.as_bool() {
                eval_dax_expr_with_stack(&args[1], env, ctx, row_stack, default_table, depth + 1)
            } else if args.len() == 3 {
                eval_dax_expr_with_stack(&args[2], env, ctx, row_stack, default_table, depth + 1)
            } else {
                Ok(DataModelValue::Blank)
            }
        }
        "SWITCH" => {
            if args.len() < 3 {
                return Err(GridError::InvalidDataTool(
                    "SWITCH expects at least 3 arguments".into(),
                ));
            }
            let target =
                eval_dax_expr_with_stack(&args[0], env, ctx, row_stack, default_table, depth + 1)?;
            let tk = target.canonical_key();
            let mut idx = 1;
            while idx + 1 < args.len() {
                let kv = eval_dax_expr_with_stack(
                    &args[idx],
                    env,
                    ctx,
                    row_stack,
                    default_table,
                    depth + 1,
                )?;
                if kv.canonical_key() == tk {
                    return eval_dax_expr_with_stack(
                        &args[idx + 1],
                        env,
                        ctx,
                        row_stack,
                        default_table,
                        depth + 1,
                    );
                }
                idx += 2;
            }
            if idx < args.len() {
                eval_dax_expr_with_stack(&args[idx], env, ctx, row_stack, default_table, depth + 1)
            } else {
                Ok(DataModelValue::Blank)
            }
        }
        "DIVIDE" => {
            if !(2..=3).contains(&args.len()) {
                return Err(GridError::InvalidDataTool(
                    "DIVIDE expects 2 or 3 arguments".into(),
                ));
            }
            let num =
                eval_dax_expr_with_stack(&args[0], env, ctx, row_stack, default_table, depth + 1)?;
            let den =
                eval_dax_expr_with_stack(&args[1], env, ctx, row_stack, default_table, depth + 1)?;
            if matches!(num, DataModelValue::Error(_)) {
                return Ok(num);
            }
            if matches!(den, DataModelValue::Error(_)) {
                return Ok(den);
            }
            let d = den.as_f64().unwrap_or(0.0);
            if d == 0.0 || den.is_blank() {
                if args.len() == 3 {
                    eval_dax_expr_with_stack(
                        &args[2],
                        env,
                        ctx,
                        row_stack,
                        default_table,
                        depth + 1,
                    )
                } else {
                    Ok(DataModelValue::Blank)
                }
            } else {
                let res = num.as_f64().unwrap_or(0.0) / d;
                if res.is_finite() {
                    Ok(DataModelValue::Number(res))
                } else {
                    Ok(DataModelValue::Error("#NUM!".into()))
                }
            }
        }
        "ROUND" => {
            if !(1..=2).contains(&args.len()) {
                return Err(GridError::InvalidDataTool(
                    "ROUND expects 1 or 2 arguments".into(),
                ));
            }
            let val =
                eval_dax_expr_with_stack(&args[0], env, ctx, row_stack, default_table, depth + 1)?;
            if matches!(val, DataModelValue::Error(_)) {
                return Ok(val);
            }
            let n = val.as_f64().unwrap_or(0.0);
            let digits = args
                .get(1)
                .map(|a| eval_dax_expr_with_stack(a, env, ctx, row_stack, default_table, depth + 1))
                .transpose()?
                .and_then(|v| v.as_f64())
                .unwrap_or(0.0) as i32;
            let scale = 10f64.powi(digits);
            let rounded = (n * scale).round() / scale;
            if rounded.is_finite() {
                Ok(DataModelValue::Number(rounded))
            } else {
                Ok(DataModelValue::Error("#NUM!".into()))
            }
        }
        "ABS" => {
            if args.len() != 1 {
                return Err(GridError::InvalidDataTool("ABS expects 1 argument".into()));
            }
            let val =
                eval_dax_expr_with_stack(&args[0], env, ctx, row_stack, default_table, depth + 1)?;
            if matches!(val, DataModelValue::Error(_)) {
                return Ok(val);
            }
            let out = val.as_f64().unwrap_or(0.0).abs();
            if out.is_finite() {
                Ok(DataModelValue::Number(out))
            } else {
                Ok(DataModelValue::Error("#NUM!".into()))
            }
        }
        "SQRT" => {
            if args.len() != 1 {
                return Err(GridError::InvalidDataTool("SQRT expects 1 argument".into()));
            }
            let val =
                eval_dax_expr_with_stack(&args[0], env, ctx, row_stack, default_table, depth + 1)?;
            if matches!(val, DataModelValue::Error(_)) {
                return Ok(val);
            }
            let n = val.as_f64().unwrap_or(0.0);
            if !n.is_finite() || n < 0.0 {
                return Ok(DataModelValue::Error("#NUM!".into()));
            }
            Ok(DataModelValue::Number(n.sqrt()))
        }
        "DATE" => {
            if args.len() != 3 {
                return Err(GridError::InvalidDataTool(
                    "DATE expects (year, month, day)".into(),
                ));
            }
            let y =
                eval_dax_expr_with_stack(&args[0], env, ctx, row_stack, default_table, depth + 1)?
                    .as_f64()
                    .unwrap_or(0.0)
                    .floor() as i64;
            let m =
                eval_dax_expr_with_stack(&args[1], env, ctx, row_stack, default_table, depth + 1)?
                    .as_f64()
                    .unwrap_or(0.0)
                    .floor() as i64;
            let d =
                eval_dax_expr_with_stack(&args[2], env, ctx, row_stack, default_table, depth + 1)?
                    .as_f64()
                    .unwrap_or(0.0)
                    .floor() as i64;
            let y_adj = if (0..1900).contains(&y) { y + 1900 } else { y };
            match crate::format::date_to_serial(y_adj, m, d, false) {
                Ok(serial) => Ok(DataModelValue::Number(serial as f64)),
                Err(_) => Ok(DataModelValue::Error("#NUM!".into())),
            }
        }
        "YEAR" | "QUARTER" | "MONTH" | "DAY" => {
            if args.len() != 1 {
                return Err(GridError::InvalidDataTool(format!(
                    "{name} expects 1 date argument"
                )));
            }
            let v =
                eval_dax_expr_with_stack(&args[0], env, ctx, row_stack, default_table, depth + 1)?;
            if v.is_blank() {
                return Ok(DataModelValue::Blank);
            }
            let Some((y, m, d)) = value_to_date_ymd(&v) else {
                return Ok(DataModelValue::Error("#VALUE!".into()));
            };
            let res = match name {
                "YEAR" => y as f64,
                "QUARTER" => (((m - 1) / 3) + 1) as f64,
                "MONTH" => m as f64,
                "DAY" => d as f64,
                _ => unreachable!(),
            };
            Ok(DataModelValue::Number(res))
        }
        "FORMAT" => {
            if args.len() != 2 {
                return Err(GridError::InvalidDataTool(
                    "FORMAT expects (value, format_string)".into(),
                ));
            }
            let val =
                eval_dax_expr_with_stack(&args[0], env, ctx, row_stack, default_table, depth + 1)?;
            if val.is_blank() {
                return Ok(DataModelValue::Text(String::new()));
            }
            let fmt_val =
                eval_dax_expr_with_stack(&args[1], env, ctx, row_stack, default_table, depth + 1)?;
            let raw_fmt = fmt_val.display_string();
            let trimmed_fmt = raw_fmt.trim();
            match trimmed_fmt.to_ascii_lowercase().as_str() {
                "yes/no" => {
                    return Ok(DataModelValue::Text(
                        if val.as_bool() { "Yes" } else { "No" }.into(),
                    ));
                }
                "true/false" => {
                    return Ok(DataModelValue::Text(
                        if val.as_bool() { "True" } else { "False" }.into(),
                    ));
                }
                "on/off" => {
                    return Ok(DataModelValue::Text(
                        if val.as_bool() { "On" } else { "Off" }.into(),
                    ));
                }
                _ => {}
            }
            let pat = match trimmed_fmt.to_ascii_lowercase().as_str() {
                "general number" | "general" => "General",
                "currency" => "$#,##0.00",
                "fixed" => "0.00",
                "standard" => "#,##0.00",
                "percent" => "0.00%",
                "short date" => "m/d/yyyy",
                "medium date" => "dd-mmm-yy",
                "long date" => "dddd, mmmm dd, yyyy",
                _ => trimmed_fmt,
            };
            let pat_low = pat.to_ascii_lowercase();
            let looks_like_date_pat = pat_low.contains("yyyy")
                || pat_low.contains("yy")
                || pat_low.contains("mmm")
                || pat_low.contains("dd")
                || pat_low.contains("m/d")
                || pat_low.contains("mm-");
            let cv = if looks_like_date_pat {
                if let Some((y, m, d)) = value_to_date_ymd(&val) {
                    if let Ok(serial) =
                        crate::format::date_to_serial(y as i64, m as i64, d as i64, false)
                    {
                        super::cell::CellValue::Number(serial as f64)
                    } else {
                        val.to_cell_value()
                    }
                } else {
                    val.to_cell_value()
                }
            } else {
                val.to_cell_value()
            };
            match crate::format::format_cell_value(&cv, pat, 0, false) {
                Ok(disp) => Ok(DataModelValue::Text(disp.text)),
                Err(_) => Ok(DataModelValue::Text(val.display_string())),
            }
        }
        "RELATED" => {
            let Some(top) = row_stack.last() else {
                return Err(GridError::InvalidDataTool(
                    "RELATED requires row context".into(),
                ));
            };
            if args.len() != 1 {
                return Err(GridError::InvalidDataTool(
                    "RELATED expects 1 argument".into(),
                ));
            }
            let DaxExpr::Ref {
                table: Some(tname),
                name: cname,
            } = &args[0]
            else {
                return Err(GridError::InvalidDataTool(
                    "RELATED expects Table[Column]".into(),
                ));
            };
            if let Some(v) = resolve_frame_col(top, Some(tname), cname) {
                return Ok(v);
            }
            env.model.lookup_related_value_with_overrides(
                &top.table.name,
                top.row,
                tname,
                cname,
                &ctx.active_rel_overrides,
            )
        }
        "EARLIER" | "EARLIEST" => {
            if row_stack.is_empty() {
                return Err(GridError::InvalidDataTool(format!(
                    "{name} requires a row context"
                )));
            }
            let step = if name == "EARLIEST" {
                if args.len() != 1 {
                    return Err(GridError::InvalidDataTool(
                        "EARLIEST expects 1 column argument".into(),
                    ));
                }
                row_stack.len().saturating_sub(1)
            } else {
                if !(1..=2).contains(&args.len()) {
                    return Err(GridError::InvalidDataTool(
                        "EARLIER expects 1 or 2 arguments".into(),
                    ));
                }
                if args.len() == 2 {
                    let s = eval_dax_expr_with_stack(
                        &args[1],
                        env,
                        ctx,
                        row_stack,
                        default_table,
                        depth + 1,
                    )?
                    .as_f64()
                    .unwrap_or(1.0)
                    .round() as isize;
                    if s < 1 {
                        return Err(GridError::InvalidDataTool(
                            "EARLIER step must be >= 1".into(),
                        ));
                    }
                    s as usize
                } else {
                    1usize
                }
            };
            if name == "EARLIER" && row_stack.len() <= step {
                return Err(GridError::InvalidDataTool(
                    "EARLIER cannot access an outer row context (need nested iterator)".into(),
                ));
            }
            let target_idx = if name == "EARLIEST" {
                0
            } else {
                row_stack.len() - 1 - step
            };
            let target_frame = &row_stack[target_idx];
            let DaxExpr::Ref { table, name: cname } = &args[0] else {
                return Err(GridError::InvalidDataTool(format!(
                    "{name} first argument must be a column reference"
                )));
            };
            resolve_frame_col(target_frame, table.as_deref(), cname).ok_or_else(|| {
                GridError::InvalidDataTool(format!(
                    "column '{cname}' not found in outer row context '{}'",
                    target_frame.table.name
                ))
            })
        }
        "HASONEVALUE" | "SELECTEDVALUE" => {
            if name == "HASONEVALUE" && args.len() != 1 {
                return Err(GridError::InvalidDataTool(
                    "HASONEVALUE expects 1 column argument".into(),
                ));
            }
            if name == "SELECTEDVALUE" && !(1..=2).contains(&args.len()) {
                return Err(GridError::InvalidDataTool(
                    "SELECTEDVALUE expects 1 or 2 arguments".into(),
                ));
            }
            let (tname, cname) = resolve_col_ref(&args[0], default_table, name)?;
            let tbl = resolve_table(env.model, &tname)?;
            let ci = tbl.column_index(&cname).ok_or_else(|| {
                GridError::InvalidDataTool(format!("column '{cname}' not found in '{}'", tbl.name))
            })?;
            let rows = filtered_row_indices(env.model, &tbl.name, ctx)?;
            let mut distinct_keys = HashSet::new();
            let mut single_val: Option<DataModelValue> = None;
            for r in rows {
                if let Some(v) = tbl.columns[ci].values.get(r) {
                    if distinct_keys.insert(v.canonical_key()) {
                        single_val = Some(v.clone());
                        if distinct_keys.len() > 1 {
                            break;
                        }
                    }
                }
            }
            if name == "HASONEVALUE" {
                Ok(DataModelValue::Bool(distinct_keys.len() == 1))
            } else if distinct_keys.len() == 1 {
                Ok(single_val.unwrap_or(DataModelValue::Blank))
            } else if args.len() == 2 {
                eval_dax_expr_with_stack(&args[1], env, ctx, row_stack, default_table, depth + 1)
            } else {
                Ok(DataModelValue::Blank)
            }
        }
        "ISINSCOPE" => {
            if args.len() != 1 {
                return Err(GridError::InvalidDataTool(
                    "ISINSCOPE expects 1 column argument".into(),
                ));
            }
            let (tname, cname) = resolve_col_ref(&args[0], default_table, "ISINSCOPE")?;
            let (tlow, clow) = if let Ok(tbl) = resolve_table(env.model, &tname) {
                if let Some(ci) = tbl.column_index(&cname) {
                    (
                        tbl.name.to_ascii_lowercase(),
                        tbl.columns[ci].name.to_ascii_lowercase(),
                    )
                } else {
                    (tname.to_ascii_lowercase(), cname.to_ascii_lowercase())
                }
            } else {
                (tname.to_ascii_lowercase(), cname.to_ascii_lowercase())
            };
            Ok(DataModelValue::Bool(
                ctx.scope_columns.contains(&(tlow, clow)),
            ))
        }
        "TOTALYTD" | "TOTALQTD" | "TOTALMTD" => {
            let max_args = if name == "TOTALYTD" { 4 } else { 3 };
            if !(2..=max_args).contains(&args.len()) {
                return Err(GridError::InvalidDataTool(format!(
                    "{name} expects between 2 and {max_args} arguments"
                )));
            }
            let mut inner = ctx.clone();
            apply_row_context_transition_stack(&mut inner, row_stack);
            let (extra_filter, ye_expr) = if name == "TOTALYTD" {
                match args.len() {
                    2 => (None, None),
                    3 => {
                        let third = &args[2];
                        let is_explicit_filter = match third {
                            DaxExpr::Binary { op, .. } => matches!(
                                op,
                                BinaryOp::Eq
                                    | BinaryOp::Neq
                                    | BinaryOp::Lt
                                    | BinaryOp::Lte
                                    | BinaryOp::Gt
                                    | BinaryOp::Gte
                                    | BinaryOp::And
                                    | BinaryOp::Or
                            ),
                            DaxExpr::Call { name, .. } => matches!(
                                name.as_str(),
                                "ALL"
                                    | "ALLEXCEPT"
                                    | "ALLSELECTED"
                                    | "FILTER"
                                    | "VALUES"
                                    | "DISTINCT"
                                    | "CALCULATETABLE"
                                    | "USERELATIONSHIP"
                                    | "CROSSFILTER"
                                    | "DATESYTD"
                                    | "DATESQTD"
                                    | "DATESMTD"
                                    | "DATESBETWEEN"
                                    | "SAMEPERIODLASTYEAR"
                                    | "DATEADD"
                                    | "NOT"
                                    | "AND"
                                    | "OR"
                            ),
                            _ => false,
                        };
                        if is_explicit_filter {
                            (Some(third), None)
                        } else if matches!(third, DaxExpr::Literal(_)) {
                            (None, Some(third.clone()))
                        } else if let Ok(DataModelValue::Text(s)) = eval_dax_expr_with_stack(
                            third,
                            env,
                            &inner,
                            row_stack,
                            default_table,
                            depth + 1,
                        ) {
                            (None, Some(DaxExpr::Literal(DataModelValue::Text(s))))
                        } else {
                            (Some(third), None)
                        }
                    }
                    4 => (Some(&args[2]), Some(args[3].clone())),
                    _ => unreachable!(),
                }
            } else {
                (args.get(2), None)
            };

            let pre_filter_probe = inner.clone();
            if let Some(flt) = extra_filter {
                if matches!(flt, DaxExpr::Call { name, .. } if name == "USERELATIONSHIP") {
                    apply_calculate_filter(
                        flt,
                        env,
                        &pre_filter_probe,
                        &mut inner,
                        row_stack,
                        default_table,
                        depth + 1,
                    )?;
                }
            }
            let dates_fn = match name {
                "TOTALYTD" => "DATESYTD",
                "TOTALQTD" => "DATESQTD",
                "TOTALMTD" => "DATESMTD",
                _ => unreachable!(),
            };
            let mut dates_args = vec![args[1].clone()];
            if let Some(ye) = ye_expr {
                dates_args.push(ye);
            }
            let date_filter_expr = DaxExpr::Call {
                name: dates_fn.to_string(),
                args: dates_args,
            };
            if let Some(flt) = extra_filter {
                if !matches!(flt, DaxExpr::Call { name, .. } if name == "USERELATIONSHIP") {
                    let flt_probe = inner.clone();
                    apply_calculate_filter(
                        flt,
                        env,
                        &flt_probe,
                        &mut inner,
                        row_stack,
                        default_table,
                        depth + 1,
                    )?;
                }
            }
            let probe_ctx = inner.clone();
            apply_calculate_filter(
                &date_filter_expr,
                env,
                &probe_ctx,
                &mut inner,
                row_stack,
                default_table,
                depth + 1,
            )?;
            eval_dax_expr_with_stack(&args[0], env, &inner, &[], default_table, depth + 1)
        }
        "CALCULATE" => {
            if args.is_empty() {
                return Err(GridError::InvalidDataTool(
                    "CALCULATE expects at least 1 argument".into(),
                ));
            }
            let mut inner = ctx.clone();
            apply_row_context_transition_stack(&mut inner, row_stack);
            for flt in &args[1..] {
                if matches!(flt, DaxExpr::Call { name, .. } if name == "USERELATIONSHIP") {
                    apply_calculate_filter(
                        flt,
                        env,
                        ctx,
                        &mut inner,
                        row_stack,
                        default_table,
                        depth + 1,
                    )?;
                }
            }
            for flt in &args[1..] {
                if !matches!(flt, DaxExpr::Call { name, .. } if name == "USERELATIONSHIP") {
                    apply_calculate_filter(
                        flt,
                        env,
                        ctx,
                        &mut inner,
                        row_stack,
                        default_table,
                        depth + 1,
                    )?;
                }
            }
            eval_dax_expr_with_stack(&args[0], env, &inner, &[], default_table, depth + 1)
        }
        "RANKX" => {
            if !(2..=5).contains(&args.len()) {
                return Err(GridError::InvalidDataTool(
                    "RANKX expects 2 to 5 arguments: (table, expr[, value][, order][, ties])"
                        .into(),
                ));
            }
            let dt = eval_table_expr_impl(&args[0], env, ctx, row_stack, depth + 1)?;
            let value_opt = args
                .get(2)
                .filter(|e| !matches!(e, DaxExpr::Literal(DataModelValue::Blank)));
            let asc = if let Some(ord_expr) = args
                .get(3)
                .filter(|e| !matches!(e, DaxExpr::Literal(DataModelValue::Blank)))
            {
                let kw = extract_keyword(ord_expr, env, ctx, row_stack, default_table, depth)?;
                kw == "ASC" || kw == "1" || kw == "TRUE"
            } else {
                false // DESC is default in DAX RANKX
            };
            let dense = if let Some(ties_expr) = args
                .get(4)
                .filter(|e| !matches!(e, DaxExpr::Literal(DataModelValue::Blank)))
            {
                let kw = extract_keyword(ties_expr, env, ctx, row_stack, default_table, depth)?;
                kw == "DENSE" || kw == "1" || kw == "TRUE"
            } else {
                false // SKIP is default in DAX RANKX
            };

            let tbl_ref = dt.table_ref();
            let origins = dt.col_origins();
            let mut pop_vals: Vec<DataModelValue> = Vec::with_capacity(dt.rows().len());
            for &r in dt.rows() {
                let mut next_stack = row_stack.to_vec();
                next_stack.push(EvalRowFrame {
                    table: tbl_ref,
                    col_origins: origins,
                    row: r,
                });
                let v = eval_dax_expr_with_stack(
                    &args[1],
                    env,
                    ctx,
                    &next_stack,
                    Some(&tbl_ref.name),
                    depth + 1,
                )?;
                if !v.is_blank() && !matches!(v, DataModelValue::Error(_)) {
                    pop_vals.push(v);
                }
            }

            let target_val = if let Some(ve) = value_opt {
                eval_dax_expr_with_stack(ve, env, ctx, row_stack, default_table, depth + 1)?
            } else {
                eval_dax_expr_with_stack(&args[1], env, ctx, row_stack, default_table, depth + 1)?
            };
            if target_val.is_blank() {
                return Ok(DataModelValue::Blank);
            }
            if matches!(target_val, DataModelValue::Error(_)) {
                return Ok(target_val);
            }

            let is_ahead = |v: &DataModelValue| -> bool {
                let ord = compare_values(v, &target_val);
                if asc {
                    ord == std::cmp::Ordering::Less
                } else {
                    ord == std::cmp::Ordering::Greater
                }
            };
            let ahead_count = if dense {
                let mut seen_ahead = HashSet::new();
                for pv in &pop_vals {
                    if is_ahead(pv) {
                        seen_ahead.insert(pv.canonical_key());
                    }
                }
                seen_ahead.len()
            } else {
                pop_vals.iter().filter(|pv| is_ahead(pv)).count()
            };
            Ok(DataModelValue::Number((ahead_count + 1) as f64))
        }
        "COUNTROWS" => {
            if args.len() != 1 {
                return Err(GridError::InvalidDataTool(
                    "COUNTROWS expects 1 table argument".into(),
                ));
            }
            let dt = eval_table_expr_impl(&args[0], env, ctx, row_stack, depth + 1)?;
            Ok(DataModelValue::Number(dt.rows().len() as f64))
        }
        "SUM" | "AVERAGE" | "MIN" | "MAX" | "COUNT" | "COUNTA" | "DISTINCTCOUNT" => {
            if args.len() != 1 {
                return Err(GridError::InvalidDataTool(format!(
                    "{name} expects 1 column reference"
                )));
            }
            let DaxExpr::Ref { table, name: cname } = &args[0] else {
                return Err(GridError::InvalidDataTool(format!(
                    "{name} requires Table[Column]"
                )));
            };
            let tname = table.as_deref().or(default_table).ok_or_else(|| {
                GridError::InvalidDataTool(format!("{name} requires qualified Table[{cname}]"))
            })?;
            let tbl = resolve_table(env.model, tname)?;
            let ci = tbl.column_index(cname).ok_or_else(|| {
                GridError::InvalidDataTool(format!("column '{cname}' not found in '{}'", tbl.name))
            })?;
            let rows = filtered_row_indices(env.model, &tbl.name, ctx)?;
            aggregate_column(&tbl.columns[ci].values, &rows, name)
        }
        "SUMX" | "AVERAGEX" | "COUNTX" | "MINX" | "MAXX" => {
            if args.len() != 2 {
                return Err(GridError::InvalidDataTool(format!(
                    "{name} expects (table, expression)"
                )));
            }
            let dt = eval_table_expr_impl(&args[0], env, ctx, row_stack, depth + 1)?;
            let tbl_ref = dt.table_ref();
            let origins = dt.col_origins();
            let mut vals = Vec::with_capacity(dt.rows().len());
            for &r in dt.rows() {
                let mut next_stack = row_stack.to_vec();
                next_stack.push(EvalRowFrame {
                    table: tbl_ref,
                    col_origins: origins,
                    row: r,
                });
                vals.push(eval_dax_expr_with_stack(
                    &args[1],
                    env,
                    ctx,
                    &next_stack,
                    Some(&tbl_ref.name),
                    depth + 1,
                )?);
            }
            let indices: Vec<usize> = (0..vals.len()).collect();
            let agg_kind = &name[..name.len() - 1]; // SUMX -> SUM, etc.
            aggregate_column(&vals, &indices, agg_kind)
        }
        other => Err(GridError::InvalidDataTool(format!(
            "unsupported DAX function '{other}'"
        ))),
    }
}

fn aggregate_column(
    values: &[DataModelValue],
    rows: &[usize],
    fn_name: &str,
) -> Result<DataModelValue, GridError> {
    match fn_name {
        "SUM" => {
            let mut s = 0.0;
            let mut any = false;
            for &r in rows {
                if let Some(n) = values.get(r).and_then(DataModelValue::as_f64) {
                    s += n;
                    any = true;
                }
            }
            Ok(if any {
                DataModelValue::Number(s)
            } else {
                DataModelValue::Blank
            })
        }
        "AVERAGE" => {
            let mut s = 0.0;
            let mut cnt = 0usize;
            for &r in rows {
                if let Some(n) = values.get(r).and_then(DataModelValue::as_f64) {
                    s += n;
                    cnt += 1;
                }
            }
            Ok(if cnt == 0 {
                DataModelValue::Blank
            } else {
                DataModelValue::Number(s / cnt as f64)
            })
        }
        "MIN" => {
            let mut best: Option<f64> = None;
            for &r in rows {
                if let Some(n) = values.get(r).and_then(DataModelValue::as_f64) {
                    best = Some(match best {
                        Some(prev) => prev.min(n),
                        None => n,
                    });
                }
            }
            Ok(best
                .map(DataModelValue::Number)
                .unwrap_or(DataModelValue::Blank))
        }
        "MAX" => {
            let mut best: Option<f64> = None;
            for &r in rows {
                if let Some(n) = values.get(r).and_then(DataModelValue::as_f64) {
                    best = Some(match best {
                        Some(prev) => prev.max(n),
                        None => n,
                    });
                }
            }
            Ok(best
                .map(DataModelValue::Number)
                .unwrap_or(DataModelValue::Blank))
        }
        "COUNT" => {
            let cnt = rows
                .iter()
                .filter(|&&r| values.get(r).and_then(DataModelValue::as_f64).is_some())
                .count();
            Ok(DataModelValue::Number(cnt as f64))
        }
        "COUNTA" => {
            let cnt = rows
                .iter()
                .filter(|&&r| values.get(r).is_some_and(|v| !v.is_blank()))
                .count();
            Ok(DataModelValue::Number(cnt as f64))
        }
        "DISTINCTCOUNT" => {
            let mut set = HashSet::new();
            for &r in rows {
                if let Some(v) = values.get(r) {
                    set.insert(v.canonical_key());
                }
            }
            Ok(DataModelValue::Number(set.len() as f64))
        }
        _ => Err(GridError::InvalidDataTool(format!(
            "unknown DAX aggregator '{fn_name}'"
        ))),
    }
}
