use crate::grid::ExcelError;

const MAX_CAPTURE_GROUPS: usize = 64;
const MAX_REGEX_STEPS: usize = 500_000;
const MAX_REGEX_PARSE_DEPTH: usize = 64;
const MAX_REGEX_MATCH_DEPTH: usize = 512;
const MAX_LOOKBEHIND_BACK: usize = 1024;

#[derive(Debug, Clone, Copy, Default)]
struct Flags {
    case_insensitive: bool,
    multi_line: bool,
    dot_all: bool,
}

#[derive(Debug, Clone)]
enum CharClassItem {
    Single(char),
    Range(char, char),
    Digit(bool),
    Word(bool),
    Space(bool),
    Named(PosixClass),
}

#[derive(Debug, Clone, Copy)]
enum PosixClass {
    Alpha,
    Digit,
    Alnum,
    Space,
    Upper,
    Lower,
    Word,
    Punct,
    XDigit,
}

#[derive(Debug, Clone)]
struct CharClass {
    negated: bool,
    items: Vec<CharClassItem>,
}

#[derive(Debug, Clone)]
enum Atom {
    Literal(char),
    AnyChar,
    Digit(bool),
    Word(bool),
    Space(bool),
    Class(CharClass),
    AnchorStartLine,
    AnchorEndLine,
    AnchorStartInput,
    AnchorEndInput,
    AnchorEndInputOptNl,
    WordBoundary(bool),
    Backref(usize),
    Group {
        cap_idx: Option<usize>,
        flags_override: Option<FlagsPatch>,
        alts: Vec<Vec<Node>>,
    },
    Lookaround {
        ahead: bool,
        positive: bool,
        alts: Vec<Vec<Node>>,
    },
}

#[derive(Debug, Clone, Copy, Default)]
struct FlagsPatch {
    set_i: Option<bool>,
    set_m: Option<bool>,
    set_s: Option<bool>,
}

impl Flags {
    fn apply(self, patch: FlagsPatch) -> Self {
        Self {
            case_insensitive: patch.set_i.unwrap_or(self.case_insensitive),
            multi_line: patch.set_m.unwrap_or(self.multi_line),
            dot_all: patch.set_s.unwrap_or(self.dot_all),
        }
    }
}

#[derive(Debug, Clone)]
enum Node {
    Atom(Atom),
    Repeat {
        atom: Atom,
        min: usize,
        max: Option<usize>,
        lazy: bool,
    },
    InlineFlags(FlagsPatch),
}

/// Compiled pure-Rust regular expression matching Excel M365 `REGEX*` semantics.
#[derive(Debug, Clone)]
pub(crate) struct CompiledRegex {
    alts: Vec<Vec<Node>>,
    group_count: usize,
    base_flags: Flags,
}

#[derive(Debug, Clone)]
pub(crate) struct RegexMatch {
    pub start_byte: usize,
    pub end_byte: usize,
    pub groups: Vec<Option<(usize, usize)>>,
}

struct Parser {
    chars: Vec<char>,
    pos: usize,
    group_count: usize,
    depth: usize,
}

impl Parser {
    fn new(pattern: &str) -> Self {
        Self {
            chars: pattern.chars().collect(),
            pos: 0,
            group_count: 0,
            depth: 0,
        }
    }

    fn peek(&self) -> Option<char> {
        self.chars.get(self.pos).copied()
    }

    fn next(&mut self) -> Option<char> {
        let ch = self.chars.get(self.pos).copied()?;
        self.pos += 1;
        Some(ch)
    }

    fn parse_alts(&mut self, stop_on_rparen: bool) -> Result<Vec<Vec<Node>>, ExcelError> {
        if self.depth >= MAX_REGEX_PARSE_DEPTH {
            return Err(ExcelError::Value);
        }
        self.depth += 1;
        let res = (|| {
            let mut alts = Vec::new();
            loop {
                let seq = self.parse_seq(stop_on_rparen)?;
                alts.push(seq);
                match self.peek() {
                    Some('|') => {
                        self.pos += 1;
                    }
                    Some(')') if stop_on_rparen => {
                        self.pos += 1;
                        break;
                    }
                    None if !stop_on_rparen => break,
                    _ => return Err(ExcelError::Value),
                }
            }
            Ok(alts)
        })();
        self.depth -= 1;
        res
    }

    fn parse_seq(&mut self, stop_on_rparen: bool) -> Result<Vec<Node>, ExcelError> {
        let mut seq = Vec::new();
        while let Some(ch) = self.peek() {
            if ch == '|' || (stop_on_rparen && ch == ')') {
                break;
            }
            if ch == ')' && !stop_on_rparen {
                return Err(ExcelError::Value);
            }
            if matches!(ch, '*' | '+' | '?') {
                return Err(ExcelError::Value);
            }
            if ch == '(' && self.chars.get(self.pos + 1) == Some(&'?') {
                if let Some((patch, consumed)) = self.try_parse_inline_flag_directive() {
                    self.pos += consumed;
                    if self.peek() == Some(')') {
                        self.pos += 1;
                        seq.push(Node::InlineFlags(patch));
                        continue;
                    }
                    if self.peek() == Some(':') {
                        self.pos += 1;
                        let alts = self.parse_alts(true)?;
                        let atom = Atom::Group {
                            cap_idx: None,
                            flags_override: Some(patch),
                            alts,
                        };
                        seq.push(self.parse_quantifier(atom)?);
                        continue;
                    }
                    return Err(ExcelError::Value);
                }
            }
            let atom = self.parse_atom()?;
            if is_anchor_or_boundary(&atom) {
                if let Some(next_ch) = self.peek() {
                    if matches!(next_ch, '*' | '+' | '?') {
                        return Err(ExcelError::Value);
                    }
                }
                seq.push(Node::Atom(atom));
            } else {
                seq.push(self.parse_quantifier(atom)?);
            }
        }
        Ok(seq)
    }

    fn try_parse_inline_flag_directive(&self) -> Option<(FlagsPatch, usize)> {
        // Cursor sits at '(' and next char is '?'.
        let mut p = self.pos + 2;
        let mut patch = FlagsPatch::default();
        let mut neg = false;
        let mut any_flag = false;
        while let Some(&c) = self.chars.get(p) {
            match c {
                '-' => {
                    if neg {
                        return None;
                    }
                    neg = true;
                }
                'i' => {
                    patch.set_i = Some(!neg);
                    any_flag = true;
                }
                'm' => {
                    patch.set_m = Some(!neg);
                    any_flag = true;
                }
                's' => {
                    patch.set_s = Some(!neg);
                    any_flag = true;
                }
                ')' | ':' if any_flag => {
                    return Some((patch, p - self.pos));
                }
                _ => return None,
            }
            p += 1;
        }
        None
    }

    fn parse_quantifier(&mut self, atom: Atom) -> Result<Node, ExcelError> {
        let (min, max) = match self.peek() {
            Some('*') => {
                self.pos += 1;
                (0usize, None)
            }
            Some('+') => {
                self.pos += 1;
                (1usize, None)
            }
            Some('?') => {
                self.pos += 1;
                (0usize, Some(1usize))
            }
            Some('{') => {
                if let Some((min_v, max_v, end_pos)) = self.try_parse_braced_quantifier() {
                    self.pos = end_pos;
                    (min_v, max_v)
                } else {
                    return Ok(Node::Atom(atom));
                }
            }
            _ => return Ok(Node::Atom(atom)),
        };
        let lazy = if self.peek() == Some('?') {
            self.pos += 1;
            true
        } else {
            false
        };
        if self.peek().is_some_and(|c| matches!(c, '*' | '+' | '?')) {
            // Possessive quantifiers (`*+`, `++`, `?+`) or doubled quantifier rejected cleanly
            return Err(ExcelError::Value);
        }
        if let Some(mx) = max {
            if mx < min {
                return Err(ExcelError::Value);
            }
        }
        Ok(Node::Repeat {
            atom,
            min,
            max,
            lazy,
        })
    }

    fn try_parse_braced_quantifier(&self) -> Option<(usize, Option<usize>, usize)> {
        let mut p = self.pos + 1;
        let start1 = p;
        while self.chars.get(p).is_some_and(|c| c.is_ascii_digit()) {
            p += 1;
        }
        if p == start1 {
            return None;
        }
        let min_s: String = self.chars[start1..p].iter().collect();
        let min_v = min_s.parse::<usize>().ok()?;
        match self.chars.get(p) {
            Some('}') => Some((min_v, Some(min_v), p + 1)),
            Some(',') => {
                p += 1;
                if self.chars.get(p) == Some(&'}') {
                    return Some((min_v, None, p + 1));
                }
                let start2 = p;
                while self.chars.get(p).is_some_and(|c| c.is_ascii_digit()) {
                    p += 1;
                }
                if p == start2 || self.chars.get(p) != Some(&'}') {
                    return None;
                }
                let max_s: String = self.chars[start2..p].iter().collect();
                let max_v = max_s.parse::<usize>().ok()?;
                Some((min_v, Some(max_v), p + 1))
            }
            _ => None,
        }
    }

    fn parse_atom(&mut self) -> Result<Atom, ExcelError> {
        let ch = self.next().ok_or(ExcelError::Value)?;
        match ch {
            '.' => Ok(Atom::AnyChar),
            '^' => Ok(Atom::AnchorStartLine),
            '$' => Ok(Atom::AnchorEndLine),
            '[' => self.parse_char_class(),
            '(' => self.parse_group(),
            '\\' => self.parse_escape_atom(),
            other => Ok(Atom::Literal(other)),
        }
    }

    fn parse_group(&mut self) -> Result<Atom, ExcelError> {
        if self.peek() == Some('?') {
            self.pos += 1;
            match self.next() {
                Some(':') => {
                    let alts = self.parse_alts(true)?;
                    Ok(Atom::Group {
                        cap_idx: None,
                        flags_override: None,
                        alts,
                    })
                }
                Some('=') => {
                    let alts = self.parse_alts(true)?;
                    Ok(Atom::Lookaround {
                        ahead: true,
                        positive: true,
                        alts,
                    })
                }
                Some('!') => {
                    let alts = self.parse_alts(true)?;
                    Ok(Atom::Lookaround {
                        ahead: true,
                        positive: false,
                        alts,
                    })
                }
                Some('<') => match self.next() {
                    Some('=') => {
                        let alts = self.parse_alts(true)?;
                        Ok(Atom::Lookaround {
                            ahead: false,
                            positive: true,
                            alts,
                        })
                    }
                    Some('!') => {
                        let alts = self.parse_alts(true)?;
                        Ok(Atom::Lookaround {
                            ahead: false,
                            positive: false,
                            alts,
                        })
                    }
                    Some(first) if first.is_ascii_alphabetic() || first == '_' => {
                        while let Some(c) = self.next() {
                            if c == '>' {
                                break;
                            }
                            if !(c.is_ascii_alphanumeric() || c == '_') {
                                return Err(ExcelError::Value);
                            }
                        }
                        if self.group_count >= MAX_CAPTURE_GROUPS {
                            return Err(ExcelError::Value);
                        }
                        self.group_count += 1;
                        let cap_idx = self.group_count;
                        let alts = self.parse_alts(true)?;
                        Ok(Atom::Group {
                            cap_idx: Some(cap_idx),
                            flags_override: None,
                            alts,
                        })
                    }
                    _ => Err(ExcelError::Value),
                },
                _ => Err(ExcelError::Value),
            }
        } else {
            if self.group_count >= MAX_CAPTURE_GROUPS {
                return Err(ExcelError::Value);
            }
            self.group_count += 1;
            let cap_idx = self.group_count;
            let alts = self.parse_alts(true)?;
            Ok(Atom::Group {
                cap_idx: Some(cap_idx),
                flags_override: None,
                alts,
            })
        }
    }

    fn parse_escape_atom(&mut self) -> Result<Atom, ExcelError> {
        let esc = self.next().ok_or(ExcelError::Value)?;
        match esc {
            'd' => Ok(Atom::Digit(false)),
            'D' => Ok(Atom::Digit(true)),
            'w' => Ok(Atom::Word(false)),
            'W' => Ok(Atom::Word(true)),
            's' => Ok(Atom::Space(false)),
            'S' => Ok(Atom::Space(true)),
            'b' => Ok(Atom::WordBoundary(false)),
            'B' => Ok(Atom::WordBoundary(true)),
            'A' => Ok(Atom::AnchorStartInput),
            'z' => Ok(Atom::AnchorEndInput),
            'Z' => Ok(Atom::AnchorEndInputOptNl),
            'n' => Ok(Atom::Literal('\n')),
            'r' => Ok(Atom::Literal('\r')),
            't' => Ok(Atom::Literal('\t')),
            'f' => Ok(Atom::Literal('\u{000C}')),
            'v' => Ok(Atom::Literal('\u{000B}')),
            'x' => Ok(Atom::Literal(self.parse_hex_escape(false)?)),
            'u' => Ok(Atom::Literal(self.parse_hex_escape(true)?)),
            '1'..='9' => {
                let mut num = esc.to_digit(10).unwrap_or(1) as usize;
                if let Some(d2) = self.peek().and_then(|c| c.to_digit(10)) {
                    let candidate = num * 10 + d2 as usize;
                    if candidate <= self.group_count {
                        self.pos += 1;
                        num = candidate;
                    }
                }
                if num > self.group_count {
                    return Err(ExcelError::Value);
                }
                Ok(Atom::Backref(num))
            }
            other if other.is_ascii_alphanumeric() => Err(ExcelError::Value),
            other => Ok(Atom::Literal(other)),
        }
    }

    fn parse_hex_escape(&mut self, unicode: bool) -> Result<char, ExcelError> {
        if self.peek() == Some('{') {
            self.pos += 1;
            let mut val: u32 = 0;
            let mut digits = 0usize;
            while let Some(c) = self.peek() {
                if c == '}' {
                    self.pos += 1;
                    return if digits == 0 {
                        Err(ExcelError::Value)
                    } else {
                        char::from_u32(val).ok_or(ExcelError::Value)
                    };
                }
                let d = c.to_digit(16).ok_or(ExcelError::Value)?;
                val = val
                    .checked_mul(16)
                    .and_then(|v| v.checked_add(d))
                    .ok_or(ExcelError::Value)?;
                self.pos += 1;
                digits += 1;
            }
            return Err(ExcelError::Value);
        }
        let count = if unicode { 4 } else { 2 };
        let mut val = 0u32;
        for _ in 0..count {
            let c = self.next().ok_or(ExcelError::Value)?;
            let d = c.to_digit(16).ok_or(ExcelError::Value)?;
            val = val * 16 + d;
        }
        char::from_u32(val).ok_or(ExcelError::Value)
    }

    fn parse_class_escape(&mut self) -> Result<CharClassItem, ExcelError> {
        let esc = self.next().ok_or(ExcelError::Value)?;
        Ok(match esc {
            'd' => CharClassItem::Digit(false),
            'D' => CharClassItem::Digit(true),
            'w' => CharClassItem::Word(false),
            'W' => CharClassItem::Word(true),
            's' => CharClassItem::Space(false),
            'S' => CharClassItem::Space(true),
            'n' => CharClassItem::Single('\n'),
            'r' => CharClassItem::Single('\r'),
            't' => CharClassItem::Single('\t'),
            'f' => CharClassItem::Single('\u{000C}'),
            'v' => CharClassItem::Single('\u{000B}'),
            'x' => CharClassItem::Single(self.parse_hex_escape(false)?),
            'u' => CharClassItem::Single(self.parse_hex_escape(true)?),
            other => CharClassItem::Single(other),
        })
    }

    fn try_parse_posix_class(&mut self) -> Option<PosixClass> {
        if self.peek() != Some(':') {
            return None;
        }
        let rest: String = self.chars[self.pos..].iter().collect();
        let pairs: [(&str, PosixClass); 9] = [
            (":alpha:]", PosixClass::Alpha),
            (":digit:]", PosixClass::Digit),
            (":alnum:]", PosixClass::Alnum),
            (":space:]", PosixClass::Space),
            (":upper:]", PosixClass::Upper),
            (":lower:]", PosixClass::Lower),
            (":word:]", PosixClass::Word),
            (":punct:]", PosixClass::Punct),
            (":xdigit:]", PosixClass::XDigit),
        ];
        for (pat, kind) in pairs {
            if rest.starts_with(pat) {
                self.pos += pat.chars().count();
                return Some(kind);
            }
        }
        None
    }

    fn parse_char_class(&mut self) -> Result<Atom, ExcelError> {
        let negated = if self.peek() == Some('^') {
            self.pos += 1;
            true
        } else {
            false
        };
        let mut items = Vec::new();
        let mut first = true;
        while let Some(c) = self.peek() {
            if c == ']' && !first {
                self.pos += 1;
                if items.is_empty() {
                    return Err(ExcelError::Value);
                }
                return Ok(Atom::Class(CharClass { negated, items }));
            }
            first = false;
            if c == '[' {
                self.pos += 1;
                if let Some(px) = self.try_parse_posix_class() {
                    items.push(CharClassItem::Named(px));
                    continue;
                }
                if self.peek() == Some('-')
                    && self.chars.get(self.pos + 1).is_some_and(|&x| x != ']')
                {
                    self.pos += 1;
                    let end_item = self.parse_class_single_char()?;
                    if '[' > end_item {
                        return Err(ExcelError::Value);
                    }
                    items.push(CharClassItem::Range('[', end_item));
                } else {
                    items.push(CharClassItem::Single('['));
                }
                continue;
            }
            let item = if c == '\\' {
                self.pos += 1;
                self.parse_class_escape()?
            } else {
                self.pos += 1;
                CharClassItem::Single(c)
            };
            if let CharClassItem::Single(start_ch) = item {
                if self.peek() == Some('-')
                    && self.chars.get(self.pos + 1).is_some_and(|&x| x != ']')
                {
                    self.pos += 1;
                    let end_ch = self.parse_class_single_char()?;
                    if start_ch > end_ch {
                        return Err(ExcelError::Value);
                    }
                    items.push(CharClassItem::Range(start_ch, end_ch));
                    continue;
                }
            }
            items.push(item);
        }
        Err(ExcelError::Value)
    }

    fn parse_class_single_char(&mut self) -> Result<char, ExcelError> {
        let c = self.next().ok_or(ExcelError::Value)?;
        if c == '\\' {
            match self.parse_class_escape()? {
                CharClassItem::Single(ch) => Ok(ch),
                _ => Err(ExcelError::Value),
            }
        } else {
            Ok(c)
        }
    }
}

fn is_anchor_or_boundary(atom: &Atom) -> bool {
    matches!(
        atom,
        Atom::AnchorStartLine
            | Atom::AnchorEndLine
            | Atom::AnchorStartInput
            | Atom::AnchorEndInput
            | Atom::AnchorEndInputOptNl
            | Atom::WordBoundary(_)
    )
}

pub(crate) fn compile_regex(
    pattern: &str,
    case_insensitive: bool,
) -> Result<CompiledRegex, ExcelError> {
    compile_regex_with_flags(pattern, case_insensitive, false)
}

pub(crate) fn compile_regex_with_flags(
    pattern: &str,
    case_insensitive: bool,
    multi_line: bool,
) -> Result<CompiledRegex, ExcelError> {
    let mut parser = Parser::new(pattern);
    let alts = parser.parse_alts(false)?;
    Ok(CompiledRegex {
        alts,
        group_count: parser.group_count,
        base_flags: Flags {
            case_insensitive,
            multi_line,
            dot_all: false,
        },
    })
}

#[inline]
fn is_word_char(c: char) -> bool {
    c == '_' || c.is_alphanumeric()
}

#[inline]
fn char_eq(a: char, b: char, ci: bool) -> bool {
    if a == b {
        return true;
    }
    if !ci {
        return false;
    }
    if a.is_ascii() && b.is_ascii() {
        a.eq_ignore_ascii_case(&b)
    } else {
        let mut la = a.to_lowercase();
        let mut lb = b.to_lowercase();
        loop {
            match (la.next(), lb.next()) {
                (Some(ca), Some(cb)) if ca == cb => {}
                (None, None) => return true,
                _ => return false,
            }
        }
    }
}

#[inline]
fn posix_matches(px: PosixClass, c: char, ci: bool) -> bool {
    match px {
        PosixClass::Alpha => c.is_alphabetic(),
        PosixClass::Digit => c.is_ascii_digit(),
        PosixClass::Alnum => c.is_alphanumeric(),
        PosixClass::Space => c.is_whitespace(),
        PosixClass::Upper => c.is_uppercase() || (ci && c.is_lowercase()),
        PosixClass::Lower => c.is_lowercase() || (ci && c.is_uppercase()),
        PosixClass::Word => is_word_char(c),
        PosixClass::Punct => c.is_ascii_punctuation(),
        PosixClass::XDigit => c.is_ascii_hexdigit(),
    }
}

fn class_matches(cls: &CharClass, c: char, ci: bool) -> bool {
    let mut hit = false;
    for item in &cls.items {
        let m = match item {
            CharClassItem::Single(target) => char_eq(c, *target, ci),
            CharClassItem::Range(lo, hi) => {
                if !ci {
                    c >= *lo && c <= *hi
                } else {
                    (c >= *lo && c <= *hi)
                        || (c.is_ascii()
                            && lo.is_ascii()
                            && hi.is_ascii()
                            && ((c.to_ascii_lowercase() >= lo.to_ascii_lowercase()
                                && c.to_ascii_lowercase() <= hi.to_ascii_lowercase())
                                || (c.to_ascii_uppercase() >= lo.to_ascii_uppercase()
                                    && c.to_ascii_uppercase() <= hi.to_ascii_uppercase())))
                }
            }
            CharClassItem::Digit(neg) => c.is_ascii_digit() ^ neg,
            CharClassItem::Word(neg) => is_word_char(c) ^ neg,
            CharClassItem::Space(neg) => c.is_whitespace() ^ neg,
            CharClassItem::Named(px) => posix_matches(*px, c, ci),
        };
        if m {
            hit = true;
            break;
        }
    }
    if cls.negated {
        !hit
    } else {
        hit
    }
}

struct ExecCtx<'a> {
    chars: &'a [char],
    captures: Vec<Option<(usize, usize)>>,
    steps: usize,
    depth: usize,
}

impl<'a> ExecCtx<'a> {
    fn step(&mut self) -> Result<(), ExcelError> {
        self.steps += 1;
        if self.steps > MAX_REGEX_STEPS {
            Err(ExcelError::Value)
        } else {
            Ok(())
        }
    }

    fn enter_depth(&mut self) -> Result<usize, ExcelError> {
        if self.depth >= MAX_REGEX_MATCH_DEPTH {
            return Err(ExcelError::Value);
        }
        let saved = self.depth;
        self.depth += 1;
        Ok(saved)
    }
}

fn simple_char_match(atom: &Atom, ch: char, flags: Flags) -> Option<bool> {
    match atom {
        Atom::Literal(c) => Some(char_eq(ch, *c, flags.case_insensitive)),
        Atom::AnyChar => Some(flags.dot_all || ch != '\n'),
        Atom::Digit(neg) => Some(ch.is_ascii_digit() ^ *neg),
        Atom::Word(neg) => Some(is_word_char(ch) ^ *neg),
        Atom::Space(neg) => Some(ch.is_whitespace() ^ *neg),
        Atom::Class(cls) => Some(class_matches(cls, ch, flags.case_insensitive)),
        _ => None,
    }
}

type RegexTail<'a> = dyn Fn(usize, &mut ExecCtx<'_>) -> Result<Option<usize>, ExcelError> + 'a;

fn eval_alts(
    alts: &[Vec<Node>],
    pos: usize,
    flags: Flags,
    ctx: &mut ExecCtx<'_>,
    tail: &RegexTail<'_>,
) -> Result<Option<usize>, ExcelError> {
    let saved_depth = ctx.enter_depth()?;
    let saved = ctx.captures.clone();
    for seq in alts {
        match eval_seq(seq, 0, pos, flags, ctx, tail) {
            Ok(Some(end_pos)) => {
                ctx.depth = saved_depth;
                return Ok(Some(end_pos));
            }
            Ok(None) => ctx.captures = saved.clone(),
            Err(e) => {
                ctx.depth = saved_depth;
                return Err(e);
            }
        }
    }
    ctx.depth = saved_depth;
    Ok(None)
}

fn eval_seq(
    seq: &[Node],
    mut idx: usize,
    mut pos: usize,
    mut flags: Flags,
    ctx: &mut ExecCtx<'_>,
    tail: &RegexTail<'_>,
) -> Result<Option<usize>, ExcelError> {
    let saved_depth = ctx.enter_depth()?;
    let res = loop {
        ctx.step()?;
        if idx >= seq.len() {
            break tail(pos, ctx);
        }
        match &seq[idx] {
            Node::InlineFlags(patch) => {
                flags = flags.apply(*patch);
                idx += 1;
            }
            Node::Atom(atom) => {
                if let Some(det) = try_step_deterministic_atom(atom, pos, flags, ctx) {
                    match det {
                        Some(next_pos) => {
                            pos = next_pos;
                            idx += 1;
                        }
                        None => break Ok(None),
                    }
                } else {
                    break eval_atom_then(atom, pos, flags, ctx, &|next_pos, c| {
                        eval_seq(seq, idx + 1, next_pos, flags, c, tail)
                    });
                }
            }
            Node::Repeat {
                atom,
                min,
                max,
                lazy,
            } => {
                if matches!(
                    atom,
                    Atom::Literal(_)
                        | Atom::AnyChar
                        | Atom::Digit(_)
                        | Atom::Word(_)
                        | Atom::Space(_)
                        | Atom::Class(_)
                ) {
                    break eval_simple_repeat(
                        RepeatSpec {
                            atom,
                            min: *min,
                            max: *max,
                            lazy: *lazy,
                            flags,
                            seq,
                            next_idx: idx + 1,
                        },
                        pos,
                        ctx,
                        tail,
                    );
                } else {
                    break eval_repeat(
                        RepeatSpec {
                            atom,
                            min: *min,
                            max: *max,
                            lazy: *lazy,
                            flags,
                            seq,
                            next_idx: idx + 1,
                        },
                        0,
                        pos,
                        ctx,
                        tail,
                    );
                }
            }
        }
    };
    ctx.depth = saved_depth;
    res
}

#[derive(Clone, Copy)]
struct RepeatSpec<'a> {
    atom: &'a Atom,
    min: usize,
    max: Option<usize>,
    lazy: bool,
    flags: Flags,
    seq: &'a [Node],
    next_idx: usize,
}

fn eval_simple_repeat(
    spec: RepeatSpec<'_>,
    pos: usize,
    ctx: &mut ExecCtx<'_>,
    tail: &RegexTail<'_>,
) -> Result<Option<usize>, ExcelError> {
    let RepeatSpec {
        atom,
        min,
        max,
        lazy,
        flags,
        seq,
        next_idx,
    } = spec;
    if lazy {
        let mut cur = pos;
        let mut count = 0usize;
        loop {
            ctx.step()?;
            if count >= min {
                let saved = ctx.captures.clone();
                if let Some(end) = eval_seq(seq, next_idx, cur, flags, ctx, tail)? {
                    return Ok(Some(end));
                }
                ctx.captures = saved;
            }
            if max.is_some_and(|mx| count >= mx) || cur >= ctx.chars.len() {
                return Ok(None);
            }
            if !simple_char_match(atom, ctx.chars[cur], flags).unwrap_or(false) {
                return Ok(None);
            }
            cur += 1;
            count += 1;
        }
    } else {
        let mut positions = vec![pos];
        let mut cur = pos;
        let mut count = 0usize;
        while max.is_none_or(|mx| count < mx) && cur < ctx.chars.len() {
            ctx.step()?;
            if !simple_char_match(atom, ctx.chars[cur], flags).unwrap_or(false) {
                break;
            }
            cur += 1;
            count += 1;
            positions.push(cur);
        }
        if count < min {
            return Ok(None);
        }
        for &cand_pos in positions[min..].iter().rev() {
            let saved = ctx.captures.clone();
            if let Some(end) = eval_seq(seq, next_idx, cand_pos, flags, ctx, tail)? {
                return Ok(Some(end));
            }
            ctx.captures = saved;
        }
        Ok(None)
    }
}

fn eval_repeat(
    spec: RepeatSpec<'_>,
    rep_count: usize,
    pos: usize,
    ctx: &mut ExecCtx<'_>,
    tail: &RegexTail<'_>,
) -> Result<Option<usize>, ExcelError> {
    let RepeatSpec {
        atom,
        min,
        max,
        lazy,
        flags,
        seq,
        next_idx,
    } = spec;
    ctx.step()?;
    let saved_depth = ctx.enter_depth()?;
    let res = (|| {
        let can_stop = rep_count >= min;
        let can_more = max.is_none_or(|mx| rep_count < mx);

        if can_stop && lazy {
            let saved = ctx.captures.clone();
            if let Some(end) = eval_seq(seq, next_idx, pos, flags, ctx, tail)? {
                return Ok(Some(end));
            }
            ctx.captures = saved;
        }

        if can_more {
            let saved = ctx.captures.clone();
            if let Some(end) = eval_atom_then(atom, pos, flags, ctx, &|next_pos, c| {
                // Break zero-width infinite loop once minimum repetitions are satisfied
                if next_pos == pos && rep_count >= min {
                    return eval_seq(seq, next_idx, next_pos, flags, c, tail);
                }
                eval_repeat(spec, rep_count + 1, next_pos, c, tail)
            })? {
                return Ok(Some(end));
            }
            ctx.captures = saved;
        }

        if can_stop && !lazy {
            return eval_seq(seq, next_idx, pos, flags, ctx, tail);
        }

        Ok(None)
    })();
    ctx.depth = saved_depth;
    res
}

fn try_step_deterministic_atom(
    atom: &Atom,
    pos: usize,
    flags: Flags,
    ctx: &ExecCtx<'_>,
) -> Option<Option<usize>> {
    let chars = ctx.chars;
    if let Some(ch) = chars.get(pos).copied() {
        if let Some(hit) = simple_char_match(atom, ch, flags) {
            return Some(if hit { Some(pos + 1) } else { None });
        }
    } else if matches!(
        atom,
        Atom::Literal(_)
            | Atom::AnyChar
            | Atom::Digit(_)
            | Atom::Word(_)
            | Atom::Space(_)
            | Atom::Class(_)
    ) {
        return Some(None);
    }
    match atom {
        Atom::AnchorStartLine => {
            let ok = pos == 0 || (flags.multi_line && chars.get(pos - 1) == Some(&'\n'));
            Some(ok.then_some(pos))
        }
        Atom::AnchorEndLine => {
            let at_lf =
                chars.get(pos) == Some(&'\n') && (pos == 0 || chars.get(pos - 1) != Some(&'\r'));
            let at_crlf = chars.get(pos) == Some(&'\r') && chars.get(pos + 1) == Some(&'\n');
            let ok = pos == chars.len()
                || (flags.multi_line && (at_lf || at_crlf))
                || (!flags.multi_line && pos + 1 == chars.len() && chars[pos] == '\n');
            Some(ok.then_some(pos))
        }
        Atom::AnchorStartInput => Some((pos == 0).then_some(pos)),
        Atom::AnchorEndInput => Some((pos == chars.len()).then_some(pos)),
        Atom::AnchorEndInputOptNl => {
            let ok = pos == chars.len() || (pos + 1 == chars.len() && chars[pos] == '\n');
            Some(ok.then_some(pos))
        }
        Atom::WordBoundary(neg) => {
            let prev_w = pos > 0 && is_word_char(chars[pos - 1]);
            let next_w = pos < chars.len() && is_word_char(chars[pos]);
            Some(((prev_w != next_w) ^ neg).then_some(pos))
        }
        Atom::Backref(group_idx) => {
            let Some(Some((gs, ge))) = ctx.captures.get(*group_idx).copied() else {
                return Some(None);
            };
            let len = ge - gs;
            if pos + len > chars.len() {
                return Some(None);
            }
            for i in 0..len {
                if !char_eq(chars[gs + i], chars[pos + i], flags.case_insensitive) {
                    return Some(None);
                }
            }
            Some(Some(pos + len))
        }
        Atom::Group { .. } | Atom::Lookaround { .. } => None,
        Atom::Literal(_)
        | Atom::AnyChar
        | Atom::Digit(_)
        | Atom::Word(_)
        | Atom::Space(_)
        | Atom::Class(_) => None,
    }
}

fn eval_atom_then(
    atom: &Atom,
    pos: usize,
    flags: Flags,
    ctx: &mut ExecCtx<'_>,
    cont: &RegexTail<'_>,
) -> Result<Option<usize>, ExcelError> {
    ctx.step()?;
    if let Some(det) = try_step_deterministic_atom(atom, pos, flags, ctx) {
        return match det {
            Some(np) => cont(np, ctx),
            None => Ok(None),
        };
    }
    match atom {
        Atom::Group {
            cap_idx,
            flags_override,
            alts,
        } => {
            let gflags = flags_override.map_or(flags, |p| flags.apply(p));
            eval_alts(alts, pos, gflags, ctx, &|after_inner, c| {
                let prev_cap = cap_idx.and_then(|ci| c.captures.get(ci).copied()).flatten();
                if let Some(cidx) = cap_idx {
                    if *cidx < c.captures.len() {
                        c.captures[*cidx] = Some((pos, after_inner));
                    }
                }
                let res = cont(after_inner, c);
                if matches!(res, Ok(None)) {
                    if let Some(cidx) = cap_idx {
                        if *cidx < c.captures.len() {
                            c.captures[*cidx] = prev_cap;
                        }
                    }
                }
                res
            })
        }
        Atom::Lookaround {
            ahead,
            positive,
            alts,
        } => {
            let saved = ctx.captures.clone();
            let matched = if *ahead {
                eval_alts(alts, pos, flags, ctx, &|end_pos, _c| Ok(Some(end_pos)))?.is_some()
            } else {
                let start_lo = pos.saturating_sub(MAX_LOOKBEHIND_BACK);
                let mut hit = false;
                for try_pos in (start_lo..=pos).rev() {
                    if eval_alts(alts, try_pos, flags, ctx, &|end_pos, _c| {
                        Ok(if end_pos == pos { Some(end_pos) } else { None })
                    })?
                    .is_some()
                    {
                        hit = true;
                        break;
                    }
                    ctx.captures = saved.clone();
                }
                hit
            };
            if !*positive {
                ctx.captures = saved.clone();
            }
            if matched == *positive {
                if let Some(end) = cont(pos, ctx)? {
                    return Ok(Some(end));
                }
            }
            ctx.captures = saved;
            Ok(None)
        }
        _ => Ok(None),
    }
}

fn build_char_byte_offsets(text: &str) -> (Vec<char>, Vec<usize>) {
    let mut chars = Vec::with_capacity(text.len());
    let mut offsets = Vec::with_capacity(text.len() + 1);
    for (bidx, ch) in text.char_indices() {
        chars.push(ch);
        offsets.push(bidx);
    }
    offsets.push(text.len());
    (chars, offsets)
}

impl CompiledRegex {
    pub(crate) fn is_match(&self, text: &str) -> Result<bool, ExcelError> {
        let (chars, _) = build_char_byte_offsets(text);
        let mut ctx = ExecCtx {
            chars: &chars,
            captures: vec![None; self.group_count + 1],
            steps: 0,
            depth: 0,
        };
        for start in 0..=chars.len() {
            ctx.captures.fill(None);
            if eval_alts(
                &self.alts,
                start,
                self.base_flags,
                &mut ctx,
                &|end_pos, _c| Ok(Some(end_pos)),
            )?
            .is_some()
            {
                return Ok(true);
            }
        }
        Ok(false)
    }

    pub(crate) fn find_first(&self, text: &str) -> Result<Option<RegexMatch>, ExcelError> {
        let (chars, offsets) = build_char_byte_offsets(text);
        let mut ctx = ExecCtx {
            chars: &chars,
            captures: vec![None; self.group_count + 1],
            steps: 0,
            depth: 0,
        };
        for start in 0..=chars.len() {
            ctx.captures.fill(None);
            if let Some(end) = eval_alts(
                &self.alts,
                start,
                self.base_flags,
                &mut ctx,
                &|end_pos, _c| Ok(Some(end_pos)),
            )? {
                let groups = ctx.captures[1..]
                    .iter()
                    .map(|opt| opt.map(|(s, e)| (offsets[s], offsets[e])))
                    .collect();
                return Ok(Some(RegexMatch {
                    start_byte: offsets[start],
                    end_byte: offsets[end],
                    groups,
                }));
            }
        }
        Ok(None)
    }

    pub(crate) fn find_all(&self, text: &str) -> Result<Vec<RegexMatch>, ExcelError> {
        let (chars, offsets) = build_char_byte_offsets(text);
        let mut ctx = ExecCtx {
            chars: &chars,
            captures: vec![None; self.group_count + 1],
            steps: 0,
            depth: 0,
        };
        let mut out = Vec::new();
        let mut pos = 0usize;
        let mut last_empty_match: Option<usize> = None;
        while pos <= chars.len() {
            ctx.captures.fill(None);
            if let Some(end) = eval_alts(
                &self.alts,
                pos,
                self.base_flags,
                &mut ctx,
                &|end_pos, _c| Ok(Some(end_pos)),
            )? {
                if end == pos && last_empty_match == Some(pos) {
                    pos += 1;
                    continue;
                }
                let groups = ctx.captures[1..]
                    .iter()
                    .map(|opt| opt.map(|(s, e)| (offsets[s], offsets[e])))
                    .collect();
                out.push(RegexMatch {
                    start_byte: offsets[pos],
                    end_byte: offsets[end],
                    groups,
                });
                if end == pos {
                    last_empty_match = Some(pos);
                    pos += 1;
                } else {
                    last_empty_match = None;
                    pos = end;
                }
            } else {
                pos += 1;
            }
        }
        Ok(out)
    }
}

pub(crate) fn expand_replacement(text: &str, m: &RegexMatch, replacement: &str) -> String {
    let mut out = String::with_capacity(replacement.len());
    let chars: Vec<char> = replacement.chars().collect();
    let mut i = 0usize;
    while i < chars.len() {
        let ch = chars[i];
        if ch == '$' {
            if let Some(&next) = chars.get(i + 1) {
                match next {
                    '$' => {
                        out.push('$');
                        i += 2;
                        continue;
                    }
                    '&' | '0' => {
                        out.push_str(&text[m.start_byte..m.end_byte]);
                        i += 2;
                        continue;
                    }
                    '`' => {
                        out.push_str(&text[..m.start_byte]);
                        i += 2;
                        continue;
                    }
                    '\'' => {
                        out.push_str(&text[m.end_byte..]);
                        i += 2;
                        continue;
                    }
                    '_' => {
                        out.push_str(text);
                        i += 2;
                        continue;
                    }
                    '+' => {
                        if let Some((gs, ge)) = m.groups.iter().rev().flatten().next().copied() {
                            out.push_str(&text[gs..ge]);
                        }
                        i += 2;
                        continue;
                    }
                    '1'..='9' => {
                        let mut g = next.to_digit(10).unwrap_or(1) as usize;
                        let mut consumed = 2usize;
                        if let Some(&d2) = chars.get(i + 2) {
                            if let Some(v2) = d2.to_digit(10) {
                                let cand = g * 10 + v2 as usize;
                                if cand <= m.groups.len() {
                                    g = cand;
                                    consumed = 3;
                                }
                            }
                        }
                        if let Some(Some((gs, ge))) = m.groups.get(g - 1).copied() {
                            out.push_str(&text[gs..ge]);
                        }
                        i += consumed;
                        continue;
                    }
                    '{' => {
                        let mut j = i + 2;
                        let mut digits = String::new();
                        while let Some(&c) = chars.get(j) {
                            if c == '}' {
                                break;
                            }
                            if !c.is_ascii_digit() {
                                digits.clear();
                                break;
                            }
                            digits.push(c);
                            j += 1;
                        }
                        if !digits.is_empty() && chars.get(j) == Some(&'}') {
                            if let Ok(g) = digits.parse::<usize>() {
                                if g == 0 {
                                    out.push_str(&text[m.start_byte..m.end_byte]);
                                } else if let Some(Some((gs, ge))) = m.groups.get(g - 1).copied() {
                                    out.push_str(&text[gs..ge]);
                                }
                                i = j + 1;
                                continue;
                            }
                        }
                    }
                    _ => {}
                }
            }
        }
        out.push(ch);
        i += 1;
    }
    out
}
