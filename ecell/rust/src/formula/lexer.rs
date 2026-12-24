use crate::grid::ExcelError;

use super::FormulaError;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Span {
    pub start: usize,
    pub end: usize,
}

#[derive(Debug, Clone, PartialEq)]
pub enum TokenKind {
    Number { value: f64, is_plain_int: bool },
    StringLit(String),
    Error(ExcelError),
    Ident(String),
    RefIdent(String),
    QuotedIdent(String),
    BracketGroup(String),
    Whitespace,
    Plus,
    Minus,
    Star,
    Slash,
    Caret,
    Percent,
    Amp,
    Eq,
    Ne,
    Lt,
    Le,
    Gt,
    Ge,
    Colon,
    Comma,
    Semicolon,
    Bang,
    At,
    Hash,
    LParen,
    RParen,
    LBrace,
    RBrace,
}

#[derive(Debug, Clone, PartialEq)]
pub struct Token {
    pub kind: TokenKind,
    pub span: Span,
}

/// Tokenizes an Excel formula body (without the leading `=`).
pub fn tokenize(input: &str) -> Result<Vec<Token>, FormulaError> {
    let bytes = input.as_bytes();
    let len = bytes.len();
    let mut i = 0usize;
    let mut tokens = Vec::new();

    while i < len {
        let start = i;
        let b = bytes[i];

        if b.is_ascii_whitespace() {
            while i < len && bytes[i].is_ascii_whitespace() {
                i += 1;
            }
            tokens.push(Token {
                kind: TokenKind::Whitespace,
                span: Span { start, end: i },
            });
            continue;
        }

        match b {
            b'+' => {
                i += 1;
                tokens.push(Token {
                    kind: TokenKind::Plus,
                    span: Span { start, end: i },
                });
            }
            b'-' => {
                i += 1;
                tokens.push(Token {
                    kind: TokenKind::Minus,
                    span: Span { start, end: i },
                });
            }
            b'*' => {
                i += 1;
                tokens.push(Token {
                    kind: TokenKind::Star,
                    span: Span { start, end: i },
                });
            }
            b'/' => {
                i += 1;
                tokens.push(Token {
                    kind: TokenKind::Slash,
                    span: Span { start, end: i },
                });
            }
            b'^' => {
                i += 1;
                tokens.push(Token {
                    kind: TokenKind::Caret,
                    span: Span { start, end: i },
                });
            }
            b'%' => {
                i += 1;
                tokens.push(Token {
                    kind: TokenKind::Percent,
                    span: Span { start, end: i },
                });
            }
            b'&' => {
                i += 1;
                tokens.push(Token {
                    kind: TokenKind::Amp,
                    span: Span { start, end: i },
                });
            }
            b'=' => {
                i += 1;
                tokens.push(Token {
                    kind: TokenKind::Eq,
                    span: Span { start, end: i },
                });
            }
            b':' => {
                i += 1;
                tokens.push(Token {
                    kind: TokenKind::Colon,
                    span: Span { start, end: i },
                });
            }
            b',' => {
                i += 1;
                tokens.push(Token {
                    kind: TokenKind::Comma,
                    span: Span { start, end: i },
                });
            }
            b';' => {
                i += 1;
                tokens.push(Token {
                    kind: TokenKind::Semicolon,
                    span: Span { start, end: i },
                });
            }
            b'!' => {
                i += 1;
                tokens.push(Token {
                    kind: TokenKind::Bang,
                    span: Span { start, end: i },
                });
            }
            b'@' => {
                i += 1;
                tokens.push(Token {
                    kind: TokenKind::At,
                    span: Span { start, end: i },
                });
            }
            b'(' => {
                i += 1;
                tokens.push(Token {
                    kind: TokenKind::LParen,
                    span: Span { start, end: i },
                });
            }
            b')' => {
                i += 1;
                tokens.push(Token {
                    kind: TokenKind::RParen,
                    span: Span { start, end: i },
                });
            }
            b'{' => {
                i += 1;
                tokens.push(Token {
                    kind: TokenKind::LBrace,
                    span: Span { start, end: i },
                });
            }
            b'}' => {
                i += 1;
                tokens.push(Token {
                    kind: TokenKind::RBrace,
                    span: Span { start, end: i },
                });
            }
            b'[' => {
                i += 1;
                let inner_start = i;
                let mut depth = 1usize;
                let mut inner_end = i;
                while i < len {
                    let byte = bytes[i];
                    if byte == b'\'' {
                        if i + 1 < len && matches!(bytes[i + 1], b'\'' | b'#' | b'[' | b']' | b'@')
                        {
                            i += 2;
                        } else {
                            i += 1;
                        }
                        continue;
                    }
                    let Some(ch) = input[i..].chars().next() else {
                        break;
                    };
                    if ch == '[' {
                        depth += 1;
                    } else if ch == ']' {
                        depth -= 1;
                        if depth == 0 {
                            inner_end = i;
                            i += 1;
                            break;
                        }
                    }
                    i += ch.len_utf8();
                }
                if depth != 0 {
                    return Err(FormulaError::UnterminatedBracket);
                }
                tokens.push(Token {
                    kind: TokenKind::BracketGroup(input[inner_start..inner_end].to_string()),
                    span: Span { start, end: i },
                });
            }
            b'<' => {
                i += 1;
                if i < len && bytes[i] == b'>' {
                    i += 1;
                    tokens.push(Token {
                        kind: TokenKind::Ne,
                        span: Span { start, end: i },
                    });
                } else if i < len && bytes[i] == b'=' {
                    i += 1;
                    tokens.push(Token {
                        kind: TokenKind::Le,
                        span: Span { start, end: i },
                    });
                } else {
                    tokens.push(Token {
                        kind: TokenKind::Lt,
                        span: Span { start, end: i },
                    });
                }
            }
            b'>' => {
                i += 1;
                if i < len && bytes[i] == b'=' {
                    i += 1;
                    tokens.push(Token {
                        kind: TokenKind::Ge,
                        span: Span { start, end: i },
                    });
                } else {
                    tokens.push(Token {
                        kind: TokenKind::Gt,
                        span: Span { start, end: i },
                    });
                }
            }
            b'"' => {
                i += 1;
                let mut text = String::new();
                let mut closed = false;
                while i < len {
                    let Some(ch) = input[i..].chars().next() else {
                        break;
                    };
                    if ch == '"' {
                        if i + 1 < len && bytes[i + 1] == b'"' {
                            text.push('"');
                            i += 2;
                        } else {
                            i += 1;
                            closed = true;
                            break;
                        }
                    } else {
                        text.push(ch);
                        i += ch.len_utf8();
                    }
                }
                if !closed {
                    return Err(FormulaError::UnterminatedString);
                }
                tokens.push(Token {
                    kind: TokenKind::StringLit(text),
                    span: Span { start, end: i },
                });
            }
            b'\'' => {
                i += 1;
                let mut name = String::new();
                let mut closed = false;
                while i < len {
                    let Some(ch) = input[i..].chars().next() else {
                        break;
                    };
                    if ch == '\'' {
                        if i + 1 < len && bytes[i + 1] == b'\'' {
                            name.push('\'');
                            i += 2;
                        } else {
                            i += 1;
                            closed = true;
                            break;
                        }
                    } else {
                        name.push(ch);
                        i += ch.len_utf8();
                    }
                }
                if !closed || name.is_empty() {
                    return Err(FormulaError::UnterminatedSheetQuote);
                }
                tokens.push(Token {
                    kind: TokenKind::QuotedIdent(name),
                    span: Span { start, end: i },
                });
            }
            b'#' => {
                if let Some(err) = try_scan_error_literal(input, &mut i) {
                    tokens.push(Token {
                        kind: TokenKind::Error(err),
                        span: Span { start, end: i },
                    });
                } else if i + 1 < len && bytes[i + 1].is_ascii_alphabetic() {
                    return Err(FormulaError::InvalidErrorLiteral(
                        input[i..].chars().take(12).collect(),
                    ));
                } else {
                    i += 1;
                    tokens.push(Token {
                        kind: TokenKind::Hash,
                        span: Span { start, end: i },
                    });
                }
            }
            b'$' => {
                i += 1;
                while i < len && bytes[i].is_ascii_alphabetic() {
                    i += 1;
                }
                if i < len && bytes[i] == b'$' {
                    i += 1;
                }
                while i < len && bytes[i].is_ascii_digit() {
                    i += 1;
                }
                let raw = &input[start..i];
                if raw == "$" {
                    return Err(FormulaError::UnexpectedChar('$'));
                }
                tokens.push(Token {
                    kind: TokenKind::RefIdent(raw.to_string()),
                    span: Span { start, end: i },
                });
            }
            b'0'..=b'9' | b'.' => {
                let num_tok = scan_number(input, &mut i)?;
                tokens.push(Token {
                    kind: num_tok,
                    span: Span { start, end: i },
                });
            }
            _ => {
                let Some(first_ch) = input[i..].chars().next() else {
                    break;
                };
                if is_ident_start(first_ch) {
                    i += first_ch.len_utf8();
                    let mut saw_dollar = false;
                    while i < len {
                        let Some(ch) = input[i..].chars().next() else {
                            break;
                        };
                        if is_ident_continue(ch) {
                            i += ch.len_utf8();
                        } else if ch == '$' && !saw_dollar {
                            // Handle mixed absolute row refs like `A$1` or `XFD$1048576`
                            let after = i + 1;
                            if after < len && bytes[after].is_ascii_digit() {
                                saw_dollar = true;
                                i = after;
                                while i < len && bytes[i].is_ascii_digit() {
                                    i += 1;
                                }
                            }
                            break;
                        } else {
                            break;
                        }
                    }
                    let raw = &input[start..i];
                    let kind = if saw_dollar {
                        TokenKind::RefIdent(raw.to_string())
                    } else {
                        TokenKind::Ident(raw.to_string())
                    };
                    tokens.push(Token {
                        kind,
                        span: Span { start, end: i },
                    });
                } else {
                    return Err(FormulaError::UnexpectedChar(first_ch));
                }
            }
        }
    }

    Ok(tokens)
}

// P46-T02 (`EXCEL.EXE 20468` `IsIdentChar` `0x00822608`,
// `ev_2b1ac67733b88bf6c8192a293a0a1fe811410260cec3431d06529e78fdbc5b22`):
// `'\\'` (`0x5c`) is valid at both identifier start (`dl=1`) and continuation (`dl=0`).
fn is_ident_start(ch: char) -> bool {
    ch.is_alphabetic() || ch == '_' || ch == '\\'
}

fn is_ident_continue(ch: char) -> bool {
    ch.is_alphanumeric() || ch == '_' || ch == '.' || ch == '?' || ch == '\\'
}

fn try_scan_error_literal(input: &str, i: &mut usize) -> Option<ExcelError> {
    let rest = &input[*i..];
    const LITERALS: [(&str, ExcelError); 7] = [
        ("#NULL!", ExcelError::Null),
        ("#DIV/0!", ExcelError::Div0),
        ("#VALUE!", ExcelError::Value),
        ("#REF!", ExcelError::Ref),
        ("#NAME?", ExcelError::Name),
        ("#NUM!", ExcelError::Num),
        ("#N/A", ExcelError::Na),
    ];

    for (lit, err) in LITERALS {
        if rest.is_char_boundary(lit.len()) && rest[..lit.len()].eq_ignore_ascii_case(lit) {
            *i += lit.len();
            return Some(err);
        }
    }
    None
}

fn scan_number(input: &str, i: &mut usize) -> Result<TokenKind, FormulaError> {
    let bytes = input.as_bytes();
    let len = bytes.len();
    let start = *i;
    let mut has_dot = false;
    let mut has_exp = false;
    let mut has_digit = false;

    while *i < len && bytes[*i].is_ascii_digit() {
        has_digit = true;
        *i += 1;
    }

    if *i < len && bytes[*i] == b'.' {
        has_dot = true;
        *i += 1;
        while *i < len && bytes[*i].is_ascii_digit() {
            has_digit = true;
            *i += 1;
        }
    }

    if !has_digit {
        return Err(FormulaError::InvalidNumber(input[start..*i].to_string()));
    }

    if *i < len && (bytes[*i] == b'e' || bytes[*i] == b'E') {
        let mut exp_pos = *i + 1;
        if exp_pos < len && (bytes[exp_pos] == b'+' || bytes[exp_pos] == b'-') {
            exp_pos += 1;
        }
        if exp_pos < len && bytes[exp_pos].is_ascii_digit() {
            has_exp = true;
            *i = exp_pos;
            while *i < len && bytes[*i].is_ascii_digit() {
                *i += 1;
            }
        }
    }

    let raw = &input[start..*i];
    let value: f64 = super::excel_formula_xll_calc::excel_parse_numeric_literal_15(raw)
        .ok_or_else(|| FormulaError::InvalidNumber(raw.to_string()))?;
    Ok(TokenKind::Number {
        value,
        is_plain_int: !has_dot && !has_exp,
    })
}
