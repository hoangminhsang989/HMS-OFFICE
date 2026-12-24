use super::FormatError;

#[derive(Debug, Clone, Copy, PartialEq)]
pub enum ConditionOp {
    Lt,
    Le,
    Gt,
    Ge,
    Eq,
    Ne,
}

#[derive(Debug, Clone, Copy, PartialEq)]
pub struct Condition {
    pub op: ConditionOp,
    pub value: f64,
}

impl Condition {
    pub fn matches(&self, n: f64) -> bool {
        match self.op {
            ConditionOp::Lt => n < self.value,
            ConditionOp::Le => n <= self.value,
            ConditionOp::Gt => n > self.value,
            ConditionOp::Ge => n >= self.value,
            ConditionOp::Eq => n == self.value,
            ConditionOp::Ne => n != self.value,
        }
    }
}

#[derive(Debug, Clone, PartialEq)]
pub enum FormatToken {
    General,
    TextAt,
    Literal(String),
    QuotedLiteral(String),
    SkipWidth(char),
    FillRepeat(u16),
    DigitZero,
    DigitHash,
    DigitQuestion,
    DecimalPoint,
    GroupingOrScaleComma,
    Percent,
    Exponent {
        exp_char: char,
        always_plus: bool,
    },
    Slash,
    DateYear {
        digits: usize,
    },
    DateBuddhistYear {
        digits: usize,
    },
    DateEraYear {
        digits: usize,
    },
    DateEra {
        count: usize,
    },
    DateMonthOrMin {
        count: usize,
    },
    DateDay {
        count: usize,
    },
    DateHour {
        digits: usize,
    },
    DateSecond {
        digits: usize,
    },
    ElapsedHours {
        digits: usize,
    },
    ElapsedMinutes {
        digits: usize,
    },
    ElapsedSeconds {
        digits: usize,
    },
    AmPm {
        text: String,
    },
    /// P49-T11 (`EXCEL.EXE 20468` `0x0061534f`, `0x006155c2`,
    /// `ev_058f21dac42bd37cd7877eeaa154477eaa9c9e63ead395e1e572c58392058285`):
    /// zero-width marker for `[$-XXXX]` / `[$curr-XXXX]` (`0x5e`) that occupies a positional
    /// `D`-slot in `CELL("format")` DateTime classification identically to `B1` (`0x30`).
    LocaleSlot,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum SectionKind {
    General,
    Number,
    DateTime,
    TextOnly,
    Empty,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum CalendarPrefix {
    GregorianB1,
    HijriB2,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum SystemDateTimeKind {
    LongDate,
    Time,
}

#[derive(Debug, Clone, PartialEq)]
pub struct FormatSection {
    pub color_rgb: Option<u32>,
    pub condition: Option<Condition>,
    pub calendar_prefix: Option<CalendarPrefix>,
    pub post_locale_b_digit: Option<u8>,
    pub system_datetime: Option<SystemDateTimeKind>,
    pub locale_id: Option<u32>,
    pub dbnum: Option<u8>,
    pub has_bracket_tag: bool,
    pub has_lotus_currency: bool,
    pub has_lotus_open_paren: bool,
    pub compiled_lit_bytes: usize,
    pub tokens: Vec<FormatToken>,
    pub kind: SectionKind,
}

#[derive(Debug, Clone, PartialEq)]
pub struct ParsedFormat {
    pub sections: Vec<FormatSection>,
}

/// Exact 342-codepoint (160-range) BMP non-ASCII token-folding table extracted from Win32
/// `CompareStringW(0x0409, NORM_IGNORECASE | NORM_IGNORENONSPACE)` (`EXCEL.EXE 0x02c8d0c4`,
/// `0x00bab89d..=0x00bab99c`, `ev_1ff3084c48c0b3a7f7ffa762272a96bb41ae54f4ef4dca99d8a7c3825a021c1d`,
/// `ev_4b55db0acf5fd82986b0e6bd23c7d84294f353c026e381421cc5dc06a6890993`).
const FORMAT_NON_ASCII_TOKEN_FOLD: &[(u16, u16, u8)] = &[
    (0x00C8, 0x00CB, b'E'),
    (0x00D0, 0x00D0, b'D'),
    (0x00D1, 0x00D1, b'N'),
    (0x00DD, 0x00DD, b'Y'),
    (0x00E8, 0x00EB, b'E'),
    (0x00F0, 0x00F0, b'D'),
    (0x00F1, 0x00F1, b'N'),
    (0x00FD, 0x00FD, b'Y'),
    (0x00FF, 0x00FF, b'Y'),
    (0x010E, 0x0111, b'D'),
    (0x0112, 0x011B, b'E'),
    (0x011C, 0x0123, b'G'),
    (0x0124, 0x0127, b'H'),
    (0x0143, 0x0149, b'N'),
    (0x015A, 0x0161, b'S'),
    (0x0176, 0x0178, b'Y'),
    (0x0180, 0x0185, b'B'),
    (0x018A, 0x018D, b'D'),
    (0x018E, 0x018F, b'E'),
    (0x0193, 0x0194, b'G'),
    (0x019C, 0x019C, b'M'),
    (0x019D, 0x019E, b'N'),
    (0x01A7, 0x01AA, b'S'),
    (0x01B3, 0x01B4, b'Y'),
    (0x01DD, 0x01DD, b'E'),
    (0x01E4, 0x01E7, b'G'),
    (0x01F4, 0x01F5, b'G'),
    (0x01F8, 0x01F9, b'N'),
    (0x0204, 0x0207, b'E'),
    (0x0218, 0x0219, b'S'),
    (0x021E, 0x021F, b'H'),
    (0x0220, 0x0220, b'N'),
    (0x0228, 0x0229, b'E'),
    (0x0232, 0x0233, b'Y'),
    (0x023F, 0x023F, b'S'),
    (0x0243, 0x0243, b'B'),
    (0x0246, 0x0247, b'E'),
    (0x024E, 0x024F, b'Y'),
    (0x0253, 0x0253, b'B'),
    (0x0257, 0x0257, b'D'),
    (0x0258, 0x025A, b'E'),
    (0x0260, 0x0261, b'G'),
    (0x0263, 0x0264, b'G'),
    (0x0265, 0x0266, b'H'),
    (0x026F, 0x0271, b'M'),
    (0x0272, 0x0273, b'N'),
    (0x0282, 0x0283, b'S'),
    (0x0285, 0x0286, b'S'),
    (0x028E, 0x028E, b'Y'),
    (0x02A4, 0x02A4, b'D'),
    (0x02B0, 0x02B1, b'H'),
    (0x02B8, 0x02B8, b'Y'),
    (0x02E0, 0x02E0, b'G'),
    (0x02E2, 0x02E2, b'S'),
    (0x0364, 0x0364, b'E'),
    (0x0369, 0x0369, b'D'),
    (0x036A, 0x036A, b'H'),
    (0x036B, 0x036B, b'M'),
    (0x1D1F, 0x1D1F, b'M'),
    (0x1D2E, 0x1D2F, b'B'),
    (0x1D30, 0x1D30, b'D'),
    (0x1D31, 0x1D32, b'E'),
    (0x1D33, 0x1D33, b'G'),
    (0x1D34, 0x1D34, b'H'),
    (0x1D39, 0x1D39, b'M'),
    (0x1D3A, 0x1D3B, b'N'),
    (0x1D47, 0x1D47, b'B'),
    (0x1D48, 0x1D48, b'D'),
    (0x1D49, 0x1D4A, b'E'),
    (0x1D4D, 0x1D4D, b'G'),
    (0x1D50, 0x1D50, b'M'),
    (0x1D5A, 0x1D5A, b'M'),
    (0x1D6C, 0x1D6C, b'B'),
    (0x1D6D, 0x1D6D, b'D'),
    (0x1D6F, 0x1D6F, b'M'),
    (0x1D70, 0x1D70, b'N'),
    (0x1D74, 0x1D74, b'S'),
    (0x1D77, 0x1D77, b'G'),
    (0x1D80, 0x1D80, b'B'),
    (0x1D81, 0x1D81, b'D'),
    (0x1D83, 0x1D83, b'G'),
    (0x1D86, 0x1D86, b'M'),
    (0x1D87, 0x1D87, b'N'),
    (0x1D8A, 0x1D8B, b'S'),
    (0x1D91, 0x1D91, b'D'),
    (0x1D92, 0x1D92, b'E'),
    (0x1D95, 0x1D95, b'E'),
    (0x1D98, 0x1D98, b'S'),
    (0x1D9E, 0x1D9E, b'D'),
    (0x1DA2, 0x1DA2, b'G'),
    (0x1DA3, 0x1DA3, b'H'),
    (0x1DAC, 0x1DAD, b'M'),
    (0x1DAE, 0x1DAF, b'N'),
    (0x1DB3, 0x1DB4, b'S'),
    (0x1DD8, 0x1DD9, b'D'),
    (0x1DDA, 0x1DDA, b'G'),
    (0x1DE0, 0x1DE0, b'N'),
    (0x1DE4, 0x1DE4, b'S'),
    (0x1E02, 0x1E07, b'B'),
    (0x1E0A, 0x1E13, b'D'),
    (0x1E14, 0x1E1D, b'E'),
    (0x1E20, 0x1E21, b'G'),
    (0x1E22, 0x1E2B, b'H'),
    (0x1E3E, 0x1E43, b'M'),
    (0x1E44, 0x1E4B, b'N'),
    (0x1E60, 0x1E69, b'S'),
    (0x1E8E, 0x1E8F, b'Y'),
    (0x1E96, 0x1E96, b'H'),
    (0x1E99, 0x1E99, b'Y'),
    (0x1EB8, 0x1EC7, b'E'),
    (0x1EF2, 0x1EF9, b'Y'),
    (0x1EFE, 0x1EFF, b'Y'),
    (0x210A, 0x210A, b'G'),
    (0x210B, 0x210F, b'H'),
    (0x2115, 0x2115, b'N'),
    (0x212C, 0x212C, b'B'),
    (0x212E, 0x2130, b'E'),
    (0x2133, 0x2133, b'M'),
    (0x2140, 0x2140, b'E'),
    (0x2141, 0x2141, b'G'),
    (0x2144, 0x2144, b'Y'),
    (0x2145, 0x2146, b'D'),
    (0x2147, 0x2147, b'E'),
    (0x249D, 0x249D, b'B'),
    (0x249F, 0x249F, b'D'),
    (0x24A0, 0x24A0, b'E'),
    (0x24A2, 0x24A2, b'G'),
    (0x24A3, 0x24A3, b'H'),
    (0x24A8, 0x24A8, b'M'),
    (0x24A9, 0x24A9, b'N'),
    (0x24AE, 0x24AE, b'S'),
    (0x24B4, 0x24B4, b'Y'),
    (0x24B7, 0x24B7, b'B'),
    (0x24B9, 0x24B9, b'D'),
    (0x24BA, 0x24BA, b'E'),
    (0x24BC, 0x24BC, b'G'),
    (0x24BD, 0x24BD, b'H'),
    (0x24C2, 0x24C2, b'M'),
    (0x24C3, 0x24C3, b'N'),
    (0x24C8, 0x24C8, b'S'),
    (0x24CE, 0x24CE, b'Y'),
    (0x24D1, 0x24D1, b'B'),
    (0x24D3, 0x24D3, b'D'),
    (0x24D4, 0x24D4, b'E'),
    (0x24D6, 0x24D6, b'G'),
    (0x24D7, 0x24D7, b'H'),
    (0x24DC, 0x24DC, b'M'),
    (0x24DD, 0x24DD, b'N'),
    (0x24E2, 0x24E2, b'S'),
    (0x24E8, 0x24E8, b'Y'),
    (0x2C67, 0x2C68, b'H'),
    (0x2C6E, 0x2C6E, b'M'),
    (0x2C78, 0x2C78, b'E'),
    (0x2C7E, 0x2C7E, b'S'),
    (0xA773, 0xA773, b'M'),
    (0xA779, 0xA77A, b'D'),
    (0xA77E, 0xA77F, b'G'),
    (0xA7A0, 0xA7A1, b'G'),
    (0xA7A4, 0xA7A5, b'N'),
    (0xA7FD, 0xA7FD, b'M'),
];

#[inline]
fn fold_non_ascii_format_token(ch: char) -> Option<u8> {
    let cp = ch as u32;
    if !(0x0080..=0xFFFF).contains(&cp) {
        return None;
    }
    let u = cp as u16;
    FORMAT_NON_ASCII_TOKEN_FOLD
        .binary_search_by(|&(lo, hi, _)| {
            if u < lo {
                std::cmp::Ordering::Greater
            } else if u > hi {
                std::cmp::Ordering::Less
            } else {
                std::cmp::Ordering::Equal
            }
        })
        .ok()
        .map(|idx| FORMAT_NON_ASCII_TOKEN_FOLD[idx].2)
}

#[inline]
fn match_b_calendar_prefix(slice: &str) -> Option<(usize, u8)> {
    let ch = slice.chars().next()?;
    let is_b = matches!(ch, 'B' | 'b') || fold_non_ascii_format_token(ch) == Some(b'B');
    if !is_b {
        return None;
    }
    let ch_len = ch.len_utf8();
    let d = *slice.as_bytes().get(ch_len)?;
    if matches!(d, b'1' | b'2') {
        Some((ch_len + 1, d))
    } else {
        None
    }
}

/// ECMA-376 indexed colors 1..=56 (1-based index -> 0xRRGGBB).
const INDEXED_COLORS: [u32; 56] = [
    0x000000, 0xFFFFFF, 0xFF0000, 0x00FF00, 0x0000FF, 0xFFFF00, 0xFF00FF, 0x00FFFF, 0x800000,
    0x008000, 0x000080, 0x808000, 0x800080, 0x008080, 0xC0C0C0, 0x808080, 0x9999FF, 0x993366,
    0xFFFFCC, 0xCCFFFF, 0x660066, 0xFF8080, 0x0066CC, 0xCCCCFF, 0x000080, 0xFF00FF, 0xFFFF00,
    0x00FFFF, 0x800080, 0x800000, 0x008080, 0x0000FF, 0x00CCFF, 0xCCFFFF, 0xCCFFCC, 0xFFFF99,
    0x99CCFF, 0xFF99CC, 0xCC99FF, 0xFFCC99, 0x3366FF, 0x33CCCC, 0x99CC00, 0xFFCC00, 0xFF9900,
    0xFF6600, 0x666699, 0x969696, 0x003366, 0x339966, 0x003300, 0x333300, 0x993300, 0x993366,
    0x333399, 0x333333,
];

pub fn parse_format(pattern: &str) -> Result<ParsedFormat, FormatError> {
    parse_format_impl(pattern, true)
}

/// P45-T11 (`EXCEL.EXE 20468` `0x0054c5a0` `push 0` -> `0x0055abe2`,
/// `ev_e4a904e16fe091d3087812a7d2c503cdee435a7319868ea62e7ee078a1dc5aee`,
/// `ev_5bde4f4ad7042082ddd9070b331cd08fe7de7b4a924c7f4b2ba54b512a96bd80`):
/// Worksheet `TEXT(value, format_text)` compiles with `allow_english_colors = false`, matching
/// only the host `vi-VN` localized UTF-16 color table (`[Đen]`..`[Lục lam]`, `[Màu1]`..`[Màu56]`).
pub fn parse_format_text_fn(pattern: &str) -> Result<ParsedFormat, FormatError> {
    parse_format_impl(pattern, false)
}

fn parse_format_impl(
    pattern: &str,
    allow_english_colors: bool,
) -> Result<ParsedFormat, FormatError> {
    if pattern.is_empty() {
        return Ok(ParsedFormat {
            sections: vec![FormatSection {
                color_rgb: None,
                condition: None,
                calendar_prefix: None,
                post_locale_b_digit: None,
                system_datetime: None,
                locale_id: None,
                dbnum: None,
                has_bracket_tag: false,
                has_lotus_currency: false,
                has_lotus_open_paren: false,
                compiled_lit_bytes: 0,
                tokens: vec![FormatToken::General],
                kind: SectionKind::General,
            }],
        });
    }

    let raw_sections = split_sections(pattern)?;
    if raw_sections.len() > 4 {
        return Err(FormatError::TooManySections);
    }

    let mut sections = Vec::with_capacity(raw_sections.len());
    for raw in raw_sections {
        sections.push(parse_section(raw, allow_english_colors)?);
    }
    // P51-T11, P57-T05 & P58-T05: Excel stores a single format-wide `[$-F800]`/`[$-F400]` system
    // datetime kind AND a single format-wide `[$-NCCLLLL]` locale/calendar/native-digit tag sourced
    // exclusively from section 0:
    // - If section 0 has no `[$-...]`, any `[$-...]` locale_id on section 1+ is stripped.
    // - If section 0 has `[$-NCCLLLL]`: section 1+ with its own explicit `[$-...]` inherits the
    //   full `sec0_locale` (lang + cal + native nibble); section 1+ without an explicit `[$-...]`
    //   inherits `sec0_locale` with calendar byte stripped only for `{0x04, 0x05, 0x07}` (Taiwan/
    //   Korea/Thai keep section 0's language/month names & native digits with Gregorian year unless
    //   `bbbb` is used), and full `sec0_locale` for `{0x03, 0x06, 0x08, 0x16, 0x17, ...}`.
    let sec0_sys = sections.first().and_then(|s| s.system_datetime);
    let sec0_locale = sections.first().and_then(|s| s.locale_id);
    for sec in sections.iter_mut().skip(1) {
        if sec.system_datetime.is_some() {
            sec.system_datetime = sec0_sys;
            if sec.system_datetime.is_none() {
                sec.kind = classify_section(&sec.tokens);
            }
        }
        let sec_had_explicit_locale = sec.locale_id.is_some();
        sec.locale_id = match sec0_locale {
            None => None,
            Some(l0) => {
                let cal0 = (l0 >> 16) & 0xFF;
                if !sec_had_explicit_locale && matches!(cal0, 0x04 | 0x05 | 0x07) {
                    Some(l0 & !0x00FF_0000)
                } else {
                    Some(l0)
                }
            }
        };
    }
    // Excel rejects `@` (text placeholder) in any non-final section of a multi-section format.
    if sections.len() >= 2
        && sections[..sections.len() - 1]
            .iter()
            .any(|s| s.tokens.iter().any(|t| matches!(t, FormatToken::TextAt)))
    {
        return Err(FormatError::InvalidValue);
    }
    // P28-T22: Excel permits conditions only on sections 0 and 1 (never section 2 or 3).
    if sections.iter().skip(2).any(|s| s.condition.is_some()) {
        return Err(FormatError::InvalidValue);
    }
    // P28-T21 & P95-T01: Section 3 (4th section) is strictly a text section and rejects
    // numeric/datetime placeholders (`0`, `#`, `?`, `.`, `%`, `E+`/`E-`, date/time/elapsed tokens)
    // AND unquoted bare ASCII digits `1..=9` (`3_a4;5_b6;7_c8;9_d1`, `a;b;c;9`, `a;b;c;3,4`).
    if let Some(sec4) = sections.get(3) {
        if sec4.tokens.iter().any(|t| {
            matches!(
                t,
                FormatToken::DigitZero
                    | FormatToken::DigitHash
                    | FormatToken::DigitQuestion
                    | FormatToken::DecimalPoint
                    | FormatToken::Percent
                    | FormatToken::Exponent { .. }
                    | FormatToken::DateYear { .. }
                    | FormatToken::DateBuddhistYear { .. }
                    | FormatToken::DateEraYear { .. }
                    | FormatToken::DateEra { .. }
                    | FormatToken::DateMonthOrMin { .. }
                    | FormatToken::DateDay { .. }
                    | FormatToken::DateHour { .. }
                    | FormatToken::DateSecond { .. }
                    | FormatToken::ElapsedHours { .. }
                    | FormatToken::ElapsedMinutes { .. }
                    | FormatToken::ElapsedSeconds { .. }
                    | FormatToken::AmPm { .. }
            ) || matches!(t, FormatToken::Literal(s) if s.bytes().any(|b| (b'1'..=b'9').contains(&b)))
        }) {
            return Err(FormatError::InvalidValue);
        }
    }
    Ok(ParsedFormat { sections })
}

fn split_sections(pattern: &str) -> Result<Vec<&str>, FormatError> {
    let mut sections = Vec::new();
    let bytes = pattern.as_bytes();
    let mut i = 0usize;
    let mut start = 0usize;

    while i < bytes.len() {
        match bytes[i] {
            b'"' => {
                i += 1;
                while i < bytes.len() && bytes[i] != b'"' {
                    let ch_len = pattern[i..].chars().next().map(char::len_utf8).unwrap_or(1);
                    i += ch_len;
                }
                if i >= bytes.len() {
                    return Err(FormatError::UnterminatedQuote);
                }
                i += 1;
            }
            b'\\' | b'_' | b'*' => {
                i += 1;
                if i >= bytes.len() {
                    return Err(FormatError::DanglingEscape);
                }
                let ch_len = pattern[i..].chars().next().map(char::len_utf8).unwrap_or(1);
                i += ch_len;
            }
            b'[' => {
                i += 1;
                while i < bytes.len() && bytes[i] != b']' {
                    let ch_len = pattern[i..].chars().next().map(char::len_utf8).unwrap_or(1);
                    i += ch_len;
                }
                if i >= bytes.len() {
                    return Err(FormatError::UnterminatedBracket);
                }
                i += 1;
            }
            b';' => {
                sections.push(&pattern[start..i]);
                i += 1;
                start = i;
            }
            _ => {
                let ch_len = pattern[i..].chars().next().map(char::len_utf8).unwrap_or(1);
                i += ch_len;
            }
        }
    }

    sections.push(&pattern[start..]);
    Ok(sections)
}

fn parse_section(raw: &str, allow_english_colors: bool) -> Result<FormatSection, FormatError> {
    if raw.is_empty() {
        return Ok(FormatSection {
            color_rgb: None,
            condition: None,
            calendar_prefix: None,
            post_locale_b_digit: None,
            system_datetime: None,
            locale_id: None,
            dbnum: None,
            has_bracket_tag: false,
            has_lotus_currency: false,
            has_lotus_open_paren: false,
            compiled_lit_bytes: 0,
            tokens: Vec::new(),
            kind: SectionKind::Empty,
        });
    }

    let mut color_rgb: Option<u32> = None;
    let mut condition: Option<Condition> = None;
    let mut calendar_prefix: Option<CalendarPrefix> = None;
    let mut post_locale_b_digit: Option<u8> = None;
    let mut system_datetime: Option<SystemDateTimeKind> = None;
    let mut locale_id: Option<u32> = None;
    let mut dbnum: Option<u8> = None;
    let mut has_bracket_tag = false;
    let mut has_lotus_currency = false;
    let mut has_lotus_open_paren = false;
    let mut compiled_lit_bytes = 0usize;
    let mut seen_locale_tag = false;
    let mut seen_non_locale_token = false;
    let mut seen_post_locale_b_prefix = false;
    let mut last_tok_unquoted_ascii_alpha = false;
    let mut tokens: Vec<FormatToken> = Vec::new();

    let bytes = raw.as_bytes();
    let mut i = 0usize;

    while i < bytes.len() {
        let b = bytes[i];
        // P37-T07 + P38-T07 + P40-T08: Leading case-insensitive `B1` (Gregorian) / `B2` (Hijri)
        // calendar prefix (including non-ASCII `CompareStringW`-folded `B` such as `ƀ2`;
        // `EXCEL.EXE 0x007aa150..0x007aa20a`,
        // `ev_23923904a30091f05b91c0f6030253bbac17c7a52005754828e10cf6f78dccd2`).
        // Before any `[$-...]` locale/currency tag it activates `B1`/`B2` calendar mode; when
        // placed immediately after `[$-...]`/`[$USD-409]`, Excel consumes `B1`/`B2` as a no-op
        // for display while recording its Lotus date-unit slot (`0x00615101`, `P48-T13`).
        if !seen_non_locale_token
            && color_rgb.is_none()
            && calendar_prefix.is_none()
            && !seen_post_locale_b_prefix
        {
            if let Some((step, digit)) = match_b_calendar_prefix(&raw[i..]) {
                // P39-T07: Consume any contiguous identical `B1+` or `B2+` prefix run (including
                // after `[$-409]` or `[>0]`), while leaving mixed `B1B2`/`B2B1` or non-adjacent
                // `B2[>0]B2`/`B2 B2` to fail with `#VALUE!`.
                i += step;
                while let Some((next_step, next_d)) = match_b_calendar_prefix(&raw[i..]) {
                    if next_d != digit {
                        break;
                    }
                    i += next_step;
                }
                if seen_locale_tag {
                    seen_post_locale_b_prefix = true;
                    post_locale_b_digit = Some(digit);
                } else {
                    calendar_prefix = Some(if digit == b'1' {
                        CalendarPrefix::GregorianB1
                    } else {
                        CalendarPrefix::HijriB2
                    });
                }
                last_tok_unquoted_ascii_alpha = false;
                continue;
            }
        }
        match b {
            b'"' => {
                i += 1;
                let str_start = i;
                while i < bytes.len() && bytes[i] != b'"' {
                    let ch_len = raw[i..].chars().next().map(char::len_utf8).unwrap_or(1);
                    i += ch_len;
                }
                if i >= bytes.len() {
                    return Err(FormatError::UnterminatedQuote);
                }
                let lit = &raw[str_start..i];
                // P45-T06, P52-T08 & P75-T05 (`0x00624dc7`, `0x008448fb`): exact quoted `"$"` sets
                // the Lotus currency flag (`"\"$\"#,##0.00"` -> `"C2"`), whereas padded
                // `"\"$ \"#,##0.00"` -> `",2"` and `"\"(\"0.00"` -> `"F2"`. Preserve empty quoted
                // literals `""` so `#"",?/8` retains a non-comma separator before `,?/8`.
                if lit == "$" {
                    has_lotus_currency = true;
                }
                // P78-T01a & P79-T01b: Excel 16 compiled format bytecode encodes each `"..."`
                // segment as `2 + 2 * utf16_len` bytes, and each `\x` / `_x` / `*x` / bare literal
                // UTF-16 code unit as `3` bytes.
                compiled_lit_bytes =
                    compiled_lit_bytes.saturating_add(2 + 2 * lit.encode_utf16().count());
                push_quoted_literal(&mut tokens, lit);
                seen_non_locale_token = true;
                last_tok_unquoted_ascii_alpha = false;
                i += 1;
            }
            b'\\' => {
                i += 1;
                let ch = raw[i..].chars().next().ok_or(FormatError::DanglingEscape)?;
                // P45-T06 & P45-T07 (`0x00624dc7`, `0x008448fb`): `\(` sets the Lotus open-paren
                // flag (`"\\(0.00"` -> `"F2()"`, `1`), whereas `\$` does NOT set currency (`",2"`).
                if ch == '(' {
                    has_lotus_open_paren = true;
                }
                compiled_lit_bytes = compiled_lit_bytes.saturating_add(3 * ch.len_utf16());
                let mut buf = [0u8; 4];
                push_quoted_literal(&mut tokens, ch.encode_utf8(&mut buf));
                seen_non_locale_token = true;
                last_tok_unquoted_ascii_alpha = false;
                i += ch.len_utf8();
            }
            b'_' => {
                i += 1;
                let ch = raw[i..].chars().next().ok_or(FormatError::DanglingEscape)?;
                // P80-T01a: Excel 16 `_` consumes a single UTF-16 code unit; for a non-BMP
                // surrogate pair, emit the trailing low surrogate as a literal code unit.
                let mut u16_buf = [0u16; 2];
                let units = ch.encode_utf16(&mut u16_buf);
                compiled_lit_bytes = compiled_lit_bytes.saturating_add(3);
                if units.len() == 2 {
                    tokens.push(FormatToken::SkipWidth(' '));
                    let lo =
                        crate::formula::excel_formula_xll_calc::excel_utf16_to_str(&[units[1]]);
                    compiled_lit_bytes = compiled_lit_bytes.saturating_add(3);
                    push_quoted_literal(&mut tokens, &lo);
                } else {
                    tokens.push(FormatToken::SkipWidth(ch));
                }
                seen_non_locale_token = true;
                last_tok_unquoted_ascii_alpha = false;
                i += ch.len_utf8();
            }
            b'*' => {
                i += 1;
                let ch = raw[i..].chars().next().ok_or(FormatError::DanglingEscape)?;
                // P80-T01a & P81-T01a: Excel 16 `*` consumes a single UTF-16 code unit; for a
                // non-BMP surrogate pair, store the high surrogate unit for fill repeat and leave
                // the trailing low surrogate as a literal code unit.
                let mut u16_buf = [0u16; 2];
                let units = ch.encode_utf16(&mut u16_buf);
                compiled_lit_bytes = compiled_lit_bytes.saturating_add(3);
                if units.len() == 2 {
                    tokens.push(FormatToken::FillRepeat(units[0]));
                    let lo =
                        crate::formula::excel_formula_xll_calc::excel_utf16_to_str(&[units[1]]);
                    compiled_lit_bytes = compiled_lit_bytes.saturating_add(3);
                    push_quoted_literal(&mut tokens, &lo);
                } else {
                    tokens.push(FormatToken::FillRepeat(units[0]));
                }
                seen_non_locale_token = true;
                last_tok_unquoted_ascii_alpha = false;
                i += ch.len_utf8();
            }
            b'[' => {
                has_bracket_tag = true;
                i += 1;
                let inner_start = i;
                while i < bytes.len() && bytes[i] != b']' {
                    let ch_len = raw[i..].chars().next().map(char::len_utf8).unwrap_or(1);
                    i += ch_len;
                }
                if i >= bytes.len() {
                    return Err(FormatError::UnterminatedBracket);
                }
                let inner = &raw[inner_start..i];
                i += 1;
                let had_color = color_rgb.is_some();
                let mut tag_state = BracketTagState {
                    color_rgb: &mut color_rgb,
                    condition: &mut condition,
                    system_datetime: &mut system_datetime,
                    locale_id: &mut locale_id,
                    dbnum: &mut dbnum,
                    tokens: &mut tokens,
                };
                let tag_kind = handle_bracket_tag(inner, allow_english_colors, &mut tag_state)?;
                match tag_kind {
                    // P40-T08, P97-T01 & P98-T02: Reject duplicate `[Color]` or `[Color]` placed
                    // after `B1`/`B2`, while allowing canonical single `[Color]`/`[ColorN]` after
                    // numeric/literal tokens or `[$-...]` locale tags (`0[Red]`, `[$-0409]0[Red]`,
                    // `[$-0411]0[Green]`, `0[$-0411][Green]`).
                    BracketTagKind::Color => {
                        if had_color || calendar_prefix.is_some() || seen_post_locale_b_prefix {
                            return Err(FormatError::InvalidValue);
                        }
                    }
                    // P40-T08: At most one `[$-...]` locale/currency tag per format section.
                    BracketTagKind::LocaleOrCurrency => {
                        if seen_locale_tag {
                            return Err(FormatError::InvalidValue);
                        }
                        seen_locale_tag = true;
                    }
                    BracketTagKind::ElapsedToken => seen_non_locale_token = true,
                    BracketTagKind::Meta => {}
                }
                last_tok_unquoted_ascii_alpha = false;
            }
            b'@' => {
                tokens.push(FormatToken::TextAt);
                seen_non_locale_token = true;
                last_tok_unquoted_ascii_alpha = false;
                i += 1;
            }
            b'0' => {
                tokens.push(FormatToken::DigitZero);
                seen_non_locale_token = true;
                last_tok_unquoted_ascii_alpha = false;
                i += 1;
            }
            b'#' => {
                tokens.push(FormatToken::DigitHash);
                seen_non_locale_token = true;
                last_tok_unquoted_ascii_alpha = false;
                i += 1;
            }
            b'?' => {
                tokens.push(FormatToken::DigitQuestion);
                seen_non_locale_token = true;
                last_tok_unquoted_ascii_alpha = false;
                i += 1;
            }
            b'.' => {
                tokens.push(FormatToken::DecimalPoint);
                seen_non_locale_token = true;
                last_tok_unquoted_ascii_alpha = false;
                i += 1;
            }
            b',' => {
                tokens.push(FormatToken::GroupingOrScaleComma);
                seen_non_locale_token = true;
                last_tok_unquoted_ascii_alpha = false;
                i += 1;
            }
            b'%' => {
                tokens.push(FormatToken::Percent);
                seen_non_locale_token = true;
                last_tok_unquoted_ascii_alpha = false;
                i += 1;
            }
            b'/' => {
                tokens.push(FormatToken::Slash);
                seen_non_locale_token = true;
                last_tok_unquoted_ascii_alpha = false;
                i += 1;
            }
            b'E' => {
                if i + 1 < bytes.len() && matches!(bytes[i + 1], b'+' | b'-') {
                    let always_plus = bytes[i + 1] == b'+';
                    tokens.push(FormatToken::Exponent {
                        exp_char: 'E',
                        always_plus,
                    });
                    seen_non_locale_token = true;
                    last_tok_unquoted_ascii_alpha = false;
                    i += 2;
                } else {
                    // P36-T13: Unquoted uppercase `E` without `+`/`-` is rejected (`#VALUE!`).
                    return Err(FormatError::InvalidValue);
                }
            }
            b'e' => {
                // P36-T13 + P37-T08 + P46-T04 (`EXCEL.EXE 20468` `0x019698e8`, `0x00cbc281`,
                // `ev_b140d109ec11a92912b451221069f203b3c614be721ced736482fbaac6fc08a9`,
                // `ev_7ec38eb454d2de769bda46611382283ec93d1484d0a0f4d83931c2aba139c31c`):
                // Unquoted lowercase `e` is the era-year token (`TEXT(0,"e") -> "1900"`,
                // `TEXT(DATE(2024,2,29),"e-mm-dd") -> "2024-02-29"`, while `CELL("format")` does NOT
                // count `e` as Western year `Y` so `"dd/mm/e" -> "D2"`, `"mm/dd/e" -> "D5"`, `"e-mm-dd" -> "G"`).
                let mut j = i + 1;
                while j < bytes.len() && bytes[j] == b'e' {
                    j += 1;
                }
                tokens.push(FormatToken::DateEraYear { digits: j - i });
                seen_non_locale_token = true;
                last_tok_unquoted_ascii_alpha = false;
                i = j;
            }
            b'B' => {
                // P36-T13: Standalone unquoted uppercase `B` is rejected (`#VALUE!`).
                return Err(FormatError::InvalidValue);
            }
            b'b' => {
                // P36-T13: Unquoted lowercase `b` is Buddhist/short year (`year + 543`: `TEXT(0,"b") -> "43"`).
                let mut j = i + 1;
                while j < bytes.len() && bytes[j] == b'b' {
                    j += 1;
                }
                tokens.push(FormatToken::DateBuddhistYear { digits: j - i });
                seen_non_locale_token = true;
                last_tok_unquoted_ascii_alpha = false;
                i = j;
            }
            b'N' | b'n' => {
                // P36-T13: Unquoted `N`/`n` is rejected (`#VALUE!`).
                return Err(FormatError::InvalidValue);
            }
            b'G' | b'g' => {
                // P39-T07: Excel matches `General` case-insensitively adjacent to any of the 17
                // non-token literal ASCII letters (`a,c,f,i,j,k,l,o,p,q,r,t,u,v,w,x,z`), while
                // `gGeneral` consumes `gG` as `DateEra` and format-code letters (`b,d,e,g,h,m,n,s,y`)
                // emit their own datetime/error tokens.
                let _ = last_tok_unquoted_ascii_alpha;
                if raw
                    .get(i..i + 7)
                    .is_some_and(|s| s.eq_ignore_ascii_case("general"))
                {
                    tokens.push(FormatToken::General);
                    i += 7;
                } else {
                    // P36-T13 + P40-T08: Unquoted `G`/`g` outside `General` is the Era token,
                    // stopping before any embedded case-insensitive `"general"` (`"gGeneral"`,
                    // `"GGeneral"`, `"ggGeneral"` -> `[DateEra, General]`).
                    let mut j = i + 1;
                    let mut count = 1usize;
                    while j < bytes.len() {
                        if raw
                            .get(j..j + 7)
                            .is_some_and(|s| s.eq_ignore_ascii_case("general"))
                        {
                            break;
                        }
                        if let Some(c2) = raw[j..].chars().next() {
                            if matches!(c2, 'G' | 'g')
                                || fold_non_ascii_format_token(c2) == Some(b'G')
                            {
                                j += c2.len_utf8();
                                count += 1;
                                continue;
                            }
                        }
                        break;
                    }
                    tokens.push(FormatToken::DateEra { count });
                    i = j;
                }
                seen_non_locale_token = true;
                last_tok_unquoted_ascii_alpha = false;
            }
            b'A' | b'a' => {
                if let Some(slice) = raw
                    .get(i..i + 5)
                    .filter(|s| s.eq_ignore_ascii_case("am/pm"))
                {
                    tokens.push(FormatToken::AmPm {
                        text: slice.to_string(),
                    });
                    last_tok_unquoted_ascii_alpha = false;
                    i += 5;
                } else if let Some(slice) =
                    raw.get(i..i + 3).filter(|s| s.eq_ignore_ascii_case("a/p"))
                {
                    tokens.push(FormatToken::AmPm {
                        text: slice.to_string(),
                    });
                    last_tok_unquoted_ascii_alpha = false;
                    i += 3;
                } else {
                    let mut buf = [0u8; 4];
                    push_literal(&mut tokens, (b as char).encode_utf8(&mut buf));
                    last_tok_unquoted_ascii_alpha = true;
                    i += 1;
                }
                seen_non_locale_token = true;
            }
            b'Y' | b'y' | b'M' | b'm' | b'D' | b'd' | b'H' | b'h' | b'S' | b's' => {
                let upper = b.to_ascii_uppercase();
                let mut j = i + 1;
                let mut count = 1usize;
                while j < bytes.len() {
                    if let Some(c2) = raw[j..].chars().next() {
                        let matches_cls = (c2.is_ascii()
                            && (c2 as u8).to_ascii_uppercase() == upper)
                            || fold_non_ascii_format_token(c2) == Some(upper);
                        if matches_cls {
                            j += c2.len_utf8();
                            count += 1;
                            continue;
                        }
                    }
                    break;
                }
                let tok = match upper {
                    b'Y' => FormatToken::DateYear { digits: count },
                    b'M' => FormatToken::DateMonthOrMin { count },
                    b'D' => FormatToken::DateDay { count },
                    b'H' => FormatToken::DateHour { digits: count },
                    _ => FormatToken::DateSecond { digits: count },
                };
                tokens.push(tok);
                seen_non_locale_token = true;
                last_tok_unquoted_ascii_alpha = false;
                i = j;
            }
            _ => {
                if let Some(ch) = raw[i..].chars().next() {
                    if let Some(cls) = fold_non_ascii_format_token(ch) {
                        let ch_len = ch.len_utf8();
                        match cls {
                            b'E' => {
                                if i + ch_len < bytes.len()
                                    && matches!(bytes[i + ch_len], b'+' | b'-')
                                {
                                    let always_plus = bytes[i + ch_len] == b'+';
                                    tokens.push(FormatToken::Exponent {
                                        exp_char: ch,
                                        always_plus,
                                    });
                                    seen_non_locale_token = true;
                                    last_tok_unquoted_ascii_alpha = false;
                                    i += ch_len + 1;
                                } else {
                                    return Err(FormatError::InvalidValue);
                                }
                            }
                            b'B' | b'N' => {
                                return Err(FormatError::InvalidValue);
                            }
                            b'G' => {
                                let mut j = i + ch_len;
                                let mut g_count = 1usize;
                                while j < bytes.len() {
                                    if raw
                                        .get(j..j + 7)
                                        .is_some_and(|s| s.eq_ignore_ascii_case("general"))
                                    {
                                        break;
                                    }
                                    if let Some(c2) = raw[j..].chars().next() {
                                        if matches!(c2, 'G' | 'g')
                                            || fold_non_ascii_format_token(c2) == Some(b'G')
                                        {
                                            j += c2.len_utf8();
                                            g_count += 1;
                                            continue;
                                        }
                                    }
                                    break;
                                }
                                tokens.push(FormatToken::DateEra { count: g_count });
                                seen_non_locale_token = true;
                                last_tok_unquoted_ascii_alpha = false;
                                i = j;
                            }
                            b'Y' | b'M' | b'D' | b'H' | b'S' => {
                                let mut j = i + ch_len;
                                let mut count = 1usize;
                                while j < bytes.len() {
                                    if let Some(c2) = raw[j..].chars().next() {
                                        let matches_cls = (c2.is_ascii()
                                            && (c2 as u8).to_ascii_uppercase() == cls)
                                            || fold_non_ascii_format_token(c2) == Some(cls);
                                        if matches_cls {
                                            j += c2.len_utf8();
                                            count += 1;
                                            continue;
                                        }
                                    }
                                    break;
                                }
                                let tok = match cls {
                                    b'Y' => FormatToken::DateYear { digits: count },
                                    b'M' => FormatToken::DateMonthOrMin { count },
                                    b'D' => FormatToken::DateDay { count },
                                    b'H' => FormatToken::DateHour { digits: count },
                                    _ => FormatToken::DateSecond { digits: count },
                                };
                                tokens.push(tok);
                                seen_non_locale_token = true;
                                last_tok_unquoted_ascii_alpha = false;
                                i = j;
                            }
                            _ => {
                                if ch == '$' {
                                    has_lotus_currency = true;
                                } else if ch == '(' {
                                    has_lotus_open_paren = true;
                                }
                                let mut buf = [0u8; 4];
                                push_literal(&mut tokens, ch.encode_utf8(&mut buf));
                                seen_non_locale_token = true;
                                last_tok_unquoted_ascii_alpha = false;
                                i += ch_len;
                            }
                        }
                    } else {
                        if ch == '$' {
                            has_lotus_currency = true;
                        } else if ch == '(' {
                            has_lotus_open_paren = true;
                        }
                        let mut buf = [0u8; 4];
                        push_literal(&mut tokens, ch.encode_utf8(&mut buf));
                        seen_non_locale_token = true;
                        last_tok_unquoted_ascii_alpha = ch.is_ascii_alphabetic();
                        i += ch.len_utf8();
                    }
                } else {
                    break;
                }
            }
        }
    }

    // P27-TXT-02: Excel rejects mixing `@` (text placeholder) with numeric/datetime/General
    // placeholders in the same format section (e.g. `"X"0@` -> `#VALUE!`).
    let has_text_at = tokens.iter().any(|t| matches!(t, FormatToken::TextAt));
    if has_text_at
        && tokens.iter().any(|t| {
            matches!(
                t,
                FormatToken::DigitZero
                    | FormatToken::DigitHash
                    | FormatToken::DigitQuestion
                    | FormatToken::DecimalPoint
                    | FormatToken::Percent
                    | FormatToken::Exponent { .. }
                    | FormatToken::General
                    | FormatToken::DateYear { .. }
                    | FormatToken::DateBuddhistYear { .. }
                    | FormatToken::DateEraYear { .. }
                    | FormatToken::DateEra { .. }
                    | FormatToken::DateMonthOrMin { .. }
                    | FormatToken::DateDay { .. }
                    | FormatToken::DateHour { .. }
                    | FormatToken::DateSecond { .. }
                    | FormatToken::ElapsedHours { .. }
                    | FormatToken::ElapsedMinutes { .. }
                    | FormatToken::ElapsedSeconds { .. }
                    | FormatToken::AmPm { .. }
            )
        })
    {
        return Err(FormatError::InvalidValue);
    }

    // P36-T13 + P37-T07 + P37-T08:
    // - At most one `General` token per section (`"General General"` -> `#VALUE!`).
    // - `General` cannot mix with numeric placeholders (`0`/`#`/`?`/`.`/`E+`/`E-`/`/`) except
    //   subsecond `.0+` right after `s`/`[s]` in a DateTime section (while `General%` and
    //   `General yyyy` / `General hh:mm:ss.00` are valid).
    // - `B1`/`B2` calendar prefix cannot mix with numeric placeholders (`B10.00`, `B20.00` -> `#VALUE!`).
    // - Datetime/era tokens cannot mix with numeric placeholders (`0`/`#`/`?`/`%`/`E+`/`E-`) except
    //   subsecond `.0+` immediately following `s`/`[s]`.
    let general_count = tokens
        .iter()
        .filter(|t| matches!(t, FormatToken::General))
        .count();
    if general_count > 1 {
        return Err(FormatError::InvalidValue);
    }
    let has_datetime = tokens.iter().any(|t| {
        matches!(
            t,
            FormatToken::DateYear { .. }
                | FormatToken::DateBuddhistYear { .. }
                | FormatToken::DateEraYear { .. }
                | FormatToken::DateEra { .. }
                | FormatToken::DateMonthOrMin { .. }
                | FormatToken::DateDay { .. }
                | FormatToken::DateHour { .. }
                | FormatToken::DateSecond { .. }
                | FormatToken::ElapsedHours { .. }
                | FormatToken::ElapsedMinutes { .. }
                | FormatToken::ElapsedSeconds { .. }
                | FormatToken::AmPm { .. }
        )
    });
    let mut has_subsec = false;
    if has_datetime || calendar_prefix.is_some() {
        // P64-T08, P65-T10, P88-T03 & P88-T06:
        // - In a DateTime or `B1`/`B2` section, `.0`/`.00`/`.000` is valid after a datetime token,
        //   `B1`/`B2` calendar prefix, OR a leading bare `:` with no preceding digit (`:.0b`,
        //   `:.00b`, `:.000b`, `:.0d`); 4+ zeros (`.0000`), `.#`/`.?`, or standalone
        //   `0`/`#`/`?`/`%`/`E+` reject with `#VALUE!`.
        // - Bare ASCII digits `1..=9` mixed with `DateBuddhistYear` (`b`) or other datetime tokens
        //   (`2b`, `2.3b`, `b2.3`, `2,b`, `b,2`, `2b,`, `2d`, `2y`, `2m`, `2h`, `2s`) reject with
        //   `#VALUE!`.
        let mut seen_dt_or_cal = calendar_prefix.is_some();
        let mut seen_bare_colon_before_dt = false;
        let mut subsec_zeros: Option<usize> = None;
        for tok in &tokens {
            match tok {
                FormatToken::DateYear { .. }
                | FormatToken::DateBuddhistYear { .. }
                | FormatToken::DateEraYear { .. }
                | FormatToken::DateEra { .. }
                | FormatToken::DateMonthOrMin { .. }
                | FormatToken::DateDay { .. }
                | FormatToken::DateHour { .. }
                | FormatToken::DateSecond { .. }
                | FormatToken::ElapsedHours { .. }
                | FormatToken::ElapsedMinutes { .. }
                | FormatToken::ElapsedSeconds { .. }
                | FormatToken::AmPm { .. } => {
                    seen_dt_or_cal = true;
                    subsec_zeros = None;
                }
                FormatToken::Literal(s) => {
                    if s.bytes().any(|b| (b'1'..=b'9').contains(&b)) {
                        return Err(FormatError::InvalidValue);
                    }
                    if !seen_dt_or_cal && s.contains(':') {
                        seen_bare_colon_before_dt = true;
                    }
                    subsec_zeros = None;
                }
                FormatToken::DecimalPoint if seen_dt_or_cal || seen_bare_colon_before_dt => {
                    subsec_zeros = Some(0);
                }
                FormatToken::DigitZero if subsec_zeros.is_some() => {
                    let next = subsec_zeros.unwrap_or(0) + 1;
                    if next > 3 {
                        return Err(FormatError::InvalidValue);
                    }
                    subsec_zeros = Some(next);
                    has_subsec = true;
                }
                FormatToken::DigitZero
                | FormatToken::DigitHash
                | FormatToken::DigitQuestion
                | FormatToken::Exponent { .. } => {
                    return Err(FormatError::InvalidValue);
                }
                FormatToken::Percent if has_datetime => {
                    return Err(FormatError::InvalidValue);
                }
                _ => {
                    subsec_zeros = None;
                }
            }
        }
    }
    if general_count == 1 {
        let mut seen_dt_or_cal = calendar_prefix.is_some();
        let mut seen_bare_colon_before_dt = false;
        let mut seen_general = false;
        let mut subsec_zeros: Option<usize> = None;
        for tok in &tokens {
            match tok {
                FormatToken::DateYear { .. }
                | FormatToken::DateBuddhistYear { .. }
                | FormatToken::DateEraYear { .. }
                | FormatToken::DateEra { .. }
                | FormatToken::DateMonthOrMin { .. }
                | FormatToken::DateDay { .. }
                | FormatToken::DateHour { .. }
                | FormatToken::DateSecond { .. }
                | FormatToken::ElapsedHours { .. }
                | FormatToken::ElapsedMinutes { .. }
                | FormatToken::ElapsedSeconds { .. }
                | FormatToken::AmPm { .. } => {
                    seen_dt_or_cal = true;
                    subsec_zeros = None;
                }
                FormatToken::General => {
                    // P92-T02b: Only allow `.0{1,3}` directly after `General` when a bare `:`
                    // already preceded `General` (`:.0General.0`), keeping bare `General.` rejected.
                    seen_general = seen_bare_colon_before_dt;
                    subsec_zeros = None;
                }
                FormatToken::Literal(s) => {
                    // P91-T02: Track bare `:` anywhere before a `.0{1,3}` segment (including
                    // after `General`, e.g. `:.0General:.0`) so multiple subsecond segments work.
                    if s.contains(':') {
                        seen_bare_colon_before_dt = true;
                    }
                    subsec_zeros = None;
                }
                FormatToken::DecimalPoint
                    if seen_dt_or_cal || seen_bare_colon_before_dt || seen_general =>
                {
                    subsec_zeros = Some(0);
                }
                FormatToken::Slash if has_datetime || seen_bare_colon_before_dt => {
                    subsec_zeros = None;
                }
                FormatToken::DigitZero if subsec_zeros.is_some() => {
                    let next = subsec_zeros.unwrap_or(0) + 1;
                    if next > 3 {
                        return Err(FormatError::InvalidValue);
                    }
                    subsec_zeros = Some(next);
                }
                FormatToken::DigitZero
                | FormatToken::DigitHash
                | FormatToken::DigitQuestion
                | FormatToken::DecimalPoint
                | FormatToken::Exponent { .. }
                | FormatToken::Slash => {
                    return Err(FormatError::InvalidValue);
                }
                _ => {
                    subsec_zeros = None;
                }
            }
        }
    }

    // P86-T03, P87-T03, P90-T02 & P91-T02:
    // - In non-DateTime, non-TextOnly sections (including `general_count == 1` like `:.0General`
    //   and `:.0General:.0`), a bare `:` with NO preceding digit placeholder or bare ASCII digit
    //   `1..9`, followed by `.` (with at most 3 `0`s and no `#`/`?`), switches the section into
    //   DateTime subsecond mode (`:.0`, `::.0`, `:.000`, `a:.0`, `:.0General`, `:.0General:.0`).
    // - Otherwise, when `general_count == 0`, reject any unquoted/unescaped bare `:` appearing
    //   before a digit placeholder (`0`/`#`/`?`), exponent (`E+`/`E-`), or bare ASCII digit `1..9`
    //   (`0:0`, `0:1`, `1:2`, `:1`, `0/:8`, `0/8:8`, `0::/8`, `0":":1`, `0:.0`) with `#VALUE!`, while
    //   keeping trailing bare `:` (`0:`, `0::`, `0:.`, `0:a`, `0:$`), quoted `0"::"0`/`0":"1`/
    //   `0/8"::"8`, and escaped `0\:\:0`/`0\:1` valid.
    let mut is_colon_subsec = false;
    if !has_datetime && calendar_prefix.is_none() && general_count <= 1 && !has_text_at {
        let mut seen_digit_or_ph = false;
        let mut seen_bare_colon = false;
        let mut dot_after_colon_idx: Option<usize> = None;
        for (ti, tok) in tokens.iter().enumerate() {
            match tok {
                FormatToken::Literal(s) => {
                    for b in s.bytes() {
                        if b == b':' {
                            if !seen_digit_or_ph {
                                seen_bare_colon = true;
                            }
                        } else if (b'1'..=b'9').contains(&b) {
                            seen_digit_or_ph = true;
                        }
                    }
                }
                FormatToken::DigitZero
                | FormatToken::DigitHash
                | FormatToken::DigitQuestion
                | FormatToken::Exponent { .. } => {
                    seen_digit_or_ph = true;
                }
                FormatToken::DecimalPoint
                    if seen_bare_colon && !seen_digit_or_ph && dot_after_colon_idx.is_none() =>
                {
                    dot_after_colon_idx = Some(ti);
                }
                _ => {}
            }
        }
        if let Some(d_idx) = dot_after_colon_idx {
            let mut zeros = 0usize;
            let mut cur_zeros = 0usize;
            let mut in_subsec = true;
            let mut saw_colon_since = false;
            for tok in &tokens[d_idx + 1..] {
                match tok {
                    FormatToken::DigitZero if in_subsec => {
                        cur_zeros += 1;
                        zeros += 1;
                        if cur_zeros > 3 {
                            return Err(FormatError::InvalidValue);
                        }
                    }
                    FormatToken::General => {
                        in_subsec = false;
                        saw_colon_since = true;
                    }
                    FormatToken::Literal(s) => {
                        in_subsec = false;
                        if general_count == 1 && s.bytes().any(|b| (b'1'..=b'9').contains(&b)) {
                            // P94-T03c: Reject unquoted bare digits `1..=9` in colon-subsec
                            // `General` sections (`:.0General1`, `:.0General 1`, `:.0General,1`,
                            // `:.0General"a"1`, `:.0General/1`).
                            return Err(FormatError::InvalidValue);
                        }
                        if s.contains(':') {
                            saw_colon_since = true;
                        }
                    }
                    FormatToken::DecimalPoint
                        if general_count == 1 && (saw_colon_since || in_subsec) =>
                    {
                        in_subsec = true;
                        cur_zeros = 0;
                        saw_colon_since = false;
                    }
                    FormatToken::Percent => {
                        // P92-T02a: `:.0General%` and `General:.0%` reject with `#VALUE!`.
                        return Err(FormatError::InvalidValue);
                    }
                    FormatToken::DigitZero
                    | FormatToken::DigitHash
                    | FormatToken::DigitQuestion
                    | FormatToken::Exponent { .. } => {
                        return Err(FormatError::InvalidValue);
                    }
                    _ => {
                        in_subsec = false;
                    }
                }
            }
            if zeros > 0 {
                // P92-T02a: Also reject `%` appearing before `d_idx` (e.g. `%:.0General`).
                if tokens[..=d_idx]
                    .iter()
                    .any(|t| matches!(t, FormatToken::Percent))
                {
                    return Err(FormatError::InvalidValue);
                }
                is_colon_subsec = true;
                has_subsec = true;
            }
        }
        if !is_colon_subsec && general_count == 0 {
            let mut seen_bare_colon = false;
            for tok in &tokens {
                match tok {
                    FormatToken::Literal(s) => {
                        for b in s.bytes() {
                            if b == b':' {
                                seen_bare_colon = true;
                            } else if seen_bare_colon && (b'1'..=b'9').contains(&b) {
                                return Err(FormatError::InvalidValue);
                            }
                        }
                    }
                    FormatToken::DigitZero
                    | FormatToken::DigitHash
                    | FormatToken::DigitQuestion
                    | FormatToken::Exponent { .. }
                        if seen_bare_colon =>
                    {
                        return Err(FormatError::InvalidValue);
                    }
                    _ => {}
                }
            }
        } else if !is_colon_subsec
            && general_count == 1
            && !has_datetime
            && calendar_prefix.is_none()
        {
            // P93-T02a, P94-T03b & P95-T03a: In non-subsec `General` sections, reject any
            // unquoted bare ASCII digit `1..=9` when a bare `:` is present (`General:1`,
            // `General:1.`, `1:General`, `1:General/`, `:1General.`, `1:.General`), or bare
            // `:` followed by `.0`.
            let has_bare_colon = tokens
                .iter()
                .any(|t| matches!(t, FormatToken::Literal(s) if s.contains(':')));
            let has_bare_nz_digit = tokens.iter().any(
                |t| matches!(t, FormatToken::Literal(s) if s.bytes().any(|b| (b'1'..=b'9').contains(&b))),
            );
            if has_bare_colon && has_bare_nz_digit {
                return Err(FormatError::InvalidValue);
            }
            let mut seen_digit_before_colon = false;
            let mut seen_bare_colon = false;
            let mut seen_dot_after_colon = false;
            for tok in &tokens {
                match tok {
                    FormatToken::Literal(s) => {
                        for b in s.bytes() {
                            if b == b':' {
                                seen_bare_colon = true;
                                seen_dot_after_colon = false;
                            } else if !seen_bare_colon && (b'1'..=b'9').contains(&b) {
                                seen_digit_before_colon = true;
                            }
                        }
                    }
                    FormatToken::DecimalPoint if seen_bare_colon => {
                        if seen_digit_before_colon {
                            return Err(FormatError::InvalidValue);
                        }
                        seen_dot_after_colon = true;
                    }
                    FormatToken::DigitZero if seen_dot_after_colon => {
                        return Err(FormatError::InvalidValue);
                    }
                    _ => {
                        seen_dot_after_colon = false;
                    }
                }
            }
        }
    }

    // P87-T04: Eager parse-time validation for every section (so unselected invalid sections like
    // `[=0]/;General;"q87"`, `0;0;0/8/2`, `0;0;0/:`, `0E+0,0` fail at parse time just like Excel 16).
    if !has_datetime
        && !is_colon_subsec
        && calendar_prefix.is_none()
        && general_count == 0
        && !has_text_at
    {
        let slash_positions: Vec<usize> = tokens
            .iter()
            .enumerate()
            .filter_map(|(i, t)| matches!(t, FormatToken::Slash).then_some(i))
            .collect();
        if slash_positions.len() > 1 {
            return Err(FormatError::InvalidValue);
        }
        if let Some(&s_idx) = slash_positions.first() {
            let has_digit_or_ph = |t: &FormatToken| {
                matches!(
                    t,
                    FormatToken::DigitZero | FormatToken::DigitHash | FormatToken::DigitQuestion
                ) || matches!(t, FormatToken::Literal(s) if s.bytes().any(|b| (b'1'..=b'9').contains(&b)))
            };
            let bare_colon_before_slash = tokens[..s_idx]
                .iter()
                .any(|t| matches!(t, FormatToken::Literal(s) if s.contains(':')));
            let has_num = tokens[..s_idx].iter().any(has_digit_or_ph);
            let has_den = tokens[s_idx + 1..].iter().any(has_digit_or_ph);
            if !has_num || (!has_den && !bare_colon_before_slash) {
                return Err(FormatError::InvalidValue);
            }
            // P88-T04: Eagerly reject `0,2/16`-shaped sections (digit placeholder immediately
            // followed by `,` run and bare ASCII digits before `/`) at parse time.
            let mut ph_comma_bare_digit = false;
            let mut st = 0u8; // 0=start, 1=seen_ph, 2=seen_comma_after_ph
            for tok in &tokens[..s_idx] {
                match tok {
                    FormatToken::DigitZero
                    | FormatToken::DigitHash
                    | FormatToken::DigitQuestion => {
                        st = 1;
                    }
                    FormatToken::GroupingOrScaleComma if st == 1 || st == 2 => {
                        st = 2;
                    }
                    FormatToken::Literal(s) if st == 2 => {
                        if s.bytes().next().is_some_and(|b| b.is_ascii_digit()) {
                            ph_comma_bare_digit = true;
                            break;
                        }
                        st = 0;
                    }
                    _ => {
                        st = 0;
                    }
                }
            }
            if ph_comma_bare_digit {
                return Err(FormatError::InvalidValue);
            }
        }
        let exp_count = tokens
            .iter()
            .filter(|t| matches!(t, FormatToken::Exponent { .. }))
            .count();
        if exp_count > 1 {
            // P95-T04a: Reject multiple `E+`/`E-` exponents (`0E+0.0E+0`, `0E+.0E+0`, `0E+0E-0`).
            return Err(FormatError::InvalidValue);
        }
        if let Some(exp_idx) = tokens
            .iter()
            .position(|t| matches!(t, FormatToken::Exponent { .. }))
        {
            // P96-T02d: Reject scientific + fraction (`0E+0/1`).
            if tokens.iter().any(|t| matches!(t, FormatToken::Slash)) {
                return Err(FormatError::InvalidValue);
            }
            // P95-T04d: Reject scientific formats with no digit placeholder and no unquoted bare
            // ASCII digit `1..=9` in the mantissa (`"a",E+0`, `"x"E+0`).
            let has_mant_digit = tokens[..exp_idx].iter().any(|t| {
                matches!(
                    t,
                    FormatToken::DigitZero
                        | FormatToken::DigitHash
                        | FormatToken::DigitQuestion
                        | FormatToken::DecimalPoint
                ) || matches!(t, FormatToken::Literal(s) if s.bytes().any(|b| (b'1'..=b'9').contains(&b)))
            });
            if !has_mant_digit {
                return Err(FormatError::InvalidValue);
            }
            // P96-T02f: Require at least one exponent digit placeholder anywhere after `E+`/`E-`
            // (`0E+`, `0E-`, `0.0E+`, `0.0E-`, `1E+`, `0.0E+,`, `0E+"a",`, `0.0E+"a",` reject at
            // parse time, including inside unselected sections like `0E+0;0.0E+,`).
            let has_exp_digit = tokens[exp_idx + 1..].iter().any(|t| {
                matches!(
                    t,
                    FormatToken::DigitZero
                        | FormatToken::DigitHash
                        | FormatToken::DigitQuestion
                        | FormatToken::DecimalPoint
                )
            });
            if !has_exp_digit {
                return Err(FormatError::InvalidValue);
            }
            let has_dot_before_exp = tokens[..exp_idx]
                .iter()
                .any(|t| matches!(t, FormatToken::DecimalPoint));
            if !has_dot_before_exp {
                let mut seen_exp_digit = false;
                let mut saw_comma_after_exp_digit = false;
                for tok in &tokens[exp_idx + 1..] {
                    match tok {
                        FormatToken::DigitZero
                        | FormatToken::DigitHash
                        | FormatToken::DigitQuestion => {
                            if saw_comma_after_exp_digit {
                                return Err(FormatError::InvalidValue);
                            }
                            seen_exp_digit = true;
                        }
                        FormatToken::GroupingOrScaleComma if seen_exp_digit => {
                            saw_comma_after_exp_digit = true;
                        }
                        FormatToken::GroupingOrScaleComma => {}
                        _ => break,
                    }
                }
            }
        }
    }

    // P68-T05: Reject invalid elapsed-bracket combinations at parse time (matching Excel 16
    // `Range.NumberFormat` compile rejection): multiple elapsed brackets (`[h]:[m]`, `[h]:[h]`),
    // elapsed brackets with `AM/PM`/`A/P`, or any clock unit of higher or equal rank preceding
    // the elapsed bracket (`hh"x"[h]`, `hh"x"[m]`, `mm:ss:[m]`, `hh"x"[s]`, `ss"x"[s]`).
    if has_datetime {
        let mut elapsed_count = 0usize;
        let mut elapsed_idx = None;
        let mut has_12h = false;
        for (i, tok) in tokens.iter().enumerate() {
            match tok {
                FormatToken::ElapsedHours { .. }
                | FormatToken::ElapsedMinutes { .. }
                | FormatToken::ElapsedSeconds { .. } => {
                    elapsed_count += 1;
                    if elapsed_idx.is_none() {
                        elapsed_idx = Some(i);
                    }
                }
                FormatToken::AmPm { .. } => {
                    has_12h = true;
                }
                _ => {}
            }
        }
        if elapsed_count > 1 || (elapsed_count > 0 && has_12h) {
            return Err(FormatError::InvalidValue);
        }
        if let Some(e_idx) = elapsed_idx {
            let is_minute = super::eval::resolve_m_tokens(&tokens);
            let elapsed_rank: u8 = match tokens[e_idx] {
                FormatToken::ElapsedHours { .. } => 3,
                FormatToken::ElapsedMinutes { .. } => 2,
                FormatToken::ElapsedSeconds { .. } => 1,
                _ => 0,
            };
            let bad_before = tokens[..e_idx].iter().enumerate().any(|(i, tok)| {
                let clock_rank: u8 = match tok {
                    FormatToken::DateHour { .. } => 3,
                    FormatToken::DateMonthOrMin { count } if *count <= 2 && is_minute[i] => 2,
                    FormatToken::DateSecond { .. } => 1,
                    _ => 0,
                };
                clock_rank >= elapsed_rank
            });
            if bad_before {
                return Err(FormatError::InvalidValue);
            }
        }
    }

    // P66-T03 & P67-T02: Reject fraction formats mixing unquoted fixed denominator digits
    // `1..=9` with variable denominator placeholders (`?`/`#`) inside the FIRST contiguous
    // denominator digit/placeholder run (`?/16?`, `?/?16`, `?/"x"16#`), while accepting patterns
    // where a quoted/escaped literal separates the first run from later tokens (`?/1"x"6?`,
    // `?/16"x"?`, `?/?"x"16`, `?/0"x"6?`).
    if !has_datetime && !is_colon_subsec && calendar_prefix.is_none() {
        if let Some(slash_idx) = tokens.iter().position(|t| matches!(t, FormatToken::Slash)) {
            let has_num_placeholder = tokens[..slash_idx].iter().any(|t| {
                matches!(
                    t,
                    FormatToken::DigitZero | FormatToken::DigitHash | FormatToken::DigitQuestion
                )
            });
            if has_num_placeholder {
                let after_slash = &tokens[slash_idx + 1..];
                let mut started = false;
                let mut first_has_var = false;
                let mut first_has_fixed_nz = false;
                let mut run_end_idx = after_slash.len();
                let mut trailing_after_first = "";
                for (ai, tok) in after_slash.iter().enumerate() {
                    match tok {
                        FormatToken::DigitHash | FormatToken::DigitQuestion => {
                            started = true;
                            first_has_var = true;
                        }
                        FormatToken::DigitZero => {
                            started = true;
                        }
                        FormatToken::Literal(s) => {
                            if !started {
                                if let Some(dpos) = s.bytes().position(|b| b.is_ascii_digit()) {
                                    started = true;
                                    let run = &s[dpos..];
                                    let dlen =
                                        run.bytes().take_while(|b| b.is_ascii_digit()).count();
                                    if run[..dlen].bytes().any(|b| (b'1'..=b'9').contains(&b)) {
                                        first_has_fixed_nz = true;
                                    }
                                    if dpos + dlen < s.len() {
                                        run_end_idx = after_slash.len();
                                        trailing_after_first = &run[dlen..];
                                        break;
                                    }
                                }
                            } else {
                                let dlen = s.bytes().take_while(|b| b.is_ascii_digit()).count();
                                if dlen == 0 {
                                    run_end_idx = ai;
                                    break;
                                }
                                if s[..dlen].bytes().any(|b| (b'1'..=b'9').contains(&b)) {
                                    first_has_fixed_nz = true;
                                }
                                if dlen < s.len() {
                                    run_end_idx = after_slash.len();
                                    trailing_after_first = &s[dlen..];
                                    break;
                                }
                            }
                        }
                        _ => {
                            if started {
                                run_end_idx = ai;
                                break;
                            }
                        }
                    }
                }
                if first_has_var && first_has_fixed_nz {
                    return Err(FormatError::InvalidValue);
                }
                // P73-T06, P92-T03a & P96-T01a/b: Reject decimal-point + digit placeholders inside
                // a fraction section (`0.0 ?/8`, `0 ?/8.0`, `0 2/5,.1"q"0?`, `0 2/5..1"q"0?`), while
                // keeping bare `0. ?/8`, `0 "a".3/5`, `0 3/5"a"..?`, and post-slash-separated mixed
                // fractions (`0 3/5"a".0`, `0 2/5 .001?`, `0 2/5_k.01?`, `0 2/5*k.01?`) valid.
                for (di, dtok) in tokens.iter().enumerate() {
                    if !matches!(dtok, FormatToken::DecimalPoint) {
                        continue;
                    }
                    let next_is_ph = tokens.get(di + 1).is_some_and(|nt| {
                        matches!(
                            nt,
                            FormatToken::DigitZero
                                | FormatToken::DigitHash
                                | FormatToken::DigitQuestion
                        )
                    });
                    let next_is_bare_digit = tokens.get(di + 1).is_some_and(|nt| {
                        matches!(nt, FormatToken::Literal(s) if s.bytes().next().is_some_and(|b| b.is_ascii_digit()))
                    });
                    let prev_is_bad_sep = di > 0
                        && matches!(
                            tokens.get(di - 1),
                            Some(FormatToken::GroupingOrScaleComma | FormatToken::DecimalPoint)
                        );
                    let after_slash_sep = di > slash_idx
                        && tokens[slash_idx + 1..di].iter().any(|t| {
                            matches!(
                                t,
                                FormatToken::QuotedLiteral(_)
                                    | FormatToken::SkipWidth(_)
                                    | FormatToken::FillRepeat(_)
                            ) || matches!(t, FormatToken::Literal(s) if s.bytes().any(|b| !b.is_ascii_digit()))
                        });
                    if next_is_ph {
                        if !after_slash_sep {
                            return Err(FormatError::InvalidValue);
                        }
                    } else if next_is_bare_digit
                        && di > slash_idx
                        && prev_is_bad_sep
                        && !after_slash_sep
                    {
                        // P96-T01b & P97-T02a: Reject `0 2/5,.1"q"0?` and `0 2/5..1"q"0?` (no
                        // separator before bad `,.`/`..`), while keeping `0 3/5"a".01..2?` and
                        // `0 3/5"a",.1.2,0` valid.
                        return Err(FormatError::InvalidValue);
                    }
                }
                // P73-T06: Reject fixed denominator runs > 5 digits (e.g. `# ?/4294967295`)
                // at parse time so `apply_style_range`, `format_preview`, and `TEXT()` agree.
                if !first_has_var && first_has_fixed_nz {
                    let mut den_digs = String::new();
                    for tok in after_slash {
                        match tok {
                            FormatToken::DigitZero => den_digs.push('0'),
                            FormatToken::Literal(s) => {
                                if den_digs.is_empty() {
                                    if let Some(dpos) = s.bytes().position(|b| b.is_ascii_digit()) {
                                        let run = &s[dpos..];
                                        let dlen =
                                            run.bytes().take_while(|b| b.is_ascii_digit()).count();
                                        den_digs.push_str(&run[..dlen]);
                                        if dpos + dlen < s.len() {
                                            break;
                                        }
                                    }
                                } else {
                                    let dlen = s.bytes().take_while(|b| b.is_ascii_digit()).count();
                                    if dlen == 0 {
                                        break;
                                    }
                                    den_digs.push_str(&s[..dlen]);
                                    if dlen < s.len() {
                                        break;
                                    }
                                }
                            }
                            _ if !den_digs.is_empty() => break,
                            _ => {}
                        }
                    }
                    if den_digs.len() > 5 {
                        return Err(FormatError::InvalidValue);
                    }
                    // P104-T04 & P105-T02: Reject `0 1/2."3",.4,.5` and `0 1/2."N",1,2,3`
                    // (unquoted fixed-den fraction followed by `.` + any `QuotedLiteral` + `,`
                    // with no `QuotedLiteral` before `.`) at parse time so `apply_style_range`
                    // matches Excel's NumberFormat reject and Rust never writes invalid `.xlsx`.
                    let has_pre_dot_quoted_lit = after_slash
                        .iter()
                        .take_while(|t| !matches!(t, FormatToken::DecimalPoint))
                        .any(|t| matches!(t, FormatToken::QuotedLiteral(_)));
                    if !has_pre_dot_quoted_lit
                        && after_slash.windows(3).any(|w| {
                            matches!(w[0], FormatToken::DecimalPoint)
                                && matches!(&w[1], FormatToken::QuotedLiteral(_))
                                && matches!(w[2], FormatToken::GroupingOrScaleComma)
                        })
                    {
                        return Err(FormatError::InvalidValue);
                    }
                }
                // P73-T06: Reject comma-only separator between whole integer part and numerator
                // (`#,? /16`, `#,?/16`, `#,,?/16`) at parse time.
                {
                    let is_d = |t: &FormatToken| {
                        matches!(
                            t,
                            FormatToken::DigitZero
                                | FormatToken::DigitHash
                                | FormatToken::DigitQuestion
                        )
                    };
                    if let (Some(first_d), Some(last_num_d)) = (
                        tokens[..slash_idx].iter().position(is_d),
                        tokens[..slash_idx].iter().rposition(is_d),
                    ) {
                        // P89-T06a & P89-T06b: If bare ASCII digits `1..=9` follow a non-comma,
                        // non-decimal-point separator after the last digit placeholder before `/`
                        // (e.g. `0,0 3/5`, `#,##0 3/5`, `0, 3/5`, `0,0"x"3/16`, `0,0""3/16`,
                        // `0,03 3/16`), all placeholders before `/` belong to the integer part,
                        // so skip the whole/numerator comma-only check; reject directly adjacent
                        // `0,03/16`, `0,0.3/5`, and bare-digit comma runs (`3,4/5`).
                        let mut saw_non_digit_sep = false;
                        let mut has_lit_num_after = false;
                        for tok_after in &tokens[last_num_d + 1..slash_idx] {
                            match tok_after {
                                FormatToken::Literal(s) => {
                                    let mut after_nd = saw_non_digit_sep;
                                    for b in s.bytes() {
                                        if !b.is_ascii_digit() {
                                            after_nd = true;
                                            saw_non_digit_sep = true;
                                        } else if after_nd && (b'1'..=b'9').contains(&b) {
                                            has_lit_num_after = true;
                                            break;
                                        }
                                    }
                                    if has_lit_num_after {
                                        break;
                                    }
                                }
                                FormatToken::QuotedLiteral(_)
                                | FormatToken::SkipWidth(_)
                                | FormatToken::FillRepeat(_)
                                | FormatToken::Percent => {
                                    saw_non_digit_sep = true;
                                }
                                FormatToken::GroupingOrScaleComma | FormatToken::DecimalPoint => {}
                                _ => {}
                            }
                        }
                        if has_lit_num_after {
                            let tail = &tokens[last_num_d + 1..slash_idx];
                            // P90-T05: When a bare `.` precedes the bare-digit numerator
                            // (`0. 3,4/5`, `0.. 3,4/5`), Excel swallows commas between bare digits
                            // instead of rejecting them.
                            let tail_has_dot = tail
                                .iter()
                                .any(|t| matches!(t, FormatToken::DecimalPoint));
                            if !tail_has_dot {
                                let mut st_d = 0u8; // 0=none, 1=seen_bare_digit, 2=seen_comma_after_bare_digit
                                for tok in tail {
                                    match tok {
                                        FormatToken::Literal(s) => {
                                            if st_d == 2
                                                && s.bytes()
                                                    .next()
                                                    .is_some_and(|b| b.is_ascii_digit())
                                            {
                                                return Err(FormatError::InvalidValue);
                                            }
                                            if s.bytes()
                                                .last()
                                                .is_some_and(|b| (b'1'..=b'9').contains(&b))
                                            {
                                                st_d = 1;
                                            } else {
                                                st_d = 0;
                                            }
                                        }
                                        FormatToken::GroupingOrScaleComma
                                            if st_d == 1 || st_d == 2 =>
                                        {
                                            st_d = 2;
                                        }
                                        _ => {
                                            st_d = 0;
                                        }
                                    }
                                }
                            }
                        } else {
                            let before_slash = &tokens[first_d..=last_num_d];
                            let mut num_start_rel = before_slash.len();
                            for idx_b in (0..before_slash.len()).rev() {
                                if is_d(&before_slash[idx_b]) {
                                    num_start_rel = idx_b;
                                } else {
                                    break;
                                }
                            }
                            if num_start_rel > 0 {
                                let int_part = &before_slash[..num_start_rel];
                                if let Some(last_int_rel) = int_part.iter().rposition(is_d) {
                                    let sep = &int_part[last_int_rel + 1..];
                                    if !sep.is_empty()
                                        && sep
                                            .iter()
                                            .all(|t| matches!(t, FormatToken::GroupingOrScaleComma))
                                    {
                                        return Err(FormatError::InvalidValue);
                                    }
                                }
                            }
                        }
                    }
                }
                // P70-T02: Reject bare comma(s) immediately after the first denominator
                // digit/placeholder run when followed directly (no space/literal separator)
                // by another digit (`0..=9`), `?`, or `#` (matching Excel 16 `Range.NumberFormat`
                // compile rejection for `?/1,8`, `?/1,?8`, `?/1,#8`, `?/1,?`, `?/1,#`, `?/1,0`,
                // `?/0,8`, `?/1,,8` while accepting `?/1, 8`, `?/1,a8`, `?/1"x"6,2`, `?/1,`).
                if started && trailing_after_first.is_empty() {
                    let mut saw_comma = false;
                    for tok in &after_slash[run_end_idx..] {
                        match tok {
                            FormatToken::GroupingOrScaleComma => {
                                saw_comma = true;
                            }
                            FormatToken::DigitZero
                            | FormatToken::DigitQuestion
                            | FormatToken::DigitHash
                                if saw_comma =>
                            {
                                return Err(FormatError::InvalidValue);
                            }
                            FormatToken::Literal(s)
                                if saw_comma
                                    && s.bytes().next().is_some_and(|b| b.is_ascii_digit()) =>
                            {
                                return Err(FormatError::InvalidValue);
                            }
                            _ => break,
                        }
                    }
                }
            } else if tokens[..slash_idx].iter().any(|t| {
                matches!(t, FormatToken::Literal(s) if s.bytes().any(|b| (b'1'..=b'9').contains(&b)))
            }) {
                // P90-T03b, P91-T03a, P91-T03d & P91-T08: Pure-literal fractions:
                // - Reject non-zero fixed denominator runs > 5 digits (`3/0000016`, keeping
                //   all-zero `3/0000000` valid).
                // - Reject bare `,`, `:`, or `.` / `.,` immediately after denominator digits when
                //   followed directly by a digit (`0..=9`), `?`, or `#` (`3/5,0`, `3/5,,0`, `3/5:,0`,
                //   `3/5:0`, `3/5,1`, `3/5.0`, `3/5.,0`, `3/5.,1`).
                // - Accept post-literal `.0`/`.#`/`.?` and quoted/escaped/space separators
                //   (`3/5"a".0`, `3/5"a",0.0`, `3/5"q".#`, `3/5"q".?`, `3/5"a",0`, `3/5 ,0`).
                let after_slash = &tokens[slash_idx + 1..];
                {
                    let mut den_digs = String::new();
                    for tok in after_slash {
                        match tok {
                            FormatToken::DigitZero => den_digs.push('0'),
                            FormatToken::Literal(s) => {
                                if den_digs.is_empty() {
                                    if let Some(dpos) = s.bytes().position(|b| b.is_ascii_digit()) {
                                        let run = &s[dpos..];
                                        let dlen =
                                            run.bytes().take_while(|b| b.is_ascii_digit()).count();
                                        den_digs.push_str(&run[..dlen]);
                                        if dpos + dlen < s.len() {
                                            break;
                                        }
                                    }
                                } else {
                                    let dlen = s.bytes().take_while(|b| b.is_ascii_digit()).count();
                                    if dlen == 0 {
                                        break;
                                    }
                                    den_digs.push_str(&s[..dlen]);
                                    if dlen < s.len() {
                                        break;
                                    }
                                }
                            }
                            _ if !den_digs.is_empty() => break,
                            _ => {}
                        }
                    }
                    if den_digs.len() > 5 && den_digs.bytes().any(|b| (b'1'..=b'9').contains(&b)) {
                        return Err(FormatError::InvalidValue);
                    }
                }
                let mut started = false;
                let mut saw_bad_sep = false;
                let mut saw_bad_dot = false;
                let mut saw_colon_before_dot = false;
                for tok in after_slash {
                    match tok {
                        FormatToken::DigitZero if !started => started = true,
                        FormatToken::DigitZero if saw_bad_sep => {
                            return Err(FormatError::InvalidValue);
                        }
                        FormatToken::DigitZero => {}
                        FormatToken::DigitHash | FormatToken::DigitQuestion if saw_bad_sep => {
                            return Err(FormatError::InvalidValue);
                        }
                        FormatToken::GroupingOrScaleComma if started => {
                            saw_bad_sep = true;
                        }
                        FormatToken::DecimalPoint if started => {
                            saw_bad_sep = true;
                            saw_bad_dot = true;
                        }
                        FormatToken::QuotedLiteral(_) if saw_bad_dot && !saw_colon_before_dot => {
                            // P93-T03g & P93-T03h: Reject bare `.` followed by `QuotedLiteral`
                            // (`3/5."a"`, `3/5."a"0`, `3/5,."a"`, `3/5.:"a"`), while keeping
                            // colon-prefixed `3/5:."a"` valid.
                            return Err(FormatError::InvalidValue);
                        }
                        FormatToken::Literal(s) => {
                            if !started {
                                if let Some(dpos) = s.bytes().position(|b| b.is_ascii_digit()) {
                                    started = true;
                                    let run = &s[dpos..];
                                    let dlen =
                                        run.bytes().take_while(|b| b.is_ascii_digit()).count();
                                    let rest = &run[dlen..];
                                    if !rest.is_empty() {
                                        if rest.bytes().all(|b| b == b':') {
                                            saw_bad_sep = true;
                                            saw_colon_before_dot = true;
                                        } else {
                                            break;
                                        }
                                    }
                                }
                            } else if saw_bad_sep {
                                if s.bytes().next().is_some_and(|b| b.is_ascii_digit()) {
                                    return Err(FormatError::InvalidValue);
                                }
                                // P92-T03g & P93-T03g: Reject bare `3/5.a`, `3/5.a0`, `3/5.,a`,
                                // `3/5,.a` where an unquoted `.` without a preceding `:` is
                                // followed by a non-`:` literal, while keeping `3/5:.a`, `3/5,a`,
                                // and `3/5,a0` valid.
                                if saw_bad_dot
                                    && !saw_colon_before_dot
                                    && !s.is_empty()
                                    && !s.bytes().all(|b| b == b':')
                                {
                                    return Err(FormatError::InvalidValue);
                                }
                                if !s.bytes().all(|b| b == b':') {
                                    break;
                                }
                                if !saw_bad_dot {
                                    saw_colon_before_dot = true;
                                }
                            } else {
                                let dlen = s.bytes().take_while(|b| b.is_ascii_digit()).count();
                                let rest = &s[dlen..];
                                if !rest.is_empty() {
                                    if rest.bytes().all(|b| b == b':') {
                                        saw_bad_sep = true;
                                        saw_colon_before_dot = true;
                                    } else {
                                        break;
                                    }
                                }
                            }
                        }
                        _ if started => break,
                        _ => {}
                    }
                }
            }
        }
    }

    let kind = if system_datetime.is_some()
        || (calendar_prefix.is_some() && has_subsec)
        || is_colon_subsec
    {
        SectionKind::DateTime
    } else {
        classify_section(&tokens)
    };
    Ok(FormatSection {
        color_rgb,
        condition,
        calendar_prefix,
        post_locale_b_digit,
        system_datetime,
        locale_id,
        dbnum,
        has_bracket_tag,
        has_lotus_currency,
        has_lotus_open_paren,
        compiled_lit_bytes,
        tokens,
        kind,
    })
}

fn push_literal(tokens: &mut Vec<FormatToken>, text: &str) {
    if let Some(FormatToken::Literal(existing)) = tokens.last_mut() {
        existing.push_str(text);
    } else {
        tokens.push(FormatToken::Literal(text.to_string()));
    }
}

fn push_quoted_literal(tokens: &mut Vec<FormatToken>, text: &str) {
    if let Some(FormatToken::QuotedLiteral(existing)) = tokens.last_mut() {
        existing.push_str(text);
    } else {
        tokens.push(FormatToken::QuotedLiteral(text.to_string()));
    }
}

enum BracketTagKind {
    Meta,
    Color,
    LocaleOrCurrency,
    ElapsedToken,
}

struct BracketTagState<'a> {
    color_rgb: &'a mut Option<u32>,
    condition: &'a mut Option<Condition>,
    system_datetime: &'a mut Option<SystemDateTimeKind>,
    locale_id: &'a mut Option<u32>,
    dbnum: &'a mut Option<u8>,
    tokens: &'a mut Vec<FormatToken>,
}

fn handle_bracket_tag(
    inner: &str,
    allow_english_colors: bool,
    state: &mut BracketTagState<'_>,
) -> Result<BracketTagKind, FormatError> {
    let trimmed = inner.trim();
    if trimmed.is_empty() {
        return Err(FormatError::InvalidBracketToken(inner.to_string()));
    }

    // Elapsed time: [h], [hh], [m], [mm], [s], [ss]
    if trimmed.bytes().all(|b| b.eq_ignore_ascii_case(&b'h')) {
        state.tokens.push(FormatToken::ElapsedHours {
            digits: trimmed.len(),
        });
        return Ok(BracketTagKind::ElapsedToken);
    }
    if trimmed.bytes().all(|b| b.eq_ignore_ascii_case(&b'm')) {
        state.tokens.push(FormatToken::ElapsedMinutes {
            digits: trimmed.len(),
        });
        return Ok(BracketTagKind::ElapsedToken);
    }
    if trimmed.bytes().all(|b| b.eq_ignore_ascii_case(&b's')) {
        state.tokens.push(FormatToken::ElapsedSeconds {
            digits: trimmed.len(),
        });
        return Ok(BracketTagKind::ElapsedToken);
    }

    // Condition: [>=1000], [<0], [=0], [<>0], etc.
    // P28-T22: Excel allows at most one condition bracket per format section (`[>0][<10]0` -> `#VALUE!`).
    if let Some(cond) = try_parse_condition(trimmed)? {
        if state.condition.is_some() {
            return Err(FormatError::InvalidValue);
        }
        *state.condition = Some(cond);
        return Ok(BracketTagKind::Meta);
    }

    // Named / indexed color (`EXCEL.EXE 20468` `0x00624fc8`, `0x00615c60`, `0x00615e09`, `0x03044cb8`)
    if let Some(rgb) = try_parse_color(inner, allow_english_colors) {
        *state.color_rgb = Some(rgb);
        return Ok(BracketTagKind::Color);
    }

    // Locale/currency tag: [$USD-409] or [$-409] or [$€-2] or [$-F800] / [$-F400]
    if let Some(rest) = trimmed.strip_prefix('$') {
        let mut parts = rest.splitn(2, '-');
        let currency = parts.next().unwrap_or("");
        let locale_part = parts.next();
        if !currency.is_empty() {
            push_quoted_literal(state.tokens, currency);
        }
        if let Some(loc_hex) = locale_part {
            // P50-T10, P51-T11 & P65-T03: `[$-F800]` / `[$$-F800]` selects Windows system Long Date
            // (`LOCALE_SLONGDATE`) and `[$-F400]` / `[$$-F400]` selects Windows system Time
            // (`LOCALE_STIMEFORMAT`), while preserving any non-zero `[$-NNCCLLLL]` (including
            // zero-LCID tags like `[$-60000]`, `[$-70000]`, `[$-2000000]`).
            if let Ok(code) = u32::from_str_radix(loc_hex.trim(), 16) {
                let lo16 = code & 0xFFFF;
                if lo16 == 0xF800 {
                    *state.system_datetime = Some(SystemDateTimeKind::LongDate);
                } else if lo16 == 0xF400 {
                    *state.system_datetime = Some(SystemDateTimeKind::Time);
                } else if code != 0 {
                    *state.locale_id = Some(code);
                }
            }
            state.tokens.push(FormatToken::LocaleSlot);
        }
        return Ok(BracketTagKind::LocaleOrCurrency);
    }

    // P64-T07 & P65-T09: Excel accepts at most one untrimmed `[DBNum1]`..`[DBNum4]` tag per
    // section (rejecting `[ DBNum1 ]`, duplicate `[DBNum1][DBNum2]`, `[DBNum0]`, `[DBNum5]`+,
    // and `[g]`/`[e]` bracket tokens with `#VALUE!`).
    let lower_raw = inner.to_ascii_lowercase();
    if let Some(rest) = lower_raw.strip_prefix("dbnum") {
        let code = match rest {
            "1" => 1u8,
            "2" => 2u8,
            "3" => 3u8,
            "4" => 4u8,
            _ => return Err(FormatError::InvalidBracketToken(inner.to_string())),
        };
        if state.dbnum.is_some() {
            return Err(FormatError::InvalidValue);
        }
        *state.dbnum = Some(code);
        return Ok(BracketTagKind::Meta);
    }

    Err(FormatError::InvalidBracketToken(inner.to_string()))
}

fn try_parse_condition(s: &str) -> Result<Option<Condition>, FormatError> {
    let (op, rest) = if let Some(r) = s.strip_prefix(">=") {
        (ConditionOp::Ge, r)
    } else if let Some(r) = s.strip_prefix("<=") {
        (ConditionOp::Le, r)
    } else if let Some(r) = s.strip_prefix("<>") {
        (ConditionOp::Ne, r)
    } else if let Some(r) = s.strip_prefix('>') {
        (ConditionOp::Gt, r)
    } else if let Some(r) = s.strip_prefix('<') {
        (ConditionOp::Lt, r)
    } else if let Some(r) = s.strip_prefix('=') {
        (ConditionOp::Eq, r)
    } else {
        return Ok(None);
    };
    // P98-T01b & P99-T02: Match Excel 16's C-style prefix condition operand parser:
    // - Leading whitespace, optional sign, `[0-9]* ('.' [0-9]*)?`
    // - Non-numeric starts (`""`, `"NaN"`, `"inf"`, `"abc"`, `"e1"`, `".e1"`, `"--1"`) -> `0.0`
    // - Incomplete exponent (`1e`, `1.e`, `-.e`, `1.2e+`, `1.2e-`) -> reject (`InvalidBracketToken`)
    // - Out-of-range exponent or magnitude (`|v| >= 1e308`, `exp < -308`, non-finite) -> reject
    // - Trailing non-exponent chars (`1.2.3`, `1+2`, `1-2`, `1,2`, `2/3`, `123abc`) ignored
    let trimmed = rest.trim();
    if trimmed.is_empty() {
        return Ok(Some(Condition { op, value: 0.0 }));
    }
    let bytes = trimmed.as_bytes();
    let mut i = 0usize;
    if i < bytes.len() && (bytes[i] == b'+' || bytes[i] == b'-') {
        i += 1;
    }
    let int_start = i;
    while i < bytes.len() && bytes[i].is_ascii_digit() {
        i += 1;
    }
    let int_digits = i - int_start;
    let mut had_dot = false;
    let mut frac_digits = 0usize;
    if i < bytes.len() && bytes[i] == b'.' {
        had_dot = true;
        i += 1;
        let frac_start = i;
        while i < bytes.len() && bytes[i].is_ascii_digit() {
            i += 1;
        }
        frac_digits = i - frac_start;
    }
    // `-.e` / `.e` after a sign has no digits, yet Excel 16 rejects `[-.e]` while accepting `[=.e1]`
    if int_digits == 0 && frac_digits == 0 {
        if had_dot && int_start > 0 && i < bytes.len() && (bytes[i] == b'e' || bytes[i] == b'E') {
            return Err(FormatError::InvalidBracketToken(s.to_string()));
        }
        return Ok(Some(Condition { op, value: 0.0 }));
    }
    let mut mant_end = i;
    let mut has_exp = false;
    let mut exp_val: i64 = 0;
    if i < bytes.len() && (bytes[i] == b'e' || bytes[i] == b'E') {
        has_exp = true;
        i += 1;
        let mut exp_neg = false;
        if i < bytes.len() && (bytes[i] == b'+' || bytes[i] == b'-') {
            exp_neg = bytes[i] == b'-';
            i += 1;
        }
        let exp_start = i;
        while i < bytes.len() && bytes[i].is_ascii_digit() {
            exp_val = exp_val
                .saturating_mul(10)
                .saturating_add(i64::from(bytes[i] - b'0'));
            i += 1;
        }
        if i == exp_start {
            return Err(FormatError::InvalidBracketToken(s.to_string()));
        }
        if exp_neg {
            exp_val = -exp_val;
        }
        mant_end = i;
    }
    if has_exp && !(-308..=308).contains(&exp_val) {
        return Err(FormatError::InvalidBracketToken(s.to_string()));
    }
    let prefix = &trimmed[..mant_end];
    let val = match prefix.parse::<f64>() {
        Ok(v) if v.is_finite() && v.abs() < 1e308 => {
            if v.abs() <= f64::MIN_POSITIVE {
                0.0
            } else {
                v
            }
        }
        _ => return Err(FormatError::InvalidBracketToken(s.to_string())),
    };
    Ok(Some(Condition { op, value: val }))
}

/// Folds a single BMP UTF-16 code unit case-insensitively without NFC/NFD normalization,
/// matching Win32 `CompareStringEx(NORM_IGNORECASE)` per fixed code-unit length in `0x00615c60` /
/// `0x00615e09` (`ev_1b8467bb1c24f17894c230fd8ed811e5d7c723848f6e3cac0a0bbc9a5ac315f5`,
/// `ev_ab3cb9beafe782d9291548d8951b4b0f8031037871ea3f6f7c7dc78ffc178919`).
#[inline]
fn fold_bmp_u16_lower(u: u16) -> u16 {
    if let Some(c) = char::from_u32(u as u32) {
        let mut it = c.to_lowercase();
        if let (Some(low), None) = (it.next(), it.next()) {
            let cp = low as u32;
            if cp <= 0xFFFF {
                return cp as u16;
            }
        }
    }
    u
}

/// Exact 8 named `vi-VN` localized color prefixes from `EXCEL.EXE 20468` `NumberFormatLocal`
/// (`0x00624fc8`, `0x00615c60`, `0x00615e09`,
/// `ev_f17d745f8c6ed7940753f142f433a6e3d6413a1d5ed62977ea64284ce144295f`), ordered with longer
/// prefixes (`"Đỏ tươi"`, `"Lục lam"`) before `"Đỏ"` / `"Lục"` so RGB selection is exact.
const VI_VN_COLOR_PREFIXES: &[(&[u16], u32)] = &[
    // [6] Magenta: "Đo\u{0309} t\u{01b0}\u{01a1}i"
    (
        &[
            0x0111, 0x006f, 0x0309, 0x0020, 0x0074, 0x01b0, 0x01a1, 0x0069,
        ],
        0xFF00FF,
    ),
    // [2] Red: "Đo\u{0309}"
    (&[0x0111, 0x006f, 0x0309], 0xFF0000),
    // [7] Cyan: "Lu\u{0323}c lam" (decomposed u + U+0323)
    (
        &[
            0x006c, 0x0075, 0x0323, 0x0063, 0x0020, 0x006c, 0x0061, 0x006d,
        ],
        0x00FFFF,
    ),
    // [3] Green: "L\u{1ee5}c" (precomposed NFC U+1EE5)
    (&[0x006c, 0x1ee5, 0x0063], 0x00FF00),
    // [0] Black: "Đen"
    (&[0x0111, 0x0065, 0x006e], 0x000000),
    // [1] White: "Tr\u{0103}\u{0301}ng"
    (&[0x0074, 0x0072, 0x0103, 0x0301, 0x006e, 0x0067], 0xFFFFFF),
    // [4] Blue: "Lam"
    (&[0x006c, 0x0061, 0x006d], 0x0000FF),
    // [5] Yellow: "Va\u{0300}ng"
    (&[0x0076, 0x0061, 0x0300, 0x006e, 0x0067], 0xFFFF00),
];

/// [8] Indexed color prefix `"Ma\u{0300}u"` (`1..=56`) in `vi-VN` `EXCEL.EXE 20468`.
const VI_VN_MAU_PREFIX: &[u16] = &[0x006d, 0x0061, 0x0300, 0x0075];

fn try_parse_color(raw_inner: &str, allow_english_colors: bool) -> Option<u32> {
    let folded: Vec<u16> = raw_inner.encode_utf16().map(fold_bmp_u16_lower).collect();
    for &(prefix, rgb) in VI_VN_COLOR_PREFIXES {
        if folded.starts_with(prefix) {
            return Some(rgb);
        }
    }
    if folded.starts_with(VI_VN_MAU_PREFIX) {
        let mut pos = VI_VN_MAU_PREFIX.len();
        while pos < folded.len() && folded[pos] == 0x0020 {
            pos += 1;
        }
        let mut idx = 0usize;
        let mut has_digit = false;
        while pos < folded.len() && (0x0030..=0x0039).contains(&folded[pos]) {
            has_digit = true;
            idx = idx
                .saturating_mul(10)
                .saturating_add((folded[pos] - 0x0030) as usize);
            pos += 1;
        }
        if has_digit && (1..=56).contains(&idx) {
            return Some(INDEXED_COLORS[idx - 1]);
        }
        return None;
    }

    if !allow_english_colors {
        return None;
    }

    // Invariant English color fallback table (`.rdata 0x03044cb8` / `0x03044d28`,
    // `ev_05ca90d1ae0c16bda62aa2bf4537d52fb91108d779235019baeeb3b3be5cce22`) enabled for cell
    // `NumberFormat` / `CELL("format")` / `CELL("color")` (`allow_english_colors = true`).
    let lower = raw_inner.trim().to_ascii_lowercase();
    match lower.as_str() {
        "black" => return Some(0x000000),
        "white" => return Some(0xFFFFFF),
        "red" => return Some(0xFF0000),
        "green" => return Some(0x00FF00),
        "blue" => return Some(0x0000FF),
        "yellow" => return Some(0xFFFF00),
        "magenta" => return Some(0xFF00FF),
        "cyan" => return Some(0x00FFFF),
        _ => {}
    }
    for kw in ["colour", "color"] {
        if let Some(num_str) = lower.strip_prefix(kw) {
            if let Ok(idx) = num_str.trim().parse::<usize>() {
                if (1..=56).contains(&idx) {
                    return Some(INDEXED_COLORS[idx - 1]);
                }
            }
        }
    }
    None
}

fn classify_section(tokens: &[FormatToken]) -> SectionKind {
    let non_meta: Vec<&FormatToken> = tokens
        .iter()
        .filter(|t| !matches!(t, FormatToken::LocaleSlot))
        .collect();
    if non_meta.is_empty() {
        return SectionKind::Empty;
    }
    if non_meta.len() == 1 && matches!(non_meta[0], FormatToken::General) {
        return SectionKind::General;
    }
    let has_datetime = tokens.iter().any(|t| {
        matches!(
            t,
            FormatToken::DateYear { .. }
                | FormatToken::DateBuddhistYear { .. }
                | FormatToken::DateEraYear { .. }
                | FormatToken::DateEra { .. }
                | FormatToken::DateMonthOrMin { .. }
                | FormatToken::DateDay { .. }
                | FormatToken::DateHour { .. }
                | FormatToken::DateSecond { .. }
                | FormatToken::ElapsedHours { .. }
                | FormatToken::ElapsedMinutes { .. }
                | FormatToken::ElapsedSeconds { .. }
                | FormatToken::AmPm { .. }
        )
    });
    if has_datetime {
        return SectionKind::DateTime;
    }
    let has_numeric = tokens.iter().any(|t| {
        matches!(
            t,
            FormatToken::DigitZero
                | FormatToken::DigitHash
                | FormatToken::DigitQuestion
                | FormatToken::DecimalPoint
                | FormatToken::Percent
                | FormatToken::Exponent { .. }
        )
    });
    if has_numeric {
        return SectionKind::Number;
    }
    if tokens.iter().any(|t| matches!(t, FormatToken::TextAt)) {
        return SectionKind::TextOnly;
    }
    SectionKind::Number
}
