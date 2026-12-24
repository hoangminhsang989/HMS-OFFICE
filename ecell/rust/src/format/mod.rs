use thiserror::Error;

use crate::grid::{CellValue, ExcelError};

pub mod eval;
pub mod parser;

pub use eval::{
    date_to_serial, excel_days_in_month, format_general_cell_number,
    format_general_cell_number_for_width, format_general_number, max_serial_for_epoch, now_serial,
    serial_to_date, serial_to_date_hms, serial_to_hms, today_serial, weekday_sun0,
    DATE_1904_OFFSET, MAX_SERIAL_DATE, UNIX_EPOCH_EXCEL_SERIAL,
};

/// Result of formatting a `CellValue` with an ECMA-376 number format string.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct FormattedDisplay {
    pub text: String,
    pub color_rgb: Option<u32>,
}

#[derive(Debug, Error, Clone, PartialEq, Eq)]
pub enum FormatError {
    #[error("unterminated string literal in format pattern")]
    UnterminatedQuote,

    #[error("unterminated bracket expression in format pattern")]
    UnterminatedBracket,

    #[error("dangling escape character in format pattern")]
    DanglingEscape,

    #[error("too many format sections (max 4)")]
    TooManySections,

    #[error("invalid bracket token in format pattern: '{0}'")]
    InvalidBracketToken(String),

    #[error("invalid numeric or date value for format")]
    InvalidValue,

    #[error("out-of-range date or time serial for format")]
    OutOfRangeDate,

    #[error("numeric overflow for format")]
    NumericOverflow,
}

impl From<FormatError> for ExcelError {
    fn from(_: FormatError) -> Self {
        ExcelError::Value
    }
}

/// Formats a `CellValue` according to an ECMA-376 number format string.
///
/// `col_width_chars` controls `*<ch>` fill expansion (`0` disables fill padding).
/// `date_1904` selects the 1904 calendar epoch (`+1462` days vs 1900 epoch) for date tokens.
pub fn format_cell_value(
    val: &CellValue,
    pattern: &str,
    col_width_chars: usize,
    date_1904: bool,
) -> Result<FormattedDisplay, FormatError> {
    let parsed = parser::parse_format(pattern)?;
    eval::eval_parsed_format(val, &parsed, col_width_chars, date_1904).map_err(|e| match e {
        FormatError::OutOfRangeDate | FormatError::NumericOverflow => FormatError::InvalidValue,
        other => other,
    })
}

/// P51-T11: Formats a `CellValue` for direct cell `.Text` display & `format_preview`, rendering
/// out-of-range 1900 date/time serials (e.g. `-1.0`, `-0.25`, `>2958465`) as column-width-filled
/// `#` strings (`"#".repeat(col_width_chars)`) while still returning `FormatError::InvalidValue`
/// for malformed format patterns.
pub fn format_cell_display_value(
    val: &CellValue,
    pattern: &str,
    col_width_chars: usize,
    date_1904: bool,
) -> Result<FormattedDisplay, FormatError> {
    format_cell_display_value_ex(
        val,
        pattern,
        col_width_chars,
        date_1904,
        col_width_chars > 0,
    )
}

/// P56-T09: Formats a `CellValue` for worksheet display with explicit control over whether
/// numeric/date strings wider than `col_width_chars * 7` px overflow into `"#".repeat(col_width_chars)`.
/// Set `overflow_hash_fill = true` when the column has an explicit width override (or `format_preview`),
/// and `false` for auto-widened default-width columns.
pub fn format_cell_display_value_ex(
    val: &CellValue,
    pattern: &str,
    col_width_chars: usize,
    date_1904: bool,
    overflow_hash_fill: bool,
) -> Result<FormattedDisplay, FormatError> {
    format_cell_display_value_px(
        val,
        pattern,
        col_width_chars,
        None,
        date_1904,
        overflow_hash_fill,
    )
}

/// P83-T04: Formats a `CellValue` using the exact inner column pixel budget (`col_px - 5`) when
/// available so fractional Excel column widths (`7.5`, `8.5`, `9.5`, `10.5`) do not round early.
pub fn format_cell_display_value_px(
    val: &CellValue,
    pattern: &str,
    col_width_chars: usize,
    col_avail_px: Option<u32>,
    date_1904: bool,
    overflow_hash_fill: bool,
) -> Result<FormattedDisplay, FormatError> {
    let parsed = parser::parse_format(pattern)?;
    eval::eval_parsed_format_display_px(
        val,
        &parsed,
        col_width_chars,
        col_avail_px,
        date_1904,
        overflow_hash_fill,
    )
    .map_err(|e| match e {
        FormatError::OutOfRangeDate | FormatError::NumericOverflow => FormatError::InvalidValue,
        other => other,
    })
}

/// P37-T08: Formats a `CellValue` for the worksheet `TEXT(value, format_text)` function,
/// where an empty format string `""` selects a single `SectionKind::Empty` section
/// (`TEXT(1234,"") -> ""`, `TEXT(-5,"") -> "-"`, `TEXT("hi","") -> "hi"`).
pub fn format_text_function_value(
    val: &CellValue,
    pattern: &str,
    date_1904: bool,
) -> Result<FormattedDisplay, FormatError> {
    let parsed = if pattern.is_empty() {
        parser::ParsedFormat {
            sections: vec![parser::FormatSection {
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
                kind: parser::SectionKind::Empty,
            }],
        }
    } else {
        // P45-T11 (`EXCEL.EXE 20468` `0x00bab92d`, `0x00bacf7f`, `0x0054c5a0`, `0x00624fc8`,
        // `0x00615c60`, `0x00615e09`, `0x03044cb8`,
        // `ev_29ba1aebd5a7df7622efa6cb6cef39b6e11c9a88fd04c58072ecf9b68f5fd791`,
        // `ev_4387ee297c30551fad9a50e31248165f0ea426c58c434b4756fd060bcc788b97`,
        // `ev_e4a904e16fe091d3087812a7d2c503cdee435a7319868ea62e7ee078a1dc5aee`,
        // `ev_f17d745f8c6ed7940753f142f433a6e3d6413a1d5ed62977ea64284ce144295f`,
        // `ev_1b8467bb1c24f17894c230fd8ed811e5d7c723848f6e3cac0a0bbc9a5ac315f5`,
        // `ev_ab3cb9beafe782d9291548d8951b4b0f8031037871ea3f6f7c7dc78ffc178919`,
        // `ev_05ca90d1ae0c16bda62aa2bf4537d52fb91108d779235019baeeb3b3be5cce22`):
        // `0x0054c5a0` passes `allow_invariant_english_colors = 0` (`push 0`), so worksheet `TEXT()`
        // accepts host `vi-VN` localized `[Color]` tokens (`[Đen]`..`[Lục lam]`, `[Màu1]`..`[Màu56]`)
        // while skipping the invariant English fallback table `0x03044cb8` (`[Red]`/`[Color 1] -> #VALUE!`).
        parser::parse_format_text_fn(pattern)?
    };
    eval::eval_parsed_format_text_fn(val, &parsed, 0, date_1904).map_err(|e| match e {
        FormatError::OutOfRangeDate | FormatError::NumericOverflow => FormatError::InvalidValue,
        other => other,
    })
}
