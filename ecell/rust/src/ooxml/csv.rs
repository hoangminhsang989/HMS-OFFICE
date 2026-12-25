use std::fs;
use std::path::Path;

use encoding_rs::{UTF_16BE, UTF_16LE, UTF_8, WINDOWS_1252, WINDOWS_1258};

use crate::commands::{CommandHistory, SetRangeCommand};
use crate::grid::{CellCoord, GridError, Workbook};
use crate::MAX_COLS;

/// Supported text encodings for CSV / TSV import and export.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum CsvEncoding {
    #[default]
    Auto,
    Utf8,
    Utf8Bom,
    Utf16Le,
    Utf16Be,
    Windows1258,
    Windows1252,
}

impl CsvEncoding {
    pub fn parse(raw: &str) -> Result<Self, GridError> {
        let norm: String = raw
            .chars()
            .filter(|c| !matches!(c, '-' | '_' | ' '))
            .flat_map(char::to_lowercase)
            .collect();
        match norm.as_str() {
            "auto" => Ok(Self::Auto),
            "utf8" => Ok(Self::Utf8),
            "utf8bom" | "utf8sig" => Ok(Self::Utf8Bom),
            "utf16le" => Ok(Self::Utf16Le),
            "utf16be" => Ok(Self::Utf16Be),
            "windows1258" | "cp1258" => Ok(Self::Windows1258),
            "windows1252" | "cp1252" => Ok(Self::Windows1252),
            _ => Err(GridError::Ooxml(format!("unsupported CSV encoding: {raw}"))),
        }
    }

    pub const fn as_str(self) -> &'static str {
        match self {
            Self::Auto => "auto",
            Self::Utf8 => "utf-8",
            Self::Utf8Bom => "utf-8-bom",
            Self::Utf16Le => "utf-16le",
            Self::Utf16Be => "utf-16be",
            Self::Windows1258 => "windows-1258",
            Self::Windows1252 => "windows-1252",
        }
    }
}

/// CSV parsing / serialization configuration.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct CsvOptions {
    /// Field delimiter (`'\0'` triggers auto-detection on import).
    pub delimiter: char,
    pub encoding: CsvEncoding,
}

impl Default for CsvOptions {
    fn default() -> Self {
        Self {
            delimiter: ',',
            encoding: CsvEncoding::Auto,
        }
    }
}

const VIET_NFC_TABLE: &[(char, [char; 5])] = &[
    ('a', ['à', 'ả', 'ã', 'á', 'ạ']),
    ('ă', ['ằ', 'ẳ', 'ẵ', 'ắ', 'ặ']),
    ('â', ['ầ', 'ẩ', 'ẫ', 'ấ', 'ậ']),
    ('e', ['è', 'ẻ', 'ẽ', 'é', 'ẹ']),
    ('ê', ['ề', 'ể', 'ễ', 'ế', 'ệ']),
    ('i', ['ì', 'ỉ', 'ĩ', 'í', 'ị']),
    ('o', ['ò', 'ỏ', 'õ', 'ó', 'ọ']),
    ('ô', ['ồ', 'ổ', 'ỗ', 'ố', 'ộ']),
    ('ơ', ['ờ', 'ở', 'ỡ', 'ớ', 'ợ']),
    ('u', ['ù', 'ủ', 'ũ', 'ú', 'ụ']),
    ('ư', ['ừ', 'ử', 'ữ', 'ứ', 'ự']),
    ('y', ['ỳ', 'ỷ', 'ỹ', 'ý', 'ỵ']),
    ('A', ['À', 'Ả', 'Ã', 'Á', 'Ạ']),
    ('Ă', ['Ằ', 'Ẳ', 'Ẵ', 'Ắ', 'Ặ']),
    ('Â', ['Ầ', 'Ẩ', 'Ẫ', 'Ấ', 'Ậ']),
    ('E', ['È', 'Ẻ', 'Ẽ', 'É', 'Ẹ']),
    ('Ê', ['Ề', 'Ể', 'Ễ', 'Ế', 'Ệ']),
    ('I', ['Ì', 'Ỉ', 'Ĩ', 'Í', 'Ị']),
    ('O', ['Ò', 'Ỏ', 'Õ', 'Ó', 'Ọ']),
    ('Ô', ['Ồ', 'Ổ', 'Ỗ', 'Ố', 'Ộ']),
    ('Ơ', ['Ờ', 'Ở', 'Ỡ', 'Ớ', 'Ợ']),
    ('U', ['Ù', 'Ủ', 'Ũ', 'Ú', 'Ụ']),
    ('Ư', ['Ừ', 'Ử', 'Ữ', 'Ứ', 'Ự']),
    ('Y', ['Ỳ', 'Ỷ', 'Ỹ', 'Ý', 'Ỵ']),
];

const VIET_TONE_MARKS: [char; 5] = ['\u{0300}', '\u{0309}', '\u{0303}', '\u{0301}', '\u{0323}'];

fn tone_index(ch: char) -> Option<usize> {
    VIET_TONE_MARKS.iter().position(|&t| t == ch)
}

fn compose_vietnamese_pair(base: char, tone: char) -> Option<char> {
    let tidx = tone_index(tone)?;
    VIET_NFC_TABLE
        .iter()
        .find(|&&(b, _)| b == base)
        .map(|&(_, forms)| forms[tidx])
}

/// Composes Windows-1258 `(vowel + combining tone mark)` sequences into standard NFC Vietnamese.
fn compose_vietnamese_nfc(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    let mut chars = s.chars().peekable();
    while let Some(ch) = chars.next() {
        if let Some(&next) = chars.peek() {
            if let Some(composed) = compose_vietnamese_pair(ch, next) {
                chars.next();
                out.push(composed);
                continue;
            }
        }
        out.push(ch);
    }
    out
}

/// Decomposes precomposed Vietnamese toned vowels into Windows-1258 `(base_vowel, combining_tone)`.
fn decompose_vietnamese_for_1258(s: &str) -> String {
    let mut out = String::with_capacity(s.len() + 16);
    for ch in s.chars() {
        let mut found = None;
        for &(base, forms) in VIET_NFC_TABLE {
            if let Some(tidx) = forms.iter().position(|&f| f == ch) {
                found = Some((base, VIET_TONE_MARKS[tidx]));
                break;
            }
        }
        if let Some((base, tone)) = found {
            out.push(base);
            out.push(tone);
        } else {
            out.push(ch);
        }
    }
    out
}

fn is_win1258_vowel_byte(b: u8) -> bool {
    matches!(
        b,
        b'A' | b'E'
            | b'I'
            | b'O'
            | b'U'
            | b'Y'
            | b'a'
            | b'e'
            | b'i'
            | b'o'
            | b'u'
            | b'y'
            | 0xC2
            | 0xE2
            | 0xC3
            | 0xE3
            | 0xCA
            | 0xEA
            | 0xD4
            | 0xF4
            | 0xD5
            | 0xF5
            | 0xDD
            | 0xFD
    )
}

fn is_win1258_tone_byte(b: u8) -> bool {
    matches!(b, 0xCC | 0xD2 | 0xDE | 0xEC | 0xF2)
}

/// Auto-detects text encoding from BOM markers, strict UTF-8 validity, and Windows-1258/1252 heuristics.
pub fn detect_encoding(bytes: &[u8]) -> CsvEncoding {
    if bytes.starts_with(b"\xEF\xBB\xBF") {
        return CsvEncoding::Utf8Bom;
    }
    if bytes.starts_with(b"\xFF\xFE") {
        return CsvEncoding::Utf16Le;
    }
    if bytes.starts_with(b"\xFE\xFF") {
        return CsvEncoding::Utf16Be;
    }

    // Heuristic for BOM-less UTF-16 (valid CSV never contains raw NUL bytes in UTF-8)
    if bytes.len() >= 2 && bytes.len().is_multiple_of(2) && bytes.contains(&0) {
        let pairs = bytes.len() / 2;
        let even_zeros = bytes.iter().step_by(2).filter(|&&b| b == 0).count();
        let odd_zeros = bytes.iter().skip(1).step_by(2).filter(|&&b| b == 0).count();
        if odd_zeros * 4 >= pairs && even_zeros * 10 < pairs {
            return CsvEncoding::Utf16Le;
        }
        if even_zeros * 4 >= pairs && odd_zeros * 10 < pairs {
            return CsvEncoding::Utf16Be;
        }
    }

    match std::str::from_utf8(bytes) {
        Ok(_) => return CsvEncoding::Utf8,
        Err(err)
            if err.error_len().is_none()
                && err.valid_up_to() > 0
                && bytes.len().saturating_sub(err.valid_up_to()) < 4 =>
        {
            return CsvEncoding::Utf8;
        }
        Err(_) => {}
    }

    // Bytes 0x8A, 0x8E, 0x9A, 0x9E are defined in Windows-1252 (Š, Ž, š, ž) and unmapped in 1258.
    if bytes
        .iter()
        .any(|&b| matches!(b, 0x8A | 0x8E | 0x9A | 0x9E))
    {
        return CsvEncoding::Windows1252;
    }

    // Strongest Windows-1258 signal: combining tone mark immediately following a Windows-1258 vowel.
    for w in bytes.windows(2) {
        if is_win1258_vowel_byte(w[0]) && is_win1258_tone_byte(w[1]) {
            return CsvEncoding::Windows1258;
        }
    }

    // Đ/đ (0xD0/0xF0) and Dong symbol ₫ (0xFE) strongly indicate Vietnamese Windows-1258.
    if bytes.iter().any(|&b| matches!(b, 0xD0 | 0xF0 | 0xFE)) {
        return CsvEncoding::Windows1258;
    }

    // Check Ơ/ơ (0xD5/0xF5), Ư/ư (0xDD/0xFD), Ă/ă (0xC3/0xE3) when not obvious Portuguese ão/õe.
    for (idx, &b) in bytes.iter().enumerate() {
        if matches!(b, 0xD5 | 0xF5 | 0xDD | 0xFD | 0xC3 | 0xE3) {
            let next = bytes.get(idx + 1).copied();
            let portuguese_diphthong = matches!(
                (b, next),
                (0xE3, Some(b'o' | b'e' | b'O' | b'E')) | (0xF5, Some(b'e' | b'E'))
            );
            if !portuguese_diphthong {
                return CsvEncoding::Windows1258;
            }
        }
    }

    CsvEncoding::Windows1252
}

/// Decodes raw CSV bytes using the requested (or auto-detected) encoding into UTF-8 text.
pub fn decode_csv_bytes(
    bytes: &[u8],
    encoding: CsvEncoding,
) -> Result<(String, CsvEncoding), GridError> {
    let resolved = if encoding == CsvEncoding::Auto {
        detect_encoding(bytes)
    } else {
        encoding
    };

    let decoded = match resolved {
        CsvEncoding::Auto => unreachable!("Auto resolved above"),
        CsvEncoding::Utf8 | CsvEncoding::Utf8Bom => {
            let slice = bytes.strip_prefix(b"\xEF\xBB\xBF").unwrap_or(bytes);
            let (cow, _) = UTF_8.decode_without_bom_handling(slice);
            cow.into_owned()
        }
        CsvEncoding::Utf16Le => {
            let slice = bytes.strip_prefix(b"\xFF\xFE").unwrap_or(bytes);
            let (cow, _) = UTF_16LE.decode_without_bom_handling(slice);
            cow.into_owned()
        }
        CsvEncoding::Utf16Be => {
            let slice = bytes.strip_prefix(b"\xFE\xFF").unwrap_or(bytes);
            let (cow, _) = UTF_16BE.decode_without_bom_handling(slice);
            cow.into_owned()
        }
        CsvEncoding::Windows1258 => {
            let (cow, _) = WINDOWS_1258.decode_without_bom_handling(bytes);
            compose_vietnamese_nfc(&cow)
        }
        CsvEncoding::Windows1252 => {
            let (cow, _) = WINDOWS_1252.decode_without_bom_handling(bytes);
            cow.into_owned()
        }
    };

    Ok((decoded, resolved))
}

/// Auto-detects the delimiter (`,`, `;`, `\t`, `|`) from sample logical records while ignoring quoted text.
pub fn detect_delimiter(text: &str) -> char {
    const CANDIDATES: [char; 4] = [',', ';', '\t', '|'];
    const MAX_SAMPLE_LINES: usize = 20;

    let mut per_line_counts: Vec<[usize; 4]> = Vec::new();
    let mut cur = [0usize; 4];
    let mut line_has_content = false;
    let mut in_quotes = false;
    let mut at_field_start = true;
    let mut chars = text.chars().peekable();

    while let Some(ch) = chars.next() {
        if in_quotes {
            if ch == '"' {
                if chars.peek() == Some(&'"') {
                    chars.next();
                } else {
                    in_quotes = false;
                }
            }
            line_has_content = true;
            continue;
        }

        if at_field_start && ch == '"' {
            in_quotes = true;
            at_field_start = false;
            line_has_content = true;
            continue;
        }

        match ch {
            '\r' => {
                if chars.peek() == Some(&'\n') {
                    chars.next();
                }
                if line_has_content {
                    per_line_counts.push(cur);
                    cur = [0; 4];
                    line_has_content = false;
                    if per_line_counts.len() >= MAX_SAMPLE_LINES {
                        break;
                    }
                }
                at_field_start = true;
            }
            '\n' => {
                if line_has_content {
                    per_line_counts.push(cur);
                    cur = [0; 4];
                    line_has_content = false;
                    if per_line_counts.len() >= MAX_SAMPLE_LINES {
                        break;
                    }
                }
                at_field_start = true;
            }
            other => {
                line_has_content = true;
                if let Some(idx) = CANDIDATES.iter().position(|&c| c == other) {
                    cur[idx] += 1;
                    at_field_start = true;
                } else {
                    at_field_start = false;
                }
            }
        }
    }

    if line_has_content && per_line_counts.len() < MAX_SAMPLE_LINES {
        per_line_counts.push(cur);
    }

    if per_line_counts.is_empty() {
        return ',';
    }

    let num_lines = per_line_counts.len();
    let mut best_idx = 0usize;
    let mut best_score: Option<(usize, usize, usize, usize)> = None;

    for idx in 0..CANDIDATES.len() {
        let nonzero_lines = per_line_counts.iter().filter(|row| row[idx] > 0).count();
        if nonzero_lines == 0 {
            continue;
        }
        let min_c = per_line_counts
            .iter()
            .map(|row| row[idx])
            .min()
            .unwrap_or(0);
        let max_c = per_line_counts
            .iter()
            .map(|row| row[idx])
            .max()
            .unwrap_or(0);
        let total: usize = per_line_counts.iter().map(|row| row[idx]).sum();
        let all_consistent = usize::from(nonzero_lines == num_lines && min_c == max_c);
        // Higher tuple = better: consistent positive count across all lines > count of positive lines > total hits > reverse tie-break
        let spread_penalty = max_c.saturating_sub(min_c);
        let stability = usize::MAX.saturating_sub(spread_penalty);
        let score = (all_consistent, nonzero_lines, stability, total);
        if best_score.is_none_or(|cur_best| score > cur_best) {
            best_score = Some(score);
            best_idx = idx;
        }
    }

    if best_score.is_some() {
        CANDIDATES[best_idx]
    } else {
        ','
    }
}

/// Streaming RFC-4180 CSV/TSV parser supporting quoted newlines, escaped quotes `""`, and custom delimiters.
pub fn parse_csv_text(text: &str, delimiter: char) -> Vec<Vec<String>> {
    let mut rows: Vec<Vec<String>> = Vec::new();
    let mut current_row: Vec<String> = Vec::new();
    let mut field = String::new();
    let mut in_quotes = false;
    let mut at_field_start = true;
    let mut row_started = false;

    let mut chars = text.chars().peekable();
    while let Some(ch) = chars.next() {
        if in_quotes {
            if ch == '"' {
                if chars.peek() == Some(&'"') {
                    chars.next();
                    field.push('"');
                } else {
                    in_quotes = false;
                }
            } else if ch == '\r' {
                if chars.peek() == Some(&'\n') {
                    chars.next();
                }
                field.push('\n');
            } else {
                field.push(ch);
            }
            continue;
        }

        if at_field_start && ch == '"' {
            in_quotes = true;
            at_field_start = false;
            row_started = true;
            continue;
        }

        if ch == delimiter {
            current_row.push(std::mem::take(&mut field));
            at_field_start = true;
            row_started = true;
        } else if ch == '\r' || ch == '\n' {
            if ch == '\r' && chars.peek() == Some(&'\n') {
                chars.next();
            }
            if row_started || !current_row.is_empty() || !field.is_empty() {
                current_row.push(std::mem::take(&mut field));
                rows.push(std::mem::take(&mut current_row));
            }
            at_field_start = true;
            row_started = false;
        } else {
            field.push(ch);
            at_field_start = false;
            row_started = true;
        }
    }

    if row_started || !current_row.is_empty() || !field.is_empty() {
        current_row.push(field);
        rows.push(current_row);
    }

    rows
}

/// Parses raw CSV bytes using the given `CsvOptions` (auto-detecting encoding / delimiter if needed).
pub fn parse_csv_bytes(bytes: &[u8], options: CsvOptions) -> Result<Vec<Vec<String>>, GridError> {
    let (text, _) = decode_csv_bytes(bytes, options.encoding)?;
    let delim = if options.delimiter == '\0' {
        detect_delimiter(&text)
    } else {
        options.delimiter
    };
    Ok(parse_csv_text(&text, delim))
}

/// Inspects raw CSV bytes and returns `(detected_encoding, detected_delimiter, preview_rows)`.
pub fn detect_csv_metadata(
    bytes: &[u8],
    encoding: CsvEncoding,
    delimiter: Option<char>,
    max_preview_rows: usize,
) -> Result<(CsvEncoding, char, Vec<Vec<String>>), GridError> {
    let resolved = if encoding == CsvEncoding::Auto {
        detect_encoding(bytes)
    } else {
        encoding
    };
    let slice = if matches!(resolved, CsvEncoding::Utf8 | CsvEncoding::Utf8Bom) {
        let body = bytes.strip_prefix(b"\xEF\xBB\xBF").unwrap_or(bytes);
        match std::str::from_utf8(body) {
            Ok(_) => bytes,
            Err(err)
                if err.error_len().is_none()
                    && err.valid_up_to() > 0
                    && body.len().saturating_sub(err.valid_up_to()) < 4 =>
            {
                let prefix_len = (bytes.len() - body.len()) + err.valid_up_to();
                &bytes[..prefix_len]
            }
            Err(_) => bytes,
        }
    } else {
        bytes
    };

    let (text, actual_enc) = decode_csv_bytes(slice, resolved)?;
    let actual_delim = delimiter.unwrap_or_else(|| detect_delimiter(&text));
    let mut rows = parse_csv_text(&text, actual_delim);
    if max_preview_rows > 0 && rows.len() > max_preview_rows {
        rows.truncate(max_preview_rows);
    }
    Ok((actual_enc, actual_delim, rows))
}

fn validate_rows_bounds(
    rows: &[Vec<String>],
    start_row: u32,
    start_col: u16,
) -> Result<(), GridError> {
    for (r_idx, row_vals) in rows.iter().enumerate() {
        let row_u32 = u32::try_from(r_idx)
            .ok()
            .and_then(|r| start_row.checked_add(r))
            .ok_or(GridError::RowOutOfBounds {
                row: u32::MAX,
                max: crate::MAX_ROWS,
            })?;
        crate::grid::coord::validate_row(row_u32)?;
        for c_idx in 0..row_vals.len() {
            let col_u16 = u16::try_from(c_idx)
                .ok()
                .and_then(|c| start_col.checked_add(c))
                .ok_or(GridError::ColOutOfBounds {
                    col: MAX_COLS,
                    max: MAX_COLS,
                })?;
            let _ = CellCoord::new(row_u32, col_u16)?;
        }
    }
    Ok(())
}

/// Phone numbers, codes and card numbers would lose their zeros or digits as numbers.
fn is_code_not_number(raw: &str) -> bool {
    let t = raw.trim();
    t.bytes().all(|b| b.is_ascii_digit()) && ((t.len() > 1 && t.starts_with('0')) || t.len() > 15)
}

fn populate_sheet_from_rows(
    wb: &mut Workbook,
    sheet: &str,
    rows: Vec<Vec<String>>,
    start_row: u32,
    start_col: u16,
) -> Result<(usize, usize), GridError> {
    validate_rows_bounds(&rows, start_row, start_col)?;
    let mut max_cols = 0usize;
    let total_rows = rows.len();
    let text_style = wb.styles_mut().intern(crate::grid::CellStyle {
        num_format: "@".to_string(),
        ..Default::default()
    });

    for (r_idx, row_vals) in rows.into_iter().enumerate() {
        let row_u32 = start_row + (r_idx as u32);
        max_cols = max_cols.max(row_vals.len());
        for (c_idx, raw) in row_vals.into_iter().enumerate() {
            let col_u16 = start_col + (c_idx as u16);
            if !raw.is_empty() {
                if is_code_not_number(&raw) {
                    let coord = CellCoord::new(row_u32, col_u16)?;
                    let ws = wb.sheet_mut(sheet)?;
                    if ws.effective_style_id(coord) == 0 {
                        ws.set_record(
                            coord,
                            Some(crate::grid::CellRecord::empty_with_style(text_style)),
                        );
                    }
                }
                wb.set_cell_input_direct(sheet, row_u32, col_u16, &raw)?;
            }
        }
    }

    wb.eval_if_auto();
    Ok((total_rows, max_cols))
}

/// Imports CSV bytes into a fresh `Workbook`, returning `(workbook, encoding, delimiter)`.
pub fn import_csv_into_workbook(
    bytes: &[u8],
    options: Option<CsvOptions>,
) -> Result<(Workbook, CsvEncoding, char), GridError> {
    let opts = options.unwrap_or(CsvOptions {
        delimiter: '\0',
        encoding: CsvEncoding::Auto,
    });
    let (text, actual_enc) = decode_csv_bytes(bytes, opts.encoding)?;
    let actual_delim = if opts.delimiter == '\0' {
        detect_delimiter(&text)
    } else {
        opts.delimiter
    };
    let rows = parse_csv_text(&text, actual_delim);
    let mut wb = Workbook::new();
    let _ = populate_sheet_from_rows(&mut wb, "Sheet1", rows, 0, 0)?;
    Ok((wb, actual_enc, actual_delim))
}

/// Imports CSV bytes into an existing `Workbook` atomically (staging before committing so `*wb` is
/// never mutated when bounds or sheet validation fails).
#[allow(clippy::too_many_arguments)]
pub fn import_csv_bytes_into(
    wb: &mut Workbook,
    bytes: &[u8],
    encoding: CsvEncoding,
    delimiter: Option<char>,
    sheet: Option<&str>,
    start_row: u32,
    start_col: u16,
    clear_sheet: bool,
) -> Result<(CsvEncoding, char, usize, usize), GridError> {
    let (text, actual_enc) = decode_csv_bytes(bytes, encoding)?;
    let actual_delim = delimiter.unwrap_or_else(|| detect_delimiter(&text));
    let rows = parse_csv_text(&text, actual_delim);
    validate_rows_bounds(&rows, start_row, start_col)?;

    let full_replace = sheet.is_none() && start_row == 0 && start_col == 0 && clear_sheet;
    let mut staged = if full_replace {
        Workbook::new()
    } else {
        wb.clone()
    };

    let target_sheet = if let Some(name) = sheet {
        if staged.sheet_index(name).is_none() {
            staged.add_sheet_direct(name)?;
        } else {
            staged.ensure_sheet_contents_unlocked(name)?;
            if clear_sheet {
                clear_sheet_contents(&mut staged, name)?;
            }
        }
        staged.sheet(name)?.name().to_string()
    } else {
        let first_name = staged
            .sheet_names()
            .first()
            .copied()
            .unwrap_or("Sheet1")
            .to_string();
        if !full_replace {
            staged.ensure_sheet_contents_unlocked(&first_name)?;
        }
        first_name
    };

    let (row_count, col_count) =
        populate_sheet_from_rows(&mut staged, &target_sheet, rows, start_row, start_col)?;
    *wb = staged;
    Ok((actual_enc, actual_delim, row_count, col_count))
}

/// Reads a CSV/TSV file from disk into `Workbook`.
#[allow(clippy::too_many_arguments)]
pub fn import_csv_path_into(
    wb: &mut Workbook,
    path: &Path,
    encoding: CsvEncoding,
    delimiter: Option<char>,
    sheet: Option<&str>,
    start_row: u32,
    start_col: u16,
    clear_sheet: bool,
) -> Result<(CsvEncoding, char, usize, usize), GridError> {
    let bytes = fs::read(path)?;
    import_csv_bytes_into(
        wb,
        &bytes,
        encoding,
        delimiter,
        sheet,
        start_row,
        start_col,
        clear_sheet,
    )
}

fn clear_sheet_contents(wb: &mut Workbook, sheet: &str) -> Result<(), GridError> {
    let bounds = wb.sheet(sheet)?.used_range();
    if let Some(((r0, c0), (r1, c1))) = bounds {
        let existing: Vec<CellCoord> = wb
            .iter_non_empty_cells(sheet, r0, c0, r1, c1)?
            .into_iter()
            .map(|(r, c, _, _)| CellCoord { row: r, col: c })
            .collect();
        {
            let ws = wb.sheet_mut(sheet)?;
            for &coord in &existing {
                ws.set_record(coord, None);
            }
        }
        for coord in existing {
            wb.mark_cell_dirty(sheet, coord);
        }
    }
    Ok(())
}

fn quote_csv_field(text: &str, delimiter: char) -> String {
    let needs_quote = text.contains(delimiter)
        || text.contains('"')
        || text.contains('\n')
        || text.contains('\r');
    if !needs_quote {
        return text.to_owned();
    }
    let mut out = String::with_capacity(text.len() + 4);
    out.push('"');
    for ch in text.chars() {
        if ch == '"' {
            out.push_str("\"\"");
        } else {
            out.push(ch);
        }
    }
    out.push('"');
    out
}

fn encode_csv_text(text: &str, encoding: CsvEncoding) -> Vec<u8> {
    match encoding {
        CsvEncoding::Auto | CsvEncoding::Utf8 => text.as_bytes().to_vec(),
        CsvEncoding::Utf8Bom => {
            let mut out = Vec::with_capacity(3 + text.len());
            out.extend_from_slice(b"\xEF\xBB\xBF");
            out.extend_from_slice(text.as_bytes());
            out
        }
        CsvEncoding::Utf16Le => {
            let mut out = Vec::with_capacity(2 + text.len() * 2);
            out.extend_from_slice(b"\xFF\xFE");
            for u in text.encode_utf16() {
                out.extend_from_slice(&u.to_le_bytes());
            }
            out
        }
        CsvEncoding::Utf16Be => {
            let mut out = Vec::with_capacity(2 + text.len() * 2);
            out.extend_from_slice(b"\xFE\xFF");
            for u in text.encode_utf16() {
                out.extend_from_slice(&u.to_be_bytes());
            }
            out
        }
        CsvEncoding::Windows1258 => {
            let decomposed = decompose_vietnamese_for_1258(text);
            WINDOWS_1258.encode(&decomposed).0.into_owned()
        }
        CsvEncoding::Windows1252 => WINDOWS_1252.encode(text).0.into_owned(),
    }
}

/// Exports a worksheet to RFC-4180 CSV bytes using the specified delimiter and encoding.
pub fn export_sheet_csv(
    wb: &Workbook,
    sheet: &str,
    options: CsvOptions,
) -> Result<Vec<u8>, GridError> {
    let ws = wb.sheet(sheet)?;
    let delim = if options.delimiter == '\0' {
        ','
    } else {
        options.delimiter
    };
    let Some(((_, _), (ur1, uc1))) = ws.used_range() else {
        return Ok(encode_csv_text("", options.encoding));
    };

    let cell_area = (ur1 as u64 + 1).saturating_mul(uc1 as u64 + 1);
    if cell_area > 5_000_000 {
        return Err(GridError::Ooxml(format!(
            "used range ({}x{}) exceeds CSV dense export limit",
            ur1 + 1,
            uc1 + 1
        )));
    }

    let entries = wb.export_cell_texts(sheet, ur1, uc1)?;
    let mut grid = vec![vec![String::new(); uc1 as usize + 1]; ur1 as usize + 1];
    for (r, c, disp) in entries {
        grid[r as usize][c as usize] = quote_csv_field(&disp, delim);
    }

    let mut out = String::new();
    let delim_str = delim.to_string();
    for (idx, row) in grid.iter().enumerate() {
        if idx > 0 {
            out.push_str("\r\n");
        }
        out.push_str(&row.join(&delim_str));
    }
    if !grid.is_empty() {
        out.push_str("\r\n");
    }

    Ok(encode_csv_text(&out, options.encoding))
}

/// Alias matching `export_sheet_csv_bytes` naming.
pub fn export_sheet_csv_bytes(
    wb: &Workbook,
    sheet: &str,
    options: CsvOptions,
) -> Result<Vec<u8>, GridError> {
    export_sheet_csv(wb, sheet, options)
}

/// Writes an exported worksheet CSV/TSV file directly to disk.
pub fn export_sheet_csv_path(
    wb: &Workbook,
    sheet: &str,
    path: &Path,
    options: CsvOptions,
) -> Result<(), GridError> {
    let bytes = export_sheet_csv(wb, sheet, options)?;
    crate::safe_write::write_file(path, &bytes)?;
    Ok(())
}

/// Splits a single cell string using delimited Text-to-Columns rules.
pub fn split_delimited_line(
    input: &str,
    delimiters: &str,
    consecutive_delims_as_one: bool,
    text_qualifier: Option<char>,
) -> Vec<String> {
    if input.is_empty() {
        return Vec::new();
    }

    let delim_chars: Vec<char> = delimiters.chars().collect();
    if delim_chars.is_empty() && text_qualifier.is_none() {
        return vec![input.to_owned()];
    }

    let mut fields: Vec<String> = Vec::new();
    let mut cur = String::new();
    let mut in_quote = false;
    let mut at_field_start = true;
    let mut emitted_any = false;
    let mut chars = input.chars().peekable();

    while let Some(ch) = chars.next() {
        if in_quote {
            if Some(ch) == text_qualifier {
                if chars.peek() == text_qualifier.as_ref() {
                    chars.next();
                    cur.push(ch);
                } else {
                    in_quote = false;
                }
            } else {
                cur.push(ch);
            }
            continue;
        }

        if at_field_start && Some(ch) == text_qualifier {
            in_quote = true;
            at_field_start = false;
            emitted_any = true;
            continue;
        }

        if delim_chars.contains(&ch) {
            if consecutive_delims_as_one {
                if !at_field_start {
                    fields.push(std::mem::take(&mut cur));
                    at_field_start = true;
                }
            } else {
                fields.push(std::mem::take(&mut cur));
                at_field_start = true;
                emitted_any = true;
            }
        } else {
            cur.push(ch);
            at_field_start = false;
            emitted_any = true;
        }
    }

    if !consecutive_delims_as_one {
        if emitted_any || !cur.is_empty() {
            fields.push(cur);
        }
    } else if !at_field_start || !cur.is_empty() {
        fields.push(cur);
    }

    fields
}

/// Splits a single cell string according to character widths (`split_widths`), emitting a trailing
/// slice if non-empty characters remain.
pub fn split_fixed_line(input: &str, split_widths: &[usize]) -> Vec<String> {
    if input.is_empty() {
        return Vec::new();
    }
    if split_widths.is_empty() {
        return vec![input.trim().to_owned()];
    }

    let chars: Vec<char> = input.chars().collect();
    let mut pos = 0usize;
    let mut fields = Vec::with_capacity(split_widths.len() + 1);

    for &w in split_widths {
        if pos >= chars.len() {
            break;
        }
        let end = pos.saturating_add(w).min(chars.len());
        let slice: String = chars[pos..end].iter().collect();
        fields.push(slice.trim().to_owned());
        pos = end;
    }

    if pos < chars.len() {
        let rem: String = chars[pos..].iter().collect();
        let trimmed = rem.trim().to_owned();
        if !trimmed.is_empty() {
            fields.push(trimmed);
        }
    }

    fields
}

fn commit_split_rows(
    wb: &mut Workbook,
    history: &mut CommandHistory,
    sheet: &str,
    src_col: u16,
    dest_col: u16,
    split_rows: Vec<(u32, Vec<String>)>,
) -> Result<bool, GridError> {
    if split_rows.is_empty() {
        return Ok(false);
    }

    let max_cols_out = split_rows
        .iter()
        .map(|(_, parts)| parts.len())
        .max()
        .unwrap_or(0);

    if max_cols_out > 0 {
        let last_col_usize = (dest_col as usize) + max_cols_out - 1;
        if last_col_usize >= MAX_COLS as usize {
            return Err(GridError::ColOutOfBounds {
                col: MAX_COLS,
                max: MAX_COLS,
            });
        }
    }

    let mut edits: Vec<(CellCoord, String)> = Vec::new();
    for (row, parts) in split_rows {
        if max_cols_out == 0 {
            if dest_col == src_col {
                edits.push((CellCoord::new(row, src_col)?, String::new()));
            }
            continue;
        }
        for col_offset in 0..max_cols_out {
            let target_col = dest_col + (col_offset as u16);
            let coord = CellCoord::new(row, target_col)?;
            let val = parts.get(col_offset).cloned().unwrap_or_default();
            edits.push((coord, val));
        }
    }

    if edits.is_empty() {
        return Ok(false);
    }

    history.execute(Box::new(SetRangeCommand::new(sheet, edits)), wb)?;
    wb.eval_if_auto();
    Ok(true)
}

/// Splits cell text in `[r0..=r1, c0]` across columns starting at `dest_col` (default `c0`)
/// using delimited rules and commits all writes as ONE atomic `SetRangeCommand`.
/// Returns `true` if a command was pushed to `history`.
#[allow(clippy::too_many_arguments)]
pub fn text_to_columns_delimited(
    wb: &mut Workbook,
    history: &mut CommandHistory,
    sheet: &str,
    r0: u32,
    c0: u16,
    r1: u32,
    delimiters: &str,
    consecutive_delims_as_one: bool,
    text_qualifier: Option<char>,
    dest_col: Option<u16>,
) -> Result<bool, GridError> {
    let row_min = r0.min(r1);
    let row_max = r0.max(r1);
    let _ = CellCoord::new(row_min, c0)?;
    let _ = CellCoord::new(row_max, c0)?;
    let target_start_col = dest_col.unwrap_or(c0);
    let _ = CellCoord::new(row_min, target_start_col)?;
    let canonical_sheet = wb.sheet(sheet)?.name().to_string();

    let populated = wb.iter_non_empty_cells(&canonical_sheet, row_min, c0, row_max, c0)?;
    let mut split_rows = Vec::with_capacity(populated.len());
    for (r, _c, display, _) in populated {
        let parts = split_delimited_line(
            &display,
            delimiters,
            consecutive_delims_as_one,
            text_qualifier,
        );
        split_rows.push((r, parts));
    }

    commit_split_rows(
        wb,
        history,
        &canonical_sheet,
        c0,
        target_start_col,
        split_rows,
    )
}

/// Splits cell text in `[r0..=r1, c0]` across columns starting at `dest_col` (default `c0`)
/// using fixed column widths and commits all writes as ONE atomic `SetRangeCommand`.
/// Returns `true` if a command was pushed to `history`.
#[allow(clippy::too_many_arguments)]
pub fn text_to_columns_fixed(
    wb: &mut Workbook,
    history: &mut CommandHistory,
    sheet: &str,
    r0: u32,
    c0: u16,
    r1: u32,
    split_widths: &[usize],
    dest_col: Option<u16>,
) -> Result<bool, GridError> {
    if split_widths.is_empty() || split_widths.contains(&0) {
        return Err(GridError::InvalidSearchOption(
            "split_widths must contain positive column widths".to_string(),
        ));
    }

    let row_min = r0.min(r1);
    let row_max = r0.max(r1);
    let _ = CellCoord::new(row_min, c0)?;
    let _ = CellCoord::new(row_max, c0)?;
    let target_start_col = dest_col.unwrap_or(c0);
    let _ = CellCoord::new(row_min, target_start_col)?;
    let canonical_sheet = wb.sheet(sheet)?.name().to_string();

    let populated = wb.iter_non_empty_cells(&canonical_sheet, row_min, c0, row_max, c0)?;
    let mut split_rows = Vec::with_capacity(populated.len());
    for (r, _c, display, _) in populated {
        let parts = split_fixed_line(&display, split_widths);
        split_rows.push((r, parts));
    }

    commit_split_rows(
        wb,
        history,
        &canonical_sheet,
        c0,
        target_start_col,
        split_rows,
    )
}
