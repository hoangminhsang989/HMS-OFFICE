use serde::{Deserialize, Serialize};

use super::GridError;
use crate::{MAX_COLS, MAX_ROWS};

/// 0-based Excel cell coordinate bounded by `MAX_ROWS` x `MAX_COLS`.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, PartialOrd, Ord, Serialize, Deserialize)]
pub struct CellCoord {
    pub row: u32,
    pub col: u16,
}

/// Inclusive 0-based rectangular bounds `((min_row, min_col), (max_row, max_col))`.
pub type CellBounds = ((u32, u16), (u32, u16));

impl CellCoord {
    /// Validates and constructs a 0-based `CellCoord`.
    pub fn new(row: u32, col: u16) -> Result<Self, GridError> {
        validate_row(row)?;
        validate_col(col)?;
        Ok(Self { row, col })
    }

    /// Parses an A1 reference such as `"A1"` or `"XFD1048576"` into a 0-based `CellCoord`.
    pub fn from_a1(s: &str) -> Result<Self, GridError> {
        if s.is_empty() {
            return Err(GridError::InvalidA1(s.to_string()));
        }

        let split_idx = s
            .bytes()
            .position(|b| !b.is_ascii_alphabetic())
            .ok_or_else(|| GridError::InvalidA1(s.to_string()))?;

        if split_idx == 0 {
            return Err(GridError::InvalidA1(s.to_string()));
        }

        let (col_part, row_part) = s.split_at(split_idx);
        if row_part.is_empty()
            || row_part.starts_with('0')
            || !row_part.bytes().all(|b| b.is_ascii_digit())
        {
            return Err(GridError::InvalidA1(s.to_string()));
        }

        let col = letters_to_col(col_part).map_err(|_| GridError::InvalidA1(s.to_string()))?;
        let row_1based: u32 = row_part
            .parse()
            .map_err(|_| GridError::InvalidA1(s.to_string()))?;
        if row_1based == 0 || row_1based > MAX_ROWS {
            return Err(GridError::RowOutOfBounds {
                row: row_1based.saturating_sub(1),
                max: MAX_ROWS,
            });
        }

        Ok(Self {
            row: row_1based - 1,
            col,
        })
    }

    /// Formats this coordinate in canonical uppercase A1 notation.
    pub fn to_a1(&self) -> String {
        format!("{}{}", col_to_letters(self.col), self.row + 1)
    }

    pub fn as_tuple(&self) -> (u32, u16) {
        (self.row, self.col)
    }
}

impl PartialEq<(u32, u16)> for CellCoord {
    fn eq(&self, other: &(u32, u16)) -> bool {
        self.row == other.0 && self.col == other.1
    }
}

/// Validates a 0-based row index against `MAX_ROWS`.
pub fn validate_row(row: u32) -> Result<(), GridError> {
    if row >= MAX_ROWS {
        return Err(GridError::RowOutOfBounds { row, max: MAX_ROWS });
    }
    Ok(())
}

/// Validates a 0-based column index against `MAX_COLS`.
pub fn validate_col(col: u16) -> Result<(), GridError> {
    if col >= MAX_COLS {
        return Err(GridError::ColOutOfBounds { col, max: MAX_COLS });
    }
    Ok(())
}

/// Converts Excel column letters (`"A"`..`"XFD"`) into a 0-based column index.
pub fn letters_to_col(letters: &str) -> Result<u16, GridError> {
    if letters.is_empty() || letters.len() > 3 {
        return Err(GridError::InvalidColumn(letters.to_string()));
    }

    let mut col_1based: u32 = 0;
    for byte in letters.bytes() {
        let upper = byte.to_ascii_uppercase();
        if !upper.is_ascii_uppercase() {
            return Err(GridError::InvalidColumn(letters.to_string()));
        }
        col_1based = col_1based * 26 + (upper - b'A') as u32 + 1;
        if col_1based > MAX_COLS as u32 {
            return Err(GridError::ColOutOfBounds {
                col: (col_1based - 1).min(u16::MAX as u32) as u16,
                max: MAX_COLS,
            });
        }
    }

    Ok((col_1based - 1) as u16)
}

/// Converts a 0-based column index into uppercase Excel column letters.
pub fn col_to_letters(col: u16) -> String {
    let mut n = col as u32 + 1;
    let mut chars = Vec::with_capacity(4);
    while n > 0 {
        n -= 1;
        chars.push(b'A' + (n % 26) as u8);
        n /= 26;
    }
    chars.reverse();
    String::from_utf8(chars).expect("column letters are valid ASCII")
}

/// Bounds-checked variant of `col_to_letters`.
pub fn try_col_to_letters(col: u16) -> Result<String, GridError> {
    validate_col(col)?;
    Ok(col_to_letters(col))
}
