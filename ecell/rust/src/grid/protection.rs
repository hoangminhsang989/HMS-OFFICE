use base64::{engine::general_purpose::STANDARD as B64, Engine as _};
use digest::Digest;
use serde::{Deserialize, Serialize};
use sha1::Sha1;
use sha2::{Sha256, Sha384, Sha512};
use zeroize::Zeroizing;

use super::cf::{format_sqref_str, normalize_sqref, parse_sqref_str};
use super::coord::CellCoord;
use super::GridError;

pub const DEFAULT_PROTECT_SPIN_COUNT: u32 = 100_000;
const MAX_PROTECT_SPIN_COUNT: u32 = 10_000_000;

typelib_enum! {
    /// Worksheet selection restriction matching Excel `XlEnableSelection`.
    pub enum EnableSelection (default = NoRestrictions) {
        NoRestrictions => ("no_restrictions", "xlNoRestrictions", 0),
        UnlockedCells => ("unlocked_cells", "xlUnlockedCells", 1),
        NoSelection => ("no_selection", "xlNoSelection", -4142),
    }
}

/// Computes Excel's legacy 16-bit XOR password verifier hash (`ST_UnsignedShortHex`).
///
/// Empty password returns `0`.
pub fn legacy_sheet_password_hash(password: &str) -> u16 {
    let bytes = password.as_bytes();
    if bytes.is_empty() {
        return 0;
    }
    let mut hash: u16 = 0;
    for &b in bytes.iter().rev() {
        hash = ((hash >> 14) & 0x0001) | ((hash << 1) & 0x7FFF);
        hash ^= b as u16;
    }
    hash = ((hash >> 14) & 0x0001) | ((hash << 1) & 0x7FFF);
    hash ^= bytes.len() as u16;
    hash ^= 0xCE4B;
    hash
}

/// Formats a 16-bit legacy Excel password hash as 4-digit uppercase hex (`XXXX`).
pub fn format_legacy_password_hash(hash: u16) -> String {
    format!("{hash:04X}")
}

/// Parses a 4-hex-digit (or shorter hex) legacy Excel password verifier string.
pub fn parse_legacy_password_hash(raw: &str) -> Option<u16> {
    let trimmed = raw.trim();
    if trimmed.is_empty() || trimmed.len() > 4 || !trimmed.bytes().all(|b| b.is_ascii_hexdigit()) {
        return None;
    }
    u16::from_str_radix(trimmed, 16).ok()
}

/// Supported hash algorithms for ECMA-376 / Excel 2013+ sheet/workbook password verifiers.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum VerifierHashAlg {
    Sha1,
    Sha256,
    Sha384,
    Sha512,
}

impl VerifierHashAlg {
    pub(crate) fn parse(name: &str) -> Option<Self> {
        let norm = name.trim().to_ascii_uppercase().replace(['-', '_'], "");
        match norm.as_str() {
            "SHA1" => Some(Self::Sha1),
            "SHA256" => Some(Self::Sha256),
            "SHA384" => Some(Self::Sha384),
            "SHA512" => Some(Self::Sha512),
            _ => None,
        }
    }

    pub(crate) const fn canonical_name(self) -> &'static str {
        match self {
            Self::Sha1 => "SHA-1",
            Self::Sha256 => "SHA-256",
            Self::Sha384 => "SHA-384",
            Self::Sha512 => "SHA-512",
        }
    }
}

fn constant_time_eq(a: &[u8], b: &[u8]) -> bool {
    if a.len() != b.len() {
        return false;
    }
    let mut diff: u8 = 0;
    for (&x, &y) in a.iter().zip(b.iter()) {
        diff |= x ^ y;
    }
    diff == 0
}

fn utf16le_bytes(s: &str) -> Zeroizing<Vec<u8>> {
    let mut out = Zeroizing::new(Vec::with_capacity(s.len().saturating_mul(2)));
    for unit in s.encode_utf16() {
        out.extend_from_slice(&unit.to_le_bytes());
    }
    out
}

fn iterate_ecma376_hash<D: Digest + Default>(
    salt: &[u8],
    pw_u16: &[u8],
    spin_count: u32,
) -> Zeroizing<Vec<u8>> {
    let mut h = D::new();
    h.update(salt);
    h.update(pw_u16);
    let mut cur = Zeroizing::new(h.finalize().to_vec());
    for i in 0..spin_count {
        let mut iter_h = D::new();
        iter_h.update(&*cur);
        iter_h.update(i.to_le_bytes());
        let next = iter_h.finalize();
        cur.copy_from_slice(&next);
    }
    cur
}

fn compute_ecma376_verifier_hash(
    alg: VerifierHashAlg,
    salt: &[u8],
    password: &str,
    spin_count: u32,
) -> Zeroizing<Vec<u8>> {
    let pw_u16 = utf16le_bytes(password);
    match alg {
        VerifierHashAlg::Sha1 => iterate_ecma376_hash::<Sha1>(salt, &pw_u16, spin_count),
        VerifierHashAlg::Sha256 => iterate_ecma376_hash::<Sha256>(salt, &pw_u16, spin_count),
        VerifierHashAlg::Sha384 => iterate_ecma376_hash::<Sha384>(salt, &pw_u16, spin_count),
        VerifierHashAlg::Sha512 => iterate_ecma376_hash::<Sha512>(salt, &pw_u16, spin_count),
    }
}

/// Password verifier stored on `<sheetProtection>`, `<workbookProtection>`, `<protectedRange>`,
/// or `<fileSharing>`.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub enum PasswordVerifier {
    LegacyXor {
        hash: u16,
    },
    SaltedHash {
        algorithm_name: String,
        salt_b64: String,
        hash_b64: String,
        spin_count: u32,
    },
}

impl PasswordVerifier {
    /// Creates a legacy 16-bit XOR password verifier.
    pub fn legacy_from_password(password: &str) -> Self {
        Self::LegacyXor {
            hash: legacy_sheet_password_hash(password),
        }
    }

    /// Creates a modern salted iterated SHA-512 verifier (`spinCount = 100_000`) matching Excel 16.
    pub fn sha512_from_password(password: &str) -> Result<Self, GridError> {
        let mut salt = Zeroizing::new([0u8; 16]);
        getrandom::getrandom(&mut *salt)
            .map_err(|e| GridError::UnsupportedCrypto(format!("RNG failure: {e}")))?;
        let digest = compute_ecma376_verifier_hash(
            VerifierHashAlg::Sha512,
            &*salt,
            password,
            DEFAULT_PROTECT_SPIN_COUNT,
        );
        Ok(Self::SaltedHash {
            algorithm_name: VerifierHashAlg::Sha512.canonical_name().to_string(),
            salt_b64: B64.encode(*salt),
            hash_b64: B64.encode(&*digest),
            spin_count: DEFAULT_PROTECT_SPIN_COUNT,
        })
    }

    /// Verifies `password` in constant time against this verifier.
    pub fn verify(&self, password: &str) -> bool {
        if password.is_empty() {
            return false;
        }
        match self {
            Self::LegacyXor { hash } => legacy_sheet_password_hash(password) == *hash,
            Self::SaltedHash {
                algorithm_name,
                salt_b64,
                hash_b64,
                spin_count,
            } => {
                if *spin_count > MAX_PROTECT_SPIN_COUNT {
                    return false;
                }
                let Some(alg) = VerifierHashAlg::parse(algorithm_name) else {
                    return false;
                };
                let Ok(salt) = B64.decode(salt_b64.trim()).map(Zeroizing::new) else {
                    return false;
                };
                let Ok(expected) = B64.decode(hash_b64.trim()).map(Zeroizing::new) else {
                    return false;
                };
                let actual = compute_ecma376_verifier_hash(alg, &salt, password, *spin_count);
                constant_time_eq(&actual, &expected)
            }
        }
    }

    pub fn algorithm_name(&self) -> &str {
        match self {
            Self::LegacyXor { .. } => "XOR-16",
            Self::SaltedHash { algorithm_name, .. } => algorithm_name.as_str(),
        }
    }
}

/// Worksheet permission targets checked by runtime protection guards.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum SheetPermission {
    EditCells,
    EditObjects,
    EditScenarios,
    FormatCells,
    FormatColumns,
    FormatRows,
    InsertColumns,
    InsertRows,
    InsertHyperlinks,
    DeleteColumns,
    DeleteRows,
    Sort,
    AutoFilter,
    PivotTables,
}

impl SheetPermission {
    pub const fn label(self) -> &'static str {
        match self {
            Self::EditCells => "edit locked cells",
            Self::EditObjects => "edit drawing objects",
            Self::EditScenarios => "edit scenarios",
            Self::FormatCells => "format cells",
            Self::FormatColumns => "format columns",
            Self::FormatRows => "format rows",
            Self::InsertColumns => "insert columns",
            Self::InsertRows => "insert rows",
            Self::InsertHyperlinks => "insert hyperlinks",
            Self::DeleteColumns => "delete columns",
            Self::DeleteRows => "delete rows",
            Self::Sort => "sort cells",
            Self::AutoFilter => "use AutoFilter",
            Self::PivotTables => "use PivotTables",
        }
    }
}

/// Worksheet protection settings matching OOXML `<sheetProtection>` (ECMA-376 §18.3.1.85).
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct SheetProtection {
    pub sheet: bool,
    pub objects: bool,
    pub scenarios: bool,
    pub allow_select_locked_cells: bool,
    pub allow_select_unlocked_cells: bool,
    pub allow_format_cells: bool,
    pub allow_format_columns: bool,
    pub allow_format_rows: bool,
    pub allow_insert_columns: bool,
    pub allow_insert_rows: bool,
    pub allow_insert_hyperlinks: bool,
    pub allow_delete_columns: bool,
    pub allow_delete_rows: bool,
    pub allow_sort: bool,
    pub allow_auto_filter: bool,
    pub allow_pivot_tables: bool,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub password_verifier: Option<PasswordVerifier>,
}

impl Default for SheetProtection {
    fn default() -> Self {
        Self {
            sheet: true,
            objects: true,
            scenarios: true,
            allow_select_locked_cells: true,
            allow_select_unlocked_cells: true,
            allow_format_cells: false,
            allow_format_columns: false,
            allow_format_rows: false,
            allow_insert_columns: false,
            allow_insert_rows: false,
            allow_insert_hyperlinks: false,
            allow_delete_columns: false,
            allow_delete_rows: false,
            allow_sort: false,
            allow_auto_filter: false,
            allow_pivot_tables: false,
            password_verifier: None,
        }
    }
}

impl SheetProtection {
    /// Returns `true` when any protection aspect (`sheet`, `objects`, or `scenarios`) is active.
    pub const fn is_active(&self) -> bool {
        self.sheet || self.objects || self.scenarios
    }

    /// Maps selection flags to Excel `XlEnableSelection`.
    pub const fn enable_selection(&self) -> EnableSelection {
        match (
            self.allow_select_locked_cells,
            self.allow_select_unlocked_cells,
        ) {
            (false, false) => EnableSelection::NoSelection,
            (false, true) => EnableSelection::UnlockedCells,
            (true, _) => EnableSelection::NoRestrictions,
        }
    }

    /// Updates `allow_select_locked_cells` and `allow_select_unlocked_cells` from `XlEnableSelection`.
    pub fn set_enable_selection(&mut self, mode: EnableSelection) {
        match mode {
            EnableSelection::NoRestrictions => {
                self.allow_select_locked_cells = true;
                self.allow_select_unlocked_cells = true;
            }
            EnableSelection::UnlockedCells => {
                self.allow_select_locked_cells = false;
                self.allow_select_unlocked_cells = true;
            }
            EnableSelection::NoSelection => {
                self.allow_select_locked_cells = false;
                self.allow_select_unlocked_cells = false;
            }
        }
    }

    /// Returns `true` if `perm` is permitted under this protection configuration.
    pub const fn allows(&self, perm: SheetPermission) -> bool {
        match perm {
            SheetPermission::EditCells => !self.sheet,
            SheetPermission::EditObjects => !self.objects,
            SheetPermission::EditScenarios => !self.scenarios,
            SheetPermission::FormatCells => !self.sheet || self.allow_format_cells,
            SheetPermission::FormatColumns => !self.sheet || self.allow_format_columns,
            SheetPermission::FormatRows => !self.sheet || self.allow_format_rows,
            SheetPermission::InsertColumns => !self.sheet || self.allow_insert_columns,
            SheetPermission::InsertRows => !self.sheet || self.allow_insert_rows,
            SheetPermission::InsertHyperlinks => !self.sheet || self.allow_insert_hyperlinks,
            SheetPermission::DeleteColumns => !self.sheet || self.allow_delete_columns,
            SheetPermission::DeleteRows => !self.sheet || self.allow_delete_rows,
            SheetPermission::Sort => !self.sheet || self.allow_sort,
            SheetPermission::AutoFilter => !self.sheet || self.allow_auto_filter,
            SheetPermission::PivotTables => !self.sheet || self.allow_pivot_tables,
        }
    }
}

/// Allow-edit range on a protected worksheet matching OOXML `<protectedRange>`.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct ProtectedRange {
    pub title: String,
    pub sqref: Vec<(CellCoord, CellCoord)>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub password_verifier: Option<PasswordVerifier>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub security_descriptor: Option<String>,
}

impl ProtectedRange {
    pub fn validate_and_normalize(&mut self) -> Result<(), GridError> {
        let trimmed = self.title.trim().to_string();
        if trimmed.is_empty() {
            return Err(GridError::InvalidProtection(
                "protected range title cannot be empty".to_string(),
            ));
        }
        self.title = trimmed;
        if self.sqref.is_empty() {
            return Err(GridError::InvalidProtection(format!(
                "protected range '{}' must cover at least one cell",
                self.title
            )));
        }
        self.sqref = normalize_sqref(std::mem::take(&mut self.sqref))?;
        Ok(())
    }

    pub fn from_sqref_str(
        title: impl Into<String>,
        sqref_str: &str,
        password_verifier: Option<PasswordVerifier>,
    ) -> Result<Self, GridError> {
        let sqref = parse_sqref_str(sqref_str)?;
        let mut range = Self {
            title: title.into(),
            sqref,
            password_verifier,
            security_descriptor: None,
        };
        range.validate_and_normalize()?;
        Ok(range)
    }

    pub fn sqref_string(&self) -> String {
        format_sqref_str(&self.sqref)
    }

    pub fn contains(&self, coord: CellCoord) -> bool {
        self.sqref.iter().any(|&(tl, br)| {
            coord.row >= tl.row && coord.row <= br.row && coord.col >= tl.col && coord.col <= br.col
        })
    }
}

/// Workbook structure/windows/revision protection matching OOXML `<workbookProtection>`.
#[derive(Debug, Clone, Default, PartialEq, Eq, Serialize, Deserialize)]
pub struct WorkbookProtection {
    pub lock_structure: bool,
    pub lock_windows: bool,
    pub lock_revision: bool,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub password_verifier: Option<PasswordVerifier>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub revisions_password_verifier: Option<PasswordVerifier>,
}

impl WorkbookProtection {
    pub const fn is_active(&self) -> bool {
        self.lock_structure || self.lock_windows || self.lock_revision
    }
}

/// Workbook file-sharing metadata matching OOXML `<fileSharing>`.
#[derive(Debug, Clone, Default, PartialEq, Eq, Serialize, Deserialize)]
pub struct FileSharingSpec {
    pub read_only_recommended: bool,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub user_name: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub password_verifier: Option<PasswordVerifier>,
}

impl FileSharingSpec {
    pub fn is_active(&self) -> bool {
        self.read_only_recommended
            || self.user_name.as_deref().is_some_and(|s| !s.is_empty())
            || self.password_verifier.is_some()
    }
}
