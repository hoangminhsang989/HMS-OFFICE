use std::collections::{BTreeMap, HashMap};
use std::io::{Cursor, Read};

use cfb::CompoundFile;
use sha1::{Digest as _, Sha1};
use zeroize::{Zeroize, Zeroizing};
use zip::ZipArchive;

use super::formula_rpn::{
    decode_biff8_ansi, decode_utf16_le, decompile_rpn, excel_error_from_code, BiffVariant,
    DecompiledRpn, ExternSheetRef, RpnContext, RpnNameEntry,
};
use super::{
    biff8_builtin_name, biff_border_from_code, biff_fill_pattern_from_code, biff_print_comments,
    biff_print_errors, decode_rk, ensure_valid_cell_style, finalize_loaded_workbook,
    resolve_indexed_color, resolve_loaded_style_id, sanitize_margins,
};
use crate::grid::{
    AlignmentStyle, ArrayExtent, BorderEdge, BordersStyle, CalcMode, CellComment, CellCoord,
    CellHyperlink, CellRecord, CellStyle, CellValue, DefinedName, FileSharingSpec, FillStyle,
    FontStyle, GridError, HorizontalAlign, PageOrientation, PageSetupSpec, PaperSize,
    PasswordVerifier, PrintOrder, ProtectionStyle, SheetProtection, SheetVisibility, StoredValue,
    UnderlineStyle, VerticalAlign, WindowViewMode, Workbook, WorkbookProtection, Worksheet,
};
use crate::ooxml::theme::{
    ColorSpec, IndexedPalette, RawColorSpec, ThemePalette, DEFAULT_INDEXED_COLORS,
};
use crate::ooxml::{builtin_num_fmt, ooxml_col_width_to_px, row_height_pt_to_px};
use crate::{MAX_COLS, MAX_ROWS};

// ---------------------------------------------------------------------------
// Minimal RFC 1321 MD5 + RC4 + BIFF8 XorObfuscation (zero extra crates)
// ---------------------------------------------------------------------------

pub(crate) struct Rc4 {
    s: [u8; 256],
    i: u8,
    j: u8,
}

impl Drop for Rc4 {
    fn drop(&mut self) {
        self.s.zeroize();
        self.i.zeroize();
        self.j.zeroize();
    }
}

impl Rc4 {
    pub(crate) fn new(key: &[u8]) -> Self {
        let mut s = [0u8; 256];
        for (idx, slot) in s.iter_mut().enumerate() {
            *slot = idx as u8;
        }
        let mut j = 0u8;
        for i in 0..256 {
            j = j.wrapping_add(s[i]).wrapping_add(key[i % key.len()]);
            s.swap(i, j as usize);
        }
        Self { s, i: 0, j: 0 }
    }

    #[inline]
    pub(crate) fn next_byte(&mut self) -> u8 {
        self.i = self.i.wrapping_add(1);
        self.j = self.j.wrapping_add(self.s[self.i as usize]);
        self.s.swap(self.i as usize, self.j as usize);
        let idx = self.s[self.i as usize].wrapping_add(self.s[self.j as usize]);
        self.s[idx as usize]
    }

    pub(crate) fn apply(&mut self, buf: &mut [u8]) {
        for b in buf.iter_mut() {
            *b ^= self.next_byte();
        }
    }
}

pub(crate) fn md5_digest(input: &[u8]) -> [u8; 16] {
    const S: [u32; 64] = [
        7, 12, 17, 22, 7, 12, 17, 22, 7, 12, 17, 22, 7, 12, 17, 22, 5, 9, 14, 20, 5, 9, 14, 20, 5,
        9, 14, 20, 5, 9, 14, 20, 4, 11, 16, 23, 4, 11, 16, 23, 4, 11, 16, 23, 4, 11, 16, 23, 6, 10,
        15, 21, 6, 10, 15, 21, 6, 10, 15, 21, 6, 10, 15, 21,
    ];
    const K: [u32; 64] = [
        0xd76aa478, 0xe8c7b756, 0x242070db, 0xc1bdceee, 0xf57c0faf, 0x4787c62a, 0xa8304613,
        0xfd469501, 0x698098d8, 0x8b44f7af, 0xffff5bb1, 0x895cd7be, 0x6b901122, 0xfd987193,
        0xa679438e, 0x49b40821, 0xf61e2562, 0xc040b340, 0x265e5a51, 0xe9b6c7aa, 0xd62f105d,
        0x02441453, 0xd8a1e681, 0xe7d3fbc8, 0x21e1cde6, 0xc33707d6, 0xf4d50d87, 0x455a14ed,
        0xa9e3e905, 0xfcefa3f8, 0x676f02d9, 0x8d2a4c8a, 0xfffa3942, 0x8771f681, 0x6d9d6122,
        0xfde5380c, 0xa4beea44, 0x4bdecfa9, 0xf6bb4b60, 0xbebfbc70, 0x289b7ec6, 0xeaa127fa,
        0xd4ef3085, 0x04881d05, 0xd9d4d039, 0xe6db99e5, 0x1fa27cf8, 0xc4ac5665, 0xf4292244,
        0x432aff97, 0xab9423a7, 0xfc93a039, 0x655b59c3, 0x8f0ccc92, 0xffeff47d, 0x85845dd1,
        0x6fa87e4f, 0xfe2ce6e0, 0xa3014314, 0x4e0811a1, 0xf7537e82, 0xbd3af235, 0x2ad7d2bb,
        0xeb86d391,
    ];
    let bit_len = (input.len() as u64) * 8;
    let mut padded = Zeroizing::new(input.to_vec());
    padded.push(0x80);
    while (padded.len() % 64) != 56 {
        padded.push(0);
    }
    padded.extend_from_slice(&bit_len.to_le_bytes());

    let mut a0: u32 = 0x6745_2301;
    let mut b0: u32 = 0xefcd_ab89;
    let mut c0: u32 = 0x98ba_dcfe;
    let mut d0: u32 = 0x1032_5476;

    for chunk in padded.as_chunks::<64>().0 {
        let mut m = Zeroizing::new([0u32; 16]);
        for (i, word) in m.iter_mut().enumerate() {
            *word = u32::from_le_bytes(chunk[i * 4..i * 4 + 4].try_into().unwrap());
        }
        let (mut a, mut b, mut c, mut d) = (a0, b0, c0, d0);
        for i in 0..64 {
            let (f, g) = match i {
                0..=15 => ((b & c) | ((!b) & d), i),
                16..=31 => ((d & b) | ((!d) & c), (5 * i + 1) % 16),
                32..=47 => (b ^ c ^ d, (3 * i + 5) % 16),
                _ => (c ^ (b | (!d)), (7 * i) % 16),
            };
            let temp = d;
            d = c;
            c = b;
            b = b.wrapping_add(
                a.wrapping_add(f)
                    .wrapping_add(K[i])
                    .wrapping_add(m[g])
                    .rotate_left(S[i]),
            );
            a = temp;
        }
        a0 = a0.wrapping_add(a);
        b0 = b0.wrapping_add(b);
        c0 = c0.wrapping_add(c);
        d0 = d0.wrapping_add(d);
    }
    let mut out = [0u8; 16];
    out[0..4].copy_from_slice(&a0.to_le_bytes());
    out[4..8].copy_from_slice(&b0.to_le_bytes());
    out[8..12].copy_from_slice(&c0.to_le_bytes());
    out[12..16].copy_from_slice(&d0.to_le_bytes());
    out
}

const XOR_INITIAL_CODE: [u16; 15] = [
    0xE1F0, 0x1D0F, 0xCC9C, 0x84C0, 0x110C, 0x0E10, 0xF1CE, 0x313E, 0x1872, 0xE139, 0xD40F, 0x84F9,
    0x280C, 0xA96A, 0x4EC3,
];
const XOR_PAD: [u8; 15] = [
    0xBB, 0xFF, 0xFF, 0xBA, 0xFF, 0xFF, 0xB9, 0x80, 0x00, 0xBE, 0x0F, 0x00, 0xBF, 0x0F, 0x00,
];
const XOR_MATRIX: [u16; 105] = [
    0xAEFC, 0x4DD9, 0x9BB2, 0x2745, 0x4E8A, 0x9D14, 0x2A09, 0x7B61, 0xF6C2, 0xFDA5, 0xEB6B, 0xC6F7,
    0x9DCF, 0x2BBF, 0x4563, 0x8AC6, 0x05AD, 0x0B5A, 0x16B4, 0x2D68, 0x5AD0, 0x0375, 0x06EA, 0x0DD4,
    0x1BA8, 0x3750, 0x6EA0, 0xDD40, 0xD849, 0xA0B3, 0x5147, 0xA28E, 0x553D, 0xAA7A, 0x44D5, 0x6F45,
    0xDE8A, 0xAD35, 0x4A4B, 0x9496, 0x390D, 0x721A, 0xEB23, 0xC667, 0x9CEF, 0x29FF, 0x53FE, 0xA7FC,
    0x5FD9, 0x47D3, 0x8FA6, 0x0F6D, 0x1EDA, 0x3DB4, 0x7B68, 0xF6D0, 0xB861, 0x60E3, 0xC1C6, 0x93AD,
    0x377B, 0x6EF6, 0xDDEC, 0x45A0, 0x8B40, 0x06A1, 0x0D42, 0x1A84, 0x3508, 0x6A10, 0xAA51, 0x4483,
    0x8906, 0x022D, 0x045A, 0x08B4, 0x1168, 0x76B4, 0xED68, 0xCAF1, 0x85C3, 0x1BA7, 0x374E, 0x6E9C,
    0x3730, 0x6E60, 0xDCC0, 0xA9A1, 0x4363, 0x86C6, 0x1DAD, 0x3331, 0x6662, 0xCCC4, 0x89A9, 0x0373,
    0x06E6, 0x0DCC, 0x1021, 0x2042, 0x4084, 0x8108, 0x1231, 0x2462, 0x48C4,
];

fn create_biff8_xor_array(password: &str) -> Result<(u16, u16, Zeroizing<[u8; 16]>), GridError> {
    let pw = password.as_bytes();
    if pw.is_empty() {
        return Err(GridError::PasswordRequired);
    }
    if pw.len() > 15 {
        return Err(GridError::InvalidPassword);
    }
    let mut key = XOR_INITIAL_CODE[pw.len() - 1];
    let mut mat_idx = 0x68usize;
    for &b in pw.iter().rev() {
        for bit in (0..7).rev() {
            if (b & (1 << bit)) != 0 {
                key ^= XOR_MATRIX[mat_idx];
            }
            mat_idx = mat_idx.saturating_sub(1);
        }
    }
    let verifier = crate::grid::legacy_sheet_password_hash(password);
    let key_bytes = Zeroizing::new(key.to_le_bytes());
    let mut buf = Zeroizing::new([0u8; 16]);
    buf[..pw.len()].copy_from_slice(pw);
    buf[pw.len()..].copy_from_slice(&XOR_PAD[..16 - pw.len()]);
    let mut arr = Zeroizing::new([0u8; 16]);
    for i in 0..16 {
        arr[i] = (buf[i] ^ key_bytes[i & 1]).rotate_right(1);
    }
    Ok((key, verifier, arr))
}

#[inline]
pub(crate) fn is_unencrypted_biff8_record(id: u16) -> bool {
    matches!(
        id,
        0x0809 | 0x002F | 0x0194 | 0x0195 | 0x00E1 | 0x0196 | 0x0138
    )
}

enum Biff8Cipher {
    Xor(Zeroizing<[u8; 16]>),
    StandardRc4(Zeroizing<[u8; 5]>),
    CryptoApiRc4 {
        h0: Zeroizing<[u8; 20]>,
        key_bytes: usize,
    },
}

impl Biff8Cipher {
    fn key_for_block(&self, block: u32) -> Zeroizing<Vec<u8>> {
        match self {
            Self::StandardRc4(h0) => {
                let mut input = Zeroizing::new(Vec::with_capacity(9));
                input.extend_from_slice(&**h0);
                input.extend_from_slice(&block.to_le_bytes());
                Zeroizing::new(md5_digest(&input).to_vec())
            }
            Self::CryptoApiRc4 { h0, key_bytes } => {
                let mut hasher = Sha1::new();
                hasher.update(**h0);
                hasher.update(block.to_le_bytes());
                let digest: Zeroizing<[u8; 20]> = Zeroizing::new(hasher.finalize().into());
                if *key_bytes == 5 {
                    let mut padded = Zeroizing::new(vec![0u8; 16]);
                    padded[..5].copy_from_slice(&digest[..5]);
                    padded
                } else {
                    Zeroizing::new(digest[..*key_bytes].to_vec())
                }
            }
            Self::Xor(_) => Zeroizing::new(Vec::new()),
        }
    }

    fn from_filepass(payload: &[u8], password: Option<&str>) -> Result<Self, GridError> {
        let Some(pw) = password.filter(|s| !s.is_empty()) else {
            return Err(GridError::PasswordRequired);
        };
        if payload.len() < 6 {
            return Err(GridError::UnsupportedCrypto(
                "truncated BIFF8 FILEPASS".into(),
            ));
        }
        let enc_type = u16::from_le_bytes([payload[0], payload[1]]);
        if enc_type == 0x0000 {
            let expected_key = u16::from_le_bytes([payload[2], payload[3]]);
            let expected_ver = u16::from_le_bytes([payload[4], payload[5]]);
            let (key, verifier, arr) = create_biff8_xor_array(pw)?;
            if key != expected_key || verifier != expected_ver {
                return Err(GridError::InvalidPassword);
            }
            return Ok(Self::Xor(arr));
        }
        if enc_type != 0x0001 {
            return Err(GridError::UnsupportedCrypto(format!(
                "unsupported BIFF8 FILEPASS encryption type 0x{enc_type:04X}"
            )));
        }
        let v_major = u16::from_le_bytes([payload[2], payload[3]]);
        let v_minor = u16::from_le_bytes([payload[4], payload[5]]);
        let pw_u16 = Zeroizing::new(
            pw.encode_utf16()
                .flat_map(|u| u.to_le_bytes())
                .collect::<Vec<u8>>(),
        );

        if v_major == 1 && v_minor == 1 {
            if payload.len() < 6 + 48 {
                return Err(GridError::UnsupportedCrypto(
                    "truncated BIFF8 Standard RC4 FILEPASS".into(),
                ));
            }
            let salt = &payload[6..22];
            let mut enc_ver_buf = Zeroizing::new([0u8; 32]);
            enc_ver_buf.copy_from_slice(&payload[22..54]);

            let pw_md5 = Zeroizing::new(md5_digest(&pw_u16));
            let mut inter = Zeroizing::new(Vec::with_capacity((5 + 16) * 16));
            for _ in 0..16 {
                inter.extend_from_slice(&pw_md5[..5]);
                inter.extend_from_slice(salt);
            }
            let inter_hash = Zeroizing::new(md5_digest(&inter));
            let mut h0 = Zeroizing::new([0u8; 5]);
            h0.copy_from_slice(&inter_hash[..5]);

            let cipher = Self::StandardRc4(h0);
            let mut rc4 = Rc4::new(&cipher.key_for_block(0));
            rc4.apply(&mut *enc_ver_buf);
            let actual_hash = Zeroizing::new(md5_digest(&enc_ver_buf[..16]));
            if *actual_hash != enc_ver_buf[16..32] {
                return Err(GridError::InvalidPassword);
            }
            return Ok(cipher);
        }

        if (2..=4).contains(&v_major) && v_minor == 2 {
            if payload.len() < 14 {
                return Err(GridError::UnsupportedCrypto(
                    "truncated BIFF8 CryptoAPI FILEPASS".into(),
                ));
            }
            let header_size = u32::from_le_bytes(payload[10..14].try_into().unwrap()) as usize;
            let hdr_end = 14usize.checked_add(header_size).ok_or_else(|| {
                GridError::UnsupportedCrypto("CryptoAPI EncryptionHeader overflow".into())
            })?;
            let min_total = hdr_end.checked_add(8 + 16).ok_or_else(|| {
                GridError::UnsupportedCrypto("CryptoAPI EncryptionHeader overflow".into())
            })?;
            if payload.len() < min_total {
                return Err(GridError::UnsupportedCrypto(
                    "truncated CryptoAPI EncryptionHeader".into(),
                ));
            }
            let hdr = &payload[14..hdr_end];
            if hdr.len() < 20 {
                return Err(GridError::UnsupportedCrypto(
                    "short CryptoAPI EncryptionHeader".into(),
                ));
            }
            let key_size_bits = u32::from_le_bytes(hdr[16..20].try_into().unwrap());
            let key_bytes = match key_size_bits {
                0 | 40 => 5usize,
                b if b % 8 == 0 && b <= 160 => (b / 8) as usize,
                other => {
                    return Err(GridError::UnsupportedCrypto(format!(
                        "unsupported BIFF8 CryptoAPI keySize {other}"
                    )))
                }
            };
            let ver = &payload[hdr_end..];
            if ver.len() < 4 + 16 + 16 + 4 + 20 {
                return Err(GridError::UnsupportedCrypto(
                    "truncated CryptoAPI EncryptionVerifier".into(),
                ));
            }
            let salt_sz = u32::from_le_bytes(ver[0..4].try_into().unwrap()) as usize;
            if salt_sz != 16 || ver.len() < 4 + 16 + 16 + 4 + 20 {
                return Err(GridError::UnsupportedCrypto(
                    "unexpected CryptoAPI salt length".into(),
                ));
            }
            let salt = &ver[4..20];
            let enc_verifier = &ver[20..36];
            let ver_hash_sz = u32::from_le_bytes(ver[36..40].try_into().unwrap()) as usize;
            let hash_end = 40usize.checked_add(ver_hash_sz).ok_or_else(|| {
                GridError::UnsupportedCrypto("CryptoAPI verifierHash overflow".into())
            })?;
            if ver_hash_sz < 20 || ver.len() < hash_end {
                return Err(GridError::UnsupportedCrypto(
                    "truncated CryptoAPI verifierHash".into(),
                ));
            }
            let enc_hash = &ver[40..40 + 20];

            let mut h0_hasher = Sha1::new();
            h0_hasher.update(salt);
            h0_hasher.update(&*pw_u16);
            let h0_digest = Zeroizing::new(h0_hasher.finalize().into());
            let cipher = Self::CryptoApiRc4 {
                h0: h0_digest,
                key_bytes,
            };

            let mut buf = Zeroizing::new(Vec::with_capacity(36));
            buf.extend_from_slice(enc_verifier);
            buf.extend_from_slice(enc_hash);
            let mut rc4 = Rc4::new(&cipher.key_for_block(0));
            rc4.apply(&mut buf);
            let check: Zeroizing<[u8; 20]> = Zeroizing::new(Sha1::digest(&buf[..16]).into());
            if *check != buf[16..36] {
                return Err(GridError::InvalidPassword);
            }
            return Ok(cipher);
        }

        Err(GridError::UnsupportedCrypto(format!(
            "unsupported BIFF8 FILEPASS version {v_major}.{v_minor}"
        )))
    }
}

fn decrypt_biff8_stream(raw: &[u8], cipher: &Biff8Cipher) -> Result<Vec<u8>, GridError> {
    let mut out = raw.to_vec();
    match cipher {
        Biff8Cipher::Xor(arr) => {
            let mut pos = 0usize;
            while pos + 4 <= out.len() {
                let id = u16::from_le_bytes([out[pos], out[pos + 1]]);
                let len = u16::from_le_bytes([out[pos + 2], out[pos + 3]]) as usize;
                let data_start = pos + 4;
                let Some(rec_end) = data_start.checked_add(len).filter(|&e| e <= out.len()) else {
                    break;
                };
                if !is_unencrypted_biff8_record(id) {
                    let skip = if id == 0x0085 { 4 } else { 0 };
                    let mut idx = rec_end & 0x0F;
                    for i in 0..len {
                        if i >= skip {
                            out[data_start + i] = (out[data_start + i] ^ arr[idx]).rotate_right(5);
                        }
                        idx = (idx + 1) & 0x0F;
                    }
                }
                pos = rec_end;
            }
        }
        Biff8Cipher::StandardRc4(_) | Biff8Cipher::CryptoApiRc4 { .. } => {
            let mut cur_block = 0u32;
            let mut rc4 = Rc4::new(&cipher.key_for_block(0));
            let mut stream_off = 0usize;

            let mut pos = 0usize;
            while pos + 4 <= out.len() {
                let id = u16::from_le_bytes([out[pos], out[pos + 1]]);
                let len = u16::from_le_bytes([out[pos + 2], out[pos + 3]]) as usize;
                let data_start = pos + 4;
                let Some(rec_end) = data_start.checked_add(len).filter(|&e| e <= out.len()) else {
                    break;
                };
                // Advance RC4 stream across 4-byte record header without altering header bytes.
                for _ in 0..4 {
                    let blk = (stream_off / 1024) as u32;
                    if blk != cur_block {
                        cur_block = blk;
                        rc4 = Rc4::new(&cipher.key_for_block(blk));
                    }
                    let _ = rc4.next_byte();
                    stream_off += 1;
                }

                let skip_all = is_unencrypted_biff8_record(id);
                for i in 0..len {
                    let blk = (stream_off / 1024) as u32;
                    if blk != cur_block {
                        cur_block = blk;
                        rc4 = Rc4::new(&cipher.key_for_block(blk));
                    }
                    let k = rc4.next_byte();
                    if !skip_all && !(id == 0x0085 && i < 4) {
                        out[data_start + i] ^= k;
                    }
                    stream_off += 1;
                }
                pos = rec_end;
            }
        }
    }
    Ok(out)
}

// ---------------------------------------------------------------------------
// BIFF8 record slicing + string readers
// ---------------------------------------------------------------------------

#[derive(Debug, Clone)]
struct BiffRec<'a> {
    id: u16,
    offset: usize,
    data: &'a [u8],
}

fn collect_records(stream: &[u8]) -> Result<Vec<BiffRec<'_>>, GridError> {
    let mut recs = Vec::new();
    let mut pos = 0usize;
    while pos + 4 <= stream.len() {
        let id = u16::from_le_bytes([stream[pos], stream[pos + 1]]);
        let len = u16::from_le_bytes([stream[pos + 2], stream[pos + 3]]) as usize;
        let Some(end) = pos.checked_add(4).and_then(|p| p.checked_add(len)) else {
            break;
        };
        if end > stream.len() {
            break;
        }
        recs.push(BiffRec {
            id,
            offset: pos,
            data: &stream[pos + 4..end],
        });
        pos = end;
    }
    Ok(recs)
}

fn read_short_unicode_str(data: &[u8], codepage: u16) -> Result<(String, usize), GridError> {
    if data.len() < 2 {
        return Err(GridError::Ooxml(
            "truncated BIFF8 ShortXLUnicodeString".into(),
        ));
    }
    let cch = data[0] as usize;
    let flags = data[1];
    let unicode = (flags & 0x01) != 0;
    let blen = if unicode {
        cch.checked_mul(2)
            .ok_or_else(|| GridError::Ooxml("ShortXLUnicodeString overflow".into()))?
    } else {
        cch
    };
    let end = 2usize
        .checked_add(blen)
        .filter(|&e| e <= data.len())
        .ok_or_else(|| GridError::Ooxml("truncated BIFF8 ShortXLUnicodeString chars".into()))?;
    let slice = &data[2..end];
    let s = if unicode {
        decode_utf16_le(slice)
    } else {
        decode_biff8_ansi(slice, codepage)
    };
    Ok((s, end))
}

fn read_xl_unicode_str(data: &[u8], codepage: u16) -> Result<(String, usize), GridError> {
    if data.len() < 3 {
        return Err(GridError::Ooxml("truncated BIFF8 XLUnicodeString".into()));
    }
    let cch = u16::from_le_bytes([data[0], data[1]]) as usize;
    let flags = data[2];
    let unicode = (flags & 0x01) != 0;
    let blen = if unicode {
        cch.checked_mul(2)
            .ok_or_else(|| GridError::Ooxml("XLUnicodeString overflow".into()))?
    } else {
        cch
    };
    let end = 3usize
        .checked_add(blen)
        .filter(|&e| e <= data.len())
        .ok_or_else(|| GridError::Ooxml("truncated BIFF8 XLUnicodeString chars".into()))?;
    let slice = &data[3..end];
    let s = if unicode {
        decode_utf16_le(slice)
    } else {
        decode_biff8_ansi(slice, codepage)
    };
    Ok((s, end))
}

/// Cursor handling MS-XLS `SST` + `CONTINUE` splits cleanly mid-character-run and mid-metadata.
struct SstCursor<'a> {
    chunks: Vec<&'a [u8]>,
    ci: usize,
    pos: usize,
    codepage: u16,
}

impl<'a> SstCursor<'a> {
    fn new(chunks: Vec<&'a [u8]>, initial_skip: usize, codepage: u16) -> Self {
        Self {
            chunks,
            ci: 0,
            pos: initial_skip,
            codepage,
        }
    }

    fn ensure_byte(&mut self) -> Result<bool, GridError> {
        while self.ci < self.chunks.len() && self.pos >= self.chunks[self.ci].len() {
            self.ci += 1;
            self.pos = 0;
        }
        Ok(self.ci < self.chunks.len())
    }

    fn read_u8(&mut self) -> Result<u8, GridError> {
        if !self.ensure_byte()? {
            return Err(GridError::Ooxml("unexpected end of BIFF8 SST".into()));
        }
        let b = self.chunks[self.ci][self.pos];
        self.pos += 1;
        Ok(b)
    }

    fn read_u16(&mut self) -> Result<u16, GridError> {
        let lo = self.read_u8()?;
        let hi = self.read_u8()?;
        Ok(u16::from_le_bytes([lo, hi]))
    }

    fn read_u32(&mut self) -> Result<u32, GridError> {
        let b0 = self.read_u8()?;
        let b1 = self.read_u8()?;
        let b2 = self.read_u8()?;
        let b3 = self.read_u8()?;
        Ok(u32::from_le_bytes([b0, b1, b2, b3]))
    }

    fn skip_raw_bytes(&mut self, mut n: usize) -> Result<(), GridError> {
        while n > 0 {
            if !self.ensure_byte()? {
                return Err(GridError::Ooxml(
                    "unexpected end of BIFF8 SST trailing bytes".into(),
                ));
            }
            let avail = self.chunks[self.ci].len() - self.pos;
            let step = n.min(avail);
            self.pos += step;
            n -= step;
        }
        Ok(())
    }

    fn read_sst_string(&mut self) -> Result<String, GridError> {
        let cch = self.read_u16()? as usize;
        let flags = self.read_u8()?;
        let mut unicode = (flags & 0x01) != 0;
        let has_ext = (flags & 0x04) != 0;
        let has_rich = (flags & 0x08) != 0;
        let c_run = if has_rich {
            self.read_u16()? as usize
        } else {
            0
        };
        let cb_ext = if has_ext {
            self.read_u32()? as usize
        } else {
            0
        };

        let mut remaining = cch;
        let mut out = String::new();
        while remaining > 0 {
            if self.ci < self.chunks.len() && self.pos >= self.chunks[self.ci].len() {
                loop {
                    self.ci += 1;
                    self.pos = 0;
                    if self.ci >= self.chunks.len() {
                        return Err(GridError::Ooxml(
                            "unexpected end of BIFF8 SST CONTINUE".into(),
                        ));
                    }
                    if !self.chunks[self.ci].is_empty() {
                        break;
                    }
                }
                let grbit = self.chunks[self.ci][0];
                self.pos = 1;
                unicode = (grbit & 0x01) != 0;
            }
            if self.ci >= self.chunks.len() {
                return Err(GridError::Ooxml(
                    "unexpected end of BIFF8 SST string".into(),
                ));
            }
            let avail_bytes = self.chunks[self.ci].len() - self.pos;
            let char_bytes = if unicode { 2 } else { 1 };
            let take_chars = (avail_bytes / char_bytes).min(remaining);
            if take_chars == 0 {
                self.pos = self.chunks[self.ci].len();
                continue;
            }
            let slice = &self.chunks[self.ci][self.pos..self.pos + take_chars * char_bytes];
            self.pos += take_chars * char_bytes;
            if unicode {
                out.push_str(&decode_utf16_le(slice));
            } else {
                out.push_str(&decode_biff8_ansi(slice, self.codepage));
            }
            remaining -= take_chars;
        }
        let trailing = c_run
            .checked_mul(4)
            .and_then(|v| v.checked_add(cb_ext))
            .ok_or_else(|| GridError::Ooxml("BIFF8 SST trailing byte length overflow".into()))?;
        self.skip_raw_bytes(trailing)?;
        Ok(out)
    }
}

fn collect_continuations<'a>(recs: &[BiffRec<'a>], start_idx: usize) -> (Vec<&'a [u8]>, usize) {
    let mut chunks = vec![recs[start_idx].data];
    let mut j = start_idx + 1;
    while j < recs.len() && recs[j].id == 0x003C {
        chunks.push(recs[j].data);
        j += 1;
    }
    (chunks, j)
}

fn read_continued_str(
    chunks: &[&[u8]],
    initial_cch: usize,
    initial_unicode: bool,
    initial_off: usize,
    codepage: u16,
) -> String {
    let mut out = String::new();
    let mut remaining = initial_cch;
    let mut unicode = initial_unicode;
    for (ci, chunk) in chunks.iter().enumerate() {
        let mut pos = if ci == 0 { initial_off } else { 0 };
        if ci > 0 {
            if pos >= chunk.len() {
                continue;
            }
            unicode = (chunk[pos] & 0x01) != 0;
            pos += 1;
        }
        let step = if unicode { 2 } else { 1 };
        let take = ((chunk.len().saturating_sub(pos)) / step).min(remaining);
        if take > 0 {
            let slice = &chunk[pos..pos + take * step];
            if unicode {
                out.push_str(&decode_utf16_le(slice));
            } else {
                out.push_str(&decode_biff8_ansi(slice, codepage));
            }
            remaining -= take;
        }
        if remaining == 0 {
            break;
        }
    }
    out
}

// ---------------------------------------------------------------------------
// BIFF8 styles (FONT, FORMAT, PALETTE, THEME, XF, XFEXT)
// ---------------------------------------------------------------------------

#[derive(Debug, Clone)]
struct Biff8Font {
    style: FontStyle,
    color_idx: u16,
}

impl Default for Biff8Font {
    fn default() -> Self {
        Self {
            style: FontStyle::default(),
            color_idx: 0x7FFF,
        }
    }
}

#[derive(Debug, Clone)]
struct Biff8XfRaw {
    ifnt: u16,
    ifmt: u16,
    locked: bool,
    hidden: bool,
    alignment: AlignmentStyle,
    left_code: u8,
    left_icv: u16,
    right_code: u8,
    right_icv: u16,
    top_code: u8,
    top_icv: u16,
    bottom_code: u8,
    bottom_icv: u16,
    diag_code: u8,
    diag_icv: u16,
    diag_down: bool,
    diag_up: bool,
    fill_pat_code: u8,
    fg_icv: u16,
    bg_icv: u16,
}

#[derive(Debug, Clone, Default)]
struct Biff8XfExtOverride {
    font_color: Option<ColorSpec>,
    fill_fg: Option<ColorSpec>,
    fill_bg: Option<ColorSpec>,
    border_top: Option<ColorSpec>,
    border_left: Option<ColorSpec>,
    border_right: Option<ColorSpec>,
    border_bottom: Option<ColorSpec>,
    border_diag: Option<ColorSpec>,
}

fn parse_biff8_theme_zip(chunks: &[&[u8]]) -> Option<ThemePalette> {
    let mut joined = Vec::new();
    for c in chunks {
        joined.extend_from_slice(c);
    }
    if joined.len() <= 16 {
        return None;
    }
    let zip_bytes = &joined[16..];
    let mut archive = ZipArchive::new(Cursor::new(zip_bytes)).ok()?;
    for i in 0..archive.len() {
        let mut f = archive.by_index(i).ok()?;
        let name = f.name().to_ascii_lowercase();
        if name.contains("theme") && name.ends_with(".xml") {
            let mut xml = Vec::new();
            f.read_to_end(&mut xml).ok()?;
            if let Ok(pal) = ThemePalette::from_xml(&xml) {
                return Some(pal);
            }
        }
    }
    None
}

fn parse_xf_raw(d: &[u8]) -> Biff8XfRaw {
    let ifnt = if d.len() >= 2 {
        u16::from_le_bytes([d[0], d[1]])
    } else {
        0
    };
    let ifmt = if d.len() >= 4 {
        u16::from_le_bytes([d[2], d[3]])
    } else {
        0
    };
    let prot = if d.len() >= 6 {
        u16::from_le_bytes([d[4], d[5]])
    } else {
        0x0001
    };
    let b6 = *d.get(6).unwrap_or(&0);
    let b7 = *d.get(7).unwrap_or(&0);
    let b8 = *d.get(8).unwrap_or(&0);
    let horizontal = match b6 & 0x07 {
        1 => HorizontalAlign::Left,
        2 => HorizontalAlign::Center,
        3 => HorizontalAlign::Right,
        4 => HorizontalAlign::Fill,
        5 => HorizontalAlign::Justify,
        6 => HorizontalAlign::CenterAcrossSelection,
        7 => HorizontalAlign::Distributed,
        _ => HorizontalAlign::General,
    };
    let vertical = match (b6 >> 4) & 0x07 {
        0 => VerticalAlign::Top,
        1 => VerticalAlign::Center,
        3 => VerticalAlign::Justify,
        4 => VerticalAlign::Distributed,
        _ => VerticalAlign::Bottom,
    };
    let text_rotation = match b7 {
        0 => 0,
        1..=90 => b7 as i16,
        91..=180 => 90 - (b7 as i16),
        255 => 255,
        _ => 0,
    };
    let alignment = AlignmentStyle {
        horizontal,
        vertical,
        wrap_text: (b6 & 0x08) != 0,
        shrink_to_fit: (b8 & 0x10) != 0,
        indent: b8 & 0x0F,
        text_rotation,
        reading_order: (b8 >> 6) & 0x03,
        justify_last_line: (b6 & 0x80) != 0,
    };

    let b10 = if d.len() >= 14 {
        u32::from_le_bytes(d[10..14].try_into().unwrap())
    } else {
        0
    };
    let b14 = if d.len() >= 18 {
        u32::from_le_bytes(d[14..18].try_into().unwrap())
    } else {
        0
    };
    let b18 = if d.len() >= 20 {
        u16::from_le_bytes(d[18..20].try_into().unwrap())
    } else {
        64 | (64 << 7)
    };
    let diag_bits = ((b10 >> 30) & 0x03) as u8;
    Biff8XfRaw {
        ifnt,
        ifmt,
        locked: (prot & 0x0001) != 0,
        hidden: (prot & 0x0002) != 0,
        alignment,
        left_code: (b10 & 0x0F) as u8,
        right_code: ((b10 >> 4) & 0x0F) as u8,
        top_code: ((b10 >> 8) & 0x0F) as u8,
        bottom_code: ((b10 >> 12) & 0x0F) as u8,
        left_icv: ((b10 >> 16) & 0x7F) as u16,
        right_icv: ((b10 >> 23) & 0x7F) as u16,
        diag_down: (diag_bits & 0x01) != 0,
        diag_up: (diag_bits & 0x02) != 0,
        top_icv: (b14 & 0x7F) as u16,
        bottom_icv: ((b14 >> 7) & 0x7F) as u16,
        diag_icv: ((b14 >> 14) & 0x7F) as u16,
        diag_code: ((b14 >> 21) & 0x0F) as u8,
        fill_pat_code: ((b14 >> 26) & 0x3F) as u8,
        fg_icv: b18 & 0x7F,
        bg_icv: (b18 >> 7) & 0x7F,
    }
}

fn parse_xfext(data: &[u8], out: &mut HashMap<u16, Biff8XfExtOverride>) {
    if data.len() < 20 {
        return;
    }
    let ixfe = u16::from_le_bytes([data[14], data[15]]);
    let cexts = u16::from_le_bytes([data[18], data[19]]) as usize;
    let entry = out.entry(ixfe).or_default();
    let mut pos = 20usize;
    for _ in 0..cexts {
        let Some(hdr_end) = pos.checked_add(4).filter(|&e| e <= data.len()) else {
            break;
        };
        let ext_type = u16::from_le_bytes([data[pos], data[pos + 1]]);
        let cb = u16::from_le_bytes([data[pos + 2], data[pos + 3]]) as usize;
        let Some(prop_end) = pos.checked_add(cb).filter(|&e| cb >= 4 && e <= data.len()) else {
            break;
        };
        let ext_data = &data[hdr_end..prop_end];
        if ext_data.len() >= 8 {
            let xclr_type = u16::from_le_bytes([ext_data[0], ext_data[1]]);
            let n_tint = i16::from_le_bytes([ext_data[2], ext_data[3]]);
            let tint = if n_tint == 0 {
                None
            } else {
                Some((n_tint as f64) / 32767.0)
            };
            let color = match xclr_type {
                1 => {
                    let idx = u32::from_le_bytes(ext_data[4..8].try_into().unwrap());
                    Some(ColorSpec {
                        kind: RawColorSpec::Indexed(idx),
                        tint,
                    })
                }
                2 => {
                    let rgb = ((ext_data[4] as u32) << 16)
                        | ((ext_data[5] as u32) << 8)
                        | (ext_data[6] as u32);
                    Some(ColorSpec {
                        kind: RawColorSpec::Rgb(rgb),
                        tint,
                    })
                }
                3 => {
                    let theme_idx = u32::from_le_bytes(ext_data[4..8].try_into().unwrap());
                    Some(ColorSpec {
                        kind: RawColorSpec::Theme(theme_idx),
                        tint,
                    })
                }
                _ => None,
            };
            if let Some(c) = color {
                match ext_type {
                    4 => entry.fill_fg = Some(c),
                    5 => entry.fill_bg = Some(c),
                    7 => entry.border_top = Some(c),
                    8 => entry.border_bottom = Some(c),
                    9 => entry.border_left = Some(c),
                    10 => entry.border_right = Some(c),
                    11 => entry.border_diag = Some(c),
                    13 => entry.font_color = Some(c),
                    _ => {}
                }
            }
        }
        pos = prop_end;
    }
}

// ---------------------------------------------------------------------------
// Sheet structures & comment/hyperlink helpers
// ---------------------------------------------------------------------------

#[derive(Debug, Clone)]
struct Biff8BoundSheet {
    offset: usize,
    visibility: SheetVisibility,
    sheet_type: u8,
    name: String,
}

#[derive(Debug, Clone)]
enum Biff8SupBook {
    SelfDoc,
    AddIn,
    External {
        book_name: String,
        sheet_names: Vec<String>,
    },
}

#[derive(Debug, Clone)]
struct Biff8ShrFmla {
    rgce: Vec<u8>,
    extra: Vec<u8>,
}

#[derive(Debug, Clone)]
struct Biff8PendingFormula {
    coord: CellCoord,
    rgce: Vec<u8>,
    extra: Vec<u8>,
}

fn parse_hlink_record(data: &[u8]) -> Option<((u32, u32, u16, u16), CellHyperlink)> {
    if data.len() < 32 {
        return None;
    }
    let rw_first = u16::from_le_bytes([data[0], data[1]]) as u32;
    let rw_last = u16::from_le_bytes([data[2], data[3]]) as u32;
    let col_first = u16::from_le_bytes([data[4], data[5]]);
    let col_last = u16::from_le_bytes([data[6], data[7]]);
    // bytes 8..24: StdLink CLSID, 24..28: version, 28..32: flags
    let flags = u32::from_le_bytes(data[28..32].try_into().unwrap());
    let mut pos = 32usize;

    let read_u32_utf16_z = |p: &mut usize| -> Option<String> {
        let len_end = p.checked_add(4)?;
        let cch = u32::from_le_bytes(data.get(*p..len_end)?.try_into().ok()?) as usize;
        *p = len_end;
        let blen = cch.checked_mul(2)?;
        let end = p.checked_add(blen)?;
        let slice = data.get(*p..end)?;
        let s = decode_utf16_le(slice).trim_end_matches('\0').to_string();
        *p = end;
        Some(s)
    };

    let display = if (flags & 0x10) != 0 {
        read_u32_utf16_z(&mut pos)
    } else {
        None
    };
    if (flags & 0x80) != 0 {
        let _frame = read_u32_utf16_z(&mut pos);
    }

    let mut target = String::new();
    if (flags & 0x101) == 0x101 {
        target = read_u32_utf16_z(&mut pos).unwrap_or_default(); // \\server path as plain text
    } else if (flags & 0x01) != 0 && pos.checked_add(16).is_some_and(|e| e <= data.len()) {
        let clsid = &data[pos..pos + 16];
        pos += 16;
        // URL Moniker CLSID: E0 C9 EA 79 F9 BA CE 11 8C 82 00 AA 00 4B A9 0B
        if clsid.starts_with(&[0xE0, 0xC9, 0xEA, 0x79, 0xF9, 0xBA, 0xCE, 0x11]) {
            if let Some(cb_end) = pos.checked_add(4).filter(|&e| e <= data.len()) {
                let cb = u32::from_le_bytes(data[pos..cb_end].try_into().unwrap()) as usize;
                pos = cb_end;
                if let Some(end) = pos.checked_add(cb).filter(|&e| e <= data.len()) {
                    let slice = &data[pos..end];
                    target = decode_utf16_le(slice)
                        .split('\0')
                        .next()
                        .unwrap_or("")
                        .to_string();
                    pos = end;
                }
            }
        } else if let Some(hdr_end) = pos.checked_add(6).filter(|&e| e <= data.len()) {
            // File Moniker fallback
            let _c_anti = u16::from_le_bytes([data[pos], data[pos + 1]]);
            let ansi_len = u32::from_le_bytes(data[pos + 2..hdr_end].try_into().unwrap()) as usize;
            pos = hdr_end;
            if let Some(end) = pos.checked_add(ansi_len).filter(|&e| e <= data.len()) {
                target = String::from_utf8_lossy(&data[pos..end])
                    .trim_end_matches('\0')
                    .to_string();
                pos = end;
            }
            if let Some(u_pos) = pos
                .checked_add(24)
                .filter(|&e| e.checked_add(6).is_some_and(|x| x <= data.len()))
            {
                pos = u_pos;
                let u_sz = u32::from_le_bytes(data[pos..pos + 4].try_into().unwrap()) as usize;
                pos += 4;
                if u_sz > 6 && pos.checked_add(u_sz).is_some_and(|e| e <= data.len()) {
                    let cb_str =
                        u32::from_le_bytes(data[pos..pos + 4].try_into().unwrap()) as usize;
                    pos += 6;
                    if let Some(end) = pos.checked_add(cb_str).filter(|&e| e <= data.len()) {
                        target = decode_utf16_le(&data[pos..end]);
                    }
                }
            }
        }
    }
    let location = if (flags & 0x08) != 0 {
        read_u32_utf16_z(&mut pos)
    } else {
        None
    };

    Some((
        (rw_first, rw_last, col_first, col_last),
        CellHyperlink {
            target,
            location,
            display,
            tooltip: None,
        },
    ))
}

fn parse_header_footer_ext(data: &[u8], hf: &mut crate::grid::HeaderFooterSpec, codepage: u16) {
    // HEADERFOOTER (0x089C): frt(12) + guid(16) + grbit(2) + 6 u16 lens + 6 strings
    if data.len() < 42 {
        return;
    }
    let grbit = u16::from_le_bytes([data[28], data[29]]);
    hf.different_odd_even = (grbit & 0x0001) != 0;
    hf.different_first = (grbit & 0x0002) != 0;
    hf.scale_with_doc = (grbit & 0x0004) != 0;
    hf.align_with_margins = (grbit & 0x0008) != 0;
    let lens: [usize; 6] = [
        u16::from_le_bytes([data[30], data[31]]) as usize,
        u16::from_le_bytes([data[32], data[33]]) as usize,
        u16::from_le_bytes([data[34], data[35]]) as usize,
        u16::from_le_bytes([data[36], data[37]]) as usize,
        u16::from_le_bytes([data[38], data[39]]) as usize,
        u16::from_le_bytes([data[40], data[41]]) as usize,
    ];
    let mut pos = 42usize;
    let mut strs = Vec::with_capacity(6);
    for cch in lens {
        if cch == 0 {
            strs.push(String::new());
            continue;
        }
        if pos >= data.len() {
            strs.push(String::new());
            continue;
        }
        let grb = data[pos];
        pos += 1;
        let blen = if (grb & 0x01) != 0 {
            cch.saturating_mul(2)
        } else {
            cch
        };
        let Some(end) = pos.checked_add(blen).filter(|&e| e <= data.len()) else {
            strs.push(String::new());
            pos = data.len();
            continue;
        };
        let s = if (grb & 0x01) != 0 {
            decode_utf16_le(&data[pos..end])
        } else {
            decode_biff8_ansi(&data[pos..end], codepage)
        };
        pos = end;
        strs.push(s);
    }
    if strs.len() == 6 {
        if !strs[0].is_empty() {
            hf.odd_header = strs[0].clone();
        }
        if !strs[1].is_empty() {
            hf.odd_footer = strs[1].clone();
        }
        hf.even_header = strs[2].clone();
        hf.even_footer = strs[3].clone();
        hf.first_header = strs[4].clone();
        hf.first_footer = strs[5].clone();
    }
}

// ---------------------------------------------------------------------------
// Public BIFF8 reader entry point
// ---------------------------------------------------------------------------

/// Reads an OLE2 BIFF8 `.xls` workbook stream (`Workbook` or `Book`), decrypting `FILEPASS` if set.
/// Kinds of content of an `.xls` file that [`read_xls_bytes`] leaves out, so that the user can be
/// told before the file is written back without them. Record headers are readable without a password.
pub fn xls_parts_not_read(bytes: &[u8]) -> Result<Vec<&'static str>, GridError> {
    let io = |e: std::io::Error| GridError::Io(e.to_string());
    let mut comp = CompoundFile::open(Cursor::new(bytes)).map_err(io)?;
    let mut found = Vec::new();
    if comp.exists("_VBA_PROJECT_CUR") {
        found.push("macros");
    }
    let name = if comp.exists("Workbook") {
        "Workbook"
    } else {
        "Book"
    };
    let mut raw = Vec::new();
    comp.open_stream(name)
        .and_then(|mut s| s.read_to_end(&mut raw))
        .map_err(io)?;
    for r in collect_records(&raw)? {
        let u16_at = |i: usize| {
            r.data
                .get(i..i + 2)
                .map(|b| u16::from_le_bytes([b[0], b[1]]))
        };
        let part = match r.id {
            0x0809 if u16_at(2) == Some(0x0020) => "charts",
            0x00B0 => "pivots",
            0x01B0 | 0x0879 => "cond_formats",
            0x01BE => "validation",
            0x009D => "filters",
            // OBJ: notes, charts and filter arrows are not pictures.
            0x005D if !matches!(u16_at(4), Some(0x19 | 0x05 | 0x14) | None) => "drawings",
            _ => continue,
        };
        if !found.contains(&part) {
            found.push(part);
        }
    }
    Ok(found)
}

pub fn read_xls_bytes(bytes: &[u8], password: Option<&str>) -> Result<Workbook, GridError> {
    let mut comp = CompoundFile::open(Cursor::new(bytes))
        .map_err(|e| GridError::Ooxml(format!("invalid OLE2 .xls container: {e}")))?;
    let stream_name = if comp.exists("Workbook") {
        "Workbook"
    } else if comp.exists("Book") {
        "Book"
    } else {
        return Err(GridError::Ooxml(
            "missing BIFF8 Workbook/Book stream".into(),
        ));
    };

    let mut raw_stream = Vec::new();
    comp.open_stream(stream_name)
        .and_then(|mut s| s.read_to_end(&mut raw_stream))
        .map_err(|e| GridError::Ooxml(format!("failed reading BIFF8 {stream_name} stream: {e}")))?;

    let initial_recs = collect_records(&raw_stream)?;
    if initial_recs.is_empty() || initial_recs[0].id != 0x0809 {
        return Err(GridError::Ooxml(
            "BIFF8 stream does not begin with BOF".into(),
        ));
    }
    let ranges_unmarked = initial_recs[0].data.get(4..12)
        == Some(&[0xBB, 0x0D, 0xCC, 0x07, 0x40, 0x00, 0x00, 0x00][..]);
    let bof_vers = if initial_recs[0].data.len() >= 2 {
        u16::from_le_bytes([initial_recs[0].data[0], initial_recs[0].data[1]])
    } else {
        0x0600
    };
    if bof_vers != 0x0600 && stream_name == "Workbook" {
        return Err(GridError::Ooxml(format!(
            "unsupported BIFF version 0x{bof_vers:04X} (expected BIFF8 0x0600)"
        )));
    }

    let decrypted_buf: Vec<u8>;
    let plain_stream = if let Some(fp) = initial_recs
        .iter()
        .take_while(|r| r.id != 0x000A)
        .find(|r| r.id == 0x002F)
    {
        let cipher = Biff8Cipher::from_filepass(fp.data, password)?;
        decrypted_buf = decrypt_biff8_stream(&raw_stream, &cipher)?;
        &decrypted_buf
    } else {
        &raw_stream
    };

    let recs = collect_records(plain_stream)?;

    let mut wb = Workbook::new();
    let mut codepage: u16 = 1252;
    let mut date_1904 = false;
    let mut palette = IndexedPalette::default_ecmascript();
    let mut theme = ThemePalette::default();
    let mut fonts: Vec<Biff8Font> = Vec::new();
    let mut formats: HashMap<u16, String> = HashMap::new();
    let mut xfs: Vec<Biff8XfRaw> = Vec::new();
    let mut xfexts: HashMap<u16, Biff8XfExtOverride> = HashMap::new();
    let mut sst: Vec<String> = Vec::new();
    let mut bound_sheets: Vec<Biff8BoundSheet> = Vec::new();
    let mut supbooks: Vec<Biff8SupBook> = Vec::new();
    let mut extern_sheet_pairs: Vec<(u16, u16, u16)> = Vec::new();
    let mut extern_names: HashMap<(u16, u16), String> = HashMap::new();
    type RawBiff8Name = (u16, u16, String, Vec<u8>, Vec<u8>);
    let mut raw_names: Vec<RawBiff8Name> = Vec::new();

    let mut wb_prot_sheet = false;
    let mut wb_prot_win = false;
    let mut wb_pw_hash: Option<u16> = None;
    let mut write_res_user: Option<String> = None;
    let mut file_sharing_ro = false;
    let mut file_sharing_pw: Option<u16> = None;

    // 1. Parse Workbook Globals substream (idx 0..first EOF 0x000A)
    let mut i = 0usize;
    let mut cur_supbook_idx: i32 = -1;
    let mut cur_externname_idx: u16 = 0;

    while i < recs.len() {
        let r = &recs[i];
        if r.id == 0x000A {
            break;
        }
        match r.id {
            0x0042 if r.data.len() >= 2 => {
                codepage = u16::from_le_bytes([r.data[0], r.data[1]]);
            }
            0x0022 if r.data.len() >= 2 => {
                date_1904 = u16::from_le_bytes([r.data[0], r.data[1]]) != 0;
            }
            0x000D if r.data.len() >= 2 => {
                let mode = u16::from_le_bytes([r.data[0], r.data[1]]) as i16;
                wb.options_mut().calc_mode = if mode == 0 {
                    CalcMode::Manual
                } else {
                    CalcMode::Auto
                };
            }
            0x0012 if r.data.len() >= 2 => {
                wb_prot_sheet = u16::from_le_bytes([r.data[0], r.data[1]]) != 0;
            }
            0x0019 if r.data.len() >= 2 => {
                wb_prot_win = u16::from_le_bytes([r.data[0], r.data[1]]) != 0;
            }
            0x0013 if r.data.len() >= 2 => {
                let h = u16::from_le_bytes([r.data[0], r.data[1]]);
                if h != 0 {
                    wb_pw_hash = Some(h);
                }
            }
            0x005C if r.data.len() >= 3 => {
                if let Ok((user, _)) = read_xl_unicode_str(r.data, codepage) {
                    let trimmed = user.trim().to_string();
                    if !trimmed.is_empty() {
                        write_res_user = Some(trimmed);
                    }
                }
            }
            0x005B if r.data.len() >= 4 => {
                let flags = u16::from_le_bytes([r.data[0], r.data[1]]);
                let hash = u16::from_le_bytes([r.data[2], r.data[3]]);
                file_sharing_ro = (flags & 0x0001) != 0;
                if hash != 0 {
                    file_sharing_pw = Some(hash);
                }
            }
            0x0092 if r.data.len() >= 2 => {
                let ccv = u16::from_le_bytes([r.data[0], r.data[1]]) as usize;
                let mut colors = DEFAULT_INDEXED_COLORS.to_vec();
                for k in 0..ccv {
                    let off = 2 + k * 4;
                    if off + 4 > r.data.len() || 8 + k >= colors.len() {
                        break;
                    }
                    let rgb = ((r.data[off] as u32) << 16)
                        | ((r.data[off + 1] as u32) << 8)
                        | (r.data[off + 2] as u32);
                    colors[8 + k] = rgb;
                }
                palette = IndexedPalette { colors };
            }
            0x0896 => {
                let (chunks, next_i) = collect_continuations(&recs, i);
                if let Some(parsed) = parse_biff8_theme_zip(&chunks) {
                    theme = parsed;
                }
                i = next_i;
                continue;
            }
            0x0031 if r.data.len() >= 16 => {
                // BIFF8 skips font index 4!
                if fonts.len() == 4 {
                    fonts.push(Biff8Font::default());
                }
                let dy_height = u16::from_le_bytes([r.data[0], r.data[1]]) as f64 / 20.0;
                let grbit = u16::from_le_bytes([r.data[2], r.data[3]]);
                let icv = u16::from_le_bytes([r.data[4], r.data[5]]);
                let bls = u16::from_le_bytes([r.data[6], r.data[7]]);
                let uls = r.data[10];
                let underline = match uls {
                    1 => UnderlineStyle::Single,
                    2 => UnderlineStyle::Double,
                    0x21 => UnderlineStyle::SingleAccounting,
                    0x22 => UnderlineStyle::DoubleAccounting,
                    _ => UnderlineStyle::None,
                };
                let name = read_short_unicode_str(&r.data[14..], codepage)
                    .map(|(n, _)| n)
                    .unwrap_or_else(|_| "Calibri".to_string());
                fonts.push(Biff8Font {
                    style: FontStyle {
                        name,
                        size: dy_height.max(1.0),
                        bold: bls >= 700,
                        italic: (grbit & 0x0002) != 0,
                        underline,
                        strikethrough: (grbit & 0x0008) != 0,
                        vert_align: crate::grid::FontVertAlign::None,
                        color_rgb: None,
                        outline: (grbit & 0x0010) != 0,
                        shadow: (grbit & 0x0020) != 0,
                        family: None,
                        charset: None,
                        scheme: None,
                    },
                    color_idx: icv,
                });
            }
            0x041E if r.data.len() >= 5 => {
                let idx = u16::from_le_bytes([r.data[0], r.data[1]]);
                if let Ok((fmt_str, _)) = read_xl_unicode_str(&r.data[2..], codepage) {
                    formats.insert(idx, fmt_str);
                }
            }
            0x00E0 => {
                xfs.push(parse_xf_raw(r.data));
            }
            0x087D => {
                parse_xfext(r.data, &mut xfexts);
            }
            0x0085 if r.data.len() >= 8 => {
                let lb_ply_pos = u32::from_le_bytes(r.data[0..4].try_into().unwrap()) as usize;
                let visibility = match r.data[4] & 0x03 {
                    1 => SheetVisibility::Hidden,
                    2 => SheetVisibility::VeryHidden,
                    _ => SheetVisibility::Visible,
                };
                let sheet_type = r.data[5];
                let name = read_short_unicode_str(&r.data[6..], codepage)
                    .map(|(s, _)| s)
                    .unwrap_or_else(|_| format!("Sheet{}", bound_sheets.len() + 1));
                bound_sheets.push(Biff8BoundSheet {
                    offset: lb_ply_pos,
                    visibility,
                    sheet_type,
                    name,
                });
            }
            0x01AE if r.data.len() >= 4 => {
                let ctab = u16::from_le_bytes([r.data[0], r.data[1]]) as usize;
                let marker = u16::from_le_bytes([r.data[2], r.data[3]]);
                let sb = if marker == 0x0401 {
                    Biff8SupBook::SelfDoc
                } else if marker == 0x3A01 {
                    Biff8SupBook::AddIn
                } else if let Ok((raw_book, mut p)) = read_xl_unicode_str(&r.data[2..], codepage) {
                    p += 2;
                    let book_clean = raw_book
                        .trim_start_matches('\x01')
                        .trim_start_matches('\x02')
                        .rsplit(['\\', '/'])
                        .next()
                        .unwrap_or(&raw_book)
                        .to_string();
                    let mut sheet_names = Vec::with_capacity(ctab);
                    for _ in 0..ctab {
                        if p >= r.data.len() {
                            break;
                        }
                        if let Ok((sn, adv)) = read_xl_unicode_str(&r.data[p..], codepage) {
                            sheet_names.push(sn);
                            p += adv;
                        } else {
                            break;
                        }
                    }
                    Biff8SupBook::External {
                        book_name: book_clean,
                        sheet_names,
                    }
                } else {
                    Biff8SupBook::SelfDoc
                };
                supbooks.push(sb);
                cur_supbook_idx = (supbooks.len() as i32) - 1;
                cur_externname_idx = 0;
            }
            0x0023 if r.data.len() >= 7 => {
                cur_externname_idx += 1;
                if let Ok((nm, _)) = read_short_unicode_str(&r.data[6..], codepage) {
                    if cur_supbook_idx >= 0 {
                        extern_names.insert((cur_supbook_idx as u16, cur_externname_idx), nm);
                    }
                }
            }
            0x0017 if r.data.len() >= 2 => {
                let cxti = u16::from_le_bytes([r.data[0], r.data[1]]) as usize;
                for k in 0..cxti {
                    let off = 2 + k * 6;
                    if off + 6 > r.data.len() {
                        break;
                    }
                    let isup = u16::from_le_bytes([r.data[off], r.data[off + 1]]);
                    let itab1 = u16::from_le_bytes([r.data[off + 2], r.data[off + 3]]);
                    let itab2 = u16::from_le_bytes([r.data[off + 4], r.data[off + 5]]);
                    extern_sheet_pairs.push((isup, itab1, itab2));
                }
            }
            0x0018 if r.data.len() >= 15 => {
                let grbit = u16::from_le_bytes([r.data[0], r.data[1]]);
                let cch = r.data[3] as usize;
                let cce = u16::from_le_bytes([r.data[4], r.data[5]]) as usize;
                let itab = u16::from_le_bytes([r.data[8], r.data[9]]);
                let name_flags = r.data[14];
                let unicode = (name_flags & 0x01) != 0;
                let blen = if unicode { cch * 2 } else { cch };
                if 15 + blen <= r.data.len() {
                    let raw_slice = &r.data[15..15 + blen];
                    let nm = if (grbit & 0x0020) != 0 && blen >= 1 {
                        let code = if unicode && raw_slice.len() >= 2 {
                            u16::from_le_bytes([raw_slice[0], raw_slice[1]]) as u8
                        } else {
                            raw_slice[0]
                        };
                        biff8_builtin_name(code).to_string()
                    } else if unicode {
                        decode_utf16_le(raw_slice)
                    } else {
                        decode_biff8_ansi(raw_slice, codepage)
                    };
                    let rgce_start = 15 + blen;
                    let rgce_end = rgce_start.saturating_add(cce).min(r.data.len());
                    raw_names.push((
                        grbit,
                        itab,
                        nm,
                        r.data[rgce_start..rgce_end].to_vec(),
                        r.data[rgce_end..].to_vec(),
                    ));
                }
            }
            0x00FC if r.data.len() >= 8 => {
                let cst_unique = u32::from_le_bytes(r.data[4..8].try_into().unwrap()) as usize;
                let (chunks, next_i) = collect_continuations(&recs, i);
                let mut cur = SstCursor::new(chunks, 8, codepage);
                sst.reserve(cst_unique.min(65_536));
                for _ in 0..cst_unique {
                    match cur.read_sst_string() {
                        Ok(s) => sst.push(s),
                        Err(_) => break,
                    }
                }
                i = next_i;
                continue;
            }
            _ => {}
        }
        i += 1;
    }

    wb.options_mut().date_1904 = date_1904;
    if wb_prot_sheet || wb_prot_win || wb_pw_hash.is_some() {
        wb.set_workbook_protection(Some(WorkbookProtection {
            lock_structure: wb_prot_sheet,
            lock_windows: wb_prot_win,
            lock_revision: false,
            password_verifier: wb_pw_hash.map(|hash| PasswordVerifier::LegacyXor { hash }),
            revisions_password_verifier: None,
        }));
    }
    if file_sharing_ro || file_sharing_pw.is_some() || write_res_user.is_some() {
        wb.set_file_sharing(Some(FileSharingSpec {
            read_only_recommended: file_sharing_ro,
            user_name: write_res_user,
            password_verifier: file_sharing_pw.map(|hash| PasswordVerifier::LegacyXor { hash }),
        }));
    }

    // 2. Materialize styles from XF + FONT + FORMAT + PALETTE + THEME + XFEXT
    let mut xf_style_ids: Vec<u32> = Vec::with_capacity(xfs.len());
    for (xf_idx, xf) in xfs.iter().enumerate() {
        let mut st = CellStyle::default();
        if let Some(f) = fonts.get(xf.ifnt as usize) {
            st.font = f.style.clone();
            st.font.color_rgb = resolve_indexed_color(&palette, f.color_idx);
        }
        if let Some(custom) = formats.get(&xf.ifmt) {
            st.num_format = custom.clone();
        } else {
            let bi = builtin_num_fmt(xf.ifmt as u32);
            if !bi.is_empty() && bi != "General" {
                st.num_format = bi.to_string();
            }
        }
        st.alignment = xf.alignment;
        st.protection = ProtectionStyle {
            locked: xf.locked,
            hidden: xf.hidden,
        };
        let pat = biff_fill_pattern_from_code(xf.fill_pat_code);
        st.fill = FillStyle {
            pattern: pat,
            fg_rgb: resolve_indexed_color(&palette, xf.fg_icv),
            bg_rgb: resolve_indexed_color(&palette, xf.bg_icv),
            gradient_degree: 0,
        };
        let make_edge = |code: u8, icv: u16| -> BorderEdge {
            let (line_style, weight) = biff_border_from_code(code);
            BorderEdge {
                line_style,
                weight,
                color_rgb: resolve_indexed_color(&palette, icv),
            }
        };
        st.borders = BordersStyle {
            left: make_edge(xf.left_code, xf.left_icv),
            right: make_edge(xf.right_code, xf.right_icv),
            top: make_edge(xf.top_code, xf.top_icv),
            bottom: make_edge(xf.bottom_code, xf.bottom_icv),
            diagonal_down: if xf.diag_down {
                make_edge(xf.diag_code, xf.diag_icv)
            } else {
                BorderEdge::default()
            },
            diagonal_up: if xf.diag_up {
                make_edge(xf.diag_code, xf.diag_icv)
            } else {
                BorderEdge::default()
            },
        };

        if let Some(ext) = xfexts.get(&(xf_idx as u16)) {
            if let Some(ref c) = ext.font_color {
                st.font.color_rgb = c.resolve(&theme, &palette);
            }
            if let Some(ref c) = ext.fill_fg {
                st.fill.fg_rgb = c.resolve(&theme, &palette);
            }
            if let Some(ref c) = ext.fill_bg {
                st.fill.bg_rgb = c.resolve(&theme, &palette);
            }
            if let Some(ref c) = ext.border_top {
                st.borders.top.color_rgb = c.resolve(&theme, &palette);
            }
            if let Some(ref c) = ext.border_left {
                st.borders.left.color_rgb = c.resolve(&theme, &palette);
            }
            if let Some(ref c) = ext.border_right {
                st.borders.right.color_rgb = c.resolve(&theme, &palette);
            }
            if let Some(ref c) = ext.border_bottom {
                st.borders.bottom.color_rgb = c.resolve(&theme, &palette);
            }
            if let Some(ref c) = ext.border_diag {
                let rgb = c.resolve(&theme, &palette);
                if st.borders.diagonal_down.line_style != crate::grid::BorderLineStyle::None {
                    st.borders.diagonal_down.color_rgb = rgb;
                }
                if st.borders.diagonal_up.line_style != crate::grid::BorderLineStyle::None {
                    st.borders.diagonal_up.color_rgb = rgb;
                }
            }
        }
        st = ensure_valid_cell_style(st);
        let sid = if xf_idx == 0 {
            wb.styles_mut().set_normal(st)
        } else {
            wb.styles_mut().intern(st)
        };
        xf_style_ids.push(sid);
    }

    // 3. Build RPN cross-sheet lookup & extern name map (mapping ixti -> supbook extern names!)
    let sheet_names: Vec<String> = bound_sheets
        .iter()
        .filter(|b| b.sheet_type == 0)
        .map(|b| b.name.clone())
        .collect();
    if sheet_names.is_empty() {
        return Err(GridError::Ooxml(
            "BIFF8 workbook contains no worksheets".into(),
        ));
    }
    let sheet_idx_by_bound: HashMap<usize, usize> = bound_sheets
        .iter()
        .enumerate()
        .filter(|(_, b)| b.sheet_type == 0)
        .enumerate()
        .map(|(ws_i, (bs_i, _))| (bs_i, ws_i))
        .collect();

    let mut extern_sheets: Vec<ExternSheetRef> = Vec::with_capacity(extern_sheet_pairs.len());
    let mut ixti_extern_names: HashMap<(u16, u16), String> = HashMap::new();
    for (ixti, &(isup, it1, it2)) in extern_sheet_pairs.iter().enumerate() {
        for ((sb_i, nm_i), nm_val) in &extern_names {
            if *sb_i == isup {
                ixti_extern_names.insert((ixti as u16, *nm_i), nm_val.clone());
            }
        }
        let r = match supbooks.get(isup as usize) {
            Some(Biff8SupBook::SelfDoc) | None => {
                let s1 = sheet_idx_by_bound.get(&(it1 as usize)).copied();
                let s2 = sheet_idx_by_bound.get(&(it2 as usize)).copied();
                match (s1, s2) {
                    (Some(a), Some(b)) if a == b => ExternSheetRef::SelfSheet(a),
                    (Some(a), Some(b)) => ExternSheetRef::SelfSheetRange(a.min(b), a.max(b)),
                    _ => ExternSheetRef::Invalid,
                }
            }
            Some(Biff8SupBook::AddIn) => ExternSheetRef::Invalid,
            Some(Biff8SupBook::External {
                book_name,
                sheet_names: ext_sheets,
            }) => {
                let s = ext_sheets
                    .get(it1 as usize)
                    .cloned()
                    .unwrap_or_else(|| "Sheet1".to_string());
                ExternSheetRef::ExternalSheet {
                    book: book_name.clone(),
                    sheet: s,
                }
            }
        };
        extern_sheets.push(r);
    }

    let resolve_itab_sheet = |itab: u16| -> Option<usize> {
        if itab == 0 {
            None
        } else {
            sheet_idx_by_bound.get(&((itab as usize) - 1)).copied()
        }
    };

    let rpn_names: Vec<RpnNameEntry> = raw_names
        .iter()
        .map(|(_, itab, nm, _, _)| RpnNameEntry {
            name: nm.clone(),
            scope_sheet: resolve_itab_sheet(*itab),
        })
        .collect();

    let mut defined_names: Vec<DefinedName> = Vec::new();
    for (grbit, itab, nm, rgce, extra) in &raw_names {
        // BIFF8 inserts internal compatibility NAMEs (`fFunc = 0x0002`, e.g. `_xlfn.IFERROR`)
        // for RPN PtgName/PtgNameX references; keep them in `rpn_names` above, not user names.
        if rgce.is_empty()
            || (*grbit & 0x0002) != 0
            || nm.starts_with("_xlfn.")
            || nm.starts_with("_xlpm.")
        {
            continue;
        }
        let scope_ws_idx = resolve_itab_sheet(*itab);
        if *itab != 0 && scope_ws_idx.is_none() {
            continue;
        }
        let ctx = RpnContext {
            variant: BiffVariant::Biff8,
            sheet_names: &sheet_names,
            extern_sheets: &extern_sheets,
            defined_names: &rpn_names,
            extern_names: &ixti_extern_names,
            base_row: 0,
            base_col: 0,
            codepage,
        };
        if let Ok(DecompiledRpn::Formula(f)) = decompile_rpn(&ctx, rgce, extra) {
            if !f.is_empty() {
                let scope = scope_ws_idx.and_then(|idx| sheet_names.get(idx).cloned());
                defined_names.push(DefinedName {
                    name: nm.clone(),
                    scope,
                    formula_or_ref: f,
                    comment: String::new(),
                    hidden: (*grbit & 0x0001) != 0,
                });
            }
        }
    }

    // 4. Parse each worksheet substream
    let mut rec_idx_by_off: HashMap<usize, usize> = HashMap::new();
    for (idx, r) in recs.iter().enumerate() {
        rec_idx_by_off.insert(r.offset, idx);
    }
    let is_sheet_bof = |idx: usize| -> bool {
        idx > 0
            && recs.get(idx).is_some_and(|r| {
                r.id == 0x0809
                    && r.data.len() >= 4
                    && u16::from_le_bytes([r.data[2], r.data[3]]) == 0x0010
            })
    };
    let mut fallback_bof_starts: Vec<usize> = recs
        .iter()
        .enumerate()
        .skip(1)
        .filter(|(idx, _)| is_sheet_bof(*idx))
        .map(|(idx, _)| idx)
        .collect();

    let ws_bounds: Vec<&Biff8BoundSheet> =
        bound_sheets.iter().filter(|b| b.sheet_type == 0).collect();
    let mut resolved_starts: Vec<Option<usize>> = vec![None; ws_bounds.len()];
    for (i, bs) in ws_bounds.iter().enumerate() {
        if let Some(idx) = rec_idx_by_off
            .get(&bs.offset)
            .copied()
            .filter(|&idx| is_sheet_bof(idx))
        {
            resolved_starts[i] = Some(idx);
            fallback_bof_starts.retain(|&x| x != idx);
        }
    }
    for (i, bs) in ws_bounds.iter().enumerate() {
        if resolved_starts[i].is_none() && bs.offset == 0 && !fallback_bof_starts.is_empty() {
            resolved_starts[i] = Some(fallback_bof_starts.remove(0));
        }
    }

    let mut sheets: Vec<Worksheet> = Vec::new();
    let mut all_formulas: Vec<(String, CellCoord, String)> = Vec::new();

    for (bs, start_idx) in ws_bounds.into_iter().zip(resolved_starts) {
        let Some(start_k) = start_idx else {
            let mut empty = Worksheet::new(&bs.name);
            empty.set_visibility(bs.visibility);
            sheets.push(empty);
            continue;
        };
        let mut k = start_k;

        let mut ws = Worksheet::new(&bs.name);
        ws.set_visibility(bs.visibility);
        let default_style_id = *xf_style_ids.first().unwrap_or(&0);
        let _ = ws.set_default_style_id(default_style_id);
        let normal = &wb.styles().get(default_style_id).font;
        let digit_px = crate::grid::screen_digit_px(&normal.name, normal.size);

        let mut def_row_height_pt = 15.0f64;
        let mut ps = PageSetupSpec::default();
        let mut merges: Vec<(CellCoord, CellCoord)> = Vec::new();
        let mut shrfmlas: BTreeMap<(u32, u16), Biff8ShrFmla> = BTreeMap::new();
        let mut shrfmla_ranges: Vec<((u32, u32, u16, u16), Biff8ShrFmla)> = Vec::new();
        // First cell of an array formula -> its last cell
        let mut arrays: HashMap<CellCoord, CellCoord> = HashMap::new();
        let mut pending_formulas: Vec<Biff8PendingFormula> = Vec::new();
        let mut obj_texts: HashMap<u16, String> = HashMap::new();
        let mut last_note_obj_id: Option<u16> = None;
        let mut window2_frozen = false;
        let mut pending_pane: Option<(u16, u16)> = None;
        let mut prot_sheet = false;
        let mut prot_objects = true;
        let mut prot_scenarios = true;
        let mut prot_pw_hash: Option<u16> = None;
        let mut feat_prot_flags: Option<u32> = None;

        // Track last formula cell waiting for optional SHRFMLA / STRING
        let mut last_formula_coord: Option<CellCoord> = None;

        while k < recs.len() {
            let r = &recs[k];
            if r.id == 0x000A || (k != start_k && is_sheet_bof(k)) {
                break;
            }
            if k != start_k && r.id == 0x0809 {
                // An embedded chart is a nested BOF..EOF block: the sheet goes on after it.
                let mut depth = 0usize;
                while k < recs.len() {
                    match recs[k].id {
                        0x0809 => depth += 1,
                        0x000A => depth -= 1,
                        _ => {}
                    }
                    k += 1;
                    if depth == 0 {
                        break;
                    }
                }
                continue;
            }
            match r.id {
                0x000D if r.data.len() >= 2 => {
                    let mode = u16::from_le_bytes([r.data[0], r.data[1]]) as i16;
                    wb.options_mut().calc_mode = if mode == 0 {
                        CalcMode::Manual
                    } else {
                        CalcMode::Auto
                    };
                }
                0x0081 if r.data.len() >= 2 => {
                    let f = u16::from_le_bytes([r.data[0], r.data[1]]);
                    ws.set_outline_summary_below((f & 0x0040) != 0);
                    ws.set_outline_summary_right((f & 0x0080) != 0);
                    ps.fit_to_page = (f & 0x0100) != 0;
                }
                0x0225 if r.data.len() >= 4 => {
                    let _flags = u16::from_le_bytes([r.data[0], r.data[1]]);
                    let twips = u16::from_le_bytes([r.data[2], r.data[3]]);
                    if twips > 0 {
                        def_row_height_pt = twips as f64 / 20.0;
                    }
                }
                0x0055 if r.data.len() >= 2 => {
                    let _chars = u16::from_le_bytes([r.data[0], r.data[1]]);
                }
                0x007D if r.data.len() >= 10 => {
                    let c0 = u16::from_le_bytes([r.data[0], r.data[1]]);
                    let c1 = u16::from_le_bytes([r.data[2], r.data[3]]);
                    let coldx = u16::from_le_bytes([r.data[4], r.data[5]]);
                    let ixfe = u16::from_le_bytes([r.data[6], r.data[7]]);
                    let grbit = u16::from_le_bytes([r.data[8], r.data[9]]);
                    let width_chars = (coldx as f64) / 256.0;
                    let hidden = (grbit & 0x0001) != 0;
                    let outline = ((grbit >> 8) & 0x07) as u8;
                    let collapsed = (grbit & 0x1000) != 0;
                    let cstyle = xf_style_ids.get(ixfe as usize).copied();
                    for col in c0..=c1.min(MAX_COLS - 1) {
                        if width_chars > 0.0 {
                            let _ = ws.set_col_width(
                                col,
                                Some(ooxml_col_width_to_px(width_chars, digit_px)),
                            );
                        }
                        if hidden {
                            let _ = ws.set_col_hidden(col, true);
                        }
                        if outline > 0 {
                            let _ = ws.set_col_outline_level(col, outline);
                        }
                        if collapsed {
                            let _ = ws.set_col_outline_collapsed(col, true);
                        }
                        if let Some(sid) = cstyle {
                            if sid != default_style_id {
                                let _ = ws.set_col_style(col, Some(sid));
                            }
                        }
                    }
                }
                0x0208 if r.data.len() >= 16 => {
                    let row = u16::from_le_bytes([r.data[0], r.data[1]]) as u32;
                    if row < MAX_ROWS {
                        let miy_rw = u16::from_le_bytes([r.data[6], r.data[7]]) & 0x7FFF;
                        let flags = u16::from_le_bytes([r.data[12], r.data[13]]);
                        let ixfe_flags = u16::from_le_bytes([r.data[14], r.data[15]]);
                        let outline = (flags & 0x0007) as u8;
                        let collapsed = (flags & 0x0010) != 0;
                        let hidden = (flags & 0x0020) != 0;
                        let unsynced = (flags & 0x0040) != 0;
                        let has_def_fmt = (flags & 0x0080) != 0;
                        let ixfe = ixfe_flags & 0x0FFF;

                        let pt = if miy_rw > 0 {
                            miy_rw as f64 / 20.0
                        } else {
                            def_row_height_pt
                        };
                        if unsynced && pt > 0.0 {
                            let _ = ws.set_row_height(row, Some(row_height_pt_to_px(pt)));
                        }
                        if hidden {
                            let _ = ws.set_row_hidden(row, true);
                        }
                        if outline > 0 {
                            let _ = ws.set_row_outline_level(row, outline);
                        }
                        if collapsed {
                            let _ = ws.set_row_outline_collapsed(row, true);
                        }
                        if has_def_fmt {
                            if let Some(&sid) = xf_style_ids.get(ixfe as usize) {
                                if sid != default_style_id {
                                    let _ = ws.set_row_style(row, Some(sid));
                                }
                            }
                        }
                    }
                }
                0x0862 if r.data.len() >= 20 => {
                    let icv = u16::from_le_bytes([r.data[16], r.data[17]]) & 0x007F;
                    if let Some(rgb) = resolve_indexed_color(&palette, icv) {
                        let _ = ws.set_tab_color_rgb(Some(rgb));
                    }
                }
                0x0201 if r.data.len() >= 6 => {
                    // BLANK
                    let row = u16::from_le_bytes([r.data[0], r.data[1]]) as u32;
                    let col = u16::from_le_bytes([r.data[2], r.data[3]]);
                    let ixfe = u16::from_le_bytes([r.data[4], r.data[5]]);
                    set_biff8_cell(&mut ws, &xf_style_ids, row, col, ixfe, StoredValue::Empty);
                }
                0x00BE if r.data.len() >= 6 => {
                    // MULBLANK
                    let row = u16::from_le_bytes([r.data[0], r.data[1]]) as u32;
                    let col_first = u16::from_le_bytes([r.data[2], r.data[3]]);
                    let count = (r.data.len() - 6) / 2;
                    for m in 0..count {
                        let Some(col) = col_first.checked_add(m as u16).filter(|&c| c < MAX_COLS)
                        else {
                            break;
                        };
                        let off = 4 + m * 2;
                        let ixfe = u16::from_le_bytes([r.data[off], r.data[off + 1]]);
                        set_biff8_cell(&mut ws, &xf_style_ids, row, col, ixfe, StoredValue::Empty);
                    }
                }
                0x027E if r.data.len() >= 10 => {
                    // RK
                    let row = u16::from_le_bytes([r.data[0], r.data[1]]) as u32;
                    let col = u16::from_le_bytes([r.data[2], r.data[3]]);
                    let ixfe = u16::from_le_bytes([r.data[4], r.data[5]]);
                    let rk = u32::from_le_bytes(r.data[6..10].try_into().unwrap());
                    set_biff8_cell(
                        &mut ws,
                        &xf_style_ids,
                        row,
                        col,
                        ixfe,
                        StoredValue::Number(decode_rk(rk)),
                    );
                }
                0x00BD if r.data.len() >= 6 => {
                    // MULRK
                    let row = u16::from_le_bytes([r.data[0], r.data[1]]) as u32;
                    let col_first = u16::from_le_bytes([r.data[2], r.data[3]]);
                    let count = (r.data.len() - 6) / 6;
                    for m in 0..count {
                        let Some(col) = col_first.checked_add(m as u16).filter(|&c| c < MAX_COLS)
                        else {
                            break;
                        };
                        let off = 4 + m * 6;
                        let ixfe = u16::from_le_bytes([r.data[off], r.data[off + 1]]);
                        let rk = u32::from_le_bytes(r.data[off + 2..off + 6].try_into().unwrap());
                        set_biff8_cell(
                            &mut ws,
                            &xf_style_ids,
                            row,
                            col,
                            ixfe,
                            StoredValue::Number(decode_rk(rk)),
                        );
                    }
                }
                0x0203 if r.data.len() >= 14 => {
                    // NUMBER
                    let row = u16::from_le_bytes([r.data[0], r.data[1]]) as u32;
                    let col = u16::from_le_bytes([r.data[2], r.data[3]]);
                    let ixfe = u16::from_le_bytes([r.data[4], r.data[5]]);
                    let n = f64::from_le_bytes(r.data[6..14].try_into().unwrap());
                    set_biff8_cell(
                        &mut ws,
                        &xf_style_ids,
                        row,
                        col,
                        ixfe,
                        StoredValue::Number(n),
                    );
                }
                0x0205 if r.data.len() >= 8 => {
                    // BOOLERR
                    let row = u16::from_le_bytes([r.data[0], r.data[1]]) as u32;
                    let col = u16::from_le_bytes([r.data[2], r.data[3]]);
                    let ixfe = u16::from_le_bytes([r.data[4], r.data[5]]);
                    let val = if r.data[7] != 0 {
                        StoredValue::Error(excel_error_from_code(r.data[6]))
                    } else {
                        StoredValue::Bool(r.data[6] != 0)
                    };
                    set_biff8_cell(&mut ws, &xf_style_ids, row, col, ixfe, val);
                }
                0x00FD if r.data.len() >= 10 => {
                    // LABELSST
                    let row = u16::from_le_bytes([r.data[0], r.data[1]]) as u32;
                    let col = u16::from_le_bytes([r.data[2], r.data[3]]);
                    let ixfe = u16::from_le_bytes([r.data[4], r.data[5]]);
                    let isst = u32::from_le_bytes(r.data[6..10].try_into().unwrap()) as usize;
                    let text = sst.get(isst).cloned().unwrap_or_default();
                    let sid = wb.shared_strings_mut().intern(&text);
                    set_biff8_cell(
                        &mut ws,
                        &xf_style_ids,
                        row,
                        col,
                        ixfe,
                        StoredValue::SharedText(sid),
                    );
                }
                0x0204 | 0x00D6 if r.data.len() >= 9 => {
                    // LABEL / RSTRING
                    let row = u16::from_le_bytes([r.data[0], r.data[1]]) as u32;
                    let col = u16::from_le_bytes([r.data[2], r.data[3]]);
                    let ixfe = u16::from_le_bytes([r.data[4], r.data[5]]);
                    let s = read_xl_unicode_str(&r.data[6..], codepage)
                        .map(|(s, _)| s)
                        .unwrap_or_default();
                    let sid = wb.shared_strings_mut().intern(&s);
                    set_biff8_cell(
                        &mut ws,
                        &xf_style_ids,
                        row,
                        col,
                        ixfe,
                        StoredValue::SharedText(sid),
                    );
                }
                0x0006 if r.data.len() >= 22 => {
                    // FORMULA
                    let row = u16::from_le_bytes([r.data[0], r.data[1]]) as u32;
                    let col = u16::from_le_bytes([r.data[2], r.data[3]]);
                    let ixfe = u16::from_le_bytes([r.data[4], r.data[5]]);
                    let cce = u16::from_le_bytes([r.data[20], r.data[21]]) as usize;
                    let rgce_end = (22 + cce).min(r.data.len());
                    let rgce = r.data[22..rgce_end].to_vec();
                    let extra = r.data[rgce_end..].to_vec();

                    let cached = if r.data[12] == 0xFF && r.data[13] == 0xFF {
                        match r.data[6] {
                            0x00 => StoredValue::InlineText(String::new()),
                            0x01 => StoredValue::Bool(r.data[8] != 0),
                            0x02 => StoredValue::Error(excel_error_from_code(r.data[8])),
                            0x03 => StoredValue::InlineText(String::new()),
                            _ => StoredValue::Empty,
                        }
                    } else {
                        let f = f64::from_le_bytes(r.data[6..14].try_into().unwrap());
                        StoredValue::Number(f)
                    };
                    if let Ok(coord) = CellCoord::new(row, col) {
                        set_biff8_cell(&mut ws, &xf_style_ids, row, col, ixfe, cached);
                        pending_formulas.push(Biff8PendingFormula { coord, rgce, extra });
                        last_formula_coord = Some(coord);
                    }
                }
                0x0207 if r.data.len() >= 3 => {
                    // STRING cached formula text result
                    let cch = u16::from_le_bytes([r.data[0], r.data[1]]) as usize;
                    let unicode = (r.data[2] & 0x01) != 0;
                    let (chunks, next_i) = collect_continuations(&recs, k);
                    let txt = read_continued_str(&chunks, cch, unicode, 3, codepage);
                    if let Some(coord) = last_formula_coord {
                        if coord.row < MAX_ROWS && coord.col < MAX_COLS {
                            let cur_rec = ws.get_record(coord).cloned();
                            let style_id = cur_rec.as_ref().map(|c| c.style_id).unwrap_or(0);
                            let formula = cur_rec.and_then(|c| c.formula);
                            let sid = wb.shared_strings_mut().intern(&txt);
                            let _ = ws.set_record(
                                coord,
                                Some(CellRecord {
                                    value: StoredValue::SharedText(sid),
                                    formula,
                                    style_id,
                                    array: Default::default(),
                                }),
                            );
                        }
                    }
                    k = next_i;
                    continue;
                }
                0x04BC if r.data.len() >= 10 => {
                    // SHRFMLA
                    let rw_first = u16::from_le_bytes([r.data[0], r.data[1]]) as u32;
                    let rw_last = u16::from_le_bytes([r.data[2], r.data[3]]) as u32;
                    let col_first = r.data[4] as u16;
                    let col_last = r.data[5] as u16;
                    let cce = u16::from_le_bytes([r.data[8], r.data[9]]) as usize;
                    let rgce_end = (10 + cce).min(r.data.len());
                    let shr = Biff8ShrFmla {
                        rgce: r.data[10..rgce_end].to_vec(),
                        extra: r.data[rgce_end..].to_vec(),
                    };
                    shrfmlas.insert((rw_first, col_first), shr.clone());
                    shrfmla_ranges.push(((rw_first, rw_last, col_first, col_last), shr));
                }
                0x0221 if r.data.len() >= 14 => {
                    // ARRAY formula
                    let rw_first = u16::from_le_bytes([r.data[0], r.data[1]]) as u32;
                    let col_first = r.data[4] as u16;
                    let cce = u16::from_le_bytes([r.data[12], r.data[13]]) as usize;
                    let rgce_end = (14 + cce).min(r.data.len());
                    let shr = Biff8ShrFmla {
                        rgce: r.data[14..rgce_end].to_vec(),
                        extra: r.data[rgce_end..].to_vec(),
                    };
                    shrfmlas.insert((rw_first, col_first), shr);
                    let first = CellCoord {
                        row: rw_first,
                        col: col_first,
                    };
                    let last = CellCoord {
                        row: (u16::from_le_bytes([r.data[2], r.data[3]]) as u32).max(rw_first),
                        col: (r.data[5] as u16).max(col_first),
                    };
                    arrays.insert(first, last);
                }
                0x00E5 if r.data.len() >= 2 => {
                    // MERGEDCELLS
                    let cmcs = u16::from_le_bytes([r.data[0], r.data[1]]) as usize;
                    for m in 0..cmcs {
                        let off = 2 + m * 8;
                        if off + 8 > r.data.len() {
                            break;
                        }
                        let r0 = u16::from_le_bytes([r.data[off], r.data[off + 1]]) as u32;
                        let r1 = u16::from_le_bytes([r.data[off + 2], r.data[off + 3]]) as u32;
                        let c0 = u16::from_le_bytes([r.data[off + 4], r.data[off + 5]]);
                        let c1 = u16::from_le_bytes([r.data[off + 6], r.data[off + 7]]);
                        if r0 <= r1 && c0 <= c1 {
                            if let (Ok(tl), Ok(br)) =
                                (CellCoord::new(r0, c0), CellCoord::new(r1, c1))
                            {
                                merges.push((tl, br));
                            }
                        }
                    }
                }
                0x01B8 => {
                    // HLINK
                    if let Some(((r0, r1, c0, c1), link)) = parse_hlink_record(r.data) {
                        if r0 <= r1 && r1 < MAX_ROWS && c0 <= c1 && c1 < MAX_COLS {
                            let area = (r1 - r0 + 1) as u64 * (c1 - c0 + 1) as u64;
                            if area <= 1024 {
                                for row in r0..=r1 {
                                    for col in c0..=c1 {
                                        if let Ok(coord) = CellCoord::new(row, col) {
                                            ws.set_hyperlink(coord, Some(link.clone()));
                                        }
                                    }
                                }
                            } else if let Ok(tl) = CellCoord::new(r0, c0) {
                                ws.set_hyperlink(tl, Some(link));
                            }
                        }
                    }
                }
                0x0800 if r.data.len() >= 14 => {
                    // QUICKTIP tooltip
                    let r0 = u16::from_le_bytes([r.data[4], r.data[5]]) as u32;
                    let r1 = u16::from_le_bytes([r.data[6], r.data[7]]) as u32;
                    let c0 = u16::from_le_bytes([r.data[8], r.data[9]]);
                    let c1 = u16::from_le_bytes([r.data[10], r.data[11]]);
                    let tip = decode_utf16_le(&r.data[12..])
                        .trim_end_matches('\0')
                        .to_string();
                    if !tip.is_empty() && r0 <= r1 && r1 < MAX_ROWS && c0 <= c1 && c1 < MAX_COLS {
                        let matching: Vec<CellCoord> = ws
                            .hyperlinks()
                            .keys()
                            .copied()
                            .filter(|coord| {
                                coord.row >= r0
                                    && coord.row <= r1
                                    && coord.col >= c0
                                    && coord.col <= c1
                            })
                            .collect();
                        for coord in matching {
                            if let Some(mut existing) = ws.get_hyperlink(coord).cloned() {
                                existing.tooltip = Some(tip.clone());
                                ws.set_hyperlink(coord, Some(existing));
                            }
                        }
                    }
                }
                0x005D if r.data.len() >= 10 => {
                    // OBJ (ftCmo: ot at +4..+6, id at +6..+8)
                    let ft = u16::from_le_bytes([r.data[0], r.data[1]]);
                    if ft == 0x0015 {
                        let ot = u16::from_le_bytes([r.data[4], r.data[5]]);
                        let obj_id = u16::from_le_bytes([r.data[6], r.data[7]]);
                        if ot == 0x0019 {
                            last_note_obj_id = Some(obj_id);
                        } else {
                            last_note_obj_id = None;
                        }
                    }
                }
                0x01B6 if r.data.len() >= 18 => {
                    // TXO + CONTINUE(text)
                    let cch_text = u16::from_le_bytes([r.data[10], r.data[11]]) as usize;
                    if cch_text > 0 && k + 1 < recs.len() && recs[k + 1].id == 0x003C {
                        let mut text_chunks = Vec::new();
                        let mut j = k + 1;
                        let mut rem_bytes_approx = cch_text * 2 + 8;
                        while j < recs.len() && recs[j].id == 0x003C && rem_bytes_approx > 0 {
                            text_chunks.push(recs[j].data);
                            rem_bytes_approx = rem_bytes_approx.saturating_sub(recs[j].data.len());
                            j += 1;
                        }
                        if !text_chunks.is_empty() {
                            let first_grbit = *text_chunks[0].first().unwrap_or(&0);
                            let txt = read_continued_str(
                                &text_chunks,
                                cch_text,
                                (first_grbit & 0x01) != 0,
                                1,
                                codepage,
                            );
                            if let Some(oid) = last_note_obj_id {
                                obj_texts.insert(oid, txt);
                            }
                        }
                        last_note_obj_id = None;
                    }
                }
                0x001C if r.data.len() >= 11 => {
                    // NOTE
                    let row = u16::from_le_bytes([r.data[0], r.data[1]]) as u32;
                    let col = u16::from_le_bytes([r.data[2], r.data[3]]);
                    let obj_id = u16::from_le_bytes([r.data[6], r.data[7]]);
                    let author = read_xl_unicode_str(&r.data[8..], codepage)
                        .map(|(s, _)| s)
                        .unwrap_or_default();
                    let text = obj_texts.remove(&obj_id).unwrap_or_default();
                    if !text.is_empty() {
                        if let Ok(coord) = CellCoord::new(row, col) {
                            ws.set_comment(
                                coord,
                                Some(CellComment {
                                    text,
                                    author: if author.is_empty() {
                                        None
                                    } else {
                                        Some(author)
                                    },
                                }),
                            );
                        }
                    }
                }
                0x023E if r.data.len() >= 2 => {
                    // WINDOW2
                    let flags = u16::from_le_bytes([r.data[0], r.data[1]]);
                    ws.set_show_gridlines((flags & 0x0002) != 0);
                    ws.set_show_headings((flags & 0x0004) != 0);
                    ws.set_show_formulas((flags & 0x0001) != 0);
                    ws.set_show_zeros((flags & 0x0010) != 0);
                    ws.set_right_to_left((flags & 0x0040) != 0);
                    ws.set_show_outline_symbols((flags & 0x0080) != 0);
                    window2_frozen = (flags & 0x0008) != 0;
                    if (flags & 0x0800) != 0 {
                        ws.set_window_view(WindowViewMode::PageBreakPreview);
                    }
                }
                0x088B if r.data.len() >= 16 => {
                    let flags = u16::from_le_bytes([r.data[14], r.data[15]]);
                    if (flags & 0x0001) != 0 {
                        ws.set_window_view(WindowViewMode::PageLayout);
                    }
                }
                0x0041 if r.data.len() >= 8 => {
                    // PANE
                    let x = u16::from_le_bytes([r.data[0], r.data[1]]);
                    let y = u16::from_le_bytes([r.data[2], r.data[3]]);
                    pending_pane = Some((y, x));
                }
                0x002B if r.data.len() >= 2 => {
                    ps.options.gridlines = u16::from_le_bytes([r.data[0], r.data[1]]) != 0;
                }
                0x002A if r.data.len() >= 2 => {
                    ps.options.headings = u16::from_le_bytes([r.data[0], r.data[1]]) != 0;
                }
                0x0083 if r.data.len() >= 2 => {
                    ps.options.horizontal_centered =
                        u16::from_le_bytes([r.data[0], r.data[1]]) != 0;
                }
                0x0084 if r.data.len() >= 2 => {
                    ps.options.vertical_centered = u16::from_le_bytes([r.data[0], r.data[1]]) != 0;
                }
                0x0014 if !r.data.is_empty() => {
                    if let Ok((s, _)) = read_xl_unicode_str(r.data, codepage) {
                        ps.header_footer.odd_header = s;
                    }
                }
                0x0015 if !r.data.is_empty() => {
                    if let Ok((s, _)) = read_xl_unicode_str(r.data, codepage) {
                        ps.header_footer.odd_footer = s;
                    }
                }
                0x089C => {
                    parse_header_footer_ext(r.data, &mut ps.header_footer, codepage);
                }
                0x0026 if r.data.len() >= 8 => {
                    ps.margins.left = f64::from_le_bytes(r.data[0..8].try_into().unwrap());
                }
                0x0027 if r.data.len() >= 8 => {
                    ps.margins.right = f64::from_le_bytes(r.data[0..8].try_into().unwrap());
                }
                0x0028 if r.data.len() >= 8 => {
                    ps.margins.top = f64::from_le_bytes(r.data[0..8].try_into().unwrap());
                }
                0x0029 if r.data.len() >= 8 => {
                    ps.margins.bottom = f64::from_le_bytes(r.data[0..8].try_into().unwrap());
                }
                0x00A1 if r.data.len() >= 32 => {
                    // SETUP
                    let paper_raw = u16::from_le_bytes([r.data[0], r.data[1]]);
                    let scale = u16::from_le_bytes([r.data[2], r.data[3]]);
                    let page_start = u16::from_le_bytes([r.data[4], r.data[5]]);
                    let fit_w = u16::from_le_bytes([r.data[6], r.data[7]]);
                    let fit_h = u16::from_le_bytes([r.data[8], r.data[9]]);
                    let grbit = u16::from_le_bytes([r.data[10], r.data[11]]);
                    let hres = u16::from_le_bytes([r.data[12], r.data[13]]);
                    let vres = u16::from_le_bytes([r.data[14], r.data[15]]);
                    let hdr_m = f64::from_le_bytes(r.data[16..24].try_into().unwrap());
                    let ftr_m = f64::from_le_bytes(r.data[24..32].try_into().unwrap());

                    let no_pls = (grbit & 0x0004) != 0;
                    if !no_pls {
                        if let Some(p) = PaperSize::from_typelib_i32(paper_raw as i32) {
                            ps.paper_size = p;
                        }
                        if (10..=400).contains(&scale) {
                            ps.scale = scale;
                        }
                        if (grbit & 0x0040) == 0 {
                            ps.orientation = if (grbit & 0x0002) == 0 {
                                PageOrientation::Landscape
                            } else {
                                PageOrientation::Portrait
                            };
                        }
                        if hres > 0 {
                            ps.horizontal_dpi = Some(hres as u32);
                        }
                        if vres > 0 {
                            ps.vertical_dpi = Some(vres as u32);
                        }
                    }
                    ps.fit_to_width = fit_w;
                    ps.fit_to_height = fit_h;
                    ps.page_order = if (grbit & 0x0001) != 0 {
                        PrintOrder::OverThenDown
                    } else {
                        PrintOrder::DownThenOver
                    };
                    ps.black_and_white = (grbit & 0x0008) != 0;
                    ps.draft = (grbit & 0x0010) != 0;
                    ps.print_comments =
                        biff_print_comments((grbit & 0x0020) != 0, (grbit & 0x0200) != 0);
                    ps.print_errors = biff_print_errors(((grbit >> 10) & 0x03) as u8);
                    if (grbit & 0x0080) != 0 && page_start > 0 {
                        ps.first_page_number = Some(page_start as u32);
                    }
                    ps.margins.header = hdr_m;
                    ps.margins.footer = ftr_m;
                }
                0x001B if r.data.len() >= 2 => {
                    // HORIZONTALPAGEBREAKS
                    let cbrk = u16::from_le_bytes([r.data[0], r.data[1]]) as usize;
                    for b in 0..cbrk {
                        let off = 2 + b * 6;
                        if off + 2 > r.data.len() {
                            break;
                        }
                        let row = u16::from_le_bytes([r.data[off], r.data[off + 1]]) as u32;
                        if row > 0 && row < MAX_ROWS {
                            let _ = ws.set_manual_row_break(row, true);
                        }
                    }
                }
                0x001A if r.data.len() >= 2 => {
                    // VERTICALPAGEBREAKS
                    let cbrk = u16::from_le_bytes([r.data[0], r.data[1]]) as usize;
                    for b in 0..cbrk {
                        let off = 2 + b * 6;
                        if off + 2 > r.data.len() {
                            break;
                        }
                        let col = u16::from_le_bytes([r.data[off], r.data[off + 1]]);
                        if col > 0 && col < MAX_COLS {
                            let _ = ws.set_manual_col_break(col, true);
                        }
                    }
                }
                0x0012 if r.data.len() >= 2 => {
                    prot_sheet = u16::from_le_bytes([r.data[0], r.data[1]]) != 0;
                }
                0x0063 if r.data.len() >= 2 => {
                    prot_objects = u16::from_le_bytes([r.data[0], r.data[1]]) != 0;
                }
                0x00DD if r.data.len() >= 2 => {
                    prot_scenarios = u16::from_le_bytes([r.data[0], r.data[1]]) != 0;
                }
                0x0013 if r.data.len() >= 2 => {
                    let h = u16::from_le_bytes([r.data[0], r.data[1]]);
                    if h != 0 {
                        prot_pw_hash = Some(h);
                    }
                }
                0x0867 if r.data.len() >= 23 => {
                    // FEATHEAD sheet protection flags (isf == 2)
                    let isf = u16::from_le_bytes([r.data[12], r.data[13]]);
                    let cb_hdr = u32::from_le_bytes(r.data[15..19].try_into().unwrap());
                    if isf == 2 && cb_hdr >= 4 {
                        feat_prot_flags =
                            Some(u32::from_le_bytes(r.data[19..23].try_into().unwrap()));
                    }
                }
                _ => {}
            }
            k += 1;
        }

        // Resolve formulas (including PtgExp shared formula masters)
        let formula_cells: std::collections::HashSet<CellCoord> =
            pending_formulas.iter().map(|pf| pf.coord).collect();
        arrays.retain(|first, _| formula_cells.contains(first));
        for pf in pending_formulas {
            let ctx = RpnContext {
                variant: BiffVariant::Biff8,
                sheet_names: &sheet_names,
                extern_sheets: &extern_sheets,
                defined_names: &rpn_names,
                extern_names: &ixti_extern_names,
                base_row: pf.coord.row,
                base_col: pf.coord.col,
                codepage,
            };
            let mut extent = ArrayExtent::default();
            let formula_opt = match decompile_rpn(&ctx, &pf.rgce, &pf.extra) {
                Ok(DecompiledRpn::Formula(f)) => Some(f),
                Ok(DecompiledRpn::SharedMaster { base_row, base_col }) => {
                    let first = CellCoord {
                        row: base_row,
                        col: base_col,
                    };
                    if let Some(last) = arrays.get(&first) {
                        if pf.coord != first {
                            continue; // filled by the first cell
                        }
                        let (rows, cols) = (last.row - first.row + 1, last.col - first.col + 1);
                        ws.register_spill_metadata(first, rows, cols);
                        extent = ArrayExtent::new(rows, cols).unwrap_or_default();
                    }
                    let shr = shrfmlas.get(&(base_row, base_col)).or_else(|| {
                        shrfmla_ranges.iter().find_map(|((r0, r1, c0, c1), s)| {
                            if pf.coord.row >= *r0
                                && pf.coord.row <= *r1
                                && pf.coord.col >= *c0
                                && pf.coord.col <= *c1
                            {
                                Some(s)
                            } else {
                                None
                            }
                        })
                    });
                    if let Some(s) = shr {
                        match decompile_rpn(&ctx, &s.rgce, &s.extra) {
                            Ok(DecompiledRpn::Formula(f)) => Some(f),
                            _ => None,
                        }
                    } else {
                        None
                    }
                }
                Ok(DecompiledRpn::DataTable { .. }) | Err(_) => None,
            };
            if let Some(f) = formula_opt {
                if !f.is_empty() && pf.coord.row < MAX_ROWS && pf.coord.col < MAX_COLS {
                    let cur = ws.get_record(pf.coord).cloned();
                    let value = cur
                        .as_ref()
                        .map(|c| c.value.clone())
                        .unwrap_or(StoredValue::Empty);
                    let style_id = cur.map(|c| c.style_id).unwrap_or(default_style_id);
                    let _ = ws.set_record(
                        pf.coord,
                        Some(CellRecord {
                            value,
                            formula: Some(f.clone()),
                            style_id,
                            array: extent,
                        }),
                    );
                    all_formulas.push((bs.name.clone(), pf.coord, f));
                }
            }
        }

        if window2_frozen {
            if let Some((fr, fc)) = pending_pane {
                let _ = ws.set_freeze_panes(fr as u32, fc);
            }
        }
        sanitize_margins(&mut ps.margins);
        let _ = ps.validate();
        let _ = ws.set_page_setup(ps);
        ws.set_merged_ranges(merges);

        if prot_sheet || prot_pw_hash.is_some() || feat_prot_flags.is_some() {
            let mut sp = SheetProtection {
                sheet: prot_sheet,
                objects: prot_objects,
                scenarios: prot_scenarios,
                password_verifier: prot_pw_hash.map(|hash| PasswordVerifier::LegacyXor { hash }),
                ..SheetProtection::default()
            };
            if let Some(dw) = feat_prot_flags {
                sp.objects = (dw & 0x0001) == 0;
                sp.scenarios = (dw & 0x0002) == 0;
                sp.allow_format_cells = (dw & 0x0004) != 0;
                sp.allow_format_columns = (dw & 0x0008) != 0;
                sp.allow_format_rows = (dw & 0x0010) != 0;
                sp.allow_insert_columns = (dw & 0x0020) != 0;
                sp.allow_insert_rows = (dw & 0x0040) != 0;
                sp.allow_insert_hyperlinks = (dw & 0x0080) != 0;
                sp.allow_delete_columns = (dw & 0x0100) != 0;
                sp.allow_delete_rows = (dw & 0x0200) != 0;
                sp.allow_select_locked_cells = (dw & 0x0400) != 0;
                sp.allow_sort = (dw & 0x0800) != 0;
                sp.allow_auto_filter = (dw & 0x1000) != 0;
                sp.allow_pivot_tables = (dw & 0x2000) != 0;
                sp.allow_select_unlocked_cells = (dw & 0x4000) != 0;
            }
            ws.set_sheet_protection(Some(sp));
        }

        ws.mark_comments_clean();
        ws.reconcile_outline_hidden_after_load();
        let font = &wb.styles().get(default_style_id).font;
        let (col_px, row_px) = crate::grid::default_cell_size(
            &font.name,
            font.size,
            None,
            Some(crate::ooxml::row_height_pt_to_px(def_row_height_pt)),
            None,
        );
        ws.set_normal_cell(default_style_id, digit_px, col_px, row_px);
        sheets.push(ws);
    }

    let _ = CellValue::Empty;
    finalize_loaded_workbook(wb, sheets, all_formulas, defined_names, ranges_unmarked)
}

fn set_biff8_cell(
    ws: &mut Worksheet,
    xf_style_ids: &[u32],
    row: u32,
    col: u16,
    ixfe: u16,
    value: StoredValue,
) {
    let Ok(coord) = CellCoord::new(row, col) else {
        return;
    };
    let cell_sid = xf_style_ids.get(ixfe as usize).copied();
    let row_sid = ws.get_row_style_override(row).ok().flatten();
    let col_sid = ws.get_col_style_override(col).ok().flatten();
    let default_sid = Some(ws.default_style_id());
    let resolved = resolve_loaded_style_id(cell_sid, row_sid, col_sid, default_sid).unwrap_or(0);
    let _ = ws.set_record(
        coord,
        Some(CellRecord {
            value,
            formula: None,
            style_id: resolved,
            array: Default::default(),
        }),
    );
}
