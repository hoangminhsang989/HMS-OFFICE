use std::io::{Cursor, Write};

use cfb::CompoundFile;
use sha1::{Digest as _, Sha1};
use zip::write::SimpleFileOptions;
use zip::ZipWriter;

use hms_excel_core::biff::{
    load_workbook_from_bytes_with_password, load_workbook_from_path_with_password, sniff_container,
    ContainerFormat,
};
use hms_excel_core::crypto::encrypt_offcrypto_agile_xlsx;
use hms_excel_core::grid::{
    BorderLineStyle, BorderWeight, CellCoord, CellValue, EnableSelection, ExcelError,
    HorizontalAlign, PageOrientation, PaperSize, PasswordVerifier, PrintCommentsMode,
    PrintErrorsMode, PrintOrder, SheetVisibility, VerticalAlign, WindowViewMode,
};
use hms_excel_core::ooxml::{
    read_xlsx_bytes_with_password, row_height_pt_to_px, write_xlsx_bytes_with_password,
};

fn c(row: u32, col: u16) -> CellCoord {
    CellCoord::new(row, col).unwrap()
}

fn biff8_record(id: u16, payload: &[u8]) -> Vec<u8> {
    let mut out = Vec::with_capacity(4 + payload.len());
    out.extend_from_slice(&id.to_le_bytes());
    out.extend_from_slice(&(payload.len() as u16).to_le_bytes());
    out.extend_from_slice(payload);
    out
}

fn biff8_bof(substream_type: u16) -> Vec<u8> {
    let mut p = [0u8; 16];
    p[0..2].copy_from_slice(&0x0600u16.to_le_bytes());
    p[2..4].copy_from_slice(&substream_type.to_le_bytes());
    p[4..6].copy_from_slice(&0x0DBBu16.to_le_bytes());
    p[6..8].copy_from_slice(&0x07CCu16.to_le_bytes());
    p[12..16].copy_from_slice(&0x00000600u32.to_le_bytes());
    biff8_record(0x0809, &p)
}

fn biff8_short_str_utf16(s: &str) -> Vec<u8> {
    let units: Vec<u16> = s.encode_utf16().collect();
    let mut out = Vec::with_capacity(2 + units.len() * 2);
    out.push(units.len() as u8);
    out.push(0x01);
    for u in units {
        out.extend_from_slice(&u.to_le_bytes());
    }
    out
}

fn biff8_xl_unicode_str_utf16(s: &str) -> Vec<u8> {
    let units: Vec<u16> = s.encode_utf16().collect();
    let mut out = Vec::with_capacity(3 + units.len() * 2);
    out.extend_from_slice(&(units.len() as u16).to_le_bytes());
    out.push(0x01);
    for u in units {
        out.extend_from_slice(&u.to_le_bytes());
    }
    out
}

fn biff8_xl_unicode_str_compressed(s: &str) -> Vec<u8> {
    let mut out = Vec::with_capacity(3 + s.len());
    out.extend_from_slice(&(s.len() as u16).to_le_bytes());
    out.push(0x00);
    out.extend_from_slice(s.as_bytes());
    out
}

fn encode_rk_int(v: i32) -> u32 {
    ((v as u32) << 2) | 0x02
}

fn encode_rk_int_div100(v_times_100: i32) -> u32 {
    ((v_times_100 as u32) << 2) | 0x03
}

fn encode_rk_float(v: f64) -> u32 {
    let bits = v.to_bits();
    ((bits >> 32) as u32) & !0x03
}

fn encode_rk_float_div100(v_times_100: f64) -> u32 {
    let bits = v_times_100.to_bits();
    (((bits >> 32) as u32) & !0x03) | 0x01
}

fn wrap_ole2_workbook(stream_name: &str, workbook_bytes: &[u8]) -> Vec<u8> {
    let cur = Cursor::new(Vec::new());
    let mut comp = CompoundFile::create(cur).expect("create cfb");
    {
        let mut stream = comp.create_stream(stream_name).expect("create stream");
        stream.write_all(workbook_bytes).expect("write stream");
    }
    comp.into_inner().into_inner()
}

fn legacy_xor_hash(password: &str) -> u16 {
    hms_excel_core::grid::legacy_sheet_password_hash(password)
}

fn encrypt_biff8_xor_workbook(plain_stream: &[u8], password: &str) -> Vec<u8> {
    const INITIAL_CODE: [u16; 15] = [
        0xE1F0, 0x1D0F, 0xCC9C, 0x84C0, 0x110C, 0x0E10, 0xF1CE, 0x313E, 0x1872, 0xE139, 0xD40F,
        0x84F9, 0x280C, 0xA96A, 0x4EC3,
    ];
    const PAD: [u8; 15] = [
        0xBB, 0xFF, 0xFF, 0xBA, 0xFF, 0xFF, 0xB9, 0x80, 0x00, 0xBE, 0x0F, 0x00, 0xBF, 0x0F, 0x00,
    ];
    const XOR_MATRIX: [u16; 105] = [
        0xAEFC, 0x4DD9, 0x9BB2, 0x2745, 0x4E8A, 0x9D14, 0x2A09, 0x7B61, 0xF6C2, 0xFDA5, 0xEB6B,
        0xC6F7, 0x9DCF, 0x2BBF, 0x4563, 0x8AC6, 0x05AD, 0x0B5A, 0x16B4, 0x2D68, 0x5AD0, 0x0375,
        0x06EA, 0x0DD4, 0x1BA8, 0x3750, 0x6EA0, 0xDD40, 0xD849, 0xA0B3, 0x5147, 0xA28E, 0x553D,
        0xAA7A, 0x44D5, 0x6F45, 0xDE8A, 0xAD35, 0x4A4B, 0x9496, 0x390D, 0x721A, 0xEB23, 0xC667,
        0x9CEF, 0x29FF, 0x53FE, 0xA7FC, 0x5FD9, 0x47D3, 0x8FA6, 0x0F6D, 0x1EDA, 0x3DB4, 0x7B68,
        0xF6D0, 0xB861, 0x60E3, 0xC1C6, 0x93AD, 0x377B, 0x6EF6, 0xDDEC, 0x45A0, 0x8B40, 0x06A1,
        0x0D42, 0x1A84, 0x3508, 0x6A10, 0xAA51, 0x4483, 0x8906, 0x022D, 0x045A, 0x08B4, 0x1168,
        0x76B4, 0xED68, 0xCAF1, 0x85C3, 0x1BA7, 0x374E, 0x6E9C, 0x3730, 0x6E60, 0xDCC0, 0xA9A1,
        0x4363, 0x86C6, 0x1DAD, 0x3331, 0x6662, 0xCCC4, 0x89A9, 0x0373, 0x06E6, 0x0DCC, 0x1021,
        0x2042, 0x4084, 0x8108, 0x1231, 0x2462, 0x48C4,
    ];
    let pw = password.as_bytes();
    let mut key = INITIAL_CODE[pw.len() - 1];
    let mut matrix_idx = 0x68usize;
    for &b in pw.iter().rev() {
        for bit in (0..7).rev() {
            if (b & (1 << bit)) != 0 {
                key ^= XOR_MATRIX[matrix_idx];
            }
            matrix_idx = matrix_idx.saturating_sub(1);
        }
    }
    let key_bytes = key.to_le_bytes();
    let mut xor_array = [0u8; 16];
    let mut buf = [0u8; 16];
    buf[..pw.len()].copy_from_slice(pw);
    buf[pw.len()..].copy_from_slice(&PAD[..16 - pw.len()]);
    for i in 0..16 {
        xor_array[i] = (buf[i] ^ key_bytes[i & 1]).rotate_right(1);
    }
    let verifier = legacy_xor_hash(password);
    let mut filepass_payload = Vec::new();
    filepass_payload.extend_from_slice(&0x0000u16.to_le_bytes());
    filepass_payload.extend_from_slice(&key.to_le_bytes());
    filepass_payload.extend_from_slice(&verifier.to_le_bytes());
    let fp = biff8_record(0x002F, &filepass_payload);

    // Insert FILEPASS after the first BOF and adjust BOUNDSHEET offsets after encrypting records.
    let mut records = Vec::new();
    let mut pos = 0;
    while pos + 4 <= plain_stream.len() {
        let id = u16::from_le_bytes([plain_stream[pos], plain_stream[pos + 1]]);
        let len = u16::from_le_bytes([plain_stream[pos + 2], plain_stream[pos + 3]]) as usize;
        records.push((id, plain_stream[pos + 4..pos + 4 + len].to_vec()));
        pos += 4 + len;
    }
    records.insert(1, (0x002F, fp[4..].to_vec()));

    let mut out = Vec::new();
    for (id, mut data) in records {
        let unencrypted = matches!(
            id,
            0x0809 | 0x002F | 0x0194 | 0x0195 | 0x00E1 | 0x0196 | 0x0138
        );
        if !unencrypted {
            let start_skip = if id == 0x0085 { 4 } else { 0 };
            let mut idx = (out.len() + 4 + data.len()) & 0x0F;
            if id == 0x0085 && data.len() >= 4 {
                let shifted =
                    u32::from_le_bytes([data[0], data[1], data[2], data[3]]) + fp.len() as u32;
                data[0..4].copy_from_slice(&shifted.to_le_bytes());
            }
            for (i, byte) in data.iter_mut().enumerate() {
                if i >= start_skip {
                    *byte = byte.rotate_right(3) ^ xor_array[idx];
                }
                idx = (idx + 1) & 0x0F;
            }
        }
        out.extend_from_slice(&biff8_record(id, &data));
    }
    out
}

struct Rc4([u8; 256], u8, u8);
impl Rc4 {
    fn new(key: &[u8]) -> Self {
        let mut s = [0u8; 256];
        for (i, v) in s.iter_mut().enumerate() {
            *v = i as u8;
        }
        let mut j = 0u8;
        for i in 0..256 {
            j = j.wrapping_add(s[i]).wrapping_add(key[i % key.len()]);
            s.swap(i, j as usize);
        }
        Self(s, 0, 0)
    }
    fn apply(&mut self, data: &mut [u8]) {
        for b in data.iter_mut() {
            self.1 = self.1.wrapping_add(1);
            self.2 = self.2.wrapping_add(self.0[self.1 as usize]);
            self.0.swap(self.1 as usize, self.2 as usize);
            let k = self.0[self.0[self.1 as usize].wrapping_add(self.0[self.2 as usize]) as usize];
            *b ^= k;
        }
    }
}

fn encrypt_biff8_cryptoapi_rc4_workbook(plain_stream: &[u8], password: &str) -> Vec<u8> {
    let salt: [u8; 16] = [
        0x11, 0x22, 0x33, 0x44, 0x55, 0x66, 0x77, 0x88, 0x99, 0xAA, 0xBB, 0xCC, 0xDD, 0xEE, 0xFF,
        0x01,
    ];
    let pw_u16: Vec<u8> = password
        .encode_utf16()
        .flat_map(|u| u.to_le_bytes())
        .collect();
    let mut h0 = Sha1::new();
    h0.update(salt);
    h0.update(&pw_u16);
    let h0_digest = h0.finalize();

    let derive_key = |block: u32| -> [u8; 16] {
        let mut h = Sha1::new();
        h.update(h0_digest);
        h.update(block.to_le_bytes());
        let d = h.finalize();
        let mut k = [0u8; 16];
        k.copy_from_slice(&d[..16]);
        k
    };

    let verifier = *b"0123456789ABCDEF";
    let verifier_hash = Sha1::digest(verifier);
    let mut enc_ver_and_hash = Vec::with_capacity(36);
    enc_ver_and_hash.extend_from_slice(&verifier);
    enc_ver_and_hash.extend_from_slice(&verifier_hash);
    Rc4::new(&derive_key(0)).apply(&mut enc_ver_and_hash);

    let mut hdr = Vec::new();
    hdr.extend_from_slice(&0x0000_0024u32.to_le_bytes());
    hdr.extend_from_slice(&0u32.to_le_bytes());
    hdr.extend_from_slice(&0x0000_6801u32.to_le_bytes());
    hdr.extend_from_slice(&0x0000_8004u32.to_le_bytes());
    hdr.extend_from_slice(&128u32.to_le_bytes());
    hdr.extend_from_slice(&1u32.to_le_bytes());
    hdr.extend_from_slice(&0u32.to_le_bytes());
    hdr.extend_from_slice(&0u32.to_le_bytes());
    for u in "Microsoft Enhanced Cryptographic Provider v1.0\0".encode_utf16() {
        hdr.extend_from_slice(&u.to_le_bytes());
    }

    let mut fp_payload = Vec::new();
    fp_payload.extend_from_slice(&0x0001u16.to_le_bytes());
    fp_payload.extend_from_slice(&4u16.to_le_bytes());
    fp_payload.extend_from_slice(&2u16.to_le_bytes());
    fp_payload.extend_from_slice(&0x0000_0024u32.to_le_bytes());
    fp_payload.extend_from_slice(&(hdr.len() as u32).to_le_bytes());
    fp_payload.extend_from_slice(&hdr);
    fp_payload.extend_from_slice(&16u32.to_le_bytes());
    fp_payload.extend_from_slice(&salt);
    fp_payload.extend_from_slice(&enc_ver_and_hash[..16]);
    fp_payload.extend_from_slice(&20u32.to_le_bytes());
    fp_payload.extend_from_slice(&enc_ver_and_hash[16..36]);
    let fp = biff8_record(0x002F, &fp_payload);

    let mut records = Vec::new();
    let mut pos = 0;
    while pos + 4 <= plain_stream.len() {
        let id = u16::from_le_bytes([plain_stream[pos], plain_stream[pos + 1]]);
        let len = u16::from_le_bytes([plain_stream[pos + 2], plain_stream[pos + 3]]) as usize;
        records.push((id, plain_stream[pos + 4..pos + 4 + len].to_vec()));
        pos += 4 + len;
    }
    records.insert(1, (0x002F, fp[4..].to_vec()));

    let mut out = Vec::new();
    let mut rc4 = Rc4::new(&derive_key(0));
    let mut cur_block = 0u32;
    let mut stream_pos = 0usize;
    let mut advance_plain_byte = |b: u8, rc4: &mut Rc4| -> u8 {
        let blk = (stream_pos / 1024) as u32;
        if blk != cur_block {
            cur_block = blk;
            *rc4 = Rc4::new(&derive_key(blk));
        }
        let mut arr = [b];
        rc4.apply(&mut arr);
        stream_pos += 1;
        arr[0]
    };

    for (id, mut data) in records {
        if id == 0x0085 && data.len() >= 4 {
            let shifted =
                u32::from_le_bytes([data[0], data[1], data[2], data[3]]) + fp.len() as u32;
            data[0..4].copy_from_slice(&shifted.to_le_bytes());
        }
        let header_bytes = [
            (id & 0xFF) as u8,
            (id >> 8) as u8,
            (data.len() & 0xFF) as u8,
            (data.len() >> 8) as u8,
        ];
        for b in header_bytes {
            let _ = advance_plain_byte(b, &mut rc4);
        }
        out.extend_from_slice(&header_bytes);

        let skip_all = matches!(
            id,
            0x0809 | 0x002F | 0x0194 | 0x0195 | 0x00E1 | 0x0196 | 0x0138
        );
        for (i, &b) in data.iter().enumerate() {
            let enc = advance_plain_byte(b, &mut rc4);
            if skip_all || (id == 0x0085 && i < 4) {
                out.push(b);
            } else {
                out.push(enc);
            }
        }
    }
    out
}

fn brt_record(id: u16, payload: &[u8]) -> Vec<u8> {
    let mut out = Vec::new();
    if id < 0x80 {
        out.push(id as u8);
    } else {
        out.push(((id & 0x7F) as u8) | 0x80);
        out.push((id >> 7) as u8);
    }
    let mut len = payload.len();
    loop {
        let mut b = (len & 0x7F) as u8;
        len >>= 7;
        if len != 0 {
            b |= 0x80;
        }
        out.push(b);
        if len == 0 {
            break;
        }
    }
    out.extend_from_slice(payload);
    out
}

fn brt_wide_str(s: &str) -> Vec<u8> {
    let units: Vec<u16> = s.encode_utf16().collect();
    let mut out = Vec::with_capacity(4 + units.len() * 2);
    out.extend_from_slice(&(units.len() as u32).to_le_bytes());
    for u in units {
        out.extend_from_slice(&u.to_le_bytes());
    }
    out
}

fn brt_null_wide_str(opt: Option<&str>) -> Vec<u8> {
    match opt {
        None => 0xFFFF_FFFFu32.to_le_bytes().to_vec(),
        Some(s) => brt_wide_str(s),
    }
}

fn build_rich_biff8_workbook(date_1904: bool) -> Vec<u8> {
    // Build Sheet1 and Sheet2 substreams first so we know BOUNDSHEET offsets.
    let mut globals = Vec::new();
    globals.extend_from_slice(&biff8_bof(0x0005));
    globals.extend_from_slice(&biff8_record(0x0042, &1258u16.to_le_bytes())); // CODEPAGE Vietnamese
    globals.extend_from_slice(&biff8_record(
        0x0022,
        &(if date_1904 { 1u16 } else { 0u16 }).to_le_bytes(),
    ));
    // BOOKPROTECT + PASSWORD
    globals.extend_from_slice(&biff8_record(0x0012, &1u16.to_le_bytes()));
    globals.extend_from_slice(&biff8_record(0x0019, &0u16.to_le_bytes()));
    globals.extend_from_slice(&biff8_record(
        0x0013,
        &legacy_xor_hash("bookpw").to_le_bytes(),
    ));

    // PALETTE: 1 entry -> index 8 = #11AA22, index 9 = #FFE066
    let mut pal = Vec::new();
    pal.extend_from_slice(&2u16.to_le_bytes());
    pal.extend_from_slice(&[0x11, 0xAA, 0x22, 0x00]);
    pal.extend_from_slice(&[0xFF, 0xE0, 0x66, 0x00]);
    globals.extend_from_slice(&biff8_record(0x0092, &pal));

    // FONT: 0..3 normal/bold/italic, then 5 (font 4 skipped in BIFF8!)
    let push_font = |g: &mut Vec<u8>, name: &str, size_pt: u16, bold: bool, color_idx: u16| {
        let mut p = Vec::new();
        p.extend_from_slice(&(size_pt * 20).to_le_bytes());
        p.extend_from_slice(&0u16.to_le_bytes());
        p.extend_from_slice(&color_idx.to_le_bytes());
        p.extend_from_slice(&(if bold { 700u16 } else { 400u16 }).to_le_bytes());
        p.extend_from_slice(&0u16.to_le_bytes());
        p.push(0);
        p.push(0);
        p.push(0);
        p.push(0);
        p.extend_from_slice(&biff8_short_str_utf16(name));
        g.extend_from_slice(&biff8_record(0x0031, &p));
    };
    push_font(&mut globals, "Calibri", 11, false, 0x7FFF); // font 0
    push_font(&mut globals, "Calibri", 11, false, 0x7FFF); // font 1
    push_font(&mut globals, "Calibri", 11, false, 0x7FFF); // font 2
    push_font(&mut globals, "Calibri", 11, false, 0x7FFF); // font 3
                                                           // font 4 is intentionally skipped per BIFF8 spec!
    push_font(&mut globals, "Arial", 14, true, 8); // font 5 -> palette index 8 (#11AA22)

    // FORMAT 0xA4 = #,##0.00" ₫"
    let mut fmt_p = Vec::new();
    fmt_p.extend_from_slice(&0x00A4u16.to_le_bytes());
    fmt_p.extend_from_slice(&biff8_xl_unicode_str_utf16("#,##0.00\" ₫\""));
    globals.extend_from_slice(&biff8_record(0x041E, &fmt_p));

    // XF 0..14 (15 builtin placeholders), then XF 15 styled/unlocked, XF 16 hidden formula, XF 17 date
    let push_xf = |g: &mut Vec<u8>,
                   ifnt: u16,
                   ifmt: u16,
                   locked: bool,
                   hidden: bool,
                   horz: u8,
                   fill_pat: u8,
                   fg_idx: u16| {
        let mut p = [0u8; 20];
        p[0..2].copy_from_slice(&ifnt.to_le_bytes());
        p[2..4].copy_from_slice(&ifmt.to_le_bytes());
        let prot: u16 = 0x0004 | if locked { 0x0001 } else { 0 } | if hidden { 0x0002 } else { 0 };
        p[4..6].copy_from_slice(&prot.to_le_bytes());
        p[6] = horz | (1 << 4); // vertical center
        p[7] = 0x08; // wrapText
        p[9] = 0xFC; // apply bits
                     // MS-XLS 2.4.353 XF bytes 10..20
        let b10_13: u32 = 1u32 | (8u32 << 16); // thin left border (1), color 8
        let b14_17: u32 = (fill_pat as u32) << 26; // pattern fill = Solid (1)
        let b18_19: u16 = (fg_idx & 0x7F) | (64 << 7);
        p[10..14].copy_from_slice(&b10_13.to_le_bytes());
        p[14..18].copy_from_slice(&b14_17.to_le_bytes());
        p[18..20].copy_from_slice(&b18_19.to_le_bytes());
        g.extend_from_slice(&biff8_record(0x00E0, &p));
    };
    for _ in 0..15 {
        push_xf(&mut globals, 0, 0, true, false, 0, 0, 64);
    }
    push_xf(&mut globals, 5, 0x00A4, false, false, 3, 1, 9); // XF 15: unlocked, right-align, font 5, numFmt 0xA4, fill palette 9 (#FFE066)
    push_xf(&mut globals, 5, 0x0000, true, true, 2, 0, 64); // XF 16: locked+hidden formula, center
    push_xf(&mut globals, 0, 0x000E, true, false, 0, 0, 64); // XF 17: built-in date format 0x0E

    // XFEXT (0x087D) overriding XF 15 font color to RGB #CC3311
    let mut xfext = Vec::new();
    xfext.extend_from_slice(&0x087Du16.to_le_bytes());
    xfext.extend_from_slice(&0u16.to_le_bytes());
    xfext.extend_from_slice(&0u64.to_le_bytes());
    xfext.extend_from_slice(&0u16.to_le_bytes());
    xfext.extend_from_slice(&15u16.to_le_bytes()); // ixfe = 15
    xfext.extend_from_slice(&0u16.to_le_bytes());
    xfext.extend_from_slice(&1u16.to_le_bytes()); // cexts = 1
                                                  // ExtProp: extType=13 (font color), cb=20, xclrType=2 (RGB), nTintShade=0, [CC, 33, 11, FF]
    xfext.extend_from_slice(&13u16.to_le_bytes());
    xfext.extend_from_slice(&20u16.to_le_bytes());
    xfext.extend_from_slice(&2u16.to_le_bytes());
    xfext.extend_from_slice(&0i16.to_le_bytes());
    xfext.extend_from_slice(&[0xCC, 0x33, 0x11, 0xFF]);
    xfext.extend_from_slice(&0u64.to_le_bytes());
    globals.extend_from_slice(&biff8_record(0x087D, &xfext));

    // SUPBOOK internal self-reference (0x0401)
    let mut sup = Vec::new();
    sup.extend_from_slice(&3u16.to_le_bytes()); // 3 sheets
    sup.extend_from_slice(&0x0401u16.to_le_bytes());
    globals.extend_from_slice(&biff8_record(0x01AE, &sup));

    // EXTERNSHEET: [0 -> self(0, 0..=0), 1 -> self(0, 2..=2)]
    let mut ext = Vec::new();
    ext.extend_from_slice(&2u16.to_le_bytes());
    ext.extend_from_slice(&0u16.to_le_bytes());
    ext.extend_from_slice(&0u16.to_le_bytes());
    ext.extend_from_slice(&0u16.to_le_bytes());
    ext.extend_from_slice(&0u16.to_le_bytes());
    ext.extend_from_slice(&2u16.to_le_bytes());
    ext.extend_from_slice(&2u16.to_le_bytes());
    globals.extend_from_slice(&biff8_record(0x0017, &ext));

    // NAME: _xlnm.Print_Area (builtin 0x06), _xlnm.Print_Titles (builtin 0x07), and user defined name TaxRate = 0.1
    let mut nm_pa = Vec::new();
    nm_pa.extend_from_slice(&0x0020u16.to_le_bytes()); // fBuiltin
    nm_pa.push(0); // chKey
    nm_pa.push(1); // cch = 1
                   // rgce for Print_Area: PtgArea3d(0x3B) ixti=0, row0=0, row1=9, col0=0|0xC000, col1=3|0xC000 -> len 11
    let mut rgce_pa = Vec::new();
    rgce_pa.push(0x3B);
    rgce_pa.extend_from_slice(&0u16.to_le_bytes());
    rgce_pa.extend_from_slice(&0u16.to_le_bytes());
    rgce_pa.extend_from_slice(&9u16.to_le_bytes());
    rgce_pa.extend_from_slice(&0xC000u16.to_le_bytes());
    rgce_pa.extend_from_slice(&0xC003u16.to_le_bytes());
    nm_pa.extend_from_slice(&(rgce_pa.len() as u16).to_le_bytes());
    nm_pa.extend_from_slice(&0u16.to_le_bytes()); // reserved
    nm_pa.extend_from_slice(&1u16.to_le_bytes()); // itab = 1 (1-based sheet index)
    nm_pa.extend_from_slice(&[0, 0, 0, 0]);
    nm_pa.push(0x00); // compressed
    nm_pa.push(0x06); // Print_Area
    nm_pa.extend_from_slice(&rgce_pa);
    globals.extend_from_slice(&biff8_record(0x0018, &nm_pa));

    let mut nm_user = Vec::new();
    nm_user.extend_from_slice(&0x0000u16.to_le_bytes());
    nm_user.push(0);
    nm_user.push(7); // "TaxRate"
    let mut rgce_rate = Vec::new();
    rgce_rate.push(0x1F); // PtgNum
    rgce_rate.extend_from_slice(&0.1f64.to_le_bytes());
    nm_user.extend_from_slice(&(rgce_rate.len() as u16).to_le_bytes());
    nm_user.extend_from_slice(&0u16.to_le_bytes());
    nm_user.extend_from_slice(&0u16.to_le_bytes()); // workbook global
    nm_user.extend_from_slice(&[0, 0, 0, 0]);
    nm_user.push(0x00);
    nm_user.extend_from_slice(b"TaxRate");
    nm_user.extend_from_slice(&rgce_rate);
    globals.extend_from_slice(&biff8_record(0x0018, &nm_user));

    // SST split across CONTINUE mid-Vietnamese UTF-16 string!
    let s0 = "Báo cáo doanh thu tháng 11 — Tổng cộng";
    let s1 = "Mục bình thường ASCII";
    let s0_hdr = biff8_xl_unicode_str_utf16(s0);
    let s1_hdr = biff8_xl_unicode_str_compressed(s1);
    let mut sst_part1 = Vec::new();
    sst_part1.extend_from_slice(&2u32.to_le_bytes()); // cstTotal
    sst_part1.extend_from_slice(&2u32.to_le_bytes()); // cstUnique
                                                      // Split s0 right in the middle of its UTF-16 units!
    let split_at = 3 + 10 * 2;
    sst_part1.extend_from_slice(&s0_hdr[..split_at]);
    let mut sst_part2 = Vec::new();
    sst_part2.push(0x01); // CONTINUE mid-run grbit = UTF-16LE
    sst_part2.extend_from_slice(&s0_hdr[split_at..]);
    sst_part2.extend_from_slice(&s1_hdr);
    globals.extend_from_slice(&biff8_record(0x00FC, &sst_part1));
    globals.extend_from_slice(&biff8_record(0x003C, &sst_part2));

    // Sheet substreams:
    let build_sheet1 = || -> Vec<u8> {
        let mut s = Vec::new();
        s.extend_from_slice(&biff8_bof(0x0010));
        // WSBOOL: fFitToPage = 0x0100 | summaryBelow = 0x0040 | summaryRight = 0x0080
        s.extend_from_slice(&biff8_record(0x0081, &0x01C0u16.to_le_bytes()));
        // DEFAULTROWHEIGHT
        s.extend_from_slice(&biff8_record(0x0225, &[0x00, 0x00, 0x2C, 0x01])); // 300 twips = 15pt
                                                                               // COLINFO col 1..=1 width=20 chars (5120/256), hidden + outline level 1
        let mut ci = [0u8; 12];
        ci[0..2].copy_from_slice(&1u16.to_le_bytes());
        ci[2..4].copy_from_slice(&1u16.to_le_bytes());
        ci[4..6].copy_from_slice(&(20u16 * 256).to_le_bytes());
        ci[6..8].copy_from_slice(&15u16.to_le_bytes());
        ci[8..10].copy_from_slice(&(0x0001u16 | (1u16 << 8)).to_le_bytes());
        s.extend_from_slice(&biff8_record(0x007D, &ci));
        // ROW row 2 custom height 24pt (480 twips), outline level 2
        let mut rw = [0u8; 16];
        rw[0..2].copy_from_slice(&2u16.to_le_bytes());
        rw[6..8].copy_from_slice(&480u16.to_le_bytes());
        rw[12..14].copy_from_slice(&(0x0042u16 | 0x0100u16).to_le_bytes());
        s.extend_from_slice(&biff8_record(0x0208, &rw));

        // LABELSST A1 -> sst 0 (Vietnamese!), B1 -> sst 1 (ASCII)
        let mut ls0 = [0u8; 10];
        ls0[0..2].copy_from_slice(&0u16.to_le_bytes());
        ls0[2..4].copy_from_slice(&0u16.to_le_bytes());
        ls0[4..6].copy_from_slice(&15u16.to_le_bytes());
        ls0[6..10].copy_from_slice(&0u32.to_le_bytes());
        s.extend_from_slice(&biff8_record(0x00FD, &ls0));

        // MULRK A2:D2 testing all 4 RK encodings!
        let mut mrk = Vec::new();
        mrk.extend_from_slice(&1u16.to_le_bytes()); // row 1
        mrk.extend_from_slice(&0u16.to_le_bytes()); // colFirst 0
        for (xf, rk) in [
            (15u16, encode_rk_int(42)),
            (15u16, encode_rk_int_div100(1234)), // 12.34
            (15u16, encode_rk_float(1.5)),
            (15u16, encode_rk_float_div100(12345.0)), // 123.45
        ] {
            mrk.extend_from_slice(&xf.to_le_bytes());
            mrk.extend_from_slice(&rk.to_le_bytes());
        }
        mrk.extend_from_slice(&3u16.to_le_bytes()); // colLast = 3
        s.extend_from_slice(&biff8_record(0x00BD, &mrk));

        // NUMBER A3 = 45678.0 with date XF 17
        let mut num = [0u8; 14];
        num[0..2].copy_from_slice(&2u16.to_le_bytes());
        num[2..4].copy_from_slice(&0u16.to_le_bytes());
        num[4..6].copy_from_slice(&17u16.to_le_bytes());
        num[6..14].copy_from_slice(&45678.0f64.to_le_bytes());
        s.extend_from_slice(&biff8_record(0x0203, &num));

        // BOOLERR B3 = true, C3 = #DIV/0! (0x07)
        s.extend_from_slice(&biff8_record(0x0205, &[2, 0, 1, 0, 0, 0, 1, 0]));
        s.extend_from_slice(&biff8_record(0x0205, &[2, 0, 2, 0, 0, 0, 0x07, 1]));

        // FORMULA A4 (row 3, col 0): =SUM(A2:D2) via PtgArea(A2:D2) + PtgAttr(tAttrSum)
        let mut f1 = Vec::new();
        f1.extend_from_slice(&3u16.to_le_bytes());
        f1.extend_from_slice(&0u16.to_le_bytes());
        f1.extend_from_slice(&16u16.to_le_bytes()); // xf 16 (hidden=true)
        f1.extend_from_slice(&179.29f64.to_le_bytes());
        f1.extend_from_slice(&0u16.to_le_bytes()); // flags
        f1.extend_from_slice(&0u32.to_le_bytes()); // chn
                                                   // rgce: PtgArea(0x25) A2:D2 (rw0=1, rw1=1, c0=0xC000, c1=0xC003), PtgAttr(0x19, grbit=0x10, w=0)
        let mut rgce = Vec::new();
        rgce.push(0x25);
        rgce.extend_from_slice(&1u16.to_le_bytes());
        rgce.extend_from_slice(&1u16.to_le_bytes());
        rgce.extend_from_slice(&0xC000u16.to_le_bytes());
        rgce.extend_from_slice(&0xC003u16.to_le_bytes());
        rgce.push(0x19);
        rgce.push(0x10);
        rgce.extend_from_slice(&0u16.to_le_bytes());
        f1.extend_from_slice(&(rgce.len() as u16).to_le_bytes());
        f1.extend_from_slice(&rgce);
        s.extend_from_slice(&biff8_record(0x0006, &f1));

        // FORMULA B4 (row 3, col 1): =IF(A2>10,"Cao","Thấp") + STRING result "Cao"
        let mut f2 = Vec::new();
        f2.extend_from_slice(&3u16.to_le_bytes());
        f2.extend_from_slice(&1u16.to_le_bytes());
        f2.extend_from_slice(&15u16.to_le_bytes());
        // cached string marker in BIFF8 FORMULA: bytes[6..14] = [0x00, .., 0xFF, 0xFF]
        f2.extend_from_slice(&[0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0xFF, 0xFF]);
        f2.extend_from_slice(&0u16.to_le_bytes());
        f2.extend_from_slice(&0u32.to_le_bytes());
        let mut r2 = Vec::new();
        // PtgRef(A2)
        r2.push(0x24);
        r2.extend_from_slice(&1u16.to_le_bytes());
        r2.extend_from_slice(&0xC000u16.to_le_bytes());
        // PtgInt(10)
        r2.push(0x1E);
        r2.extend_from_slice(&10u16.to_le_bytes());
        // PtgGt(0x0D)
        r2.push(0x0D);
        // PtgStr("Cao") -> short str (cch: u8, grbit: u8, bytes)
        r2.push(0x17);
        r2.push(3);
        r2.push(0);
        r2.extend_from_slice(b"Cao");
        // PtgStr("Thấp")
        r2.push(0x17);
        r2.extend_from_slice(&biff8_short_str_utf16("Thấp"));
        // PtgFuncVar(IF = 1, cargs = 3)
        r2.push(0x42);
        r2.push(3);
        r2.extend_from_slice(&1u16.to_le_bytes());
        f2.extend_from_slice(&(r2.len() as u16).to_le_bytes());
        f2.extend_from_slice(&r2);
        s.extend_from_slice(&biff8_record(0x0006, &f2));
        s.extend_from_slice(&biff8_record(0x0207, &biff8_xl_unicode_str_utf16("Cao")));

        // FORMULA C4 (row 3, col 2) & D4 (row 3, col 3): SHRFMLA + PtgExp
        // Shared formula at C4:D4 = A2*2 (PtgRefN rel row=-2, rel col=-2 -> A2, PtgInt 2, PtgMul)
        let mut fc = Vec::new();
        fc.extend_from_slice(&3u16.to_le_bytes());
        fc.extend_from_slice(&2u16.to_le_bytes());
        fc.extend_from_slice(&15u16.to_le_bytes());
        fc.extend_from_slice(&84.0f64.to_le_bytes());
        fc.extend_from_slice(&0x0008u16.to_le_bytes()); // fShrFmla
        fc.extend_from_slice(&0u32.to_le_bytes());
        let mut rexp = vec![0x01];
        rexp.extend_from_slice(&3u16.to_le_bytes());
        rexp.extend_from_slice(&2u16.to_le_bytes());
        fc.extend_from_slice(&(rexp.len() as u16).to_le_bytes());
        fc.extend_from_slice(&rexp);
        s.extend_from_slice(&biff8_record(0x0006, &fc));

        let mut shrf = Vec::new();
        shrf.extend_from_slice(&3u16.to_le_bytes()); // rwFirst
        shrf.extend_from_slice(&3u16.to_le_bytes()); // rwLast
        shrf.push(2); // colFirst
        shrf.push(3); // colLast
        shrf.extend_from_slice(&0u16.to_le_bytes());
        let mut sr = Vec::new();
        sr.push(0x2C); // PtgRefN
        sr.extend_from_slice(&((-2i16) as u16).to_le_bytes());
        sr.extend_from_slice(&((((-2i16) as u16) & 0x3FFF) | 0xC000).to_le_bytes());
        sr.push(0x1E);
        sr.extend_from_slice(&2u16.to_le_bytes());
        sr.push(0x05); // PtgMul
        shrf.extend_from_slice(&(sr.len() as u16).to_le_bytes());
        shrf.extend_from_slice(&sr);
        s.extend_from_slice(&biff8_record(0x04BC, &shrf));

        let mut fd = Vec::new();
        fd.extend_from_slice(&3u16.to_le_bytes());
        fd.extend_from_slice(&3u16.to_le_bytes());
        fd.extend_from_slice(&15u16.to_le_bytes());
        fd.extend_from_slice(&24.68f64.to_le_bytes());
        fd.extend_from_slice(&0x0008u16.to_le_bytes());
        fd.extend_from_slice(&0u32.to_le_bytes());
        fd.extend_from_slice(&(rexp.len() as u16).to_le_bytes());
        fd.extend_from_slice(&rexp);
        s.extend_from_slice(&biff8_record(0x0006, &fd));

        // MERGEDCELLS: A1:D1
        let mut mc = Vec::new();
        mc.extend_from_slice(&1u16.to_le_bytes());
        mc.extend_from_slice(&0u16.to_le_bytes());
        mc.extend_from_slice(&0u16.to_le_bytes());
        mc.extend_from_slice(&0u16.to_le_bytes());
        mc.extend_from_slice(&3u16.to_le_bytes());
        s.extend_from_slice(&biff8_record(0x00E5, &mc));

        // HLINK on A1 -> https://example.com/bao-cao
        let mut hl = Vec::new();
        hl.extend_from_slice(&0u16.to_le_bytes());
        hl.extend_from_slice(&0u16.to_le_bytes());
        hl.extend_from_slice(&0u16.to_le_bytes());
        hl.extend_from_slice(&0u16.to_le_bytes());
        // StdLink CLSID (16 bytes) + version(2) + flags(HLINK_HAS_MONIKER | HLINK_HAS_URL = 0x17)
        hl.extend_from_slice(&[
            0xD0, 0xC9, 0xEA, 0x79, 0xF9, 0xBA, 0xCE, 0x11, 0x8C, 0x82, 0x00, 0xAA, 0x00, 0x4B,
            0xA9, 0x0B,
        ]);
        hl.extend_from_slice(&2u32.to_le_bytes());
        hl.extend_from_slice(&0x03u32.to_le_bytes()); // url + abs
                                                      // URL moniker GUID E0C9EA79...
        hl.extend_from_slice(&[
            0xE0, 0xC9, 0xEA, 0x79, 0xF9, 0xBA, 0xCE, 0x11, 0x8C, 0x82, 0x00, 0xAA, 0x00, 0x4B,
            0xA9, 0x0B,
        ]);
        let url_u16: Vec<u8> = "https://example.com/bao-cao\0"
            .encode_utf16()
            .flat_map(|u| u.to_le_bytes())
            .collect();
        hl.extend_from_slice(&(url_u16.len() as u32).to_le_bytes());
        hl.extend_from_slice(&url_u16);
        s.extend_from_slice(&biff8_record(0x01B8, &hl));

        // Comment on B2 (row=1, col=1): OBJ(id=1, type=0x19 Note) + TXO + CONTINUE + NOTE
        let mut obj = Vec::new();
        obj.extend_from_slice(&0x0015u16.to_le_bytes()); // ftCmo
        obj.extend_from_slice(&18u16.to_le_bytes());
        obj.extend_from_slice(&0x0019u16.to_le_bytes()); // ot = Note (0x19)
        obj.extend_from_slice(&7u16.to_le_bytes()); // id = 7
        obj.extend_from_slice(&[0u8; 14]);
        obj.extend_from_slice(&0x0000u16.to_le_bytes()); // ftEnd
        obj.extend_from_slice(&0u16.to_le_bytes());
        s.extend_from_slice(&biff8_record(0x005D, &obj));
        let cmt_text = "Ghi chú kiểm tra";
        let cmt_u16: Vec<u8> = cmt_text
            .encode_utf16()
            .flat_map(|u| u.to_le_bytes())
            .collect();
        let mut txo = [0u8; 18];
        txo[10..12].copy_from_slice(&(cmt_text.encode_utf16().count() as u16).to_le_bytes());
        s.extend_from_slice(&biff8_record(0x01B6, &txo));
        let mut ccont = vec![0x01];
        ccont.extend_from_slice(&cmt_u16);
        s.extend_from_slice(&biff8_record(0x003C, &ccont));
        let mut note = Vec::new();
        note.extend_from_slice(&1u16.to_le_bytes());
        note.extend_from_slice(&1u16.to_le_bytes());
        note.extend_from_slice(&0u16.to_le_bytes());
        note.extend_from_slice(&7u16.to_le_bytes());
        note.extend_from_slice(&biff8_xl_unicode_str_utf16("Hùng"));
        s.extend_from_slice(&biff8_record(0x001C, &note));

        // WINDOW2 (PageBreakPreview=0x0800, fFrozen=0x0008, fFrozenNoSplit=0x0100, showGridLines=0, showHeadings=1)
        let mut w2 = [0u8; 18];
        w2[0..2].copy_from_slice(&(0x0004u16 | 0x0008u16 | 0x0100u16 | 0x0800u16).to_le_bytes());
        s.extend_from_slice(&biff8_record(0x023E, &w2));
        // Freeze panes: 2 rows, 1 col
        let mut pane = [0u8; 10];
        pane[0..2].copy_from_slice(&1u16.to_le_bytes());
        pane[2..4].copy_from_slice(&2u16.to_le_bytes());
        pane[4..6].copy_from_slice(&2u16.to_le_bytes());
        pane[6..8].copy_from_slice(&1u16.to_le_bytes());
        s.extend_from_slice(&biff8_record(0x0041, &pane));

        // SETUP: A4(9), scale=85, OverThenDown(0x01), Landscape(bit 0x02 == 0!)
        let mut setup = [0u8; 34];
        setup[0..2].copy_from_slice(&9u16.to_le_bytes()); // A4
        setup[2..4].copy_from_slice(&85u16.to_le_bytes()); // scale 85%
        setup[4..6].copy_from_slice(&1u16.to_le_bytes());
        setup[6..8].copy_from_slice(&2u16.to_le_bytes()); // fitW = 2
        setup[8..10].copy_from_slice(&0u16.to_le_bytes()); // fitH = 0
        setup[10..12].copy_from_slice(&0x0001u16.to_le_bytes()); // OverThenDown, Landscape (bit1=0), fNoPls=0
        setup[16..24].copy_from_slice(&0.35f64.to_le_bytes());
        setup[24..32].copy_from_slice(&0.45f64.to_le_bytes());
        s.extend_from_slice(&biff8_record(0x00A1, &setup));
        s.extend_from_slice(&biff8_record(0x0026, &0.5f64.to_le_bytes())); // LEFTMARGIN
        s.extend_from_slice(&biff8_record(0x0027, &0.5f64.to_le_bytes())); // RIGHTMARGIN
        s.extend_from_slice(&biff8_record(0x0028, &0.6f64.to_le_bytes())); // TOPMARGIN
        s.extend_from_slice(&biff8_record(0x0029, &0.6f64.to_le_bytes())); // BOTTOMMARGIN
        s.extend_from_slice(&biff8_record(
            0x0014,
            &biff8_xl_unicode_str_utf16("&CBáo cáo"),
        ));
        s.extend_from_slice(&biff8_record(
            0x0015,
            &biff8_xl_unicode_str_utf16("&RTrang &P"),
        ));

        // Manual horizontal & vertical breaks: row 5, col 3
        let mut hbrk = Vec::new();
        hbrk.extend_from_slice(&1u16.to_le_bytes());
        hbrk.extend_from_slice(&5u16.to_le_bytes());
        hbrk.extend_from_slice(&0u16.to_le_bytes());
        hbrk.extend_from_slice(&255u16.to_le_bytes());
        s.extend_from_slice(&biff8_record(0x001B, &hbrk));
        let mut vbrk = Vec::new();
        vbrk.extend_from_slice(&1u16.to_le_bytes());
        vbrk.extend_from_slice(&3u16.to_le_bytes());
        vbrk.extend_from_slice(&0u16.to_le_bytes());
        vbrk.extend_from_slice(&65535u16.to_le_bytes());
        s.extend_from_slice(&biff8_record(0x001A, &vbrk));

        // Sheet protection: PROTECT + PASSWORD + FEATHEAD (0x0867: autoFilter 0x1000 | selectUnlocked 0x4000)
        s.extend_from_slice(&biff8_record(0x0012, &1u16.to_le_bytes()));
        s.extend_from_slice(&biff8_record(
            0x0013,
            &legacy_xor_hash("shpw").to_le_bytes(),
        ));
        let mut feat = vec![0u8; 23];
        feat[0..2].copy_from_slice(&0x0867u16.to_le_bytes());
        feat[12..14].copy_from_slice(&2u16.to_le_bytes());
        feat[14] = 1;
        feat[15..19].copy_from_slice(&4u32.to_le_bytes());
        feat[19..23].copy_from_slice(&0x5000u32.to_le_bytes()); // autoFilter | selectUnlocked
        s.extend_from_slice(&biff8_record(0x0867, &feat));

        s.extend_from_slice(&biff8_record(0x000A, &[])); // EOF
        s
    };

    let build_empty_sheet = |num_val: f64| -> Vec<u8> {
        let mut s = Vec::new();
        s.extend_from_slice(&biff8_bof(0x0010));
        let mut num = [0u8; 14];
        num[0..2].copy_from_slice(&0u16.to_le_bytes());
        num[2..4].copy_from_slice(&0u16.to_le_bytes());
        num[4..6].copy_from_slice(&15u16.to_le_bytes());
        num[6..14].copy_from_slice(&num_val.to_le_bytes());
        s.extend_from_slice(&biff8_record(0x0203, &num));
        s.extend_from_slice(&biff8_record(0x000A, &[]));
        s
    };

    let s1 = build_sheet1();
    let s2 = build_empty_sheet(99.0);
    let s3 = build_empty_sheet(777.0);

    // Reserve 3 BOUNDSHEET records (len computed carefully).
    let make_bs = |pos: u32, state: u8, name: &str| -> Vec<u8> {
        let mut p = Vec::new();
        p.extend_from_slice(&pos.to_le_bytes());
        p.push(state);
        p.push(0); // worksheet
        p.extend_from_slice(&biff8_short_str_utf16(name));
        biff8_record(0x0085, &p)
    };
    let dummy_bs1 = make_bs(0, 0x00, "DoanhThu");
    let dummy_bs2 = make_bs(0, 0x02, "AnSheet");
    let dummy_bs3 = make_bs(0, 0x01, "Extra");
    let eof = biff8_record(0x000A, &[]);
    let pos1 =
        (globals.len() + dummy_bs1.len() + dummy_bs2.len() + dummy_bs3.len() + eof.len()) as u32;
    let pos2 = pos1 + s1.len() as u32;
    let pos3 = pos2 + s2.len() as u32;

    let mut out = globals;
    out.extend_from_slice(&make_bs(pos1, 0x00, "DoanhThu"));
    out.extend_from_slice(&make_bs(pos2, 0x02, "AnSheet"));
    out.extend_from_slice(&make_bs(pos3, 0x01, "Extra"));
    out.extend_from_slice(&eof);
    out.extend_from_slice(&s1);
    out.extend_from_slice(&s2);
    out.extend_from_slice(&s3);
    out
}

fn build_rich_biff12_xlsb_zip() -> Vec<u8> {
    let mut wb_bin = Vec::new();
    // BrtBeginBook (0x0083)
    wb_bin.extend_from_slice(&brt_record(0x0083, &[]));
    // BrtWorkbookProp (0x0099): flags=0x0001 (date1904=true)
    wb_bin.extend_from_slice(&brt_record(0x0099, &0x0000_0001u32.to_le_bytes()));
    // BrtBookProtection (0x0216): lockStructure=1, lockWindows=0, wVer=legacy_xor("b12")
    let mut bp = [0u8; 6];
    bp[0..2].copy_from_slice(&legacy_xor_hash("b12").to_le_bytes());
    bp[2..6].copy_from_slice(&0x0001u32.to_le_bytes());
    wb_bin.extend_from_slice(&brt_record(0x0216, &bp));
    // BrtBeginBookViews -> BrtBookView -> BrtEndBookViews
    wb_bin.extend_from_slice(&brt_record(0x0087, &[]));
    wb_bin.extend_from_slice(&brt_record(0x009E, &[0u8; 29]));
    wb_bin.extend_from_slice(&brt_record(0x0088, &[]));
    // BrtBeginBundleShs (0x008F)
    wb_bin.extend_from_slice(&brt_record(0x008F, &[]));
    let push_bsh = |buf: &mut Vec<u8>, state: u32, sh_id: u32, rid: &str, name: &str| {
        let mut p = Vec::new();
        p.extend_from_slice(&state.to_le_bytes());
        p.extend_from_slice(&sh_id.to_le_bytes());
        p.extend_from_slice(&brt_null_wide_str(Some(rid)));
        p.extend_from_slice(&brt_wide_str(name));
        buf.extend_from_slice(&brt_record(0x009C, &p));
    };
    push_bsh(&mut wb_bin, 0, 1, "rId1", "TongHop");
    push_bsh(&mut wb_bin, 1, 2, "rId2", "Hidden12");
    push_bsh(&mut wb_bin, 2, 3, "rId3", "VeryHidden12");
    wb_bin.extend_from_slice(&brt_record(0x0090, &[]));
    // BrtBeginExternals (0x0161) -> BrtSupSelf (0x0165) -> BrtXti (0x016A: cXti + entries) -> BrtEndExternals (0x0162)
    wb_bin.extend_from_slice(&brt_record(0x0161, &[]));
    wb_bin.extend_from_slice(&brt_record(0x0165, &[]));
    let mut xti0 = Vec::new();
    xti0.extend_from_slice(&1u32.to_le_bytes()); // cXti = 1
    xti0.extend_from_slice(&0u32.to_le_bytes()); // iSupBook
    xti0.extend_from_slice(&0i32.to_le_bytes());
    xti0.extend_from_slice(&0i32.to_le_bytes());
    wb_bin.extend_from_slice(&brt_record(0x016A, &xti0));
    wb_bin.extend_from_slice(&brt_record(0x0162, &[]));
    // BrtName (0x0027): Print_Area (builtin bit 0x20) + user MarginRate=0.25
    let mut bn = Vec::new();
    bn.extend_from_slice(&0x0000_0020u32.to_le_bytes()); // fBuiltin = 0x20
    bn.push(0); // chKey
    bn.extend_from_slice(&0u32.to_le_bytes()); // itab = 0 (first sheet!)
    bn.extend_from_slice(&brt_wide_str("Print_Area"));
    // rgce: PtgArea3d (0x3B) = ixti:u16(0) + r0:u32(0) + r1:u32(4) + c0:u16(0|0xC000) + c1:u16(2|0xC000)
    let mut fml = Vec::new();
    fml.push(0x3B);
    fml.extend_from_slice(&0u16.to_le_bytes());
    fml.extend_from_slice(&0u32.to_le_bytes());
    fml.extend_from_slice(&4u32.to_le_bytes());
    fml.extend_from_slice(&0xC000u16.to_le_bytes());
    fml.extend_from_slice(&0xC002u16.to_le_bytes());
    bn.extend_from_slice(&(fml.len() as u32).to_le_bytes());
    bn.extend_from_slice(&fml);
    bn.extend_from_slice(&0u32.to_le_bytes()); // cbExtra
    bn.extend_from_slice(&brt_null_wide_str(None));
    bn.extend_from_slice(&brt_null_wide_str(None));
    bn.extend_from_slice(&brt_null_wide_str(None));
    bn.extend_from_slice(&brt_null_wide_str(None));
    wb_bin.extend_from_slice(&brt_record(0x0027, &bn));

    let mut bn2 = Vec::new();
    bn2.extend_from_slice(&0u32.to_le_bytes());
    bn2.push(0);
    bn2.extend_from_slice(&0xFFFF_FFFFu32.to_le_bytes()); // workbook global
    bn2.extend_from_slice(&brt_wide_str("MarginRate"));
    let mut fml2 = vec![0x1F];
    fml2.extend_from_slice(&0.25f64.to_le_bytes());
    bn2.extend_from_slice(&(fml2.len() as u32).to_le_bytes());
    bn2.extend_from_slice(&fml2);
    bn2.extend_from_slice(&0u32.to_le_bytes());
    bn2.extend_from_slice(&brt_null_wide_str(None));
    bn2.extend_from_slice(&brt_null_wide_str(None));
    bn2.extend_from_slice(&brt_null_wide_str(None));
    bn2.extend_from_slice(&brt_null_wide_str(None));
    wb_bin.extend_from_slice(&brt_record(0x0027, &bn2));
    wb_bin.extend_from_slice(&brt_record(0x0084, &[])); // BrtEndBook

    // sharedStrings.bin (with a long > 128 byte Vietnamese string to exercise multi-byte LEB128!)
    let long_vn = format!(
        "Báo cáo tài chính quý 4 — Công ty Cổ phần Đầu tư & Phát triển Việt Nam {}",
        "★ ".repeat(20)
    );
    let mut sst_bin = Vec::new();
    sst_bin.extend_from_slice(&brt_record(0x009F, &[2, 0, 0, 0, 2, 0, 0, 0]));
    for s in [&long_vn, "Khối lượng"] {
        let mut p = vec![0x00]; // plain flags
        p.extend_from_slice(&brt_wide_str(s));
        sst_bin.extend_from_slice(&brt_record(0x0013, &p));
    }
    sst_bin.extend_from_slice(&brt_record(0x00A0, &[]));

    // styles.bin
    let mut sty_bin = Vec::new();
    sty_bin.extend_from_slice(&brt_record(0x0116, &[])); // BeginStyleSheet
                                                         // Fmts: 1 custom format 164 = "0.00\" kg\""
    sty_bin.extend_from_slice(&brt_record(0x0267, &1u32.to_le_bytes()));
    let mut fmtp = Vec::new();
    fmtp.extend_from_slice(&164u16.to_le_bytes());
    fmtp.extend_from_slice(&brt_wide_str("0.00\" kg\""));
    sty_bin.extend_from_slice(&brt_record(0x002C, &fmtp));
    sty_bin.extend_from_slice(&brt_record(0x0268, &[]));
    // Fonts (count=2: 0=default, 1=bold italic RGB #0044CC)
    sty_bin.extend_from_slice(&brt_record(0x0263, &2u32.to_le_bytes()));
    let push_bfont = |buf: &mut Vec<u8>, bold: bool, rgb: [u8; 4]| {
        let mut p = Vec::new();
        p.extend_from_slice(&220u16.to_le_bytes());
        p.extend_from_slice(&(if bold { 0x02u16 } else { 0u16 }).to_le_bytes()); // italic bit 2
        p.extend_from_slice(&(if bold { 700u16 } else { 400u16 }).to_le_bytes());
        p.extend_from_slice(&0u16.to_le_bytes()); // sss
        p.push(0); // uls
        p.push(2); // family
        p.push(0); // charset
        p.push(0);
        // BrtColor: RGB (xColorType=2 -> (2<<1)|1 = 5), idx=0, tint=0, rgba
        p.push(0x05);
        p.push(0);
        p.extend_from_slice(&0i16.to_le_bytes());
        p.extend_from_slice(&rgb);
        p.push(2); // minor scheme
        p.extend_from_slice(&brt_wide_str("Calibri"));
        buf.extend_from_slice(&brt_record(0x002B, &p));
    };
    push_bfont(&mut sty_bin, false, [0, 0, 0, 0xFF]);
    push_bfont(&mut sty_bin, true, [0x00, 0x44, 0xCC, 0xFF]);
    sty_bin.extend_from_slice(&brt_record(0x0264, &[]));
    // Fills (count=1)
    sty_bin.extend_from_slice(&brt_record(0x025B, &1u32.to_le_bytes()));
    let mut flp = Vec::new();
    flp.extend_from_slice(&1u32.to_le_bytes()); // solid
    flp.extend_from_slice(&[0x05, 0, 0, 0, 0xEE, 0xF5, 0xFF, 0xFF]);
    flp.extend_from_slice(&[0x00, 64, 0, 0, 0, 0, 0, 0]);
    sty_bin.extend_from_slice(&brt_record(0x002D, &flp));
    sty_bin.extend_from_slice(&brt_record(0x025C, &[]));
    // Borders (count=1)
    sty_bin.extend_from_slice(&brt_record(0x0265, &1u32.to_le_bytes()));
    sty_bin.extend_from_slice(&brt_record(0x002E, &[0u8; 51]));
    sty_bin.extend_from_slice(&brt_record(0x0266, &[]));
    // CellXFs (count=2: xf 0 default, xf 1 unlocked bold fill fmt 164)
    sty_bin.extend_from_slice(&brt_record(0x0269, &2u32.to_le_bytes()));
    let push_bxf = |buf: &mut Vec<u8>, fmt: u16, fnt: u16, locked: bool, hidden: bool| {
        let mut p = [0u8; 16];
        p[0..2].copy_from_slice(&0xFFFFu16.to_le_bytes());
        p[2..4].copy_from_slice(&fmt.to_le_bytes());
        p[4..6].copy_from_slice(&fnt.to_le_bytes());
        p[12] = 0x02 | (0x01 << 3) | 0x40; // center, center, wrap
        p[13] = (if locked { 0x10 } else { 0 }) | (if hidden { 0x20 } else { 0 });
        p[14..16].copy_from_slice(&0x3F00u16.to_le_bytes());
        buf.extend_from_slice(&brt_record(0x002F, &p));
    };
    push_bxf(&mut sty_bin, 0, 0, true, false);
    push_bxf(&mut sty_bin, 164, 1, false, true);
    sty_bin.extend_from_slice(&brt_record(0x026A, &[]));
    sty_bin.extend_from_slice(&brt_record(0x0117, &[]));

    // sheet1.bin
    let mut sh1 = Vec::new();
    sh1.extend_from_slice(&brt_record(0x0081, &[])); // BeginSheet
                                                     // WsProp: flags=0x01C0 (fitToPage + summaryBelow + summaryRight), tabColor RGB #228844
    let mut wsp = [0u8; 19];
    wsp[0..2].copy_from_slice(&0x01C0u16.to_le_bytes());
    wsp[3] = 0x05;
    wsp[7..11].copy_from_slice(&[0x22, 0x88, 0x44, 0xFF]);
    sh1.extend_from_slice(&brt_record(0x0093, &wsp));
    // WsViews -> WsView2 (xlView=2 PageLayout, flags=0x0004 gridlines=1, headings=0) + Pane freeze 1 row 2 cols
    sh1.extend_from_slice(&brt_record(0x0085, &[]));
    let mut wv2 = [0u8; 30];
    wv2[0..2].copy_from_slice(&0x0004u16.to_le_bytes());
    wv2[2..6].copy_from_slice(&2u32.to_le_bytes()); // xlView = 2 PageLayout!
    sh1.extend_from_slice(&brt_record(0x0089, &wv2));
    let mut pane = [0u8; 29];
    pane[0..8].copy_from_slice(&2.0f64.to_le_bytes()); // xSplit
    pane[8..16].copy_from_slice(&1.0f64.to_le_bytes()); // ySplit
    pane[16..20].copy_from_slice(&1u32.to_le_bytes()); // rwTop
    pane[20..24].copy_from_slice(&2u32.to_le_bytes()); // colLeft
    pane[28] = 0x03; // fFrozen | fFrozenNoSplit
    sh1.extend_from_slice(&brt_record(0x0097, &pane));
    sh1.extend_from_slice(&brt_record(0x0086, &[]));

    // ColInfos
    sh1.extend_from_slice(&brt_record(0x0186, &[]));
    let mut bci = [0u8; 18];
    bci[0..4].copy_from_slice(&0u32.to_le_bytes());
    bci[4..8].copy_from_slice(&0u32.to_le_bytes());
    bci[8..12].copy_from_slice(&(24u32 * 256).to_le_bytes());
    bci[12..16].copy_from_slice(&1u32.to_le_bytes());
    bci[16..18].copy_from_slice(&(0x0002u16 | (1u16 << 8) | 0x1000u16).to_le_bytes()); // customWidth | outlineLevel=1 | collapsed
    sh1.extend_from_slice(&brt_record(0x003C, &bci));
    sh1.extend_from_slice(&brt_record(0x0187, &[]));

    // SheetData
    sh1.extend_from_slice(&brt_record(0x0091, &[]));
    // Row 0
    sh1.extend_from_slice(&brt_record(0x0000, &[0u8; 17]));
    // A1: BrtCellIsst (0x0007): col 0, xf 1, isst 0
    let mut c0 = [0u8; 12];
    c0[0..4].copy_from_slice(&0u32.to_le_bytes());
    c0[4..8].copy_from_slice(&1u32.to_le_bytes());
    c0[8..12].copy_from_slice(&0u32.to_le_bytes());
    sh1.extend_from_slice(&brt_record(0x0007, &c0));
    // B1: BrtCellRk (0x0002): col 1, xf 1, rk int*100 (1234 -> 12.34)
    let mut c1 = [0u8; 12];
    c1[0..4].copy_from_slice(&1u32.to_le_bytes());
    c1[4..8].copy_from_slice(&1u32.to_le_bytes());
    c1[8..12].copy_from_slice(&encode_rk_int_div100(1234).to_le_bytes());
    sh1.extend_from_slice(&brt_record(0x0002, &c1));
    // C1: BrtCellReal (0x0005): col 2, xf 0, val = 7.5
    let mut c2 = [0u8; 16];
    c2[0..4].copy_from_slice(&2u32.to_le_bytes());
    c2[8..16].copy_from_slice(&7.5f64.to_le_bytes());
    sh1.extend_from_slice(&brt_record(0x0005, &c2));

    // Row 1: height 30pt (600 twips), outline=1
    let mut rh1 = [0u8; 17];
    rh1[0..4].copy_from_slice(&1u32.to_le_bytes());
    rh1[8..10].copy_from_slice(&600u16.to_le_bytes());
    rh1[11] = 0x21; // customHeight | outline=1
    sh1.extend_from_slice(&brt_record(0x0000, &rh1));
    // A2: BrtFmlaNum (0x0009): =SUM(B1:C1) + IFERROR(MarginRate,0)
    let mut fm = Vec::new();
    fm.extend_from_slice(&0u32.to_le_bytes()); // col 0
    fm.extend_from_slice(&1u32.to_le_bytes()); // xf 1 (hidden formula)
    fm.extend_from_slice(&19.84f64.to_le_bytes());
    fm.extend_from_slice(&0u16.to_le_bytes());
    // rgce: PtgArea(B1:C1), PtgFuncVar(SUM=4, 1), PtgName(1, 0), PtgInt(0), PtgFunc(IFERROR=480), PtgAdd
    let mut fr = Vec::new();
    fr.push(0x25);
    fr.extend_from_slice(&0u32.to_le_bytes());
    fr.extend_from_slice(&0u32.to_le_bytes());
    fr.extend_from_slice(&0xC001u16.to_le_bytes());
    fr.extend_from_slice(&0xC002u16.to_le_bytes());
    fr.push(0x42);
    fr.push(1);
    fr.extend_from_slice(&4u16.to_le_bytes());
    fr.push(0x23);
    fr.extend_from_slice(&2u32.to_le_bytes()); // 1-based MarginRate = 2!
    fr.push(0x1E);
    fr.extend_from_slice(&0u16.to_le_bytes());
    fr.push(0x41);
    fr.extend_from_slice(&480u16.to_le_bytes());
    fr.push(0x03); // PtgAdd
    fm.extend_from_slice(&(fr.len() as u32).to_le_bytes());
    fm.extend_from_slice(&fr);
    fm.extend_from_slice(&0u32.to_le_bytes()); // cbExtra
    sh1.extend_from_slice(&brt_record(0x0009, &fm));
    sh1.extend_from_slice(&brt_record(0x0092, &[])); // EndSheetData

    // BrtSheetProtection (0x0217): verified Excel 16 dword indices [0..15]
    // 0:sheet=1, 1:objects=0(protected), 2:scenarios=0(protected), 11:selectLockedCells=0(disallowed), 12:sort=1(allowed), 13:autoFilter=1(allowed), 15:selectUnlockedCells=1(allowed)
    let mut sp = [0u8; 66];
    sp[0..2].copy_from_slice(&legacy_xor_hash("sh12").to_le_bytes());
    sp[2..6].copy_from_slice(&1u32.to_le_bytes());
    sp[2 + 12 * 4..2 + 13 * 4].copy_from_slice(&1u32.to_le_bytes());
    sp[2 + 13 * 4..2 + 14 * 4].copy_from_slice(&1u32.to_le_bytes());
    sp[2 + 15 * 4..2 + 16 * 4].copy_from_slice(&1u32.to_le_bytes());
    sh1.extend_from_slice(&brt_record(0x0217, &sp));

    // MergeCells A1:A1? Let's merge B2:C2
    sh1.extend_from_slice(&brt_record(0x00B1, &1u32.to_le_bytes()));
    let mut mc = [0u8; 16];
    mc[0..4].copy_from_slice(&1u32.to_le_bytes());
    mc[4..8].copy_from_slice(&1u32.to_le_bytes());
    mc[8..12].copy_from_slice(&1u32.to_le_bytes());
    mc[12..16].copy_from_slice(&2u32.to_le_bytes());
    sh1.extend_from_slice(&brt_record(0x00B0, &mc));
    sh1.extend_from_slice(&brt_record(0x00B2, &[]));

    // BrtHLink (0x01EE) A1 -> rId1
    let mut hl = Vec::new();
    hl.extend_from_slice(&0u32.to_le_bytes());
    hl.extend_from_slice(&0u32.to_le_bytes());
    hl.extend_from_slice(&0u32.to_le_bytes());
    hl.extend_from_slice(&0u32.to_le_bytes());
    hl.extend_from_slice(&brt_wide_str("rId1"));
    hl.extend_from_slice(&brt_null_wide_str(None));
    hl.extend_from_slice(&brt_null_wide_str(Some("Mở báo cáo")));
    hl.extend_from_slice(&brt_null_wide_str(Some("Click")));
    sh1.extend_from_slice(&brt_record(0x01EE, &hl));

    // PrintOptions, Margins, PageSetup (fLandscape = 0x02 == 1 -> Landscape in BIFF12!)
    sh1.extend_from_slice(&brt_record(0x01DD, &0x0007u16.to_le_bytes())); // headings+gridlines+horzCentered
    let mut mg = Vec::new();
    for v in [0.4f64, 0.4, 0.5, 0.5, 0.2, 0.2] {
        mg.extend_from_slice(&v.to_le_bytes());
    }
    sh1.extend_from_slice(&brt_record(0x01DC, &mg));
    let mut ps = [0u8; 38];
    ps[0..4].copy_from_slice(&9u32.to_le_bytes()); // A4
    ps[4..8].copy_from_slice(&90u32.to_le_bytes()); // scale
    ps[16..20].copy_from_slice(&1u32.to_le_bytes()); // iCopies
    ps[20..24].copy_from_slice(&1u32.to_le_bytes()); // iPageStart
    ps[24..28].copy_from_slice(&2u32.to_le_bytes()); // fitWidth
    ps[28..32].copy_from_slice(&0u32.to_le_bytes()); // fitHeight
    ps[32..34].copy_from_slice(&0x0002u16.to_le_bytes()); // grbit: fLandscape = 1 (Landscape!)
    ps[34..38].copy_from_slice(&0xFFFF_FFFFu32.to_le_bytes());
    sh1.extend_from_slice(&brt_record(0x01DE, &ps));

    let mut hf = Vec::new();
    hf.extend_from_slice(&0x000Cu16.to_le_bytes());
    hf.extend_from_slice(&brt_null_wide_str(Some("&CBáo cáo 12")));
    hf.extend_from_slice(&brt_null_wide_str(Some("&RPage &P")));
    hf.extend_from_slice(&brt_null_wide_str(None));
    hf.extend_from_slice(&brt_null_wide_str(None));
    hf.extend_from_slice(&brt_null_wide_str(None));
    hf.extend_from_slice(&brt_null_wide_str(None));
    sh1.extend_from_slice(&brt_record(0x01DF, &hf));

    // Row break at row 8
    sh1.extend_from_slice(&brt_record(0x0188, &1u32.to_le_bytes()));
    let mut brk = [0u8; 20];
    brk[0..4].copy_from_slice(&8u32.to_le_bytes());
    brk[8..12].copy_from_slice(&16383u32.to_le_bytes());
    brk[12..16].copy_from_slice(&1u32.to_le_bytes()); // manual
    sh1.extend_from_slice(&brt_record(0x018C, &brk));
    sh1.extend_from_slice(&brt_record(0x0189, &[]));
    sh1.extend_from_slice(&brt_record(0x0082, &[])); // EndSheet

    let empty_sh = {
        let mut s = Vec::new();
        s.extend_from_slice(&brt_record(0x0081, &[]));
        s.extend_from_slice(&brt_record(0x0091, &[]));
        s.extend_from_slice(&brt_record(0x0092, &[]));
        s.extend_from_slice(&brt_record(0x0082, &[]));
        s
    };

    // comments1.bin
    let mut cmt = Vec::new();
    cmt.extend_from_slice(&brt_record(0x0274, &[])); // BeginComments
    cmt.extend_from_slice(&brt_record(0x0276, &[]));
    cmt.extend_from_slice(&brt_record(0x0278, &brt_wide_str("Lan Anh")));
    cmt.extend_from_slice(&brt_record(0x0277, &[]));
    cmt.extend_from_slice(&brt_record(0x0279, &[]));
    let mut bc = [0u8; 32];
    bc[0..4].copy_from_slice(&0u32.to_le_bytes()); // author 0
    bc[4..8].copy_from_slice(&0u32.to_le_bytes()); // row 0
    bc[8..12].copy_from_slice(&1u32.to_le_bytes()); // col 1 (B1)
    cmt.extend_from_slice(&brt_record(0x027B, &bc));
    let mut ct = vec![0x00];
    ct.extend_from_slice(&brt_wide_str("Số liệu XLSB"));
    cmt.extend_from_slice(&brt_record(0x027D, &ct));
    cmt.extend_from_slice(&brt_record(0x027C, &[]));
    cmt.extend_from_slice(&brt_record(0x027A, &[]));
    cmt.extend_from_slice(&brt_record(0x0275, &[]));

    let mut cur = Cursor::new(Vec::new());
    {
        let mut zip = ZipWriter::new(&mut cur);
        let opts = SimpleFileOptions::default();
        let mut add = |name: &str, data: &[u8]| {
            zip.start_file(name, opts).unwrap();
            zip.write_all(data).unwrap();
        };
        add(
            "_rels/.rels",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.bin"/></Relationships>"#,
        );
        add(
            "xl/_rels/workbook.bin.rels",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.bin"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.bin"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.bin"/><Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.bin"/><Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.bin"/></Relationships>"#,
        );
        add(
            "xl/worksheets/_rels/sheet1.bin.rels",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/xlsb-link" TargetMode="External"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments1.bin"/></Relationships>"#,
        );
        add("xl/workbook.bin", &wb_bin);
        add("xl/sharedStrings.bin", &sst_bin);
        add("xl/styles.bin", &sty_bin);
        add("xl/worksheets/sheet1.bin", &sh1);
        add("xl/worksheets/sheet2.bin", &empty_sh);
        add("xl/worksheets/sheet3.bin", &empty_sh);
        add("xl/comments1.bin", &cmt);
        zip.finish().unwrap();
    }
    cur.into_inner()
}

#[test]
fn sniff_detects_ooxml_biff12_offcrypto_biff8_and_invalid() {
    let wb = hms_excel_core::grid::Workbook::new();
    let plain_xlsx = write_xlsx_bytes_with_password(&wb, None).unwrap();
    assert_eq!(sniff_container(&plain_xlsx), Ok(ContainerFormat::Xlsx));

    let enc_xlsx = encrypt_offcrypto_agile_xlsx(&plain_xlsx, "secret").unwrap();
    assert_eq!(sniff_container(&enc_xlsx), Ok(ContainerFormat::OffCrypto));

    let plain_xlsb = build_rich_biff12_xlsb_zip();
    assert_eq!(sniff_container(&plain_xlsb), Ok(ContainerFormat::Xlsb));

    let enc_xlsb = encrypt_offcrypto_agile_xlsx(&plain_xlsb, "xlsb_pw").unwrap();
    assert_eq!(sniff_container(&enc_xlsb), Ok(ContainerFormat::OffCrypto));

    let ole_xls = wrap_ole2_workbook("Workbook", &build_rich_biff8_workbook(false));
    assert_eq!(sniff_container(&ole_xls), Ok(ContainerFormat::Biff8));

    assert!(sniff_container(b"not an excel file").is_err());
    assert!(load_workbook_from_bytes_with_password(b"garbage", None).is_err());
}

#[test]
fn biff8_xls_comprehensive_workbook_cells_formulas_styles_pagesetup_protection() {
    let xls_bytes = wrap_ole2_workbook("Workbook", &build_rich_biff8_workbook(false));
    let mut wb = load_workbook_from_bytes_with_password(&xls_bytes, None).expect("load biff8 xls");

    assert!(!wb.options().date_1904);
    assert_eq!(wb.sheet_names(), vec!["DoanhThu", "AnSheet", "Extra"]);
    assert_eq!(
        wb.sheet("AnSheet").unwrap().visibility(),
        SheetVisibility::VeryHidden
    );
    assert_eq!(
        wb.sheet("Extra").unwrap().visibility(),
        SheetVisibility::Hidden
    );

    let wb_prot = wb.workbook_protection().expect("workbook protection");
    assert!(wb_prot.lock_structure);
    assert!(wb_prot.password_verifier.as_ref().unwrap().verify("bookpw"));

    assert!(wb
        .defined_names()
        .iter()
        .any(|d| d.name == "_xlnm.Print_Area"));
    assert!(wb.defined_names().iter().any(|d| d.name == "TaxRate"));

    let ws = wb.sheet("DoanhThu").unwrap();
    assert_eq!(
        wb.get_cell_value("DoanhThu", 0, 0).unwrap(),
        CellValue::Text("Báo cáo doanh thu tháng 11 — Tổng cộng".to_string())
    );
    assert_eq!(
        wb.get_cell_value("DoanhThu", 1, 0).unwrap(),
        CellValue::Number(42.0)
    );
    assert_eq!(
        wb.get_cell_value("DoanhThu", 1, 1).unwrap(),
        CellValue::Number(12.34)
    );
    assert_eq!(
        wb.get_cell_value("DoanhThu", 1, 2).unwrap(),
        CellValue::Number(1.5)
    );
    assert_eq!(
        wb.get_cell_value("DoanhThu", 1, 3).unwrap(),
        CellValue::Number(123.45)
    );
    assert_eq!(
        wb.get_cell_value("DoanhThu", 2, 0).unwrap(),
        CellValue::Number(45678.0)
    );
    assert_eq!(
        wb.get_cell_value("DoanhThu", 2, 1).unwrap(),
        CellValue::Bool(true)
    );
    assert_eq!(
        wb.get_cell_value("DoanhThu", 2, 2).unwrap(),
        CellValue::Error(ExcelError::Div0)
    );

    // Formulas + shared formula expansion
    assert_eq!(
        ws.get_record(c(3, 0)).and_then(|r| r.formula.as_deref()),
        Some("=SUM(A2:D2)")
    );
    assert_eq!(
        ws.get_record(c(3, 1)).and_then(|r| r.formula.as_deref()),
        Some("=IF(A2>10,\"Cao\",\"Thấp\")")
    );
    assert_eq!(
        wb.get_cell_value("DoanhThu", 3, 1).unwrap(),
        CellValue::Text("Cao".to_string())
    );
    assert_eq!(
        ws.get_record(c(3, 2)).and_then(|r| r.formula.as_deref()),
        Some("=A2*2")
    );
    assert_eq!(
        ws.get_record(c(3, 3)).and_then(|r| r.formula.as_deref()),
        Some("=B2*2")
    );

    // Style & protection flags + XFEXT RGB color
    let sid_a1 = ws.get_record(c(0, 0)).unwrap().style_id;
    let st_a1 = wb.styles().get(sid_a1);
    assert!(st_a1.font.bold);
    assert_eq!(st_a1.font.color_rgb, Some(0x00CC_3311));
    assert!(!st_a1.protection.locked);
    assert_eq!(st_a1.alignment.horizontal, HorizontalAlign::Right);
    assert_eq!(st_a1.alignment.vertical, VerticalAlign::Center);
    assert_eq!(st_a1.num_format, "#,##0.00\" ₫\"");

    let st_a4 = wb.styles().get(ws.get_record(c(3, 0)).unwrap().style_id);
    assert!(st_a4.protection.locked);
    assert!(st_a4.protection.hidden);

    // Merges, Hyperlinks, Comments
    assert_eq!(ws.merged_ranges(), &[(c(0, 0), c(0, 3))]);
    assert_eq!(
        ws.hyperlinks().get(&c(0, 0)).unwrap().target,
        "https://example.com/bao-cao"
    );
    let cmt = ws.comments().get(&c(1, 1)).unwrap();
    assert_eq!(cmt.author.as_deref(), Some("Hùng"));
    assert_eq!(cmt.text, "Ghi chú kiểm tra");

    // Layout, outlines, freeze panes, page setup, breaks, sheet protection
    assert!(ws.is_col_hidden(1).unwrap());
    assert_eq!(ws.col_outline_levels().get(&1), Some(&1));
    assert_eq!(ws.row_outline_levels().get(&2), Some(&2));
    assert_eq!(ws.freeze_panes(), (2, 1));
    assert_eq!(ws.window_view(), WindowViewMode::PageBreakPreview);
    assert!(!ws.show_gridlines());
    assert!(ws.show_headings());
    assert_eq!(ws.page_setup().orientation, PageOrientation::Landscape);
    assert_eq!(ws.page_setup().paper_size, PaperSize::A4);
    assert_eq!(ws.page_setup().scale, 85);
    assert!(ws.page_setup().fit_to_page);
    assert_eq!(ws.page_setup().page_order, PrintOrder::OverThenDown);
    assert_eq!(ws.page_setup().header_footer.odd_header, "&CBáo cáo");
    assert_eq!(ws.page_setup().header_footer.odd_footer, "&RTrang &P");
    assert!(ws.manual_row_breaks().contains(&5));
    assert!(ws.manual_col_breaks().contains(&3));

    let prot = ws.sheet_protection().unwrap();
    assert!(prot.sheet);
    assert!(prot.allow_auto_filter);
    assert!(prot.allow_select_unlocked_cells);
    assert!(!prot.allow_select_locked_cells);
    assert_eq!(prot.enable_selection(), EnableSelection::UnlockedCells);
    assert!(prot.password_verifier.as_ref().unwrap().verify("shpw"));

    // Recalc + save out to XLSX roundtrip
    let old_sum = wb.get_cell_value("DoanhThu", 3, 0).unwrap();
    assert!((old_sum.as_number().unwrap() - 179.29).abs() < 1e-9);
    wb.set_cell_input("DoanhThu", 1, 0, "100").unwrap();
    assert!(
        (wb.get_cell_value("DoanhThu", 3, 0)
            .unwrap()
            .as_number()
            .unwrap()
            - 237.29)
            .abs()
            < 1e-9
    );
    assert_eq!(
        wb.get_cell_value("DoanhThu", 3, 2).unwrap(),
        CellValue::Number(200.0)
    );

    let saved_xlsx = write_xlsx_bytes_with_password(&wb, None).unwrap();
    let reloaded = read_xlsx_bytes_with_password(&saved_xlsx, None).unwrap();
    assert!(
        (reloaded
            .get_cell_value("DoanhThu", 3, 0)
            .unwrap()
            .as_number()
            .unwrap()
            - 237.29)
            .abs()
            < 1e-9
    );
}

#[test]
fn biff8_xls_1904_datemode_and_xor_and_rc4_encryption() {
    let plain_1904 = build_rich_biff8_workbook(true);
    let wb1904 =
        load_workbook_from_bytes_with_password(&wrap_ole2_workbook("Workbook", &plain_1904), None)
            .unwrap();
    assert!(wb1904.options().date_1904);

    // XorObfuscation FILEPASS
    let xor_xls = wrap_ole2_workbook(
        "Workbook",
        &encrypt_biff8_xor_workbook(&plain_1904, "mypass"),
    );
    assert!(matches!(
        load_workbook_from_bytes_with_password(&xor_xls, None),
        Err(hms_excel_core::grid::GridError::PasswordRequired)
    ));
    assert!(matches!(
        load_workbook_from_bytes_with_password(&xor_xls, Some("wrongpw")),
        Err(hms_excel_core::grid::GridError::InvalidPassword)
    ));
    let dec_xor = load_workbook_from_bytes_with_password(&xor_xls, Some("mypass")).unwrap();
    assert_eq!(dec_xor.sheet_names(), vec!["DoanhThu", "AnSheet", "Extra"]);
    assert_eq!(
        dec_xor.get_cell_value("DoanhThu", 0, 0).unwrap(),
        CellValue::Text("Báo cáo doanh thu tháng 11 — Tổng cộng".to_string())
    );

    // CryptoAPI RC4 SHA-1 FILEPASS
    let rc4_xls = wrap_ole2_workbook(
        "Workbook",
        &encrypt_biff8_cryptoapi_rc4_workbook(&plain_1904, "OpenRC4!"),
    );
    assert!(matches!(
        load_workbook_from_bytes_with_password(&rc4_xls, None),
        Err(hms_excel_core::grid::GridError::PasswordRequired)
    ));
    assert!(matches!(
        load_workbook_from_bytes_with_password(&rc4_xls, Some("bad")),
        Err(hms_excel_core::grid::GridError::InvalidPassword)
    ));
    let dec_rc4 = load_workbook_from_bytes_with_password(&rc4_xls, Some("OpenRC4!")).unwrap();
    assert_eq!(dec_rc4.sheet_names(), vec!["DoanhThu", "AnSheet", "Extra"]);
    assert_eq!(
        dec_rc4.get_cell_value("DoanhThu", 1, 0).unwrap(),
        CellValue::Number(42.0)
    );
}

#[test]
fn biff12_xlsb_comprehensive_and_offcrypto_encrypted_xlsb() {
    let xlsb_bytes = build_rich_biff12_xlsb_zip();
    let mut wb =
        load_workbook_from_bytes_with_password(&xlsb_bytes, None).expect("load biff12 xlsb");

    assert!(wb.options().date_1904);
    assert_eq!(
        wb.sheet_names(),
        vec!["TongHop", "Hidden12", "VeryHidden12"]
    );
    assert_eq!(
        wb.sheet("Hidden12").unwrap().visibility(),
        SheetVisibility::Hidden
    );
    assert_eq!(
        wb.sheet("VeryHidden12").unwrap().visibility(),
        SheetVisibility::VeryHidden
    );
    assert!(wb
        .defined_names()
        .iter()
        .any(|d| d.name == "_xlnm.Print_Area"));
    assert!(wb.defined_names().iter().any(|d| d.name == "MarginRate"));

    let ws = wb.sheet("TongHop").unwrap();
    match wb.get_cell_value("TongHop", 0, 0).unwrap() {
        CellValue::Text(s) => assert!(s.starts_with("Báo cáo tài chính quý 4")),
        other => panic!("expected text, got {other:?}"),
    }
    assert_eq!(
        wb.get_cell_value("TongHop", 0, 1).unwrap(),
        CellValue::Number(12.34)
    );
    assert_eq!(
        wb.get_cell_value("TongHop", 0, 2).unwrap(),
        CellValue::Number(7.5)
    );
    assert_eq!(
        ws.get_record(c(1, 0)).and_then(|r| r.formula.as_deref()),
        Some("=SUM(B1:C1)+IFERROR(MarginRate,0)")
    );
    assert_eq!(ws.freeze_panes(), (1, 2));
    assert_eq!(ws.col_outline_levels().get(&0), Some(&1));
    assert!(ws.collapsed_outline_cols().contains(&0));
    assert_eq!(ws.window_view(), WindowViewMode::PageLayout);
    assert_eq!(ws.tab_color_rgb(), Some(0x0022_8844));
    assert_eq!(ws.page_setup().orientation, PageOrientation::Landscape);
    assert_eq!(ws.page_setup().paper_size, PaperSize::A4);
    assert!(ws.page_setup().fit_to_page);
    assert_eq!(ws.page_setup().fit_to_width, 2);
    assert!(ws.manual_row_breaks().contains(&8));
    assert_eq!(ws.merged_ranges(), &[(c(1, 1), c(1, 2))]);
    assert_eq!(
        ws.hyperlinks().get(&c(0, 0)).unwrap().target,
        "https://example.com/xlsb-link"
    );
    assert_eq!(
        ws.comments().get(&c(0, 1)).unwrap().author.as_deref(),
        Some("Lan Anh")
    );
    assert_eq!(ws.comments().get(&c(0, 1)).unwrap().text, "Số liệu XLSB");
    let prot12 = ws.sheet_protection().unwrap();
    assert!(prot12.sheet && prot12.objects && prot12.scenarios);
    assert!(prot12.allow_sort && prot12.allow_auto_filter);
    assert!(!prot12.allow_select_locked_cells && prot12.allow_select_unlocked_cells);
    assert!(prot12.password_verifier.as_ref().unwrap().verify("sh12"));

    // Encrypted XLSB via MS-OFFCRYPTO Agile wrapper
    let enc_xlsb = encrypt_offcrypto_agile_xlsx(&xlsb_bytes, "xlsb_open").unwrap();
    assert!(matches!(
        load_workbook_from_bytes_with_password(&enc_xlsb, None),
        Err(hms_excel_core::grid::GridError::PasswordRequired)
    ));
    assert!(matches!(
        load_workbook_from_bytes_with_password(&enc_xlsb, Some("wrong")),
        Err(hms_excel_core::grid::GridError::InvalidPassword)
    ));
    let dec = load_workbook_from_bytes_with_password(&enc_xlsb, Some("xlsb_open")).unwrap();
    assert_eq!(
        dec.sheet_names(),
        vec!["TongHop", "Hidden12", "VeryHidden12"]
    );

    // Protection enforced on locked cell C1, unlocked B1 editable -> recalculate + save out to XLSX
    assert!(matches!(
        wb.set_cell_input("TongHop", 0, 2, "10"),
        Err(hms_excel_core::grid::GridError::SheetProtected(_))
    ));
    wb.set_cell_input("TongHop", 0, 1, "20").unwrap();
    let expected = 20.0 + 7.5 + 0.25;
    if let CellValue::Number(n) = wb.get_cell_value("TongHop", 1, 0).unwrap() {
        assert!((n - expected).abs() < 1e-9);
    } else {
        panic!("expected numeric recalc");
    }
    let tmp = std::env::temp_dir().join("hms_biff12_roundtrip_test.xlsx");
    std::fs::write(&tmp, write_xlsx_bytes_with_password(&wb, None).unwrap()).unwrap();
    let reloaded = load_workbook_from_path_with_password(&tmp, None).unwrap();
    let _ = std::fs::remove_file(&tmp);
    assert_eq!(
        reloaded.sheet_names(),
        vec!["TongHop", "Hidden12", "VeryHidden12"]
    );
}

#[test]
fn biff12_office16_rels_order_multi_xti_iso_protection_and_xlfn_filter() {
    let mut wb_bin = Vec::new();
    wb_bin.extend_from_slice(&brt_record(0x0083, &[]));
    // BrtBookProtectionIso (0x02A5) followed by zero-hash BrtBookProtection (0x0216)
    let mut bpi = Vec::new();
    bpi.extend_from_slice(&100_000u32.to_le_bytes()); // dwSpinCount
    bpi.extend_from_slice(&0u32.to_le_bytes()); // revSpin
    bpi.extend_from_slice(&0x0001u16.to_le_bytes()); // lock_structure
    let hash = vec![0xAAu8; 64];
    let salt = vec![0x55u8; 16];
    bpi.extend_from_slice(&(hash.len() as u32).to_le_bytes());
    bpi.extend_from_slice(&hash);
    bpi.extend_from_slice(&(salt.len() as u32).to_le_bytes());
    bpi.extend_from_slice(&salt);
    bpi.extend_from_slice(&brt_wide_str("SHA-512"));
    wb_bin.extend_from_slice(&brt_record(0x02A5, &bpi));
    wb_bin.extend_from_slice(&brt_record(0x0216, &[0, 0, 0, 0, 1, 0])); // w_ver=0 must preserve SaltedHash!

    wb_bin.extend_from_slice(&brt_record(0x008F, &[]));
    let mut bsh1 = Vec::new();
    bsh1.extend_from_slice(&0u32.to_le_bytes());
    bsh1.extend_from_slice(&1u32.to_le_bytes());
    bsh1.extend_from_slice(&brt_null_wide_str(Some("rId1")));
    bsh1.extend_from_slice(&brt_wide_str("Main"));
    wb_bin.extend_from_slice(&brt_record(0x009C, &bsh1));
    let mut bsh2 = Vec::new();
    bsh2.extend_from_slice(&0u32.to_le_bytes());
    bsh2.extend_from_slice(&2u32.to_le_bytes());
    bsh2.extend_from_slice(&brt_null_wide_str(Some("rId2")));
    bsh2.extend_from_slice(&brt_wide_str("Rates"));
    wb_bin.extend_from_slice(&brt_record(0x009C, &bsh2));
    wb_bin.extend_from_slice(&brt_record(0x0090, &[]));

    // Multi-entry BrtXti: count=2 -> Xti[0]=(0,1,1) ("Rates"), Xti[1]=(0,0,0) ("Main")
    wb_bin.extend_from_slice(&brt_record(0x0161, &[]));
    wb_bin.extend_from_slice(&brt_record(0x0165, &[]));
    let mut xti = Vec::new();
    xti.extend_from_slice(&2u32.to_le_bytes());
    xti.extend_from_slice(&0u32.to_le_bytes());
    xti.extend_from_slice(&1i32.to_le_bytes());
    xti.extend_from_slice(&1i32.to_le_bytes());
    xti.extend_from_slice(&0u32.to_le_bytes());
    xti.extend_from_slice(&0i32.to_le_bytes());
    xti.extend_from_slice(&0i32.to_le_bytes());
    wb_bin.extend_from_slice(&brt_record(0x016A, &xti));
    wb_bin.extend_from_slice(&brt_record(0x0162, &[]));

    // Internal _xlfn.IFERROR compatibility name (fFunc=0x0002) must NOT pollute user defined_names
    let mut bn_fn = Vec::new();
    bn_fn.extend_from_slice(&0x0002_000Bu32.to_le_bytes());
    bn_fn.push(0);
    bn_fn.extend_from_slice(&0xFFFF_FFFFu32.to_le_bytes());
    bn_fn.extend_from_slice(&brt_wide_str("_xlfn.IFERROR"));
    bn_fn.extend_from_slice(&2u32.to_le_bytes());
    bn_fn.extend_from_slice(&[0x1C, 0x1D]); // PtgErr #NAME?
    bn_fn.extend_from_slice(&0u32.to_le_bytes());
    wb_bin.extend_from_slice(&brt_record(0x0027, &bn_fn));

    // User name using Xti[0] -> Rates!$A$1
    let mut bn_ok = Vec::new();
    bn_ok.extend_from_slice(&0u32.to_le_bytes());
    bn_ok.push(0);
    bn_ok.extend_from_slice(&0xFFFF_FFFFu32.to_le_bytes());
    bn_ok.extend_from_slice(&brt_wide_str("RateRef"));
    let mut fml = vec![0x3A];
    fml.extend_from_slice(&0u16.to_le_bytes()); // ixti = 0 -> Rates
    fml.extend_from_slice(&0u32.to_le_bytes());
    fml.extend_from_slice(&0u16.to_le_bytes());
    bn_ok.extend_from_slice(&(fml.len() as u32).to_le_bytes());
    bn_ok.extend_from_slice(&fml);
    bn_ok.extend_from_slice(&0u32.to_le_bytes());
    wb_bin.extend_from_slice(&brt_record(0x0027, &bn_ok));
    wb_bin.extend_from_slice(&brt_record(0x0084, &[]));

    // Sheet1: BrtSheetProtectionIso (0x02A6) BEFORE zero-hash BrtSheetProtection (0x0217)
    let mut sh1 = Vec::new();
    sh1.extend_from_slice(&brt_record(0x0081, &[]));
    sh1.extend_from_slice(&brt_record(0x0091, &[]));
    sh1.extend_from_slice(&brt_record(0x0092, &[]));
    let mut spi = Vec::new();
    spi.extend_from_slice(&100_000u32.to_le_bytes()); // dwSpinCount
    let mut flags64 = [0u8; 64];
    flags64[0..4].copy_from_slice(&1u32.to_le_bytes()); // sheet=1
    flags64[3 * 4..4 * 4].copy_from_slice(&1u32.to_le_bytes()); // allow_format_cells=1
    flags64[11 * 4..12 * 4].copy_from_slice(&1u32.to_le_bytes()); // selectLockedCells=1
    flags64[15 * 4..16 * 4].copy_from_slice(&1u32.to_le_bytes()); // selectUnlockedCells=1
    spi.extend_from_slice(&flags64);
    spi.extend_from_slice(&(hash.len() as u32).to_le_bytes());
    spi.extend_from_slice(&hash);
    spi.extend_from_slice(&(salt.len() as u32).to_le_bytes());
    spi.extend_from_slice(&salt);
    spi.extend_from_slice(&brt_wide_str("SHA-512"));
    sh1.extend_from_slice(&brt_record(0x02A6, &spi));
    let mut sp_fallback = [0u8; 66];
    sp_fallback[2..66].copy_from_slice(&flags64);
    sh1.extend_from_slice(&brt_record(0x0217, &sp_fallback));
    sh1.extend_from_slice(&brt_record(0x0082, &[]));

    let mut sh2 = Vec::new();
    sh2.extend_from_slice(&brt_record(0x0081, &[]));
    sh2.extend_from_slice(&brt_record(0x0091, &[]));
    let mut num = Vec::new();
    num.extend_from_slice(&0u32.to_le_bytes());
    num.extend_from_slice(&0u32.to_le_bytes());
    num.extend_from_slice(&0.085f64.to_le_bytes());
    sh2.extend_from_slice(&brt_record(0x0005, &num));
    sh2.extend_from_slice(&brt_record(0x0092, &[]));
    sh2.extend_from_slice(&brt_record(0x0082, &[]));

    // Crucial: put extended-properties (docProps/app.xml) BEFORE officeDocument in _rels/.rels!
    let cursor = std::io::Cursor::new(Vec::new());
    let mut zip = zip::ZipWriter::new(cursor);
    let opts = zip::write::SimpleFileOptions::default();
    zip.start_file("_rels/.rels", opts).unwrap();
    zip.write_all(br#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.bin"/></Relationships>"#).unwrap();
    zip.start_file("docProps/app.xml", opts).unwrap();
    zip.write_all(b"<Properties/>").unwrap();
    zip.start_file("xl/_rels/workbook.bin.rels", opts).unwrap();
    zip.write_all(br#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.bin"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.bin"/></Relationships>"#).unwrap();
    zip.start_file("xl/workbook.bin", opts).unwrap();
    zip.write_all(&wb_bin).unwrap();
    zip.start_file("xl/worksheets/sheet1.bin", opts).unwrap();
    zip.write_all(&sh1).unwrap();
    zip.start_file("xl/worksheets/sheet2.bin", opts).unwrap();
    zip.write_all(&sh2).unwrap();
    let bytes = zip.finish().unwrap().into_inner();

    let wb = load_workbook_from_bytes_with_password(&bytes, None).unwrap();
    assert_eq!(wb.sheet_names(), vec!["Main", "Rates"]);
    assert_eq!(wb.defined_names().len(), 1);
    assert_eq!(wb.defined_names()[0].name, "RateRef");
    assert_eq!(wb.defined_names()[0].formula_or_ref, "=Rates!$A$1");
    assert!(matches!(
        wb.workbook_protection().unwrap().password_verifier,
        Some(PasswordVerifier::SaltedHash { ref algorithm_name, spin_count: 100_000, .. }) if algorithm_name == "SHA-512"
    ));
    let prot = wb.sheet("Main").unwrap().sheet_protection().unwrap();
    assert!(
        prot.allow_format_cells
            && prot.allow_select_locked_cells
            && prot.allow_select_unlocked_cells
    );
    assert!(matches!(
        prot.password_verifier,
        Some(PasswordVerifier::SaltedHash { ref algorithm_name, spin_count: 100_000, .. }) if algorithm_name == "SHA-512"
    ));
}

#[test]
fn biff8_late_filepass_xfext_5_borders_name_extra_non_ws_boundsheet_row_guards_and_power() {
    let mut globals = Vec::new();
    globals.extend_from_slice(&biff8_bof(0x0005));
    // > 6 records before FILEPASS to verify full Globals scan up to EOF
    globals.extend_from_slice(&biff8_record(0x0086, &[])); // WRITEPROT
    globals.extend_from_slice(&biff8_record(0x0042, &1200u16.to_le_bytes())); // CODEPAGE
    globals.extend_from_slice(&biff8_record(
        0x005C,
        &biff8_xl_unicode_str_compressed("Tester"),
    )); // WRITEACCESS
    globals.extend_from_slice(&biff8_record(0x0022, &0u16.to_le_bytes())); // DATE1904
    globals.extend_from_slice(&biff8_record(0x000D, &1u16.to_le_bytes())); // CALCMODE
    globals.extend_from_slice(&biff8_record(0x000E, &1u16.to_le_bytes())); // PRECISION
    globals.extend_from_slice(&biff8_record(0x00DA, &0u16.to_le_bytes())); // BOOKBOOL

    // FONT 0
    let mut f0 = vec![0u8; 14];
    f0[0..2].copy_from_slice(&220u16.to_le_bytes());
    f0[4..6].copy_from_slice(&0x7FFFu16.to_le_bytes());
    f0[6..8].copy_from_slice(&400u16.to_le_bytes());
    f0.extend_from_slice(&biff8_short_str_utf16("Calibri"));
    globals.extend_from_slice(&biff8_record(0x0031, &f0));

    // XF 0 (default) and XF 1 (all 5 border edges enabled)
    globals.extend_from_slice(&biff8_record(0x00E0, &[0u8; 20]));
    let mut xf1 = [0u8; 20];
    xf1[4..6].copy_from_slice(&0x0001u16.to_le_bytes());
    let b10: u32 = 1u32 | (1u32 << 4) | (1u32 << 8) | (1u32 << 12) | (1u32 << 30);
    let b14: u32 = 1u32 << 21; // diag thin
    xf1[10..14].copy_from_slice(&b10.to_le_bytes());
    xf1[14..18].copy_from_slice(&b14.to_le_bytes());
    xf1[18..20].copy_from_slice(&(64u16 | (64u16 << 7)).to_le_bytes());
    globals.extend_from_slice(&biff8_record(0x00E0, &xf1));

    // XFEXT for ixfe = 1 with extType 7(top), 8(bottom), 9(left), 10(right), 11(diag)
    let mut xfext = vec![0u8; 20];
    xfext[0..2].copy_from_slice(&0x087Du16.to_le_bytes());
    xfext[14..16].copy_from_slice(&1u16.to_le_bytes());
    xfext[18..20].copy_from_slice(&5u16.to_le_bytes());
    for (ext_t, rgb) in [
        (7u16, [0xAA, 0x22, 0x11, 0xFF]),
        (8u16, [0x33, 0xAA, 0x22, 0xFF]),
        (9u16, [0x44, 0x33, 0xAA, 0xFF]),
        (10u16, [0xBB, 0x55, 0x44, 0xFF]),
        (11u16, [0xCC, 0x77, 0x66, 0xFF]),
    ] {
        xfext.extend_from_slice(&ext_t.to_le_bytes());
        xfext.extend_from_slice(&20u16.to_le_bytes());
        xfext.extend_from_slice(&2u16.to_le_bytes());
        xfext.extend_from_slice(&0i16.to_le_bytes());
        xfext.extend_from_slice(&rgb);
        xfext.extend_from_slice(&0u64.to_le_bytes());
    }
    globals.extend_from_slice(&biff8_record(0x087D, &xfext));

    // NAME 1: sheet-scoped to bound_sheets[1] ("MainSheet") -> itab = 2 (bound_sheets[0] is non-ws!)
    let mut nm_sc = Vec::new();
    nm_sc.extend_from_slice(&0u16.to_le_bytes());
    nm_sc.push(0);
    nm_sc.push(10); // "SheetScope"
    let mut rgce_sc = vec![0x1E];
    rgce_sc.extend_from_slice(&7u16.to_le_bytes());
    nm_sc.extend_from_slice(&(rgce_sc.len() as u16).to_le_bytes());
    nm_sc.extend_from_slice(&0u16.to_le_bytes());
    nm_sc.extend_from_slice(&2u16.to_le_bytes()); // itab = 2 -> bound_sheets[1]
    nm_sc.extend_from_slice(&[0u8; 4]);
    nm_sc.push(0x00);
    nm_sc.extend_from_slice(b"SheetScope");
    nm_sc.extend_from_slice(&rgce_sc);
    globals.extend_from_slice(&biff8_record(0x0018, &nm_sc));

    // NAME 2: workbook-global PtgArray NAME with trailing extra bytes: ={1,2;3,4}
    let mut nm_arr = Vec::new();
    nm_arr.extend_from_slice(&0u16.to_le_bytes());
    nm_arr.push(0);
    nm_arr.push(8); // "ArrConst"
    let rgce_arr = [0x20u8, 0, 0, 0, 0, 0, 0, 0]; // PtgArray (8B in BIFF8)
    let mut extra_arr = vec![1u8, 1, 0]; // cols-1=1 (2 cols), rows-1=1 (2 rows)
    for n in [1.0f64, 2.0, 3.0, 4.0] {
        extra_arr.push(0x01);
        extra_arr.extend_from_slice(&n.to_le_bytes());
    }
    nm_arr.extend_from_slice(&(rgce_arr.len() as u16).to_le_bytes());
    nm_arr.extend_from_slice(&0u16.to_le_bytes());
    nm_arr.extend_from_slice(&0u16.to_le_bytes());
    nm_arr.extend_from_slice(&[0u8; 4]);
    nm_arr.push(0x00);
    nm_arr.extend_from_slice(b"ArrConst");
    nm_arr.extend_from_slice(&rgce_arr);
    nm_arr.extend_from_slice(&extra_arr);
    globals.extend_from_slice(&biff8_record(0x0018, &nm_arr));

    // Sheet substream
    let mut sh = Vec::new();
    sh.extend_from_slice(&biff8_bof(0x0010));
    // Hidden row 1 with custom height 33pt (660 twips), unsynced
    let mut rw1 = [0u8; 16];
    rw1[0..2].copy_from_slice(&1u16.to_le_bytes());
    rw1[6..8].copy_from_slice(&660u16.to_le_bytes());
    rw1[12..14].copy_from_slice(&(0x0020u16 | 0x0040u16).to_le_bytes());
    sh.extend_from_slice(&biff8_record(0x0208, &rw1));
    // Row 2 with has_def_fmt pointing to default XF 0 (must NOT store row style override!)
    let mut rw2 = [0u8; 16];
    rw2[0..2].copy_from_slice(&2u16.to_le_bytes());
    rw2[12..14].copy_from_slice(&0x0080u16.to_le_bytes());
    rw2[14..16].copy_from_slice(&0u16.to_le_bytes());
    sh.extend_from_slice(&biff8_record(0x0208, &rw2));
    // A1 styled with XF 1, formula =2^(3^2) -> RPN [2, 3, 2, ^, ^]
    let rgce_p1 = [0x1E, 2, 0, 0x1E, 3, 0, 0x1E, 2, 0, 0x07, 0x07];
    let mut fa1 = Vec::new();
    fa1.extend_from_slice(&0u16.to_le_bytes());
    fa1.extend_from_slice(&0u16.to_le_bytes());
    fa1.extend_from_slice(&1u16.to_le_bytes());
    fa1.extend_from_slice(&512.0f64.to_le_bytes());
    fa1.extend_from_slice(&0u16.to_le_bytes());
    fa1.extend_from_slice(&0u32.to_le_bytes());
    fa1.extend_from_slice(&(rgce_p1.len() as u16).to_le_bytes());
    fa1.extend_from_slice(&rgce_p1);
    sh.extend_from_slice(&biff8_record(0x0006, &fa1));
    // B1 formula =(2^3)^2 -> RPN [2, 3, ^, 2, ^] -> "=2^3^2"
    let rgce_p2 = [0x1E, 2, 0, 0x1E, 3, 0, 0x07, 0x1E, 2, 0, 0x07];
    let mut fb1 = Vec::new();
    fb1.extend_from_slice(&0u16.to_le_bytes());
    fb1.extend_from_slice(&1u16.to_le_bytes());
    fb1.extend_from_slice(&0u16.to_le_bytes());
    fb1.extend_from_slice(&64.0f64.to_le_bytes());
    fb1.extend_from_slice(&0u16.to_le_bytes());
    fb1.extend_from_slice(&0u32.to_le_bytes());
    fb1.extend_from_slice(&(rgce_p2.len() as u16).to_le_bytes());
    fb1.extend_from_slice(&rgce_p2);
    sh.extend_from_slice(&biff8_record(0x0006, &fb1));
    // MERGEDCELLS: 1 reversed (invalid) + 1 valid (A4:B4)
    let mut mc = Vec::new();
    mc.extend_from_slice(&2u16.to_le_bytes());
    for v in [5u16, 3, 0, 1] {
        mc.extend_from_slice(&v.to_le_bytes());
    }
    for v in [3u16, 3, 0, 1] {
        mc.extend_from_slice(&v.to_le_bytes());
    }
    sh.extend_from_slice(&biff8_record(0x00E5, &mc));
    sh.extend_from_slice(&biff8_record(0x000A, &[]));

    let make_bs = |pos: u32, stype: u8, name: &str| -> Vec<u8> {
        let mut p = Vec::new();
        p.extend_from_slice(&pos.to_le_bytes());
        p.push(0);
        p.push(stype);
        p.extend_from_slice(&biff8_short_str_utf16(name));
        biff8_record(0x0085, &p)
    };
    let d0 = make_bs(0, 0x02, "Chart1");
    let d1 = make_bs(0, 0x00, "MainSheet");
    let eof = biff8_record(0x000A, &[]);
    let sh_off = (globals.len() + d0.len() + d1.len() + eof.len()) as u32;

    let mut plain = globals;
    plain.extend_from_slice(&make_bs(0, 0x02, "Chart1"));
    plain.extend_from_slice(&make_bs(sh_off, 0x00, "MainSheet"));
    plain.extend_from_slice(&eof);
    plain.extend_from_slice(&sh);

    // Build a clean XOR-encrypted stream where 7 unencrypted Globals records precede FILEPASS at index 8!
    let mut pre_fp = Vec::new();
    pre_fp.extend_from_slice(&biff8_bof(0x0005));
    for _ in 0..7 {
        pre_fp.extend_from_slice(&biff8_record(0x00E1, &[0xB0, 0x04])); // INTERFACEHDR (unencrypted per spec!)
    }
    let split = biff8_bof(0x0005).len();
    let mut late_plain = pre_fp;
    late_plain.extend_from_slice(&plain[split..]);
    // Adjust BOUNDSHEET offsets in late_plain by + (7 * 6 = 42) bytes
    let extra_hdr = 7 * 6u32;
    let mut recs = Vec::new();
    let mut p = 0usize;
    while p + 4 <= late_plain.len() {
        let id = u16::from_le_bytes([late_plain[p], late_plain[p + 1]]);
        let len = u16::from_le_bytes([late_plain[p + 2], late_plain[p + 3]]) as usize;
        let mut data = late_plain[p + 4..p + 4 + len].to_vec();
        if id == 0x0085 && data.len() >= 4 {
            let old = u32::from_le_bytes(data[0..4].try_into().unwrap());
            if old > 0 {
                data[0..4].copy_from_slice(&(old + extra_hdr).to_le_bytes());
            }
        }
        recs.push((id, data));
        p += 4 + len;
    }
    // Insert FILEPASS at index 8!
    let mut raw_late = Vec::new();
    for (id, d) in &recs {
        raw_late.extend_from_slice(&biff8_record(*id, d));
    }
    // encrypt_biff8_xor_workbook puts FILEPASS at idx 1, let's place FILEPASS at idx 8 cleanly:
    let fp_rec = {
        let tmp_enc = encrypt_biff8_xor_workbook(&plain, "latepw");
        let off0 = biff8_bof(0x0005).len();
        let l0 = u16::from_le_bytes([tmp_enc[off0 + 2], tmp_enc[off0 + 3]]) as usize;
        tmp_enc[off0..off0 + 4 + l0].to_vec()
    };
    recs.insert(8, (0x002F, fp_rec[4..].to_vec()));
    let mut late_xor_stream = Vec::new();
    for (id, mut data) in recs {
        let unencrypted = matches!(
            id,
            0x0809 | 0x002F | 0x0194 | 0x0195 | 0x00E1 | 0x0196 | 0x0138
        );
        if id == 0x0085 && data.len() >= 4 {
            let old = u32::from_le_bytes(data[0..4].try_into().unwrap());
            if old > 0 {
                data[0..4].copy_from_slice(&(old + fp_rec.len() as u32).to_le_bytes());
            }
        }
        if !unencrypted {
            // Compute exact XOR array via create_biff8_xor_array equivalent ("latepw")
            let xor_arr = {
                const IC: [u16; 15] = [
                    0xE1F0, 0x1D0F, 0xCC9C, 0x84C0, 0x110C, 0x0E10, 0xF1CE, 0x313E, 0x1872, 0xE139,
                    0xD40F, 0x84F9, 0x280C, 0xA96A, 0x4EC3,
                ];
                const PD: [u8; 15] = [
                    0xBB, 0xFF, 0xFF, 0xBA, 0xFF, 0xFF, 0xB9, 0x80, 0x00, 0xBE, 0x0F, 0x00, 0xBF,
                    0x0F, 0x00,
                ];
                const XM: [u16; 105] = [
                    0xAEFC, 0x4DD9, 0x9BB2, 0x2745, 0x4E8A, 0x9D14, 0x2A09, 0x7B61, 0xF6C2, 0xFDA5,
                    0xEB6B, 0xC6F7, 0x9DCF, 0x2BBF, 0x4563, 0x8AC6, 0x05AD, 0x0B5A, 0x16B4, 0x2D68,
                    0x5AD0, 0x0375, 0x06EA, 0x0DD4, 0x1BA8, 0x3750, 0x6EA0, 0xDD40, 0xD849, 0xA0B3,
                    0x5147, 0xA28E, 0x553D, 0xAA7A, 0x44D5, 0x6F45, 0xDE8A, 0xAD35, 0x4A4B, 0x9496,
                    0x390D, 0x721A, 0xEB23, 0xC667, 0x9CEF, 0x29FF, 0x53FE, 0xA7FC, 0x5FD9, 0x47D3,
                    0x8FA6, 0x0F6D, 0x1EDA, 0x3DB4, 0x7B68, 0xF6D0, 0xB861, 0x60E3, 0xC1C6, 0x93AD,
                    0x377B, 0x6EF6, 0xDDEC, 0x45A0, 0x8B40, 0x06A1, 0x0D42, 0x1A84, 0x3508, 0x6A10,
                    0xAA51, 0x4483, 0x8906, 0x022D, 0x045A, 0x08B4, 0x1168, 0x76B4, 0xED68, 0xCAF1,
                    0x85C3, 0x1BA7, 0x374E, 0x6E9C, 0x3730, 0x6E60, 0xDCC0, 0xA9A1, 0x4363, 0x86C6,
                    0x1DAD, 0x3331, 0x6662, 0xCCC4, 0x89A9, 0x0373, 0x06E6, 0x0DCC, 0x1021, 0x2042,
                    0x4084, 0x8108, 0x1231, 0x2462, 0x48C4,
                ];
                let pw = b"latepw";
                let mut k = IC[pw.len() - 1];
                let mut mi = 0x68usize;
                for &b in pw.iter().rev() {
                    for bit in (0..7).rev() {
                        if (b & (1 << bit)) != 0 {
                            k ^= XM[mi];
                        }
                        mi -= 1;
                    }
                }
                let kb = k.to_le_bytes();
                let mut bf = [0u8; 16];
                bf[..pw.len()].copy_from_slice(pw);
                bf[pw.len()..].copy_from_slice(&PD[..16 - pw.len()]);
                let mut a = [0u8; 16];
                for i in 0..16 {
                    a[i] = (bf[i] ^ kb[i & 1]).rotate_right(1);
                }
                a
            };
            let skip = if id == 0x0085 { 4 } else { 0 };
            let mut idx = (late_xor_stream.len() + 4 + data.len()) & 0x0F;
            for (i, b) in data.iter_mut().enumerate() {
                if i >= skip {
                    *b = b.rotate_right(3) ^ xor_arr[idx];
                }
                idx = (idx + 1) & 0x0F;
            }
        }
        late_xor_stream.extend_from_slice(&biff8_record(id, &data));
    }

    let xls_bytes = wrap_ole2_workbook("Workbook", &late_xor_stream);
    assert!(matches!(
        load_workbook_from_bytes_with_password(&xls_bytes, None),
        Err(hms_excel_core::grid::GridError::PasswordRequired)
    ));
    let wb = load_workbook_from_bytes_with_password(&xls_bytes, Some("latepw"))
        .expect("decrypt late-FILEPASS XOR workbook");
    assert_eq!(wb.sheet_names(), vec!["MainSheet"]);

    let dn_sc = wb
        .defined_names()
        .iter()
        .find(|d| d.name == "SheetScope")
        .expect("SheetScope defined name");
    assert_eq!(dn_sc.scope.as_deref(), Some("MainSheet"));
    let dn_arr = wb
        .defined_names()
        .iter()
        .find(|d| d.name == "ArrConst")
        .expect("ArrConst defined name");
    assert_eq!(dn_arr.formula_or_ref, "={1,2;3,4}");

    let ws = wb.sheet("MainSheet").unwrap();
    let st_a1 = wb.styles().get(ws.get_record(c(0, 0)).unwrap().style_id);
    assert_eq!(st_a1.borders.top.color_rgb, Some(0x00AA_2211));
    assert_eq!(st_a1.borders.bottom.color_rgb, Some(0x0033_AA22));
    assert_eq!(st_a1.borders.left.color_rgb, Some(0x0044_33AA));
    assert_eq!(st_a1.borders.right.color_rgb, Some(0x00BB_5544));
    assert_eq!(st_a1.borders.diagonal_down.color_rgb, Some(0x00CC_7766));

    assert_eq!(
        ws.get_record(c(0, 0)).and_then(|r| r.formula.as_deref()),
        Some("=2^(3^2)")
    );
    assert_eq!(
        ws.get_record(c(0, 1)).and_then(|r| r.formula.as_deref()),
        Some("=2^3^2")
    );
    assert!(ws.is_row_hidden(1).unwrap());
    assert!(
        (ws.get_row_height_override(1).unwrap().unwrap() - row_height_pt_to_px(33.0)).abs() < 0.01
    );
    assert_eq!(ws.get_row_style_override(2).unwrap(), None);
    assert_eq!(ws.merged_ranges(), &[(c(3, 0), c(3, 1))]);
}

#[test]
fn biff12_borders_5_edges_array_formula_col_outline_pagesetup_hidden_row_and_power() {
    let mut wb_bin = Vec::new();
    wb_bin.extend_from_slice(&brt_record(0x0083, &[]));
    wb_bin.extend_from_slice(&brt_record(0x008F, &[]));
    for (i, nm) in [(1u32, "Main12"), (2u32, "Sec12")] {
        let mut bsh = Vec::new();
        bsh.extend_from_slice(&0u32.to_le_bytes());
        bsh.extend_from_slice(&i.to_le_bytes());
        bsh.extend_from_slice(&brt_null_wide_str(Some(&format!("rId{i}"))));
        bsh.extend_from_slice(&brt_wide_str(nm));
        wb_bin.extend_from_slice(&brt_record(0x009C, &bsh));
    }
    wb_bin.extend_from_slice(&brt_record(0x0090, &[]));
    wb_bin.extend_from_slice(&brt_record(0x0084, &[]));

    // styles.bin with 5-edge colored BrtBorder matching real Excel 16.0 byte layout
    let mut sty = Vec::new();
    sty.extend_from_slice(&brt_record(0x0116, &[]));
    sty.extend_from_slice(&brt_record(0x0263, &1u32.to_le_bytes()));
    let mut f0 = vec![0u8; 21];
    f0[0..2].copy_from_slice(&220u16.to_le_bytes());
    f0[4..6].copy_from_slice(&400u16.to_le_bytes());
    f0.extend_from_slice(&brt_wide_str("Calibri"));
    sty.extend_from_slice(&brt_record(0x002B, &f0));
    sty.extend_from_slice(&brt_record(0x0264, &[]));
    sty.extend_from_slice(&brt_record(0x025B, &1u32.to_le_bytes()));
    sty.extend_from_slice(&brt_record(0x002D, &[0u8; 20]));
    sty.extend_from_slice(&brt_record(0x025C, &[]));
    sty.extend_from_slice(&brt_record(0x0265, &2u32.to_le_bytes()));
    sty.extend_from_slice(&brt_record(0x002E, &[0u8; 51])); // border 0
                                                            // border 1: flags=0x01 (diagDown), 10-byte BrtBlxf stride at 1, 11, 21, 31, 41
    let mut br1 = vec![0u8; 51];
    br1[0] = 0x01;
    let put_edge = |buf: &mut [u8], off: usize, dg: u8, r: u8, g: u8, b: u8| {
        buf[off] = dg;
        buf[off + 2] = 0x05; // RGB
        buf[off + 6] = r;
        buf[off + 7] = g;
        buf[off + 8] = b;
        buf[off + 9] = 0xFF;
    };
    put_edge(&mut br1, 1, 1, 0xAA, 0x22, 0x11); // top: Thin #AA2211
    put_edge(&mut br1, 11, 5, 0x33, 0xAA, 0x22); // bottom: Thick #33AA22
    put_edge(&mut br1, 21, 3, 0x44, 0x33, 0xAA); // left: Dash #4433AA
    put_edge(&mut br1, 31, 6, 0xBB, 0x55, 0x44); // right: Double #BB5544
    put_edge(&mut br1, 41, 1, 0xCC, 0x77, 0x66); // diag: Thin #CC7766
    sty.extend_from_slice(&brt_record(0x002E, &br1));
    sty.extend_from_slice(&brt_record(0x0266, &[]));
    sty.extend_from_slice(&brt_record(0x0269, &2u32.to_le_bytes()));
    sty.extend_from_slice(&brt_record(0x002F, &[0u8; 16])); // xf 0
    let mut xf1 = [0u8; 16];
    xf1[8..10].copy_from_slice(&1u16.to_le_bytes()); // border_id = 1
    sty.extend_from_slice(&brt_record(0x002F, &xf1));
    sty.extend_from_slice(&brt_record(0x026A, &[]));
    sty.extend_from_slice(&brt_record(0x0117, &[]));

    // sheet1.bin
    let mut sh1 = Vec::new();
    sh1.extend_from_slice(&brt_record(0x0081, &[]));
    // ColInfos matching Excel 16.0: cols 3..=4 outline=2, hidden, customWidth (0x0203); col 6 collapsed (0x1000)
    sh1.extend_from_slice(&brt_record(0x0186, &[]));
    let mut bci1 = [0u8; 18];
    bci1[0..4].copy_from_slice(&3u32.to_le_bytes());
    bci1[4..8].copy_from_slice(&4u32.to_le_bytes());
    bci1[8..12].copy_from_slice(&(12u32 * 256).to_le_bytes());
    bci1[16..18].copy_from_slice(&0x0203u16.to_le_bytes());
    sh1.extend_from_slice(&brt_record(0x003C, &bci1));
    let mut bci2 = [0u8; 18];
    bci2[0..4].copy_from_slice(&6u32.to_le_bytes());
    bci2[4..8].copy_from_slice(&6u32.to_le_bytes());
    bci2[8..12].copy_from_slice(&(9u32 * 256).to_le_bytes());
    bci2[16..18].copy_from_slice(&0x1000u16.to_le_bytes());
    sh1.extend_from_slice(&brt_record(0x003C, &bci2));
    sh1.extend_from_slice(&brt_record(0x0187, &[]));

    sh1.extend_from_slice(&brt_record(0x0091, &[]));
    // Row 0: A1=10 (xf 1 borders!), B1=5
    sh1.extend_from_slice(&brt_record(0x0000, &[0u8; 17]));
    let mut c_a1 = [0u8; 16];
    c_a1[4..8].copy_from_slice(&1u32.to_le_bytes());
    c_a1[8..16].copy_from_slice(&10.0f64.to_le_bytes());
    sh1.extend_from_slice(&brt_record(0x0005, &c_a1));
    let mut c_b1 = [0u8; 16];
    c_b1[0..4].copy_from_slice(&1u32.to_le_bytes());
    c_b1[8..16].copy_from_slice(&5.0f64.to_le_bytes());
    sh1.extend_from_slice(&brt_record(0x0005, &c_b1));

    // Row 1: A2=20
    let mut r1 = [0u8; 17];
    r1[0..4].copy_from_slice(&1u32.to_le_bytes());
    sh1.extend_from_slice(&brt_record(0x0000, &r1));
    let mut c_a2 = [0u8; 16];
    c_a2[8..16].copy_from_slice(&20.0f64.to_le_bytes());
    sh1.extend_from_slice(&brt_record(0x0005, &c_a2));

    // Row 2: A3 = {=SUM(A1:A2*3)} via 5-byte PtgExp + extra col + BrtArrFmla (0x01AA)
    let mut r2 = [0u8; 17];
    r2[0..4].copy_from_slice(&2u32.to_le_bytes());
    sh1.extend_from_slice(&brt_record(0x0000, &r2));
    let mut f_a3 = Vec::new();
    f_a3.extend_from_slice(&0u32.to_le_bytes());
    f_a3.extend_from_slice(&0u32.to_le_bytes());
    f_a3.extend_from_slice(&90.0f64.to_le_bytes());
    f_a3.extend_from_slice(&0u16.to_le_bytes());
    f_a3.extend_from_slice(&5u32.to_le_bytes());
    f_a3.push(0x01);
    f_a3.extend_from_slice(&2u32.to_le_bytes()); // 5-byte PtgExp row=2!
    f_a3.extend_from_slice(&4u32.to_le_bytes());
    f_a3.extend_from_slice(&0u32.to_le_bytes()); // extra col=0
    sh1.extend_from_slice(&brt_record(0x0009, &f_a3));
    let mut arr_a3 = Vec::new();
    arr_a3.extend_from_slice(&2u32.to_le_bytes());
    arr_a3.extend_from_slice(&2u32.to_le_bytes());
    arr_a3.extend_from_slice(&0u32.to_le_bytes());
    arr_a3.extend_from_slice(&0u32.to_le_bytes());
    arr_a3.push(0x1C);
    let arr_rgce: Vec<u8> = vec![
        0x65, 0, 0, 0, 0, 1, 0, 0, 0, 0x00, 0xC0, 0x00, 0xC0, 0x1E, 3, 0, 0x05, 0x19, 0x10, 0, 0,
    ];
    arr_a3.extend_from_slice(&(arr_rgce.len() as u32).to_le_bytes());
    arr_a3.extend_from_slice(&arr_rgce);
    arr_a3.extend_from_slice(&0u32.to_le_bytes());
    sh1.extend_from_slice(&brt_record(0x01AA, &arr_a3));

    // Row 3: Multi-cell BrtArrFmla B4:C4 = A1:B1*2 -> test C4 (col=2) pointing to master B4 (rw=3, col=1)
    let mut r3 = [0u8; 17];
    r3[0..4].copy_from_slice(&3u32.to_le_bytes());
    sh1.extend_from_slice(&brt_record(0x0000, &r3));
    let mut f_c4 = Vec::new();
    f_c4.extend_from_slice(&2u32.to_le_bytes());
    f_c4.extend_from_slice(&0u32.to_le_bytes());
    f_c4.extend_from_slice(&10.0f64.to_le_bytes());
    f_c4.extend_from_slice(&0u16.to_le_bytes());
    f_c4.extend_from_slice(&5u32.to_le_bytes());
    f_c4.push(0x01);
    f_c4.extend_from_slice(&3u32.to_le_bytes());
    f_c4.extend_from_slice(&4u32.to_le_bytes());
    f_c4.extend_from_slice(&1u32.to_le_bytes()); // master col=1!
    sh1.extend_from_slice(&brt_record(0x0009, &f_c4));
    let mut arr_b4 = Vec::new();
    arr_b4.extend_from_slice(&3u32.to_le_bytes());
    arr_b4.extend_from_slice(&3u32.to_le_bytes());
    arr_b4.extend_from_slice(&1u32.to_le_bytes());
    arr_b4.extend_from_slice(&2u32.to_le_bytes());
    arr_b4.push(0x1C);
    let arr_rgce2: Vec<u8> = vec![
        0x45, 0, 0, 0, 0, 0, 0, 0, 0, 0x00, 0xC0, 0x01, 0xC0, 0x1E, 2, 0, 0x05,
    ];
    arr_b4.extend_from_slice(&(arr_rgce2.len() as u32).to_le_bytes());
    arr_b4.extend_from_slice(&arr_rgce2);
    arr_b4.extend_from_slice(&0u32.to_le_bytes());
    sh1.extend_from_slice(&brt_record(0x01AA, &arr_b4));

    // Row 4: A5 =2^(3^2) via PtgInt 2, 3, 2, ^, ^
    let mut r4 = [0u8; 17];
    r4[0..4].copy_from_slice(&4u32.to_le_bytes());
    sh1.extend_from_slice(&brt_record(0x0000, &r4));
    let mut f_a5 = Vec::new();
    f_a5.extend_from_slice(&0u32.to_le_bytes());
    f_a5.extend_from_slice(&0u32.to_le_bytes());
    f_a5.extend_from_slice(&512.0f64.to_le_bytes());
    f_a5.extend_from_slice(&0u16.to_le_bytes());
    let p_rgce = [0x1Eu8, 2, 0, 0x1E, 3, 0, 0x1E, 2, 0, 0x07, 0x07];
    f_a5.extend_from_slice(&(p_rgce.len() as u32).to_le_bytes());
    f_a5.extend_from_slice(&p_rgce);
    f_a5.extend_from_slice(&0u32.to_le_bytes());
    sh1.extend_from_slice(&brt_record(0x0009, &f_a5));

    // Row 5: hidden + custom height 33pt (660 twips), flags=0x30
    let mut r5 = [0u8; 17];
    r5[0..4].copy_from_slice(&5u32.to_le_bytes());
    r5[8..10].copy_from_slice(&660u16.to_le_bytes());
    r5[11] = 0x30;
    sh1.extend_from_slice(&brt_record(0x0000, &r5));
    sh1.extend_from_slice(&brt_record(0x0092, &[]));

    // BrtPageSetup grbit = 0x0524 (fNotes=0x20, fEndNotes=0x100, iErrors=2<<9=0x400)
    let mut ps1 = [0u8; 38];
    ps1[0..4].copy_from_slice(&1u32.to_le_bytes());
    ps1[4..8].copy_from_slice(&100u32.to_le_bytes());
    ps1[32..34].copy_from_slice(&0x0524u16.to_le_bytes());
    sh1.extend_from_slice(&brt_record(0x01DE, &ps1));
    sh1.extend_from_slice(&brt_record(0x0082, &[]));

    // sheet2.bin: BrtPageSetup grbit = 0x0620 (fNotes=0x20, fEndNotes=0 -> InPlace, iErrors=3<<9=0x600 -> Na)
    let mut sh2 = Vec::new();
    sh2.extend_from_slice(&brt_record(0x0081, &[]));
    sh2.extend_from_slice(&brt_record(0x0091, &[]));
    sh2.extend_from_slice(&brt_record(0x0092, &[]));
    let mut ps2 = [0u8; 38];
    ps2[0..4].copy_from_slice(&1u32.to_le_bytes());
    ps2[4..8].copy_from_slice(&100u32.to_le_bytes());
    ps2[32..34].copy_from_slice(&0x0620u16.to_le_bytes());
    sh2.extend_from_slice(&brt_record(0x01DE, &ps2));
    sh2.extend_from_slice(&brt_record(0x0082, &[]));

    let cursor = Cursor::new(Vec::new());
    let mut zip = ZipWriter::new(cursor);
    let opts = SimpleFileOptions::default();
    zip.start_file("_rels/.rels", opts).unwrap();
    zip.write_all(br#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.bin"/></Relationships>"#).unwrap();
    zip.start_file("xl/_rels/workbook.bin.rels", opts).unwrap();
    zip.write_all(br#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.bin"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.bin"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.bin"/></Relationships>"#).unwrap();
    zip.start_file("xl/workbook.bin", opts).unwrap();
    zip.write_all(&wb_bin).unwrap();
    zip.start_file("xl/styles.bin", opts).unwrap();
    zip.write_all(&sty).unwrap();
    zip.start_file("xl/worksheets/sheet1.bin", opts).unwrap();
    zip.write_all(&sh1).unwrap();
    zip.start_file("xl/worksheets/sheet2.bin", opts).unwrap();
    zip.write_all(&sh2).unwrap();
    let xlsb_bytes = zip.finish().unwrap().into_inner();

    let wb = load_workbook_from_bytes_with_password(&xlsb_bytes, None).unwrap();
    let ws1 = wb.sheet("Main12").unwrap();
    let st = wb.styles().get(ws1.get_record(c(0, 0)).unwrap().style_id);
    assert_eq!(st.borders.top.line_style, BorderLineStyle::Continuous);
    assert_eq!(st.borders.top.weight, BorderWeight::Thin);
    assert_eq!(st.borders.top.color_rgb, Some(0x00AA_2211));
    assert_eq!(st.borders.bottom.line_style, BorderLineStyle::Continuous);
    assert_eq!(st.borders.bottom.weight, BorderWeight::Thick);
    assert_eq!(st.borders.bottom.color_rgb, Some(0x0033_AA22));
    assert_eq!(st.borders.left.line_style, BorderLineStyle::Dash);
    assert_eq!(st.borders.left.color_rgb, Some(0x0044_33AA));
    assert_eq!(st.borders.right.line_style, BorderLineStyle::Double);
    assert_eq!(st.borders.right.color_rgb, Some(0x00BB_5544));
    assert_eq!(
        st.borders.diagonal_down.line_style,
        BorderLineStyle::Continuous
    );
    assert_eq!(st.borders.diagonal_down.color_rgb, Some(0x00CC_7766));

    assert_eq!(
        ws1.get_record(c(2, 0)).and_then(|r| r.formula.as_deref()),
        Some("=SUM(A1:A2*3)")
    );
    assert_eq!(
        ws1.get_record(c(3, 2)).and_then(|r| r.formula.as_deref()),
        Some("=A1:B1*2")
    );
    assert_eq!(
        ws1.get_record(c(4, 0)).and_then(|r| r.formula.as_deref()),
        Some("=2^(3^2)")
    );

    assert_eq!(ws1.col_outline_levels().get(&3), Some(&2));
    assert_eq!(ws1.col_outline_levels().get(&4), Some(&2));
    assert!(ws1.is_col_hidden(3).unwrap());
    assert!(ws1.collapsed_outline_cols().contains(&6));

    assert!(ws1.is_row_hidden(5).unwrap());
    assert!(
        (ws1.get_row_height_override(5).unwrap().unwrap() - row_height_pt_to_px(33.0)).abs() < 0.01
    );

    assert_eq!(ws1.page_setup().print_comments, PrintCommentsMode::End);
    assert_eq!(ws1.page_setup().print_errors, PrintErrorsMode::Dash);
    let ws2 = wb.sheet("Sec12").unwrap();
    assert_eq!(ws2.page_setup().print_comments, PrintCommentsMode::InPlace);
    assert_eq!(ws2.page_setup().print_errors, PrintErrorsMode::Na);
}

#[test]
fn biff_corrupt_streams_overflow_and_dos_bounds_return_cleanly() {
    // 1. BIFF8: empty CONTINUE in SST, MULBLANK/MULRK col_first=0xFFFF, full u16::MAX HLINK/QUICKTIP, BOUNDSHEET offset=0
    let mut g = Vec::new();
    g.extend_from_slice(&biff8_bof(0x0005));
    // SST with 1 string split across an empty CONTINUE(len=0)!
    let mut sst = Vec::new();
    sst.extend_from_slice(&1u32.to_le_bytes());
    sst.extend_from_slice(&1u32.to_le_bytes());
    sst.extend_from_slice(&10u16.to_le_bytes());
    sst.push(0x00);
    sst.extend_from_slice(b"abc");
    g.extend_from_slice(&biff8_record(0x00FC, &sst));
    g.extend_from_slice(&biff8_record(0x003C, &[])); // len == 0!
                                                     // BOUNDSHEET pointing at offset 0 (Globals BOF!) + valid sheet 2
    let mut sh2 = Vec::new();
    sh2.extend_from_slice(&biff8_bof(0x0010));
    sh2.extend_from_slice(&biff8_record(
        0x00BE,
        &[0, 0, 0xFF, 0xFF, 0, 0, 0, 0, 0xFF, 0xFF],
    )); // MULBLANK colFirst=0xFFFF
    sh2.extend_from_slice(&biff8_record(
        0x00BD,
        &[
            0, 0, 0xFF, 0xFF, 0, 0, 2, 0, 0, 0, 0, 0, 2, 0, 0, 0, 0xFF, 0xFF,
        ],
    )); // MULRK colFirst=0xFFFF
        // HLINK spanning 0..=65535 x 0..=65535 + QUICKTIP spanning 0..=65535 x 0..=65535
    let mut hl = vec![0u8; 32];
    hl[2..4].copy_from_slice(&u16::MAX.to_le_bytes());
    hl[6..8].copy_from_slice(&u16::MAX.to_le_bytes());
    sh2.extend_from_slice(&biff8_record(0x01B8, &hl));
    let mut qt = vec![0u8; 16];
    qt[6..8].copy_from_slice(&u16::MAX.to_le_bytes());
    qt[10..12].copy_from_slice(&u16::MAX.to_le_bytes());
    qt[12..14].copy_from_slice(&(b'A' as u16).to_le_bytes());
    sh2.extend_from_slice(&biff8_record(0x0800, &qt));
    sh2.extend_from_slice(&biff8_record(0x000A, &[]));

    let mut bs0 = Vec::new();
    bs0.extend_from_slice(&0u32.to_le_bytes()); // offset 0 -> must NOT re-parse Globals!
    bs0.push(0);
    bs0.push(0);
    bs0.extend_from_slice(&biff8_short_str_utf16("ZeroOff"));
    let mut bs1 = Vec::new();
    bs1.extend_from_slice(&0u32.to_le_bytes());
    bs1.push(0);
    bs1.push(0);
    bs1.extend_from_slice(&biff8_short_str_utf16("DosGuard"));
    let r_bs0 = biff8_record(0x0085, &bs0);
    let r_bs1_dummy = biff8_record(0x0085, &bs1);
    let eof = biff8_record(0x000A, &[]);
    let sh2_off = (g.len() + r_bs0.len() + r_bs1_dummy.len() + eof.len()) as u32;
    bs1[0..4].copy_from_slice(&sh2_off.to_le_bytes());
    let mut stream = g;
    stream.extend_from_slice(&r_bs0);
    stream.extend_from_slice(&biff8_record(0x0085, &bs1));
    stream.extend_from_slice(&eof);
    stream.extend_from_slice(&sh2);
    let ole_dos = wrap_ole2_workbook("Workbook", &stream);
    let wb =
        load_workbook_from_bytes_with_password(&ole_dos, None).expect("bounded BIFF8 completes");
    assert_eq!(wb.sheet_names(), vec!["ZeroOff", "DosGuard"]);
    assert!(wb.sheet("ZeroOff").unwrap().get_record(c(0, 0)).is_none());

    // 2. BIFF8 CryptoAPI FILEPASS integer overflow lengths must return Err
    let mut fp_ovf = Vec::new();
    fp_ovf.extend_from_slice(&biff8_bof(0x0005));
    let mut fpp = vec![0u8; 32];
    fpp[0..2].copy_from_slice(&1u16.to_le_bytes());
    fpp[2..4].copy_from_slice(&4u16.to_le_bytes());
    fpp[4..6].copy_from_slice(&2u16.to_le_bytes());
    fpp[10..14].copy_from_slice(&0xFFFF_FFF8u32.to_le_bytes());
    fp_ovf.extend_from_slice(&biff8_record(0x002F, &fpp));
    fp_ovf.extend_from_slice(&biff8_record(0x000A, &[]));
    assert!(load_workbook_from_bytes_with_password(
        &wrap_ole2_workbook("Workbook", &fp_ovf),
        Some("pw"),
    )
    .is_err());

    // 3. BIFF12: huge BrtHLink (MAX_ROWS * MAX_COLS), c0=0x10000 (u32->u16 wrap guard), huge BrtArrFmla cce, huge PtgArray dims
    let mut wb_bin = Vec::new();
    wb_bin.extend_from_slice(&brt_record(0x0083, &[]));
    wb_bin.extend_from_slice(&brt_record(0x008F, &[]));
    let mut bsh = Vec::new();
    bsh.extend_from_slice(&0u32.to_le_bytes());
    bsh.extend_from_slice(&1u32.to_le_bytes());
    bsh.extend_from_slice(&brt_null_wide_str(Some("rId1")));
    bsh.extend_from_slice(&brt_wide_str("B12Guard"));
    wb_bin.extend_from_slice(&brt_record(0x009C, &bsh));
    wb_bin.extend_from_slice(&brt_record(0x0090, &[]));
    wb_bin.extend_from_slice(&brt_record(0x0084, &[]));

    let mut sh = Vec::new();
    sh.extend_from_slice(&brt_record(0x0081, &[]));
    sh.extend_from_slice(&brt_record(0x0091, &[]));
    sh.extend_from_slice(&brt_record(0x0000, &[0u8; 17]));
    // Formula with PtgArray extra claiming rows=0xFFFF_FFFF, cols=1 -> must NOT OOM!
    let mut f_oom = Vec::new();
    f_oom.extend_from_slice(&0u32.to_le_bytes());
    f_oom.extend_from_slice(&0u32.to_le_bytes());
    f_oom.extend_from_slice(&0.0f64.to_le_bytes());
    f_oom.extend_from_slice(&0u16.to_le_bytes());
    f_oom.extend_from_slice(&15u32.to_le_bytes());
    f_oom.push(0x20);
    f_oom.extend_from_slice(&[0u8; 14]);
    f_oom.extend_from_slice(&8u32.to_le_bytes());
    f_oom.extend_from_slice(&0xFFFF_FFFFu32.to_le_bytes());
    f_oom.extend_from_slice(&1u32.to_le_bytes());
    sh.extend_from_slice(&brt_record(0x0009, &f_oom));
    // BrtArrFmla with cce=0xFFFF_FFF0 -> must not panic/overflow!
    let mut bad_arr = [0u8; 24];
    bad_arr[17..21].copy_from_slice(&0xFFFF_FFF0u32.to_le_bytes());
    sh.extend_from_slice(&brt_record(0x01AA, &bad_arr));
    sh.extend_from_slice(&brt_record(0x0092, &[]));
    // BrtHLink with full MAX_ROWS x MAX_COLS rect -> bounded!
    let mut hl_big = Vec::new();
    hl_big.extend_from_slice(&0u32.to_le_bytes());
    hl_big.extend_from_slice(&(1_048_575u32).to_le_bytes());
    hl_big.extend_from_slice(&0u32.to_le_bytes());
    hl_big.extend_from_slice(&(16_383u32).to_le_bytes());
    hl_big.extend_from_slice(&brt_wide_str("https://example.com/big"));
    hl_big.extend_from_slice(&brt_null_wide_str(None));
    hl_big.extend_from_slice(&brt_null_wide_str(None));
    hl_big.extend_from_slice(&brt_null_wide_str(None));
    sh.extend_from_slice(&brt_record(0x01EE, &hl_big));
    // BrtHLink with c0 = 0x10000 -> must NOT truncate to col 0 and overwrite!
    let mut hl_trunc = Vec::new();
    hl_trunc.extend_from_slice(&1u32.to_le_bytes());
    hl_trunc.extend_from_slice(&1u32.to_le_bytes());
    hl_trunc.extend_from_slice(&0x0001_0000u32.to_le_bytes());
    hl_trunc.extend_from_slice(&0x0001_0000u32.to_le_bytes());
    hl_trunc.extend_from_slice(&brt_wide_str("https://example.com/bad-col"));
    hl_trunc.extend_from_slice(&brt_null_wide_str(None));
    hl_trunc.extend_from_slice(&brt_null_wide_str(None));
    hl_trunc.extend_from_slice(&brt_null_wide_str(None));
    sh.extend_from_slice(&brt_record(0x01EE, &hl_trunc));
    sh.extend_from_slice(&brt_record(0x0082, &[]));

    let cursor = Cursor::new(Vec::new());
    let mut zip = ZipWriter::new(cursor);
    let opts = SimpleFileOptions::default();
    zip.start_file("_rels/.rels", opts).unwrap();
    zip.write_all(br#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.bin"/></Relationships>"#).unwrap();
    zip.start_file("xl/_rels/workbook.bin.rels", opts).unwrap();
    zip.write_all(br#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.bin"/></Relationships>"#).unwrap();
    zip.start_file("xl/workbook.bin", opts).unwrap();
    zip.write_all(&wb_bin).unwrap();
    zip.start_file("xl/worksheets/sheet1.bin", opts).unwrap();
    zip.write_all(&sh).unwrap();
    let xlsb_guard = zip.finish().unwrap().into_inner();
    let wb12 = load_workbook_from_bytes_with_password(&xlsb_guard, None)
        .expect("bounded BIFF12 completes");
    let ws12 = wb12.sheet("B12Guard").unwrap();
    assert!(ws12.hyperlinks().get(&c(1, 0)).is_none());
}

#[test]
fn test_biff8_xor_15byte_password_and_biff12_rev_hash_non_blocking() {
    // 1) BIFF8 XOR with exact 15-byte password must not underflow mat_idx in debug builds
    let mut wb8 = biff8_bof(0x0005);
    wb8.extend_from_slice(&biff8_record(0x000A, &[])); // EOF
    let bs_offset = wb8.len();
    let mut sh8 = biff8_bof(0x0010);
    // NUMBER at (0, 0) = 42.0
    let mut num = Vec::new();
    num.extend_from_slice(&0u16.to_le_bytes());
    num.extend_from_slice(&0u16.to_le_bytes());
    num.extend_from_slice(&0u16.to_le_bytes());
    num.extend_from_slice(&42.0f64.to_le_bytes());
    sh8.extend_from_slice(&biff8_record(0x0203, &num));
    sh8.extend_from_slice(&biff8_record(0x000A, &[]));

    // Insert BOUNDSHEET before EOF (reconstruct properly)
    let mut plain8 = biff8_bof(0x0005);
    let bs_rec_len = 4 + 6 + 1 + 1 + 5; // "S15pw" compressed
    let sheet_off = plain8.len() + bs_rec_len + 4; // +4 for EOF
    let mut bs_payload = Vec::new();
    bs_payload.extend_from_slice(&(sheet_off as u32).to_le_bytes());
    bs_payload.extend_from_slice(&[0u8, 0u8]);
    bs_payload.push(5);
    bs_payload.push(0x00);
    bs_payload.extend_from_slice(b"S15pw");
    plain8.extend_from_slice(&biff8_record(0x0085, &bs_payload));
    plain8.extend_from_slice(&biff8_record(0x000A, &[]));
    let _ = bs_offset;
    plain8.extend_from_slice(&sh8);

    let enc_stream = encrypt_biff8_xor_workbook(&plain8, "123456789012345");
    let cfb_bytes = wrap_ole2_workbook("Workbook", &enc_stream);
    let loaded8 = load_workbook_from_bytes_with_password(&cfb_bytes, Some("123456789012345"))
        .expect("15-byte XOR password must decrypt cleanly without underflow");
    assert_eq!(
        loaded8.sheet("S15pw").unwrap().get_value(c(0, 0)),
        CellValue::Number(42.0)
    );

    // 2) BIFF12 BrtBookProtection (0x0216) with wRevHash != 0 and grbit == 0 must not lock structure
    let brt_record = |id: u32, payload: &[u8]| -> Vec<u8> {
        let mut r = Vec::new();
        let mut v = id;
        loop {
            let b = (v & 0x7F) as u8;
            v >>= 7;
            if v == 0 {
                r.push(b);
                break;
            }
            r.push(b | 0x80);
        }
        let mut lv = payload.len() as u32;
        loop {
            let b = (lv & 0x7F) as u8;
            lv >>= 7;
            if lv == 0 {
                r.push(b);
                break;
            }
            r.push(b | 0x80);
        }
        r.extend_from_slice(payload);
        r
    };
    let brt_wide_str = |s: &str| -> Vec<u8> {
        let units: Vec<u16> = s.encode_utf16().collect();
        let mut out = Vec::with_capacity(4 + units.len() * 2);
        out.extend_from_slice(&(units.len() as u32).to_le_bytes());
        for u in units {
            out.extend_from_slice(&u.to_le_bytes());
        }
        out
    };
    let mut wb_bin = brt_record(0x0083, &[]);
    // BrtBookProtection: wBkHash=0, wRevHash=3, grbit=0 (unlocked!)
    let mut bp = [0u8; 6];
    bp[2..4].copy_from_slice(&3u16.to_le_bytes());
    bp[4..6].copy_from_slice(&0u16.to_le_bytes());
    wb_bin.extend_from_slice(&brt_record(0x0216, &bp));
    wb_bin.extend_from_slice(&brt_record(0x008F, &[]));
    let mut sh_ent = Vec::new();
    sh_ent.extend_from_slice(&0u32.to_le_bytes());
    sh_ent.extend_from_slice(&1u32.to_le_bytes());
    sh_ent.extend_from_slice(&brt_wide_str("rId1"));
    sh_ent.extend_from_slice(&brt_wide_str("RevOnly"));
    wb_bin.extend_from_slice(&brt_record(0x009C, &sh_ent));
    wb_bin.extend_from_slice(&brt_record(0x0090, &[]));
    wb_bin.extend_from_slice(&brt_record(0x0084, &[]));

    let mut sh_bin = brt_record(0x0081, &[]);
    sh_bin.extend_from_slice(&brt_record(0x0082, &[]));

    let cursor = Cursor::new(Vec::new());
    let mut zip = ZipWriter::new(cursor);
    let opts = SimpleFileOptions::default();
    zip.start_file("_rels/.rels", opts).unwrap();
    zip.write_all(br#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.bin"/></Relationships>"#).unwrap();
    zip.start_file("xl/_rels/workbook.bin.rels", opts).unwrap();
    zip.write_all(br#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.bin"/></Relationships>"#).unwrap();
    zip.start_file("xl/workbook.bin", opts).unwrap();
    zip.write_all(&wb_bin).unwrap();
    zip.start_file("xl/worksheets/sheet1.bin", opts).unwrap();
    zip.write_all(&sh_bin).unwrap();
    let xlsb_rev = zip.finish().unwrap().into_inner();

    let mut loaded12 = load_workbook_from_bytes_with_password(&xlsb_rev, None)
        .expect("BIFF12 rev-hash-only workbook must load cleanly");
    let wp = loaded12
        .workbook_protection()
        .expect("workbook protection record present");
    assert!(!wp.lock_structure);
    assert!(!wp.lock_windows);
    assert!(wp.revisions_password_verifier.is_some());
    let mut hist12 = hms_excel_core::commands::CommandHistory::new();
    hist12
        .execute(
            Box::new(hms_excel_core::commands::SheetMutCommand::add("CanAdd")),
            &mut loaded12,
        )
        .expect("structure must remain unlocked");
    assert!(loaded12.sheet("CanAdd").is_ok());
}

#[test]
fn test_write_xls_and_xlsb_full_roundtrip_and_large_sst_continue() {
    use hms_excel_core::biff::{write_xls_bytes, write_xlsb_bytes};
    use hms_excel_core::commands::{CommandHistory, MergeRangeCommand};
    use hms_excel_core::grid::{
        CellComment, CellHyperlink, CellStyle, DefinedName, FillPattern, Workbook,
    };

    let mut wb = Workbook::new();
    wb.add_sheet_direct("Data").unwrap();
    wb.set_tab_color("Sheet1", Some(0x2266AA)).unwrap();

    let mut hdr_style = CellStyle::default();
    hdr_style.font.bold = true;
    hdr_style.font.size = 13.0;
    hdr_style.font.color_rgb = Some(0xFFFFFF);
    hdr_style.fill.pattern = FillPattern::Solid;
    hdr_style.fill.fg_rgb = Some(0x1F4E78);
    hdr_style.num_format = "0.00".to_string();
    let hdr_sid = wb.styles_mut().intern(hdr_style);

    wb.set_defined_name_direct(DefinedName {
        name: "BonusRate".to_string(),
        scope: None,
        formula_or_ref: "=0.25".to_string(),
        comment: String::new(),
        hidden: false,
    })
    .unwrap();

    wb.set_cell_input("Sheet1", 0, 0, "Doanh thu tiếng Việt 🚀")
        .unwrap();
    wb.sheet_mut("Sheet1")
        .unwrap()
        .set_cell_style(c(0, 0), hdr_sid);
    wb.set_cell_input("Sheet1", 1, 0, "100").unwrap();
    wb.set_cell_input("Sheet1", 1, 1, "=A2*BonusRate+SUM(Data!A1:A2)")
        .unwrap();
    wb.set_cell_input("Sheet1", 2, 0, "=IFERROR(1/0, \"Safe\")")
        .unwrap();
    wb.set_cell_input("Sheet1", 2, 1, "TRUE").unwrap();
    wb.set_cell_input("Sheet1", 2, 2, "#N/A").unwrap();
    wb.set_cell_input("Data", 0, 0, "10").unwrap();
    wb.set_cell_input("Data", 1, 0, "15").unwrap();
    wb.sheet_mut("Sheet1")
        .unwrap()
        .set_freeze_panes(1, 1)
        .unwrap();
    let mut hist = CommandHistory::new();
    hist.execute(
        Box::new(MergeRangeCommand::merge("Sheet1", c(4, 0), c(4, 2))),
        &mut wb,
    )
    .unwrap();
    wb.set_cell_comment(
        "Sheet1",
        1,
        0,
        Some(CellComment {
            text: "Ghi chú kiểm tra".to_string(),
            author: Some("Idris".to_string()),
        }),
    )
    .unwrap();
    wb.set_cell_hyperlink(
        "Sheet1",
        0,
        0,
        Some(CellHyperlink {
            target: "https://example.org/report".to_string(),
            location: None,
            display: Some("Link".to_string()),
            tooltip: Some("Open link".to_string()),
        }),
    )
    .unwrap();

    // Force BIFF8 SST > 9,500 bytes across multiple CONTINUE (0x003C) records (both ASCII and UTF-16LE!)
    let mut big_strings = Vec::new();
    for i in 0..140u32 {
        let txt = if i % 2 == 0 {
            format!("ASCII_ENTRY_{i:03}_{}", "X".repeat(64))
        } else {
            format!("Mục_Unicode_{i:03}_{}", "ệ".repeat(48))
        };
        wb.set_cell_input("Data", 5 + i, 0, &txt).unwrap();
        big_strings.push(txt);
    }

    // 1. Native .xls (BIFF8) roundtrip
    let xls_bytes = write_xls_bytes(&wb, None).expect("write_xls_bytes");
    assert_eq!(sniff_container(&xls_bytes).unwrap(), ContainerFormat::Biff8);
    let rt8 =
        load_workbook_from_bytes_with_password(&xls_bytes, None).expect("reload written .xls");
    let s1_8 = rt8.sheet("Sheet1").unwrap();
    assert_eq!(
        rt8.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Text("Doanh thu tiếng Việt 🚀".to_string())
    );
    assert_eq!(
        rt8.get_cell_value("Sheet1", 1, 1).unwrap(),
        CellValue::Number(50.0)
    );
    assert_eq!(
        rt8.get_cell_value("Sheet1", 2, 0).unwrap(),
        CellValue::Text("Safe".to_string())
    );
    assert_eq!(
        rt8.get_cell_value("Sheet1", 2, 1).unwrap(),
        CellValue::Bool(true)
    );
    assert_eq!(
        rt8.get_cell_value("Sheet1", 2, 2).unwrap(),
        CellValue::Error(ExcelError::Na)
    );
    assert_eq!(s1_8.freeze_panes(), (1, 1));
    assert_eq!(s1_8.merged_ranges(), &[(c(4, 0), c(4, 2))]);
    assert_eq!(s1_8.tab_color_rgb(), Some(0x2266AA));
    assert_eq!(
        s1_8.get_comment(c(1, 0)).map(|cm| cm.text.as_str()),
        Some("Ghi chú kiểm tra")
    );
    assert_eq!(
        s1_8.get_hyperlink(c(0, 0)).map(|h| h.target.as_str()),
        Some("https://example.org/report")
    );
    let st8 = rt8.styles().get(s1_8.effective_style_id(c(0, 0)));
    assert!(st8.font.bold);
    assert_eq!(st8.num_format, "0.00");
    for (i, expected) in big_strings.iter().enumerate() {
        assert_eq!(
            rt8.get_cell_value("Data", 5 + i as u32, 0).unwrap(),
            CellValue::Text(expected.clone()),
            "BIFF8 SST CONTINUE mismatch at row {i}"
        );
    }

    // 2. Native .xlsb (BIFF12) roundtrip
    let xlsb_bytes = write_xlsb_bytes(&wb, None).expect("write_xlsb_bytes");
    assert_eq!(sniff_container(&xlsb_bytes).unwrap(), ContainerFormat::Xlsb);
    let rt12 =
        load_workbook_from_bytes_with_password(&xlsb_bytes, None).expect("reload written .xlsb");
    let s1_12 = rt12.sheet("Sheet1").unwrap();
    assert_eq!(
        rt12.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Text("Doanh thu tiếng Việt 🚀".to_string())
    );
    assert_eq!(
        rt12.get_cell_value("Sheet1", 1, 1).unwrap(),
        CellValue::Number(50.0)
    );
    assert_eq!(
        rt12.get_cell_value("Sheet1", 2, 0).unwrap(),
        CellValue::Text("Safe".to_string())
    );
    assert_eq!(s1_12.freeze_panes(), (1, 1));
    assert_eq!(s1_12.merged_ranges(), &[(c(4, 0), c(4, 2))]);
    assert_eq!(
        s1_12.get_comment(c(1, 0)).map(|cm| cm.text.as_str()),
        Some("Ghi chú kiểm tra")
    );
    let st12 = rt12.styles().get(s1_12.effective_style_id(c(0, 0)));
    assert!(st12.font.bold);
    assert_eq!(st12.fill.fg_rgb, Some(0x1F4E78));
    for (i, expected) in big_strings.iter().enumerate() {
        assert_eq!(
            rt12.get_cell_value("Data", 5 + i as u32, 0).unwrap(),
            CellValue::Text(expected.clone()),
            "BIFF12 SST mismatch at row {i}"
        );
    }
}

#[test]
fn test_write_encrypted_xls_rc4_and_xlsb_offcrypto() {
    use hms_excel_core::biff::{write_xls_bytes, write_xlsb_bytes};
    use hms_excel_core::grid::{GridError, Workbook};

    let mut wb = Workbook::new();
    wb.set_cell_input("Sheet1", 0, 0, "42").unwrap();
    wb.set_cell_input("Sheet1", 0, 1, "=A1*2").unwrap();

    let xls_enc = write_xls_bytes(&wb, Some("SecretXls1")).expect("write encrypted .xls");
    assert!(matches!(
        load_workbook_from_bytes_with_password(&xls_enc, None),
        Err(GridError::PasswordRequired)
    ));
    assert!(matches!(
        load_workbook_from_bytes_with_password(&xls_enc, Some("wrong")),
        Err(GridError::InvalidPassword)
    ));
    let rt8 = load_workbook_from_bytes_with_password(&xls_enc, Some("SecretXls1"))
        .expect("decrypt written RC4 .xls");
    assert_eq!(
        rt8.sheet("Sheet1").unwrap().get_value(c(0, 1)),
        CellValue::Number(84.0)
    );

    let xlsb_enc = write_xlsb_bytes(&wb, Some("SecretXlsb2")).expect("write encrypted .xlsb");
    assert_eq!(
        sniff_container(&xlsb_enc).unwrap(),
        ContainerFormat::OffCrypto
    );
    assert!(matches!(
        load_workbook_from_bytes_with_password(&xlsb_enc, Some("wrong")),
        Err(GridError::InvalidPassword)
    ));
    let rt12 = load_workbook_from_bytes_with_password(&xlsb_enc, Some("SecretXlsb2"))
        .expect("decrypt written OffCrypto .xlsb");
    assert_eq!(
        rt12.sheet("Sheet1").unwrap().get_value(c(0, 1)),
        CellValue::Number(84.0)
    );
}

#[test]
fn test_write_array_const_formulas_large_sst_extsst_and_xfext_palette_overflow() {
    use hms_excel_core::biff::{
        load_workbook_from_bytes_with_password, write_xls_bytes, write_xlsb_bytes,
    };
    use hms_excel_core::grid::{CellStyle, Workbook};

    let mut wb = Workbook::new();
    // 1. Array constant formula extra payload in both .xls and .xlsb
    wb.set_cell_input("Sheet1", 0, 0, "=SUM({1,2;3,4})")
        .unwrap();

    // 2. >60 distinct custom RGB colors forcing BIFF8 XFEXT (0x087D) palette overflow
    for idx in 0..64u32 {
        let rgb = 0x10_00_00 + (idx * 0x03_05_07) % 0xE0_FF_FF;
        let st_idx = wb.styles().len();
        let mut st = CellStyle::default();
        st.font.color_rgb = Some(rgb);
        let sid = wb.styles_mut().intern(st);
        wb.set_cell_input("Sheet1", 1 + idx, 0, &format!("Color{idx}_{st_idx}"))
            .unwrap();
        wb.sheet_mut("Sheet1")
            .unwrap()
            .set_cell_style(c(1 + idx, 0), sid);
    }

    // 3. >= 8,230 unique SST strings forcing EXTSST DsSt > 8 to stay <= 8224 bytes
    wb.add_sheet_direct("ManyStrings").unwrap();
    for idx in 0..8230u32 {
        wb.set_cell_input("ManyStrings", idx, 0, &format!("U_{idx:05}"))
            .unwrap();
    }

    let xls = write_xls_bytes(&wb, None).expect("write .xls with array extra, XFEXT, 8230 strings");
    let rt8 = load_workbook_from_bytes_with_password(&xls, None).expect("reload .xls");
    assert_eq!(
        rt8.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Number(10.0)
    );
    assert_eq!(
        rt8.sheet("Sheet1")
            .unwrap()
            .get_record(c(0, 0))
            .and_then(|r| r.formula.as_deref()),
        Some("=SUM({1,2;3,4})")
    );
    assert_eq!(
        rt8.get_cell_value("ManyStrings", 8229, 0).unwrap(),
        CellValue::Text("U_08229".to_string())
    );
    let sid63 = rt8.sheet("Sheet1").unwrap().effective_style_id(c(64, 0));
    let expected_rgb = 0x10_00_00 + 63 * 0x03_05_07;
    assert_eq!(rt8.styles().get(sid63).font.color_rgb, Some(expected_rgb));

    let xlsb = write_xlsb_bytes(&wb, None).expect("write .xlsb with array extra");
    let rt12 = load_workbook_from_bytes_with_password(&xlsb, None).expect("reload .xlsb");
    assert_eq!(
        rt12.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Number(10.0)
    );
    assert_eq!(
        rt12.sheet("Sheet1")
            .unwrap()
            .get_record(c(0, 0))
            .and_then(|r| r.formula.as_deref()),
        Some("=SUM({1,2;3,4})")
    );
}
