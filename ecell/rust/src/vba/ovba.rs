use std::collections::HashMap;
use std::io::{Cursor, Read};

use cfb::CompoundFile;
use encoding_rs::Encoding;

use crate::grid::GridError;

use super::{
    VbaModuleInfo, VbaModuleKind, VbaParamInfo, VbaProcedureKind, VbaProcedureSignature,
    VbaProjectInfo, VbaReferenceInfo,
};

const MAX_OVBA_DECOMPRESSED_BYTES: usize = 64 * 1024 * 1024;
const MAX_DIR_MODULES: usize = 4096;

/// Decompresses an MS-OVBA Section 2.4.1 `CompressedContainer` stream safely.
pub fn decompress_ovba_container(compressed: &[u8]) -> Result<Vec<u8>, GridError> {
    if compressed.is_empty() {
        return Err(GridError::VbaError(
            "empty MS-OVBA compressed container".to_string(),
        ));
    }
    if compressed[0] != 0x01 {
        return Err(GridError::VbaError(format!(
            "invalid MS-OVBA container signature 0x{:02X} (expected 0x01)",
            compressed[0]
        )));
    }

    let mut out: Vec<u8> = Vec::new();
    let mut pos: usize = 1;

    while pos < compressed.len() {
        if pos + 2 > compressed.len() {
            return Err(GridError::VbaError(
                "truncated MS-OVBA chunk header".to_string(),
            ));
        }
        let header = u16::from_le_bytes([compressed[pos], compressed[pos + 1]]);
        pos += 2;

        let sig_bits = (header >> 12) & 0x07;
        if sig_bits != 0b011 {
            return Err(GridError::VbaError(format!(
                "invalid MS-OVBA chunk signature bits 0b{:03b} in header 0x{:04X}",
                sig_bits, header
            )));
        }

        let is_compressed = (header & 0x8000) != 0;
        let size_field = (header & 0x0FFF) as usize;
        let data_len = size_field + 1;
        let chunk_end = pos
            .checked_add(data_len)
            .ok_or_else(|| GridError::VbaError("MS-OVBA chunk offset overflow".to_string()))?;
        if chunk_end > compressed.len() {
            return Err(GridError::VbaError(format!(
                "truncated MS-OVBA chunk: need {} bytes, only {} remain",
                data_len,
                compressed.len() - pos
            )));
        }

        if !is_compressed {
            if size_field != 0x0FFF {
                return Err(GridError::VbaError(format!(
                    "uncompressed MS-OVBA chunk must have size 0x0FFF (4096 bytes), got 0x{size_field:03X}"
                )));
            }
            if out.len().saturating_add(4096) > MAX_OVBA_DECOMPRESSED_BYTES {
                return Err(GridError::VbaError(
                    "MS-OVBA decompressed stream exceeds safety limit".to_string(),
                ));
            }
            out.extend_from_slice(&compressed[pos..chunk_end]);
            pos = chunk_end;
            continue;
        }

        let chunk_out_start = out.len();
        while pos < chunk_end {
            let flag_byte = compressed[pos];
            pos += 1;
            for bit in 0..8u8 {
                if pos >= chunk_end {
                    break;
                }
                if (flag_byte & (1 << bit)) == 0 {
                    if out.len() - chunk_out_start >= 4096 {
                        return Err(GridError::VbaError(
                            "MS-OVBA chunk output exceeded 4096 bytes".to_string(),
                        ));
                    }
                    if out.len() >= MAX_OVBA_DECOMPRESSED_BYTES {
                        return Err(GridError::VbaError(
                            "MS-OVBA decompressed stream exceeds safety limit".to_string(),
                        ));
                    }
                    out.push(compressed[pos]);
                    pos += 1;
                } else {
                    if pos + 2 > chunk_end {
                        return Err(GridError::VbaError(
                            "truncated MS-OVBA copy token".to_string(),
                        ));
                    }
                    let token = u16::from_le_bytes([compressed[pos], compressed[pos + 1]]);
                    pos += 2;

                    let diff = out.len() - chunk_out_start;
                    if diff == 0 {
                        return Err(GridError::VbaError(
                            "invalid MS-OVBA copy token at start of chunk".to_string(),
                        ));
                    }
                    let bit_count = (diff - 1).checked_ilog2().map_or(0, |k| k + 1).clamp(4, 12);
                    let length_mask = 0xFFFFu16 >> bit_count;
                    let offset_mask = !length_mask;

                    let length = ((token & length_mask) as usize) + 3;
                    let offset = (((token & offset_mask) >> (16 - bit_count)) as usize) + 1;

                    if offset > diff {
                        return Err(GridError::VbaError(format!(
                            "MS-OVBA copy token offset {offset} exceeds chunk offset {diff}"
                        )));
                    }
                    if diff + length > 4096 {
                        return Err(GridError::VbaError(
                            "MS-OVBA copy token exceeds 4096-byte chunk boundary".to_string(),
                        ));
                    }
                    if out.len().saturating_add(length) > MAX_OVBA_DECOMPRESSED_BYTES {
                        return Err(GridError::VbaError(
                            "MS-OVBA decompressed stream exceeds safety limit".to_string(),
                        ));
                    }
                    for _ in 0..length {
                        let b = out[out.len() - offset];
                        out.push(b);
                    }
                }
            }
        }
    }

    Ok(out)
}

/// Compresses `raw` bytes into an MS-OVBA Section 2.4.1 `CompressedContainer`.
pub fn compress_ovba_container(raw: &[u8]) -> Vec<u8> {
    let mut out = Vec::with_capacity(raw.len() + 16);
    out.push(0x01);

    let mut pos = 0usize;
    while pos < raw.len() {
        let mut chunk_len = (raw.len() - pos).min(4096);
        loop {
            let chunk = &raw[pos..pos + chunk_len];
            let compressed_payload = compress_chunk_tokens(chunk);
            if compressed_payload.len() < chunk.len()
                || (chunk_len < 4096 && compressed_payload.len() <= 4096)
            {
                let header: u16 = 0xB000 | ((compressed_payload.len() - 1) as u16);
                out.extend_from_slice(&header.to_le_bytes());
                out.extend_from_slice(&compressed_payload);
                pos += chunk_len;
                break;
            }
            if chunk_len == 4096 {
                // Uncompressed 4096-byte chunk per MS-OVBA 2.4.1.1.5
                let header: u16 = 0x3FFF;
                out.extend_from_slice(&header.to_le_bytes());
                out.extend_from_slice(chunk);
                pos += 4096;
                break;
            }
            // Split incompressible final tail safely below 4096 token-expansion limit
            chunk_len = (chunk_len / 2).max(1);
        }
    }
    out
}

fn compress_chunk_tokens(chunk: &[u8]) -> Vec<u8> {
    let mut payload = Vec::with_capacity(chunk.len() + chunk.len() / 8 + 8);
    let mut i = 0usize;
    while i < chunk.len() {
        let flag_idx = payload.len();
        payload.push(0);
        let mut flags = 0u8;
        for bit in 0..8u8 {
            if i >= chunk.len() {
                break;
            }
            if i == 0 {
                payload.push(chunk[i]);
                i += 1;
                continue;
            }
            let bit_count = (i - 1).checked_ilog2().map_or(0, |k| k + 1).clamp(4, 12);
            let length_mask = 0xFFFFu16 >> bit_count;
            let max_len = ((length_mask as usize) + 3).min(chunk.len() - i);

            let mut best_len = 0usize;
            let mut best_offset = 0usize;
            if max_len >= 3 {
                let mut offset = 1usize;
                while offset <= i {
                    let mut mlen = 0usize;
                    while mlen < max_len && chunk[i - offset + (mlen % offset)] == chunk[i + mlen] {
                        // Lookback supports RLE overlapping matches byte-by-byte
                        mlen += 1;
                    }
                    if mlen > best_len {
                        best_len = mlen;
                        best_offset = offset;
                        if best_len == max_len {
                            break;
                        }
                    }
                    offset += 1;
                }
            }

            if best_len >= 3 {
                flags |= 1 << bit;
                let off_bits = ((best_offset - 1) as u16) << (16 - bit_count);
                let len_bits = (best_len - 3) as u16;
                let token = off_bits | len_bits;
                payload.extend_from_slice(&token.to_le_bytes());
                i += best_len;
            } else {
                payload.push(chunk[i]);
                i += 1;
            }
        }
        payload[flag_idx] = flags;
    }
    payload
}

struct ByteCursor<'a> {
    data: &'a [u8],
    pos: usize,
}

impl<'a> ByteCursor<'a> {
    fn new(data: &'a [u8]) -> Self {
        Self { data, pos: 0 }
    }

    fn remaining(&self) -> usize {
        self.data.len().saturating_sub(self.pos)
    }

    fn read_u16(&mut self) -> Result<u16, GridError> {
        if self.remaining() < 2 {
            return Err(GridError::VbaError(
                "unexpected EOF reading u16 in VBA/dir".into(),
            ));
        }
        let v = u16::from_le_bytes([self.data[self.pos], self.data[self.pos + 1]]);
        self.pos += 2;
        Ok(v)
    }

    fn peek_u16(&self) -> Option<u16> {
        if self.remaining() < 2 {
            None
        } else {
            Some(u16::from_le_bytes([
                self.data[self.pos],
                self.data[self.pos + 1],
            ]))
        }
    }

    fn read_u32(&mut self) -> Result<u32, GridError> {
        if self.remaining() < 4 {
            return Err(GridError::VbaError(
                "unexpected EOF reading u32 in VBA/dir".into(),
            ));
        }
        let v = u32::from_le_bytes([
            self.data[self.pos],
            self.data[self.pos + 1],
            self.data[self.pos + 2],
            self.data[self.pos + 3],
        ]);
        self.pos += 4;
        Ok(v)
    }

    fn read_bytes(&mut self, len: usize) -> Result<&'a [u8], GridError> {
        let end = self
            .pos
            .checked_add(len)
            .ok_or_else(|| GridError::VbaError("length overflow in VBA/dir".into()))?;
        if end > self.data.len() {
            return Err(GridError::VbaError(format!(
                "unexpected EOF in VBA/dir: needed {len} bytes, {} remaining",
                self.remaining()
            )));
        }
        let slice = &self.data[self.pos..end];
        self.pos = end;
        Ok(slice)
    }

    fn skip(&mut self, len: usize) -> Result<(), GridError> {
        let _ = self.read_bytes(len)?;
        Ok(())
    }
}

/// Decodes MBCS bytes using Windows codepage (`1252`, `1258`, `65001`, etc.) with clean UTF-8 fallback.
pub fn decode_codepage_bytes(bytes: &[u8], codepage: u16) -> String {
    if bytes.is_empty() {
        return String::new();
    }
    if codepage == 65001 {
        return String::from_utf8_lossy(bytes).into_owned();
    }
    let label = match codepage {
        1250 => "windows-1250",
        1251 => "windows-1251",
        1252 => "windows-1252",
        1253 => "windows-1253",
        1254 => "windows-1254",
        1255 => "windows-1255",
        1256 => "windows-1256",
        1257 => "windows-1257",
        1258 => "windows-1258",
        874 => "windows-874",
        932 => "shift_jis",
        936 => "gbk",
        949 => "euc-kr",
        950 => "big5",
        28591 => "iso-8859-1",
        _ => "windows-1252",
    };
    if let Some(enc) = Encoding::for_label(label.as_bytes()) {
        let (cow, _, _) = enc.decode(bytes);
        cow.into_owned()
    } else if let Ok(s) = std::str::from_utf8(bytes) {
        s.to_owned()
    } else {
        let (cow, _, _) = encoding_rs::WINDOWS_1252.decode(bytes);
        cow.into_owned()
    }
}

fn decode_utf16_le_bytes(bytes: &[u8]) -> String {
    let mut u16s = Vec::with_capacity(bytes.len() / 2);
    for pair in bytes.as_chunks::<2>().0 {
        u16s.push(u16::from_le_bytes(*pair));
    }
    while u16s.last() == Some(&0) {
        u16s.pop();
    }
    String::from_utf16_lossy(&u16s)
}

fn read_sized_mbcs(cur: &mut ByteCursor<'_>, codepage: u16) -> Result<String, GridError> {
    let sz = cur.read_u32()? as usize;
    let raw = cur.read_bytes(sz)?;
    Ok(decode_codepage_bytes(raw, codepage))
}

fn read_sized_utf16(cur: &mut ByteCursor<'_>) -> Result<String, GridError> {
    let sz = cur.read_u32()? as usize;
    let raw = cur.read_bytes(sz)?;
    Ok(decode_utf16_le_bytes(raw))
}

fn read_dual_mbcs_unicode(
    cur: &mut ByteCursor<'_>,
    expected_reserved: u16,
    codepage: u16,
) -> Result<String, GridError> {
    let mbcs = read_sized_mbcs(cur, codepage)?;
    if cur.peek_u16() == Some(expected_reserved) {
        let _ = cur.read_u16()?;
        let uni = read_sized_utf16(cur)?;
        if !uni.is_empty() {
            return Ok(uni);
        }
    }
    Ok(mbcs)
}

fn open_cfb_stream_ci(comp: &mut CompoundFile<Cursor<&[u8]>>, target: &str) -> Option<Vec<u8>> {
    let slash = format!("/{target}");
    let direct_path = if comp.exists(target) {
        Some(target.to_string())
    } else if comp.exists(&slash) {
        Some(slash)
    } else {
        let want = target.trim_start_matches('/');
        let mut matched = None;
        for entry in comp.walk() {
            if entry.is_stream() {
                let p = entry.path().to_string_lossy().replace('\\', "/");
                let norm = p.trim_start_matches('/');
                if norm.eq_ignore_ascii_case(want) {
                    matched = Some(p);
                    break;
                }
            }
        }
        matched
    }?;
    let mut stream = comp.open_stream(&direct_path).ok()?;
    let mut buf = Vec::new();
    stream.read_to_end(&mut buf).ok()?;
    Some(buf)
}

fn parse_project_stream_kinds(raw: &[u8], codepage: u16) -> HashMap<String, VbaModuleKind> {
    let text = decode_codepage_bytes(raw, codepage);
    let mut map = HashMap::new();
    for line in text.lines() {
        let trimmed = line.trim();
        let Some((key, val)) = trimmed.split_once('=') else {
            continue;
        };
        let key_low = key.trim().to_ascii_lowercase();
        let mod_name = val
            .split('/')
            .next()
            .unwrap_or("")
            .trim()
            .trim_matches('"')
            .to_ascii_lowercase();
        if mod_name.is_empty() {
            continue;
        }
        match key_low.as_str() {
            "module" => {
                map.insert(mod_name, VbaModuleKind::Standard);
            }
            "class" => {
                map.insert(mod_name, VbaModuleKind::Class);
            }
            "baseclass" => {
                map.insert(mod_name, VbaModuleKind::UserForm);
            }
            "document" => {
                map.insert(mod_name, VbaModuleKind::Document);
            }
            _ => {}
        }
    }
    map
}

#[derive(Default)]
struct RawDirModule {
    name: String,
    stream_name: String,
    text_offset: u32,
    is_procedural: bool,
}

struct ParsedDirStream {
    sys_kind: u32,
    lcid: u32,
    codepage: u16,
    project_name: String,
    doc_string: String,
    references: Vec<VbaReferenceInfo>,
    modules: Vec<RawDirModule>,
}

fn parse_dir_stream(dir_bytes: &[u8]) -> Result<ParsedDirStream, GridError> {
    let mut cur = ByteCursor::new(dir_bytes);
    let mut sys_kind = 0u32;
    let mut lcid = 0x0409u32;
    let mut codepage = 1252u16;
    let mut project_name = String::new();
    let mut doc_string = String::new();
    let mut references = Vec::new();
    let mut modules = Vec::new();

    let mut pending_ref_name: Option<String> = None;

    while cur.remaining() > 0 {
        let rec_id = cur.read_u16()?;
        match rec_id {
            0x0001 => {
                // PROJECTSYSKIND
                let sz = cur.read_u32()? as usize;
                if sz != 4 {
                    return Err(GridError::VbaError(format!(
                        "invalid PROJECTSYSKIND size {sz}"
                    )));
                }
                sys_kind = cur.read_u32()?;
            }
            0x004A => {
                // PROJECTCOMPATVERSION (Office 2010+)
                let sz = cur.read_u32()? as usize;
                cur.skip(sz)?;
            }
            0x0002 => {
                // PROJECTLCID
                let sz = cur.read_u32()? as usize;
                if sz != 4 {
                    return Err(GridError::VbaError(format!(
                        "invalid PROJECTLCID size {sz}"
                    )));
                }
                lcid = cur.read_u32()?;
            }
            0x0014 | 0x0007 | 0x0008 => {
                // PROJECTLCIDINVOKE / PROJECTHELPCONTEXT / PROJECTLIBFLAGS
                let sz = cur.read_u32()? as usize;
                cur.skip(sz)?;
            }
            0x0003 => {
                // PROJECTCODEPAGE
                let sz = cur.read_u32()? as usize;
                if sz != 2 {
                    return Err(GridError::VbaError(format!(
                        "invalid PROJECTCODEPAGE size {sz}"
                    )));
                }
                codepage = cur.read_u16()?;
            }
            0x0004 => {
                // PROJECTNAME
                project_name = read_sized_mbcs(&mut cur, codepage)?;
            }
            0x0005 => {
                // PROJECTDOCSTRING
                doc_string = read_dual_mbcs_unicode(&mut cur, 0x0040, codepage)?;
            }
            0x0006 => {
                // PROJECTHELPFILEPATH
                let _ = read_dual_mbcs_unicode(&mut cur, 0x003D, codepage)?;
            }
            0x0009 => {
                // PROJECTVERSION: Reserved(u32=4) + Major(u32) + Minor(u16)
                let _reserved = cur.read_u32()?;
                let _major = cur.read_u32()?;
                let _minor = cur.read_u16()?;
            }
            0x000C => {
                // PROJECTCONSTANTS
                let _ = read_dual_mbcs_unicode(&mut cur, 0x003C, codepage)?;
            }
            0x0016 => {
                // REFERENCENAME
                pending_ref_name = Some(read_dual_mbcs_unicode(&mut cur, 0x003E, codepage)?);
            }
            0x0033 => {
                // REFERENCEORIGINAL (precedes REFERENCECONTROL)
                let _ = read_sized_mbcs(&mut cur, codepage)?;
            }
            0x002F => {
                // REFERENCECONTROL
                let _size_twiddled = cur.read_u32()?;
                let libid = read_sized_mbcs(&mut cur, codepage)?;
                let _res1 = cur.read_u32()?;
                let _res2 = cur.read_u16()?;
                if cur.peek_u16() == Some(0x0016) {
                    let _id = cur.read_u16()?;
                    let ext_name = read_dual_mbcs_unicode(&mut cur, 0x003E, codepage)?;
                    if pending_ref_name.is_none() {
                        pending_ref_name = Some(ext_name);
                    }
                }
                if cur.peek_u16() == Some(0x0030) {
                    let _res3 = cur.read_u16()?;
                    let _sz_ext = cur.read_u32()?;
                    let ext_lib = read_sized_mbcs(&mut cur, codepage)?;
                    let _res4 = cur.read_u32()?;
                    let _res5 = cur.read_u16()?;
                    cur.skip(16)?; // OriginalTypeLib GUID
                    let _cookie = cur.read_u32()?;
                    references.push(VbaReferenceInfo {
                        name: pending_ref_name.take().unwrap_or_default(),
                        libid: if ext_lib.is_empty() { libid } else { ext_lib },
                    });
                } else {
                    references.push(VbaReferenceInfo {
                        name: pending_ref_name.take().unwrap_or_default(),
                        libid,
                    });
                }
            }
            0x000D => {
                // REFERENCEREGISTERED
                let _size = cur.read_u32()?;
                let libid = read_sized_mbcs(&mut cur, codepage)?;
                let _res1 = cur.read_u32()?;
                let _res2 = cur.read_u16()?;
                references.push(VbaReferenceInfo {
                    name: pending_ref_name.take().unwrap_or_default(),
                    libid,
                });
            }
            0x000E => {
                // REFERENCEPROJECT
                let _size = cur.read_u32()?;
                let lib_abs = read_sized_mbcs(&mut cur, codepage)?;
                let _lib_rel = read_sized_mbcs(&mut cur, codepage)?;
                let _major = cur.read_u32()?;
                let _minor = cur.read_u16()?;
                references.push(VbaReferenceInfo {
                    name: pending_ref_name.take().unwrap_or_default(),
                    libid: lib_abs,
                });
            }
            0x000F => {
                // PROJECTMODULES
                let sz = cur.read_u32()? as usize;
                if sz != 2 {
                    return Err(GridError::VbaError(format!(
                        "invalid PROJECTMODULES size {sz}"
                    )));
                }
                let count = (cur.read_u16()? as usize).min(MAX_DIR_MODULES);
                if cur.peek_u16() == Some(0x0013) {
                    let _ = cur.read_u16()?;
                    let csz = cur.read_u32()? as usize;
                    cur.skip(csz)?;
                }
                modules.reserve(count);
                for _ in 0..count {
                    let mod_rec = parse_dir_module(&mut cur, codepage)?;
                    modules.push(mod_rec);
                }
            }
            0x0010 => {
                // Project Terminator
                let _ = cur.read_u32()?;
                break;
            }
            other => {
                // Unknown record: check standard Size(u32)+Bytes(Size) layout gracefully
                if cur.remaining() >= 4 {
                    let sz = cur.read_u32()? as usize;
                    if sz <= cur.remaining() {
                        cur.skip(sz)?;
                    } else {
                        return Err(GridError::VbaError(format!(
                            "unrecognized VBA/dir record 0x{other:04X} with out-of-bounds size {sz}"
                        )));
                    }
                } else {
                    return Err(GridError::VbaError(format!(
                        "truncated VBA/dir record 0x{other:04X}"
                    )));
                }
            }
        }
    }

    Ok(ParsedDirStream {
        sys_kind,
        lcid,
        codepage,
        project_name,
        doc_string,
        references,
        modules,
    })
}

fn parse_dir_module(cur: &mut ByteCursor<'_>, codepage: u16) -> Result<RawDirModule, GridError> {
    let mut rec = RawDirModule::default();
    while cur.remaining() > 0 {
        let id = cur.read_u16()?;
        match id {
            0x0019 => {
                rec.name = read_sized_mbcs(cur, codepage)?;
            }
            0x0047 => {
                let uni = read_sized_utf16(cur)?;
                if !uni.is_empty() {
                    rec.name = uni;
                }
            }
            0x001A => {
                rec.stream_name = read_dual_mbcs_unicode(cur, 0x0032, codepage)?;
            }
            0x001C => {
                let _ = read_dual_mbcs_unicode(cur, 0x0048, codepage)?;
            }
            0x0031 => {
                let sz = cur.read_u32()? as usize;
                if sz != 4 {
                    return Err(GridError::VbaError(format!(
                        "invalid MODULEOFFSET size {sz}"
                    )));
                }
                rec.text_offset = cur.read_u32()?;
            }
            0x001E | 0x002C => {
                let sz = cur.read_u32()? as usize;
                cur.skip(sz)?;
            }
            0x0021 => {
                let _ = cur.read_u32()?;
                rec.is_procedural = true;
            }
            0x0022 => {
                let _ = cur.read_u32()?;
                rec.is_procedural = false;
            }
            0x0025 | 0x0028 => {
                let _ = cur.read_u32()?;
            }
            0x002B => {
                let _ = cur.read_u32()?;
                break;
            }
            0x0010 => {
                // Early terminator fallback
                let _ = cur.read_u32()?;
                break;
            }
            other => {
                let sz = cur.read_u32()? as usize;
                if sz <= cur.remaining() {
                    cur.skip(sz)?;
                } else {
                    return Err(GridError::VbaError(format!(
                        "unexpected module record 0x{other:04X} in VBA/dir"
                    )));
                }
            }
        }
    }
    if rec.stream_name.is_empty() {
        rec.stream_name = rec.name.clone();
    }
    Ok(rec)
}

/// Parses an OLE2 CFBF `xl/vbaProject.bin` buffer into structured project metadata and source modules.
pub fn parse_vba_project_bin(bytes: &[u8]) -> Result<VbaProjectInfo, GridError> {
    if bytes.len() < 8 {
        return Err(GridError::VbaError(
            "vbaProject.bin buffer too short".to_string(),
        ));
    }
    let mut comp = CompoundFile::open(Cursor::new(bytes))
        .map_err(|e| GridError::VbaError(format!("invalid OLE2 CFBF vbaProject.bin: {e}")))?;

    let dir_raw = open_cfb_stream_ci(&mut comp, "VBA/dir")
        .ok_or_else(|| GridError::VbaError("missing 'VBA/dir' stream in vbaProject.bin".into()))?;
    let dir_decompressed = decompress_ovba_container(&dir_raw)?;
    let parsed_dir = parse_dir_stream(&dir_decompressed)?;

    let project_kinds = open_cfb_stream_ci(&mut comp, "PROJECT")
        .map(|raw| parse_project_stream_kinds(&raw, parsed_dir.codepage))
        .unwrap_or_default();

    let mut form_storages: std::collections::HashSet<String> = std::collections::HashSet::new();
    for entry in comp.walk() {
        let p = entry.path().to_string_lossy().replace('\\', "/");
        let norm = p.trim_start_matches('/');
        if norm.to_ascii_lowercase().ends_with("/\x03vbframe")
            || norm.to_ascii_lowercase().ends_with("/f")
        {
            if let Some(parent) = norm.split('/').next() {
                form_storages.insert(parent.to_ascii_lowercase());
            }
        }
    }

    let mut modules = Vec::with_capacity(parsed_dir.modules.len());
    for raw_mod in parsed_dir.modules {
        let stream_path = format!("VBA/{}", raw_mod.stream_name);
        let stream_bytes = open_cfb_stream_ci(&mut comp, &stream_path).ok_or_else(|| {
            GridError::VbaError(format!(
                "missing VBA module stream '{stream_path}' referenced by VBA/dir"
            ))
        })?;
        let offset = raw_mod.text_offset as usize;
        if offset > stream_bytes.len() {
            return Err(GridError::VbaError(format!(
                "module '{}' TextOffset {} exceeds stream length {}",
                raw_mod.name,
                offset,
                stream_bytes.len()
            )));
        }
        let decompressed_src = decompress_ovba_container(&stream_bytes[offset..])?;
        let raw_source = decode_codepage_bytes(&decompressed_src, parsed_dir.codepage);
        let (attributes, source) = separate_vb_attributes(&raw_source);
        let kind = classify_module_kind(&raw_mod, &attributes, &project_kinds, &form_storages);
        let procedures = extract_vba_procedures(&source);
        let userform_spec = if kind == VbaModuleKind::UserForm {
            let vbframe_path = format!("{}/\x03VBFrame", raw_mod.name);
            let frame_text = open_cfb_stream_ci(&mut comp, &vbframe_path)
                .map(|b| decode_codepage_bytes(&b, parsed_dir.codepage));
            frame_text
                .as_deref()
                .and_then(|t| super::split_userform_designer_and_code(&raw_mod.name, t).0)
                .or_else(|| {
                    Some(super::VbaUserFormSpec {
                        name: raw_mod.name.clone(),
                        caption: raw_mod.name.clone(),
                        width: 340,
                        height: 220,
                        controls: Vec::new(),
                    })
                })
        } else {
            None
        };
        modules.push(VbaModuleInfo {
            name: raw_mod.name,
            stream_name: raw_mod.stream_name,
            kind,
            text_offset: raw_mod.text_offset,
            source,
            raw_source,
            attributes,
            procedures,
            userform_spec,
            user_edited: false,
        });
    }

    Ok(VbaProjectInfo {
        project_name: parsed_dir.project_name,
        sys_kind: parsed_dir.sys_kind,
        lcid: parsed_dir.lcid,
        codepage: parsed_dir.codepage,
        doc_string: parsed_dir.doc_string,
        references: parsed_dir.references,
        modules,
        removed_modules: Vec::new(),
        parse_error: None,
    })
}

fn classify_module_kind(
    raw_mod: &RawDirModule,
    attributes: &[(String, String)],
    project_kinds: &HashMap<String, VbaModuleKind>,
    form_storages: &std::collections::HashSet<String>,
) -> VbaModuleKind {
    if let Some(&k) = project_kinds.get(&raw_mod.name.to_ascii_lowercase()) {
        return k;
    }
    if form_storages.contains(&raw_mod.name.to_ascii_lowercase()) {
        return VbaModuleKind::UserForm;
    }
    if raw_mod.is_procedural {
        return VbaModuleKind::Standard;
    }
    let has_predeclared = attributes
        .iter()
        .any(|(k, v)| k.eq_ignore_ascii_case("VB_PredeclaredId") && v.eq_ignore_ascii_case("True"));
    let has_exposed = attributes
        .iter()
        .any(|(k, v)| k.eq_ignore_ascii_case("VB_Exposed") && v.eq_ignore_ascii_case("True"));
    let base_val = attributes
        .iter()
        .find(|(k, _)| k.eq_ignore_ascii_case("VB_Base"))
        .map(|(_, v)| v.as_str())
        .unwrap_or("");
    if base_val.contains("0{00020820-")
        || base_val.contains("0{00020819-")
        || (has_predeclared && has_exposed)
    {
        return VbaModuleKind::Document;
    }
    if has_predeclared && !has_exposed {
        return VbaModuleKind::UserForm;
    }
    VbaModuleKind::Class
}

/// Separates `Attribute VB_*` lines from clean VBA module source text.
pub fn separate_vb_attributes(raw: &str) -> (Vec<(String, String)>, String) {
    let mut attributes = Vec::new();
    let mut clean_lines = Vec::new();
    let normalized = raw.replace("\r\n", "\n").replace('\r', "\n");
    for line in normalized.lines() {
        let trimmed = line.trim();
        if let Some(rest) = strip_ascii_prefix_ci(trimmed, "Attribute ") {
            if let Some((k, v)) = rest.split_once('=') {
                let key = k.trim().to_string();
                let val = v.trim().trim_matches('"').to_string();
                attributes.push((key, val));
                continue;
            }
        }
        clean_lines.push(line);
    }
    let mut clean = clean_lines.join("\n");
    if normalized.ends_with('\n') && !clean.is_empty() {
        clean.push('\n');
    }
    (attributes, clean)
}

fn strip_ascii_prefix_ci<'a>(s: &'a str, prefix: &str) -> Option<&'a str> {
    let head = s.get(..prefix.len())?;
    if head.eq_ignore_ascii_case(prefix) {
        Some(&s[prefix.len()..])
    } else {
        None
    }
}

/// Joins `_` VBA line continuations outside string literals and comments into `(start_line_1based, logical_line)`.
pub(crate) fn join_vba_line_continuations_with_lines(source: &str) -> Vec<(u32, String)> {
    let norm = source.replace("\r\n", "\n").replace('\r', "\n");
    let raw_lines: Vec<&str> = norm.lines().collect();
    let mut out = Vec::with_capacity(raw_lines.len());
    let mut acc = String::new();
    let mut acc_start_line: u32 = 1;

    for (idx, line) in raw_lines.iter().enumerate() {
        let lineno = (idx + 1) as u32;
        let code_part = strip_trailing_comment_preservative(line);
        let trimmed_end = code_part.trim_end();
        let has_cont = trimmed_end.ends_with('_')
            && trimmed_end
                .strip_suffix('_')
                .is_some_and(|before| before.is_empty() || before.ends_with(char::is_whitespace));

        if acc.is_empty() {
            if has_cont {
                acc_start_line = lineno;
                let without = trimmed_end[..trimmed_end.len() - 1].trim_end();
                acc.push_str(without);
                acc.push(' ');
            } else {
                out.push((lineno, (*line).to_string()));
            }
        } else if has_cont {
            let without = trimmed_end[..trimmed_end.len() - 1].trim();
            acc.push_str(without);
            acc.push(' ');
        } else {
            acc.push_str(line.trim_start());
            out.push((acc_start_line, std::mem::take(&mut acc)));
        }
    }
    if !acc.is_empty() {
        out.push((acc_start_line, acc));
    }
    out
}

/// Joins `_` VBA line continuations outside string literals and comments into logical lines.
pub(crate) fn join_vba_line_continuations(source: &str) -> Vec<String> {
    join_vba_line_continuations_with_lines(source)
        .into_iter()
        .map(|(_, line)| line)
        .collect()
}

fn strip_trailing_comment_preservative(line: &str) -> &str {
    let bytes = line.as_bytes();
    let mut in_str = false;
    let mut i = 0usize;
    while i < bytes.len() {
        if bytes[i] == b'"' {
            if in_str && i + 1 < bytes.len() && bytes[i + 1] == b'"' {
                i += 2;
                continue;
            }
            in_str = !in_str;
        } else if !in_str && bytes[i] == b'\'' {
            return &line[..i];
        }
        i += 1;
    }
    line
}

/// Extracts `Sub`, `Function`, and `Property` signatures from clean VBA source code.
pub fn extract_vba_procedures(source: &str) -> Vec<VbaProcedureSignature> {
    let mut procs = Vec::new();
    for line in join_vba_line_continuations(source) {
        let code = strip_trailing_comment_preservative(&line).trim();
        if code.is_empty() {
            continue;
        }
        if let Some(sig) = try_parse_procedure_header(code) {
            procs.push(sig);
        }
    }
    procs
}

fn consume_word_ci<'a>(s: &'a str, kw: &str) -> Option<&'a str> {
    let head = s.get(..kw.len())?;
    if !head.eq_ignore_ascii_case(kw) {
        return None;
    }
    let rest = &s[kw.len()..];
    if rest.is_empty()
        || rest
            .chars()
            .next()
            .is_some_and(|c| c.is_whitespace() || c == '(')
    {
        Some(rest.trim_start())
    } else {
        None
    }
}

pub(crate) fn try_parse_procedure_header(line: &str) -> Option<VbaProcedureSignature> {
    let mut s = line.trim();
    let mut is_public = true;
    loop {
        if let Some(r) = consume_word_ci(s, "Public") {
            is_public = true;
            s = r;
        } else if let Some(r) = consume_word_ci(s, "Private") {
            is_public = false;
            s = r;
        } else if let Some(r) = consume_word_ci(s, "Friend") {
            is_public = false;
            s = r;
        } else if let Some(r) = consume_word_ci(s, "Static") {
            s = r;
        } else {
            break;
        }
    }

    // Reject `Declare Function` / `End Function` / `Exit Function`
    let (kind, after_kw) = if let Some(r) = consume_word_ci(s, "Function") {
        (VbaProcedureKind::Function, r)
    } else if let Some(r) = consume_word_ci(s, "Sub") {
        (VbaProcedureKind::Sub, r)
    } else {
        let r = consume_word_ci(s, "Property")?;
        if let Some(r2) = consume_word_ci(r, "Get") {
            (VbaProcedureKind::PropertyGet, r2)
        } else if let Some(r2) = consume_word_ci(r, "Let") {
            (VbaProcedureKind::PropertyLet, r2)
        } else {
            let r2 = consume_word_ci(r, "Set")?;
            (VbaProcedureKind::PropertySet, r2)
        }
    };

    let open_idx = after_kw.find('(')?;
    let raw_name = after_kw[..open_idx].trim();
    if raw_name.is_empty()
        || !raw_name.chars().all(|c| {
            c.is_alphanumeric() || c == '_' || matches!(c, '%' | '&' | '#' | '!' | '$' | '@')
        })
    {
        return None;
    }

    let after_open = &after_kw[open_idx + 1..];
    let close_idx = find_matching_paren(after_open)?;
    let params_str = &after_open[..close_idx];
    let tail = after_open[close_idx + 1..].trim();

    let return_type = if let Some(r) = consume_word_ci(tail, "As") {
        let rt = r.split(':').next().unwrap_or("").trim();
        if rt.is_empty() {
            None
        } else {
            Some(rt.to_string())
        }
    } else {
        None
    };

    let params = parse_vba_param_list(params_str);
    Some(VbaProcedureSignature {
        name: raw_name.to_string(),
        kind,
        is_public,
        params,
        return_type,
    })
}

fn find_matching_paren(s: &str) -> Option<usize> {
    let mut depth = 1usize;
    let mut in_str = false;
    let bytes = s.as_bytes();
    let mut i = 0usize;
    while i < bytes.len() {
        let b = bytes[i];
        if b == b'"' {
            if in_str && i + 1 < bytes.len() && bytes[i + 1] == b'"' {
                i += 2;
                continue;
            }
            in_str = !in_str;
        } else if !in_str {
            if b == b'(' {
                depth += 1;
            } else if b == b')' {
                depth -= 1;
                if depth == 0 {
                    return Some(i);
                }
            }
        }
        i += 1;
    }
    None
}

fn split_top_level_commas(s: &str) -> Vec<&str> {
    let mut out = Vec::new();
    let mut depth = 0usize;
    let mut in_str = false;
    let mut start = 0usize;
    let bytes = s.as_bytes();
    let mut i = 0usize;
    while i < bytes.len() {
        let b = bytes[i];
        if b == b'"' {
            if in_str && i + 1 < bytes.len() && bytes[i + 1] == b'"' {
                i += 2;
                continue;
            }
            in_str = !in_str;
        } else if !in_str {
            match b {
                b'(' => depth += 1,
                b')' => depth = depth.saturating_sub(1),
                b',' if depth == 0 => {
                    out.push(s[start..i].trim());
                    start = i + 1;
                }
                _ => {}
            }
        }
        i += 1;
    }
    let tail = s[start..].trim();
    if !tail.is_empty() || !out.is_empty() {
        out.push(tail);
    }
    out
}

fn parse_vba_param_list(raw: &str) -> Vec<VbaParamInfo> {
    if raw.trim().is_empty() {
        return Vec::new();
    }
    split_top_level_commas(raw)
        .into_iter()
        .filter(|part| !part.is_empty())
        .map(parse_single_vba_param)
        .collect()
}

fn parse_single_vba_param(part: &str) -> VbaParamInfo {
    let (head_part, default_value) = match split_top_level_eq(part) {
        Some((lhs, rhs)) => (lhs.trim(), Some(rhs.trim().to_string())),
        None => (part.trim(), None),
    };
    let mut s = head_part;
    let mut optional = false;
    let mut by_val = false;
    let mut by_ref = false;
    let mut param_array = false;

    loop {
        if let Some(r) = consume_word_ci(s, "Optional") {
            optional = true;
            s = r;
        } else if let Some(r) = consume_word_ci(s, "ByVal") {
            by_val = true;
            s = r;
        } else if let Some(r) = consume_word_ci(s, "ByRef") {
            by_ref = true;
            s = r;
        } else if let Some(r) = consume_word_ci(s, "ParamArray") {
            param_array = true;
            s = r;
        } else {
            break;
        }
    }
    if !by_val && !by_ref {
        by_ref = true;
    }

    let (name_raw, type_name) = if let Some(idx) = find_kw_as(s) {
        (
            s[..idx].trim(),
            Some(s[idx + 2..].trim().to_string()).filter(|t| !t.is_empty()),
        )
    } else {
        (s.trim(), None)
    };
    let name = name_raw.trim_end_matches("()").trim().to_string();

    VbaParamInfo {
        name,
        by_val,
        by_ref,
        optional,
        param_array,
        type_name,
        default_value,
    }
}

fn split_top_level_eq(s: &str) -> Option<(&str, &str)> {
    let mut depth = 0usize;
    let mut in_str = false;
    let bytes = s.as_bytes();
    let mut i = 0usize;
    while i < bytes.len() {
        let b = bytes[i];
        if b == b'"' {
            if in_str && i + 1 < bytes.len() && bytes[i + 1] == b'"' {
                i += 2;
                continue;
            }
            in_str = !in_str;
        } else if !in_str {
            match b {
                b'(' => depth += 1,
                b')' => depth = depth.saturating_sub(1),
                b'=' if depth == 0 => return Some((&s[..i], &s[i + 1..])),
                _ => {}
            }
        }
        i += 1;
    }
    None
}

fn find_kw_as(s: &str) -> Option<usize> {
    let bytes = s.as_bytes();
    let mut depth = 0usize;
    let mut i = 0usize;
    while i + 2 < bytes.len() {
        match bytes[i] {
            b'(' => depth += 1,
            b')' => depth = depth.saturating_sub(1),
            _ if depth == 0
                && bytes[i].is_ascii_whitespace()
                && bytes[i + 1..i + 3].eq_ignore_ascii_case(b"as")
                && (i + 3 == bytes.len() || bytes[i + 3].is_ascii_whitespace()) =>
            {
                return Some(i + 1);
            }
            _ => {}
        }
        i += 1;
    }
    None
}
