use std::io::{Cursor, Read, Write};

use aes::cipher::{
    block_padding::NoPadding, BlockDecrypt, BlockDecryptMut, BlockEncryptMut, KeyInit, KeyIvInit,
};
use aes::{Aes128, Aes192, Aes256};
use base64::{engine::general_purpose::STANDARD as B64, Engine as _};
use byteorder::{LittleEndian, ReadBytesExt, WriteBytesExt};
use digest::Digest;
use hmac::{Hmac, Mac};
use quick_xml::events::Event;
use sha1::Sha1;
use sha2::{Sha256, Sha384, Sha512};
use zeroize::Zeroizing;

use crate::grid::GridError;
use crate::ooxml::{for_each_xml_event, get_attr, get_attr_u32};

const OLE2_MAGIC: [u8; 8] = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];
const AGILE_SEGMENT_BYTES: usize = 4096;
const STANDARD_SPIN_COUNT: u32 = 50_000;
const AGILE_DEFAULT_SPIN_COUNT: u32 = 100_000;
const MAX_AGILE_SPIN_COUNT: u32 = 10_000_000;

const BLOCK_KEY_VERIFIER_HASH_INPUT: [u8; 8] = [0xFE, 0xA7, 0xD2, 0x76, 0x3B, 0x4B, 0x9E, 0x79];
const BLOCK_KEY_VERIFIER_HASH_VALUE: [u8; 8] = [0xD7, 0xAA, 0x0F, 0x6D, 0x30, 0x61, 0x34, 0x4E];
const BLOCK_KEY_ENCRYPTED_KEY_VALUE: [u8; 8] = [0x14, 0x6E, 0x0B, 0xE7, 0xAB, 0xAC, 0xD0, 0xD6];
const BLOCK_KEY_HMAC_KEY: [u8; 8] = [0x5F, 0xB2, 0xAD, 0x01, 0x0C, 0xB9, 0xE1, 0xF6];
const BLOCK_KEY_HMAC_VALUE: [u8; 8] = [0xA0, 0x67, 0x7F, 0x02, 0xB2, 0x2C, 0x84, 0x33];

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum OffCryptoHashAlg {
    Sha1,
    Sha256,
    Sha384,
    Sha512,
}

impl OffCryptoHashAlg {
    fn parse(name: &str) -> Result<Self, GridError> {
        let norm = name.trim().to_ascii_uppercase().replace(['-', '_'], "");
        match norm.as_str() {
            "SHA1" => Ok(Self::Sha1),
            "SHA256" => Ok(Self::Sha256),
            "SHA384" => Ok(Self::Sha384),
            "SHA512" => Ok(Self::Sha512),
            _ => Err(GridError::UnsupportedCrypto(format!(
                "unsupported OffCrypto hash algorithm '{name}'"
            ))),
        }
    }

    const fn digest_size(self) -> usize {
        match self {
            Self::Sha1 => 20,
            Self::Sha256 => 32,
            Self::Sha384 => 48,
            Self::Sha512 => 64,
        }
    }

    fn digest_one(self, parts: &[&[u8]]) -> Zeroizing<Vec<u8>> {
        match self {
            Self::Sha1 => digest_parts::<Sha1>(parts),
            Self::Sha256 => digest_parts::<Sha256>(parts),
            Self::Sha384 => digest_parts::<Sha384>(parts),
            Self::Sha512 => digest_parts::<Sha512>(parts),
        }
    }

    fn iterate_ms_offcrypto(
        self,
        salt: &[u8],
        pw_u16: &[u8],
        spin_count: u32,
    ) -> Zeroizing<Vec<u8>> {
        match self {
            Self::Sha1 => iterate_prefix_hash::<Sha1>(salt, pw_u16, spin_count),
            Self::Sha256 => iterate_prefix_hash::<Sha256>(salt, pw_u16, spin_count),
            Self::Sha384 => iterate_prefix_hash::<Sha384>(salt, pw_u16, spin_count),
            Self::Sha512 => iterate_prefix_hash::<Sha512>(salt, pw_u16, spin_count),
        }
    }

    fn hmac(self, key: &[u8], data: &[u8]) -> Result<Zeroizing<Vec<u8>>, GridError> {
        let out = match self {
            Self::Sha1 => compute_hmac::<Hmac<Sha1>>(key, data)?,
            Self::Sha256 => compute_hmac::<Hmac<Sha256>>(key, data)?,
            Self::Sha384 => compute_hmac::<Hmac<Sha384>>(key, data)?,
            Self::Sha512 => compute_hmac::<Hmac<Sha512>>(key, data)?,
        };
        Ok(out)
    }
}

fn digest_parts<D: Digest + Default>(parts: &[&[u8]]) -> Zeroizing<Vec<u8>> {
    let mut h = D::new();
    for part in parts {
        h.update(part);
    }
    Zeroizing::new(h.finalize().to_vec())
}

fn iterate_prefix_hash<D: Digest + Default>(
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
        iter_h.update(i.to_le_bytes());
        iter_h.update(&*cur);
        let next = iter_h.finalize();
        cur.copy_from_slice(&next);
    }
    cur
}

fn compute_hmac<M: Mac + KeyInit>(
    key: &[u8],
    data: &[u8],
) -> Result<Zeroizing<Vec<u8>>, GridError> {
    let mut mac = <M as Mac>::new_from_slice(key)
        .map_err(|e| GridError::UnsupportedCrypto(format!("invalid HMAC key: {e}")))?;
    mac.update(data);
    Ok(Zeroizing::new(mac.finalize().into_bytes().to_vec()))
}

fn utf16le_bytes(password: &str) -> Zeroizing<Vec<u8>> {
    let mut out = Zeroizing::new(Vec::with_capacity(password.len().saturating_mul(2)));
    for unit in password.encode_utf16() {
        out.extend_from_slice(&unit.to_le_bytes());
    }
    out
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

fn resize_with_byte(src: &[u8], target_len: usize, pad_byte: u8) -> Zeroizing<Vec<u8>> {
    let mut out = Zeroizing::new(vec![pad_byte; target_len]);
    let copy_len = src.len().min(target_len);
    out[..copy_len].copy_from_slice(&src[..copy_len]);
    out
}

fn aes_cbc_decrypt(key: &[u8], iv: &[u8], ciphertext: &[u8]) -> Result<Vec<u8>, GridError> {
    if iv.len() != 16 {
        return Err(GridError::UnsupportedCrypto(format!(
            "AES-CBC requires 16-byte IV, got {}",
            iv.len()
        )));
    }
    if !ciphertext.len().is_multiple_of(16) {
        return Err(GridError::UnsupportedCrypto(
            "AES-CBC ciphertext length is not a multiple of 16 bytes".to_string(),
        ));
    }
    let mut buf = ciphertext.to_vec();
    match key.len() {
        16 => {
            cbc::Decryptor::<Aes128>::new_from_slices(key, iv)
                .map_err(|e| GridError::UnsupportedCrypto(e.to_string()))?
                .decrypt_padded_mut::<NoPadding>(&mut buf)
                .map_err(|e| GridError::UnsupportedCrypto(e.to_string()))?;
        }
        24 => {
            cbc::Decryptor::<Aes192>::new_from_slices(key, iv)
                .map_err(|e| GridError::UnsupportedCrypto(e.to_string()))?
                .decrypt_padded_mut::<NoPadding>(&mut buf)
                .map_err(|e| GridError::UnsupportedCrypto(e.to_string()))?;
        }
        32 => {
            cbc::Decryptor::<Aes256>::new_from_slices(key, iv)
                .map_err(|e| GridError::UnsupportedCrypto(e.to_string()))?
                .decrypt_padded_mut::<NoPadding>(&mut buf)
                .map_err(|e| GridError::UnsupportedCrypto(e.to_string()))?;
        }
        other => {
            return Err(GridError::UnsupportedCrypto(format!(
                "unsupported AES key length {other} bytes"
            )));
        }
    }
    Ok(buf)
}

fn aes_cbc_encrypt_zero_padded(
    key: &[u8],
    iv: &[u8],
    plaintext: &[u8],
) -> Result<Vec<u8>, GridError> {
    if iv.len() != 16 {
        return Err(GridError::UnsupportedCrypto(format!(
            "AES-CBC requires 16-byte IV, got {}",
            iv.len()
        )));
    }
    let padded_len = if plaintext.is_empty() {
        16
    } else {
        plaintext.len().div_ceil(16) * 16
    };
    let mut buf = vec![0u8; padded_len];
    buf[..plaintext.len()].copy_from_slice(plaintext);
    match key.len() {
        16 => {
            cbc::Encryptor::<Aes128>::new_from_slices(key, iv)
                .map_err(|e| GridError::UnsupportedCrypto(e.to_string()))?
                .encrypt_padded_mut::<NoPadding>(&mut buf, padded_len)
                .map_err(|e| GridError::UnsupportedCrypto(e.to_string()))?;
        }
        24 => {
            cbc::Encryptor::<Aes192>::new_from_slices(key, iv)
                .map_err(|e| GridError::UnsupportedCrypto(e.to_string()))?
                .encrypt_padded_mut::<NoPadding>(&mut buf, padded_len)
                .map_err(|e| GridError::UnsupportedCrypto(e.to_string()))?;
        }
        32 => {
            cbc::Encryptor::<Aes256>::new_from_slices(key, iv)
                .map_err(|e| GridError::UnsupportedCrypto(e.to_string()))?
                .encrypt_padded_mut::<NoPadding>(&mut buf, padded_len)
                .map_err(|e| GridError::UnsupportedCrypto(e.to_string()))?;
        }
        other => {
            return Err(GridError::UnsupportedCrypto(format!(
                "unsupported AES key length {other} bytes"
            )));
        }
    }
    Ok(buf)
}

fn aes_ecb_decrypt(key: &[u8], ciphertext: &[u8]) -> Result<Vec<u8>, GridError> {
    if !ciphertext.len().is_multiple_of(16) {
        return Err(GridError::UnsupportedCrypto(
            "AES-ECB ciphertext length is not a multiple of 16 bytes".to_string(),
        ));
    }
    let mut buf = ciphertext.to_vec();
    match key.len() {
        16 => {
            let cipher = Aes128::new_from_slice(key)
                .map_err(|e| GridError::UnsupportedCrypto(e.to_string()))?;
            let (chunks, _) = buf.as_chunks_mut::<16>();
            for chunk in chunks {
                cipher.decrypt_block(chunk.into());
            }
        }
        24 => {
            let cipher = Aes192::new_from_slice(key)
                .map_err(|e| GridError::UnsupportedCrypto(e.to_string()))?;
            let (chunks, _) = buf.as_chunks_mut::<16>();
            for chunk in chunks {
                cipher.decrypt_block(chunk.into());
            }
        }
        32 => {
            let cipher = Aes256::new_from_slice(key)
                .map_err(|e| GridError::UnsupportedCrypto(e.to_string()))?;
            let (chunks, _) = buf.as_chunks_mut::<16>();
            for chunk in chunks {
                cipher.decrypt_block(chunk.into());
            }
        }
        other => {
            return Err(GridError::UnsupportedCrypto(format!(
                "unsupported AES key length {other} bytes"
            )));
        }
    }
    Ok(buf)
}

/// Returns `true` when `bytes` is an OLE2 Compound File containing MS-OFFCRYPTO
/// `EncryptionInfo` and `EncryptedPackage` streams.
pub fn is_offcrypto_ole2(bytes: &[u8]) -> bool {
    if bytes.len() < 512 || bytes[..8] != OLE2_MAGIC {
        return false;
    }
    let Ok(cf) = cfb::CompoundFile::open(Cursor::new(bytes)) else {
        return false;
    };
    let has_info = cf.exists("EncryptionInfo") || cf.exists("/EncryptionInfo");
    let has_pkg = cf.exists("EncryptedPackage") || cf.exists("/EncryptedPackage");
    has_info && has_pkg
}

fn open_cfb_stream<R: Read + std::io::Seek>(
    cf: &mut cfb::CompoundFile<R>,
    name: &str,
) -> Result<Vec<u8>, GridError> {
    let slash = format!("/{name}");
    let mut stream = if cf.exists(name) {
        cf.open_stream(name)
    } else {
        cf.open_stream(&slash)
    }
    .map_err(|e| GridError::Ooxml(format!("missing OLE2 stream '{name}': {e}")))?;
    let mut buf = Vec::new();
    stream
        .read_to_end(&mut buf)
        .map_err(|e| GridError::Ooxml(format!("failed reading OLE2 stream '{name}': {e}")))?;
    Ok(buf)
}

#[derive(Debug, Default)]
struct AgileKeyData {
    salt_size: usize,
    block_size: usize,
    key_bits: usize,
    hash_size: usize,
    cipher_algorithm: String,
    cipher_chaining: String,
    hash_algorithm: String,
    salt_value: Vec<u8>,
}

#[derive(Debug, Default)]
struct AgileDataIntegrity {
    encrypted_hmac_key: Vec<u8>,
    encrypted_hmac_value: Vec<u8>,
}

#[derive(Debug, Default)]
struct AgilePasswordKeyEncryptor {
    spin_count: u32,
    salt_size: usize,
    block_size: usize,
    key_bits: usize,
    hash_size: usize,
    cipher_algorithm: String,
    cipher_chaining: String,
    hash_algorithm: String,
    salt_value: Vec<u8>,
    encrypted_verifier_hash_input: Vec<u8>,
    encrypted_verifier_hash_value: Vec<u8>,
    encrypted_key_value: Vec<u8>,
}

#[derive(Debug, Default)]
struct AgileEncryptionInfo {
    key_data: AgileKeyData,
    data_integrity: Option<AgileDataIntegrity>,
    password_encryptor: Option<AgilePasswordKeyEncryptor>,
}

fn decode_b64_attr(
    e: &quick_xml::events::BytesStart<'_>,
    name: &str,
) -> Result<Vec<u8>, GridError> {
    let raw = get_attr(e, name).ok_or_else(|| {
        GridError::UnsupportedCrypto(format!("missing Agile encryption attribute '{name}'"))
    })?;
    B64.decode(raw.trim())
        .map_err(|err| GridError::UnsupportedCrypto(format!("invalid base64 in '{name}': {err}")))
}

fn parse_agile_encryption_xml(xml_bytes: &[u8]) -> Result<AgileEncryptionInfo, GridError> {
    let mut info = AgileEncryptionInfo::default();
    let mut in_password_encryptor = false;

    for_each_xml_event(xml_bytes, "EncryptionInfo", |ev| {
        match ev {
            Event::Start(e) | Event::Empty(e) => {
                let local = e.name().local_name();
                match local.as_ref() {
                    "keyData" => {
                        info.key_data = AgileKeyData {
                            salt_size: get_attr_u32(&e, "saltSize").unwrap_or(16) as usize,
                            block_size: get_attr_u32(&e, "blockSize").unwrap_or(16) as usize,
                            key_bits: get_attr_u32(&e, "keyBits").unwrap_or(256) as usize,
                            hash_size: get_attr_u32(&e, "hashSize").unwrap_or(64) as usize,
                            cipher_algorithm: get_attr(&e, "cipherAlgorithm")
                                .unwrap_or_else(|| "AES".to_string()),
                            cipher_chaining: get_attr(&e, "cipherChaining")
                                .unwrap_or_else(|| "ChainingModeCBC".to_string()),
                            hash_algorithm: get_attr(&e, "hashAlgorithm")
                                .unwrap_or_else(|| "SHA512".to_string()),
                            salt_value: decode_b64_attr(&e, "saltValue")?,
                        };
                    }
                    "dataIntegrity" => {
                        info.data_integrity = Some(AgileDataIntegrity {
                            encrypted_hmac_key: decode_b64_attr(&e, "encryptedHmacKey")?,
                            encrypted_hmac_value: decode_b64_attr(&e, "encryptedHmacValue")?,
                        });
                    }
                    "keyEncryptor" => {
                        let uri = get_attr(&e, "uri").unwrap_or_default();
                        in_password_encryptor = uri.contains("keyEncryptor/password");
                    }
                    "encryptedKey" if in_password_encryptor => {
                        info.password_encryptor = Some(AgilePasswordKeyEncryptor {
                            spin_count: get_attr_u32(&e, "spinCount").unwrap_or(100_000),
                            salt_size: get_attr_u32(&e, "saltSize").unwrap_or(16) as usize,
                            block_size: get_attr_u32(&e, "blockSize").unwrap_or(16) as usize,
                            key_bits: get_attr_u32(&e, "keyBits").unwrap_or(256) as usize,
                            hash_size: get_attr_u32(&e, "hashSize").unwrap_or(64) as usize,
                            cipher_algorithm: get_attr(&e, "cipherAlgorithm")
                                .unwrap_or_else(|| "AES".to_string()),
                            cipher_chaining: get_attr(&e, "cipherChaining")
                                .unwrap_or_else(|| "ChainingModeCBC".to_string()),
                            hash_algorithm: get_attr(&e, "hashAlgorithm")
                                .unwrap_or_else(|| "SHA512".to_string()),
                            salt_value: decode_b64_attr(&e, "saltValue")?,
                            encrypted_verifier_hash_input: decode_b64_attr(
                                &e,
                                "encryptedVerifierHashInput",
                            )?,
                            encrypted_verifier_hash_value: decode_b64_attr(
                                &e,
                                "encryptedVerifierHashValue",
                            )?,
                            encrypted_key_value: decode_b64_attr(&e, "encryptedKeyValue")?,
                        });
                    }
                    _ => {}
                }
            }
            Event::End(e) if e.name().local_name().as_ref() == "keyEncryptor" => {
                in_password_encryptor = false;
            }
            _ => {}
        }
        Ok(())
    })?;

    Ok(info)
}

fn validate_agile_cipher(
    alg: &str,
    chaining: &str,
    block_size: usize,
    key_bits: usize,
) -> Result<usize, GridError> {
    if !alg.eq_ignore_ascii_case("AES") {
        return Err(GridError::UnsupportedCrypto(format!(
            "unsupported OffCrypto cipher '{alg}'"
        )));
    }
    if chaining != "ChainingModeCBC" {
        return Err(GridError::UnsupportedCrypto(format!(
            "unsupported OffCrypto chaining '{chaining}'"
        )));
    }
    if block_size != 16 {
        return Err(GridError::UnsupportedCrypto(format!(
            "unsupported AES blockSize {block_size}"
        )));
    }
    if !matches!(key_bits, 128 | 192 | 256) {
        return Err(GridError::UnsupportedCrypto(format!(
            "unsupported AES keyBits {key_bits}"
        )));
    }
    Ok(key_bits / 8)
}

fn derive_agile_block_key(
    alg: OffCryptoHashAlg,
    h_final: &[u8],
    block_key: &[u8],
    key_len: usize,
) -> Zeroizing<Vec<u8>> {
    let h = alg.digest_one(&[h_final, block_key]);
    resize_with_byte(&h, key_len, 0x36)
}

fn decrypt_agile(xml_bytes: &[u8], enc_pkg: &[u8], password: &str) -> Result<Vec<u8>, GridError> {
    if enc_pkg.len() < 8 {
        return Err(GridError::Ooxml(
            "truncated EncryptedPackage stream".to_string(),
        ));
    }
    let trimmed_xml = xml_bytes
        .iter()
        .rposition(|&b| b != 0)
        .map_or(&[][..], |last| &xml_bytes[..=last]);
    let info = parse_agile_encryption_xml(trimmed_xml)?;
    let ke = info.password_encryptor.as_ref().ok_or_else(|| {
        GridError::UnsupportedCrypto("no password keyEncryptor found in Agile header".to_string())
    })?;
    if ke.spin_count > MAX_AGILE_SPIN_COUNT {
        return Err(GridError::UnsupportedCrypto(format!(
            "Agile spinCount {} exceeds limit",
            ke.spin_count
        )));
    }

    let ke_key_len = validate_agile_cipher(
        &ke.cipher_algorithm,
        &ke.cipher_chaining,
        ke.block_size,
        ke.key_bits,
    )?;
    let ke_hash_alg = OffCryptoHashAlg::parse(&ke.hash_algorithm)?;
    let kd_key_len = validate_agile_cipher(
        &info.key_data.cipher_algorithm,
        &info.key_data.cipher_chaining,
        info.key_data.block_size,
        info.key_data.key_bits,
    )?;
    let kd_hash_alg = OffCryptoHashAlg::parse(&info.key_data.hash_algorithm)?;
    if ke.salt_size == 0 || info.key_data.salt_size == 0 {
        return Err(GridError::UnsupportedCrypto(
            "Agile encryption saltSize must be > 0".to_string(),
        ));
    }
    if ke.hash_size != ke_hash_alg.digest_size() {
        return Err(GridError::UnsupportedCrypto(format!(
            "Agile encryptedKey hashSize ({}) does not match {} digest size ({})",
            ke.hash_size,
            ke.hash_algorithm,
            ke_hash_alg.digest_size()
        )));
    }
    if info.key_data.hash_size != kd_hash_alg.digest_size() {
        return Err(GridError::UnsupportedCrypto(format!(
            "Agile keyData hashSize ({}) does not match {} digest size ({})",
            info.key_data.hash_size,
            info.key_data.hash_algorithm,
            kd_hash_alg.digest_size()
        )));
    }

    let pw_u16 = utf16le_bytes(password);
    let h_final = ke_hash_alg.iterate_ms_offcrypto(&ke.salt_value, &pw_u16, ke.spin_count);
    let ke_iv = resize_with_byte(&ke.salt_value, ke.block_size, 0x36);

    let key_input = derive_agile_block_key(
        ke_hash_alg,
        &h_final,
        &BLOCK_KEY_VERIFIER_HASH_INPUT,
        ke_key_len,
    );
    let verifier_input = Zeroizing::new(aes_cbc_decrypt(
        &key_input,
        &ke_iv,
        &ke.encrypted_verifier_hash_input,
    )?);
    if verifier_input.len() < ke.salt_size {
        return Err(GridError::UnsupportedCrypto(
            "invalid decryptedVerifierHashInput length".to_string(),
        ));
    }

    let key_ver_hash = derive_agile_block_key(
        ke_hash_alg,
        &h_final,
        &BLOCK_KEY_VERIFIER_HASH_VALUE,
        ke_key_len,
    );
    let decrypted_ver_hash = Zeroizing::new(aes_cbc_decrypt(
        &key_ver_hash,
        &ke_iv,
        &ke.encrypted_verifier_hash_value,
    )?);
    if decrypted_ver_hash.len() < ke.hash_size {
        return Err(GridError::UnsupportedCrypto(
            "invalid decryptedVerifierHashValue length".to_string(),
        ));
    }

    let expected_ver_hash = ke_hash_alg.digest_one(&[&verifier_input[..ke.salt_size]]);
    if expected_ver_hash.len() < ke.hash_size
        || !constant_time_eq(
            &expected_ver_hash[..ke.hash_size],
            &decrypted_ver_hash[..ke.hash_size],
        )
    {
        return Err(GridError::InvalidPassword);
    }

    let key_enc_val = derive_agile_block_key(
        ke_hash_alg,
        &h_final,
        &BLOCK_KEY_ENCRYPTED_KEY_VALUE,
        ke_key_len,
    );
    let secret_key_full = Zeroizing::new(aes_cbc_decrypt(
        &key_enc_val,
        &ke_iv,
        &ke.encrypted_key_value,
    )?);
    if secret_key_full.len() < kd_key_len {
        return Err(GridError::UnsupportedCrypto(
            "decrypted secret key shorter than keyData.keyBits".to_string(),
        ));
    }
    let secret_key = Zeroizing::new(secret_key_full[..kd_key_len].to_vec());

    if let Some(di) = &info.data_integrity {
        let hmac_key_iv_full =
            kd_hash_alg.digest_one(&[&info.key_data.salt_value, &BLOCK_KEY_HMAC_KEY]);
        let hmac_key_iv = resize_with_byte(&hmac_key_iv_full, info.key_data.block_size, 0x36);
        let dec_hmac_key = Zeroizing::new(aes_cbc_decrypt(
            &secret_key,
            &hmac_key_iv,
            &di.encrypted_hmac_key,
        )?);

        let hmac_val_iv_full =
            kd_hash_alg.digest_one(&[&info.key_data.salt_value, &BLOCK_KEY_HMAC_VALUE]);
        let hmac_val_iv = resize_with_byte(&hmac_val_iv_full, info.key_data.block_size, 0x36);
        let dec_hmac_val = Zeroizing::new(aes_cbc_decrypt(
            &secret_key,
            &hmac_val_iv,
            &di.encrypted_hmac_value,
        )?);

        if dec_hmac_key.len() < info.key_data.hash_size
            || dec_hmac_val.len() < info.key_data.hash_size
        {
            return Err(GridError::UnsupportedCrypto(
                "invalid Agile dataIntegrity payload length".to_string(),
            ));
        }
        let actual_hmac = kd_hash_alg.hmac(&dec_hmac_key[..info.key_data.hash_size], enc_pkg)?;
        if actual_hmac.len() < info.key_data.hash_size
            || !constant_time_eq(
                &actual_hmac[..info.key_data.hash_size],
                &dec_hmac_val[..info.key_data.hash_size],
            )
        {
            return Err(GridError::UnsupportedCrypto(
                "OffCrypto dataIntegrity HMAC verification failed".to_string(),
            ));
        }
    }

    let mut cur = Cursor::new(enc_pkg);
    let total_size = cur
        .read_u64::<LittleEndian>()
        .map_err(|e| GridError::Ooxml(e.to_string()))?;
    let payload = &enc_pkg[8..];
    if total_size > payload.len() as u64 {
        return Err(GridError::Ooxml(format!(
            "EncryptedPackage header size ({total_size}) exceeds payload ({})",
            payload.len()
        )));
    }

    let mut out = Vec::with_capacity(total_size as usize);
    let mut remaining = total_size as usize;
    for (seg_idx, seg) in payload.chunks(AGILE_SEGMENT_BYTES).enumerate() {
        if remaining == 0 {
            break;
        }
        let seg_idx_le = (seg_idx as u32).to_le_bytes();
        let iv_full = kd_hash_alg.digest_one(&[&info.key_data.salt_value, &seg_idx_le]);
        let iv = resize_with_byte(&iv_full, info.key_data.block_size, 0x36);
        let dec = aes_cbc_decrypt(&secret_key, &iv, seg)?;
        let take = remaining.min(dec.len());
        out.extend_from_slice(&dec[..take]);
        remaining -= take;
    }
    verify_zip_magic(&out)?;
    Ok(out)
}

fn decrypt_standard(
    top_flags: u32,
    body: &[u8],
    enc_pkg: &[u8],
    password: &str,
) -> Result<Vec<u8>, GridError> {
    if enc_pkg.len() < 8 {
        return Err(GridError::Ooxml(
            "truncated EncryptedPackage stream".to_string(),
        ));
    }
    let mut cur = Cursor::new(body);
    let header_size = cur
        .read_u32::<LittleEndian>()
        .map_err(|e| GridError::Ooxml(format!("invalid Standard EncryptionHeader size: {e}")))?
        as usize;
    if header_size < 32 || 4 + header_size > body.len() {
        return Err(GridError::Ooxml(
            "invalid Standard EncryptionHeader bounds".to_string(),
        ));
    }
    let hdr_flags = cur.read_u32::<LittleEndian>().map_err(GridError::from)?;
    let _size_extra = cur.read_u32::<LittleEndian>().map_err(GridError::from)?;
    let alg_id = cur.read_u32::<LittleEndian>().map_err(GridError::from)?;
    let alg_id_hash = cur.read_u32::<LittleEndian>().map_err(GridError::from)?;
    let key_size = cur.read_u32::<LittleEndian>().map_err(GridError::from)?;
    let _provider_type = cur.read_u32::<LittleEndian>().map_err(GridError::from)?;
    let _res1 = cur.read_u32::<LittleEndian>().map_err(GridError::from)?;
    let _res2 = cur.read_u32::<LittleEndian>().map_err(GridError::from)?;

    let effective_flags = top_flags | hdr_flags;
    const FLAG_AES: u32 = 0x20;
    if (effective_flags & FLAG_AES) == 0 && !matches!(alg_id, 0x660E..=0x6610) {
        return Err(GridError::UnsupportedCrypto(format!(
            "Standard encryption is not AES (flags={effective_flags:#X}, algId={alg_id:#X})"
        )));
    }
    if alg_id_hash != 0 && alg_id_hash != 0x0000_8004 {
        return Err(GridError::UnsupportedCrypto(format!(
            "unsupported Standard hash algId {alg_id_hash:#X}"
        )));
    }
    let key_bits = match (alg_id, key_size) {
        (0x0000_660E, _) => 128,
        (0x0000_660F, _) => 192,
        (0x0000_6610, _) => 256,
        (0, 0) => 128,
        (0, k) if matches!(k, 128 | 192 | 256) => k,
        (_, k) if matches!(k, 128 | 192 | 256) => k,
        _ => {
            return Err(GridError::UnsupportedCrypto(format!(
                "unsupported Standard AES algId={alg_id:#X} keySize={key_size}"
            )));
        }
    };
    let key_len = (key_bits / 8) as usize;

    let mut ver_cur = Cursor::new(&body[4 + header_size..]);
    let salt_size = ver_cur
        .read_u32::<LittleEndian>()
        .map_err(|e| GridError::Ooxml(format!("missing Standard saltSize: {e}")))?
        as usize;
    if salt_size != 16 {
        return Err(GridError::UnsupportedCrypto(format!(
            "expected 16-byte Standard salt, got {salt_size}"
        )));
    }
    let mut salt = [0u8; 16];
    ver_cur
        .read_exact(&mut salt)
        .map_err(|e| GridError::Ooxml(format!("truncated Standard salt: {e}")))?;
    let mut encrypted_verifier = [0u8; 16];
    ver_cur
        .read_exact(&mut encrypted_verifier)
        .map_err(|e| GridError::Ooxml(format!("truncated Standard encryptedVerifier: {e}")))?;
    let verifier_hash_size = ver_cur
        .read_u32::<LittleEndian>()
        .map_err(|e| GridError::Ooxml(format!("missing Standard verifierHashSize: {e}")))?
        as usize;
    if verifier_hash_size != 20 {
        return Err(GridError::UnsupportedCrypto(format!(
            "unsupported Standard verifierHashSize {verifier_hash_size}"
        )));
    }
    let mut encrypted_verifier_hash = [0u8; 32];
    ver_cur
        .read_exact(&mut encrypted_verifier_hash)
        .map_err(|e| GridError::Ooxml(format!("truncated Standard encryptedVerifierHash: {e}")))?;

    // MS-OFFCRYPTO 2.3.4.7 key derivation
    let pw_u16 = utf16le_bytes(password);
    let h_iter = OffCryptoHashAlg::Sha1.iterate_ms_offcrypto(&salt, &pw_u16, STANDARD_SPIN_COUNT);
    let h_final = OffCryptoHashAlg::Sha1.digest_one(&[&h_iter, &0u32.to_le_bytes()]);

    let mut b1 = Zeroizing::new([0x36u8; 64]);
    let mut b2 = Zeroizing::new([0x5Cu8; 64]);
    for (i, &hb) in h_final.iter().enumerate() {
        b1[i] ^= hb;
        b2[i] ^= hb;
    }
    let x1 = Zeroizing::new(Sha1::digest(*b1).to_vec());
    let x2 = Zeroizing::new(Sha1::digest(*b2).to_vec());
    let mut x3 = Zeroizing::new(Vec::with_capacity(40));
    x3.extend_from_slice(&x1);
    x3.extend_from_slice(&x2);
    let derived_key = Zeroizing::new(x3[..key_len].to_vec());

    // MS-OFFCRYPTO 2.3.4.9 password verification (AES-ECB)
    let verifier = Zeroizing::new(aes_ecb_decrypt(&derived_key, &encrypted_verifier)?);
    let dec_ver_hash = Zeroizing::new(aes_ecb_decrypt(&derived_key, &encrypted_verifier_hash)?);
    let expected_hash = Zeroizing::new(Sha1::digest(&*verifier).to_vec());
    if !constant_time_eq(&expected_hash, &dec_ver_hash[..verifier_hash_size]) {
        return Err(GridError::InvalidPassword);
    }

    // MS-OFFCRYPTO 2.3.4.10 EncryptedPackage decryption (AES-ECB)
    let mut pkg_cur = Cursor::new(enc_pkg);
    let total_size_u64 = pkg_cur
        .read_u64::<LittleEndian>()
        .map_err(|e| GridError::Ooxml(e.to_string()))?;
    let payload = &enc_pkg[8..];
    if total_size_u64 > payload.len() as u64 {
        return Err(GridError::Ooxml(format!(
            "Standard EncryptedPackage size ({total_size_u64}) exceeds payload ({})",
            payload.len()
        )));
    }
    let total_size = total_size_u64 as usize;
    let mut out = aes_ecb_decrypt(&derived_key, payload)?;
    out.truncate(total_size);
    verify_zip_magic(&out)?;
    Ok(out)
}

fn verify_zip_magic(bytes: &[u8]) -> Result<(), GridError> {
    if bytes.len() < 4 || (!bytes.starts_with(b"PK\x03\x04") && !bytes.starts_with(b"PK\x05\x06")) {
        return Err(GridError::Ooxml(
            "decrypted OffCrypto payload is not a valid OOXML ZIP archive".to_string(),
        ));
    }
    Ok(())
}

/// Decrypts an MS-OFFCRYPTO (`Agile` or `Standard`) encrypted `.xlsx`/`.xlsm` OLE2 container.
pub fn decrypt_offcrypto_xlsx(bytes: &[u8], password: &str) -> Result<Vec<u8>, GridError> {
    if !is_offcrypto_ole2(bytes) {
        return Err(GridError::Ooxml(
            "input is not an MS-OFFCRYPTO OLE2 container".to_string(),
        ));
    }
    let mut cf = cfb::CompoundFile::open(Cursor::new(bytes))
        .map_err(|e| GridError::Ooxml(format!("invalid OLE2 container: {e}")))?;
    let enc_info = open_cfb_stream(&mut cf, "EncryptionInfo")?;
    let enc_pkg = open_cfb_stream(&mut cf, "EncryptedPackage")?;

    if enc_info.len() < 8 {
        return Err(GridError::Ooxml(
            "truncated EncryptionInfo stream".to_string(),
        ));
    }
    let mut cur = Cursor::new(&enc_info[..8]);
    let version_major = cur.read_u16::<LittleEndian>().map_err(GridError::from)?;
    let version_minor = cur.read_u16::<LittleEndian>().map_err(GridError::from)?;
    let flags = cur.read_u32::<LittleEndian>().map_err(GridError::from)?;

    match (version_major, version_minor) {
        (4, 4) => decrypt_agile(&enc_info[8..], &enc_pkg, password),
        (2..=4, 2) => decrypt_standard(flags, &enc_info[8..], &enc_pkg, password),
        _ => Err(GridError::UnsupportedCrypto(format!(
            "unsupported MS-OFFCRYPTO version {version_major}.{version_minor}"
        ))),
    }
}

/// Encrypts a plain `.xlsx`/`.xlsm` ZIP byte buffer into an Excel-compatible MS-OFFCRYPTO
/// Agile (`version 4.4`, AES-256-CBC + SHA-512 + HMAC-SHA512 `dataIntegrity`) OLE2 container.
pub fn encrypt_offcrypto_agile_xlsx(
    zip_bytes: &[u8],
    password: &str,
) -> Result<Vec<u8>, GridError> {
    let mut kd_salt = Zeroizing::new([0u8; 16]);
    let mut ke_salt = Zeroizing::new([0u8; 16]);
    let mut secret_key = Zeroizing::new([0u8; 32]);
    let mut verifier_input = Zeroizing::new([0u8; 16]);
    let mut hmac_key = Zeroizing::new([0u8; 64]);

    let rng_err = |e: getrandom::Error| GridError::UnsupportedCrypto(format!("RNG failure: {e}"));
    getrandom::getrandom(&mut *kd_salt).map_err(rng_err)?;
    getrandom::getrandom(&mut *ke_salt).map_err(rng_err)?;
    getrandom::getrandom(&mut *secret_key).map_err(rng_err)?;
    getrandom::getrandom(&mut *verifier_input).map_err(rng_err)?;
    getrandom::getrandom(&mut *hmac_key).map_err(rng_err)?;

    let pw_u16 = utf16le_bytes(password);
    let h_final =
        OffCryptoHashAlg::Sha512.iterate_ms_offcrypto(&*ke_salt, &pw_u16, AGILE_DEFAULT_SPIN_COUNT);

    let key_input = derive_agile_block_key(
        OffCryptoHashAlg::Sha512,
        &h_final,
        &BLOCK_KEY_VERIFIER_HASH_INPUT,
        32,
    );
    let key_ver_hash = derive_agile_block_key(
        OffCryptoHashAlg::Sha512,
        &h_final,
        &BLOCK_KEY_VERIFIER_HASH_VALUE,
        32,
    );
    let key_enc_val = derive_agile_block_key(
        OffCryptoHashAlg::Sha512,
        &h_final,
        &BLOCK_KEY_ENCRYPTED_KEY_VALUE,
        32,
    );

    let enc_verifier_input = aes_cbc_encrypt_zero_padded(&key_input, &*ke_salt, &*verifier_input)?;
    let ver_hash = Zeroizing::new(Sha512::digest(*verifier_input).to_vec());
    let enc_verifier_hash = aes_cbc_encrypt_zero_padded(&key_ver_hash, &*ke_salt, &ver_hash)?;
    let enc_key_value = aes_cbc_encrypt_zero_padded(&key_enc_val, &*ke_salt, &*secret_key)?;

    // Encrypt ZIP payload into 4096-byte CBC segments
    let mut enc_pkg = Vec::with_capacity(8 + zip_bytes.len() + 32);
    enc_pkg.write_u64::<LittleEndian>(zip_bytes.len() as u64)?;
    for (seg_idx, chunk) in zip_bytes.chunks(AGILE_SEGMENT_BYTES).enumerate() {
        let seg_idx_le = (seg_idx as u32).to_le_bytes();
        let iv_full = OffCryptoHashAlg::Sha512.digest_one(&[&*kd_salt, &seg_idx_le]);
        let iv = resize_with_byte(&iv_full, 16, 0x36);
        let enc_chunk = aes_cbc_encrypt_zero_padded(&*secret_key, &iv, chunk)?;
        enc_pkg.extend_from_slice(&enc_chunk);
    }

    // dataIntegrity HMAC-SHA512 over full EncryptedPackage (8-byte header + ciphertext)
    let hmac_val = OffCryptoHashAlg::Sha512.hmac(&*hmac_key, &enc_pkg)?;
    let hmac_key_iv_full = OffCryptoHashAlg::Sha512.digest_one(&[&*kd_salt, &BLOCK_KEY_HMAC_KEY]);
    let hmac_key_iv = resize_with_byte(&hmac_key_iv_full, 16, 0x36);
    let enc_hmac_key = aes_cbc_encrypt_zero_padded(&*secret_key, &hmac_key_iv, &*hmac_key)?;

    let hmac_val_iv_full = OffCryptoHashAlg::Sha512.digest_one(&[&*kd_salt, &BLOCK_KEY_HMAC_VALUE]);
    let hmac_val_iv = resize_with_byte(&hmac_val_iv_full, 16, 0x36);
    let enc_hmac_val = aes_cbc_encrypt_zero_padded(&*secret_key, &hmac_val_iv, &hmac_val)?;

    let xml = format!(
        concat!(
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n",
            "<encryption xmlns=\"http://schemas.microsoft.com/office/2006/encryption\" ",
            "xmlns:p=\"http://schemas.microsoft.com/office/2006/keyEncryptor/password\" ",
            "xmlns:c=\"http://schemas.microsoft.com/office/2006/keyEncryptor/certificate\">",
            "<keyData saltSize=\"16\" blockSize=\"16\" keyBits=\"256\" hashSize=\"64\" ",
            "cipherAlgorithm=\"AES\" cipherChaining=\"ChainingModeCBC\" hashAlgorithm=\"SHA512\" ",
            "saltValue=\"{kd_salt}\"/>",
            "<dataIntegrity encryptedHmacKey=\"{enc_hmac_key}\" encryptedHmacValue=\"{enc_hmac_val}\"/>",
            "<keyEncryptors>",
            "<keyEncryptor uri=\"http://schemas.microsoft.com/office/2006/keyEncryptor/password\">",
            "<p:encryptedKey spinCount=\"{spin}\" saltSize=\"16\" blockSize=\"16\" keyBits=\"256\" ",
            "hashSize=\"64\" cipherAlgorithm=\"AES\" cipherChaining=\"ChainingModeCBC\" hashAlgorithm=\"SHA512\" ",
            "saltValue=\"{ke_salt}\" encryptedVerifierHashInput=\"{enc_vi}\" ",
            "encryptedVerifierHashValue=\"{enc_vh}\" encryptedKeyValue=\"{enc_kv}\"/>",
            "</keyEncryptor>",
            "</keyEncryptors>",
            "</encryption>"
        ),
        kd_salt = B64.encode(*kd_salt),
        enc_hmac_key = B64.encode(&enc_hmac_key),
        enc_hmac_val = B64.encode(&enc_hmac_val),
        spin = AGILE_DEFAULT_SPIN_COUNT,
        ke_salt = B64.encode(*ke_salt),
        enc_vi = B64.encode(&enc_verifier_input),
        enc_vh = B64.encode(&enc_verifier_hash),
        enc_kv = B64.encode(&enc_key_value),
    );

    let mut enc_info = Vec::with_capacity(8 + xml.len());
    enc_info.write_u16::<LittleEndian>(4)?;
    enc_info.write_u16::<LittleEndian>(4)?;
    enc_info.write_u32::<LittleEndian>(0x40)?; // fAgile
    enc_info.extend_from_slice(xml.as_bytes());

    let mut cf = cfb::CompoundFile::create(Cursor::new(Vec::new()))?;
    cf.create_stream("EncryptionInfo")?.write_all(&enc_info)?;
    cf.create_stream("EncryptedPackage")?.write_all(&enc_pkg)?;
    cf.flush()?;
    Ok(cf.into_inner().into_inner())
}
