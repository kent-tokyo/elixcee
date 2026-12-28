//! Password-protected OOXML workbooks ([MS-OFFCRYPTO]): the package is
//! decrypted to a plain `.xlsx`/`.xlsm` that every reader takes. Agile
//! (Excel 2010 and later) and standard (Excel 2007) AES encryption.
//!
//! The package's integrity HMAC is not checked, and elixcee does not write
//! encrypted files.

use aes::cipher::{BlockDecrypt, KeyInit, generic_array::GenericArray};
use aes::{Aes128, Aes192, Aes256};
use sha1::{Digest, Sha1};
use sha2::{Sha256, Sha384, Sha512};

use super::*;

/// The most hash rounds a file may ask for; Excel writes 100,000.
const MAX_SPIN: u32 = 10_000_000;
const SEGMENT: usize = 4096;

/// Decrypt a password-protected workbook into the bytes of the plain package.
pub fn decrypt_workbook(data: &[u8], password: &str) -> Result<Vec<u8>, String> {
    let limits = ReadLimits::default();
    let file = cfb::CompoundFile::parse(data)
        .map_err(|_| "not a password-protected .xlsx/.xlsm workbook".to_string())?;
    let stream = |name: &str| -> Result<Vec<u8>, String> {
        file.stream(name, limits.max_zip_total_bytes)?
            .ok_or_else(|| "not a password-protected .xlsx/.xlsm workbook".to_string())
    };
    let info = stream("EncryptionInfo")?;
    let package = stream("EncryptedPackage")?;
    let version = info.get(..4).ok_or_else(damaged)?;
    let major = u16::from_le_bytes([version[0], version[1]]);
    let minor = u16::from_le_bytes([version[2], version[3]]);
    let plain = match (major, minor) {
        (4, 4) => agile(info.get(8..).ok_or_else(damaged)?, &package, password)?,
        (2..=4, 2) => standard(&info, &package, password)?,
        _ => return Err(format!("unsupported encryption version {major}.{minor}")),
    };
    if !plain.starts_with(b"PK") {
        return Err(damaged());
    }
    Ok(plain)
}

fn damaged() -> String {
    "the encrypted workbook is damaged".to_string()
}

fn wrong_password() -> String {
    "wrong password".to_string()
}

fn utf16le(text: &str) -> Vec<u8> {
    text.encode_utf16().flat_map(u16::to_le_bytes).collect()
}

#[derive(Clone, Copy)]
enum Hash {
    Sha1,
    Sha256,
    Sha384,
    Sha512,
}

impl Hash {
    fn named(name: &str) -> Result<Self, String> {
        Ok(match name {
            "SHA1" | "SHA-1" => Self::Sha1,
            "SHA256" | "SHA-256" => Self::Sha256,
            "SHA384" | "SHA-384" => Self::Sha384,
            "SHA512" | "SHA-512" => Self::Sha512,
            _ => return Err(format!("unsupported hash algorithm {name}")),
        })
    }

    fn of(self, parts: &[&[u8]]) -> Vec<u8> {
        fn run<D: Digest>(parts: &[&[u8]]) -> Vec<u8> {
            let mut digest = D::new();
            for part in parts {
                digest.update(part);
            }
            digest.finalize().to_vec()
        }
        match self {
            Self::Sha1 => run::<Sha1>(parts),
            Self::Sha256 => run::<Sha256>(parts),
            Self::Sha384 => run::<Sha384>(parts),
            Self::Sha512 => run::<Sha512>(parts),
        }
    }

    /// The salted password hash, stretched `spin` times.
    fn stretched(self, salt: &[u8], password: &str, spin: u32) -> Result<Vec<u8>, String> {
        if spin > MAX_SPIN {
            return Err(format!("the file asks for {spin} hash rounds"));
        }
        let mut hash = self.of(&[salt, &utf16le(password)]);
        for round in 0..spin {
            hash = self.of(&[&round.to_le_bytes(), &hash]);
        }
        Ok(hash)
    }
}

/// `bytes` cut or padded with `0x36` to `length`.
fn fit(mut bytes: Vec<u8>, length: usize) -> Vec<u8> {
    bytes.resize(length, 0x36);
    bytes
}

/// AES decryption of whole blocks, chained (CBC) when `iv` is given.
fn aes_decrypt(key: &[u8], iv: Option<&[u8]>, data: &[u8]) -> Result<Vec<u8>, String> {
    fn blocks<C: BlockDecrypt + KeyInit>(
        key: &[u8],
        iv: Option<&[u8]>,
        data: &[u8],
    ) -> Result<Vec<u8>, String> {
        let cipher = C::new_from_slice(key).map_err(|_| damaged())?;
        let mut previous = [0u8; 16];
        if let Some(iv) = iv {
            previous.copy_from_slice(iv.get(..16).ok_or_else(damaged)?);
        }
        let mut out = Vec::with_capacity(data.len());
        for chunk in data.as_chunks::<16>().0 {
            let mut block = GenericArray::clone_from_slice(chunk);
            cipher.decrypt_block(&mut block);
            if iv.is_some() {
                for (byte, chain) in block.iter_mut().zip(previous) {
                    *byte ^= chain;
                }
                previous = *chunk;
            }
            out.extend_from_slice(&block);
        }
        Ok(out)
    }
    if !data.len().is_multiple_of(16) {
        return Err(damaged());
    }
    match key.len() {
        16 => blocks::<Aes128>(key, iv, data),
        24 => blocks::<Aes192>(key, iv, data),
        32 => blocks::<Aes256>(key, iv, data),
        _ => Err("unsupported key length".to_string()),
    }
}

/// The plain size at the head of the package stream, and what follows it.
fn package_parts(package: &[u8]) -> Result<(usize, &[u8]), String> {
    let size = package.get(..8).ok_or_else(damaged)?;
    let size = u64::from_le_bytes(size.try_into().map_err(|_| damaged())?);
    let body = &package[8..];
    let size = usize::try_from(size)
        .ok()
        .filter(|&size| size <= body.len())
        .ok_or_else(damaged)?;
    Ok((size, body))
}

// ── Agile ────────────────────────────────────────────────────────────────────

/// The attributes of the first element named `element` (prefix ignored).
fn element<'a>(xml: &'a str, element: &str) -> Result<Vec<Attr<'a>>, String> {
    let mut iter = XmlIter::new(xml);
    while let Some(event) = iter.next_ev() {
        if let Ev::Open(tag, attrs) | Ev::SelfClose(tag, attrs) = event
            && tag.rsplit(':').next() == Some(element)
        {
            return Ok(attrs);
        }
    }
    Err(damaged())
}

struct Settings {
    salt: Vec<u8>,
    key_bytes: usize,
    hash: Hash,
}

fn settings(attrs: &[Attr<'_>]) -> Result<Settings, String> {
    let text = |name| attr_get(attrs, name).ok_or_else(damaged);
    if text("cipherAlgorithm")? != "AES" || text("cipherChaining")? != "ChainingModeCBC" {
        return Err("unsupported cipher".to_string());
    }
    let bits: usize = text("keyBits")?.parse().map_err(|_| damaged())?;
    Ok(Settings {
        salt: base64(text("saltValue")?)?,
        key_bytes: bits / 8,
        hash: Hash::named(text("hashAlgorithm")?)?,
    })
}

fn base64(text: &str) -> Result<Vec<u8>, String> {
    let (mut out, mut bits, mut count) = (Vec::new(), 0u32, 0);
    for byte in text.bytes().take(4096) {
        let value = match byte {
            b'A'..=b'Z' => byte - b'A',
            b'a'..=b'z' => byte - b'a' + 26,
            b'0'..=b'9' => byte - b'0' + 52,
            b'+' => 62,
            b'/' => 63,
            b'=' => break,
            _ => return Err(damaged()),
        };
        bits = (bits << 6) | u32::from(value);
        count += 6;
        if count >= 8 {
            count -= 8;
            out.push((bits >> count) as u8);
        }
    }
    Ok(out)
}

fn agile(info: &[u8], package: &[u8], password: &str) -> Result<Vec<u8>, String> {
    let xml = std::str::from_utf8(info).map_err(|_| damaged())?;
    let data = settings(&element(xml, "keyData")?)?;
    let attrs = element(xml, "encryptedKey")?;
    let key = settings(&attrs)?;
    let text = |name| attr_get(&attrs, name).ok_or_else(damaged);
    let spin: u32 = text("spinCount")?.parse().map_err(|_| damaged())?;
    let stretched = key.hash.stretched(&key.salt, password, spin)?;
    let open = |block: [u8; 8], name| -> Result<Vec<u8>, String> {
        let derived = fit(key.hash.of(&[&stretched, &block]), key.key_bytes);
        let iv = fit(key.salt.clone(), 16);
        aes_decrypt(&derived, Some(&iv), &base64(text(name)?)?)
    };
    let input = open(
        [0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79],
        "encryptedVerifierHashInput",
    )?;
    let expected = open(
        [0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e],
        "encryptedVerifierHashValue",
    )?;
    let actual = key
        .hash
        .of(&[input.get(..key.salt.len()).ok_or_else(damaged)?]);
    if expected.get(..actual.len()) != Some(&actual[..]) {
        return Err(wrong_password());
    }
    let secret = open(
        [0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6],
        "encryptedKeyValue",
    )?;
    let secret = secret.get(..data.key_bytes).ok_or_else(damaged)?;

    let (size, body) = package_parts(package)?;
    let mut out = Vec::with_capacity(body.len());
    for (index, segment) in body.chunks(SEGMENT).enumerate() {
        if out.len() >= size {
            break;
        }
        let index = u32::try_from(index).map_err(|_| damaged())?;
        let iv = fit(data.hash.of(&[&data.salt, &index.to_le_bytes()]), 16);
        out.extend(aes_decrypt(secret, Some(&iv), segment)?);
    }
    if out.len() < size {
        return Err(damaged());
    }
    out.truncate(size);
    Ok(out)
}

// ── Standard ─────────────────────────────────────────────────────────────────

fn standard(info: &[u8], package: &[u8], password: &str) -> Result<Vec<u8>, String> {
    let word = |at: usize| -> Result<u32, String> {
        let bytes = info.get(at..at.saturating_add(4)).ok_or_else(damaged)?;
        Ok(u32::from_le_bytes(bytes.try_into().map_err(|_| damaged())?))
    };
    // Version, flags, header size, then the header and the verifier.
    let header_size = word(8)? as usize;
    let header = 12;
    let algorithm = word(header + 8)?;
    if !matches!(algorithm, 0x660E..=0x6610) {
        return Err("unsupported cipher (only AES)".to_string());
    }
    let key_bytes = word(header + 16)? as usize / 8;
    let at = header.checked_add(header_size).ok_or_else(damaged)?;
    let salt_size = word(at)? as usize;
    if salt_size != 16 || !matches!(key_bytes, 16 | 24 | 32) {
        return Err(damaged());
    }
    let part = |from: usize, length: usize| info.get(from..from + length).ok_or_else(damaged);
    let salt = part(at + 4, 16)?;
    let verifier = part(at + 20, 16)?;
    let verifier_hash = part(at + 40, 32)?;

    let hash = Hash::Sha1;
    let stretched = hash.stretched(salt, password, 50_000)?;
    let last = hash.of(&[&stretched, &0u32.to_le_bytes()]);
    let spread = |fill: u8| {
        let mut block = [fill; 64];
        for (byte, value) in block.iter_mut().zip(&last) {
            *byte ^= value;
        }
        hash.of(&[&block])
    };
    let mut key = spread(0x36);
    key.extend(spread(0x5c));
    key.truncate(key_bytes);

    let plain = aes_decrypt(&key, None, verifier)?;
    let expected = aes_decrypt(&key, None, verifier_hash)?;
    if expected[..20] != hash.of(&[&plain])[..] {
        return Err(wrong_password());
    }
    let (size, body) = package_parts(package)?;
    let whole = body.len() - body.len() % 16;
    let mut out = aes_decrypt(&key, None, &body[..whole])?;
    if out.len() < size {
        return Err(damaged());
    }
    out.truncate(size);
    Ok(out)
}
