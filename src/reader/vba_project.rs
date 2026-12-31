//! The VBA source code stored in a workbook ([MS-OVBA]): the
//! `xl/vbaProject.bin` part of an `.xlsm`/`.xlsb`, or the
//! `_VBA_PROJECT_CUR` storage of an `.xls`. Reading only; nothing here runs
//! the code.

use super::cfb::CompoundFile;
use std::collections::HashMap;
use std::io::Read;

/// The most one stream of the project, compressed or not, may take.
const MAX_STREAM_BYTES: usize = 64 * 1024 * 1024;

/// What kind of module a piece of VBA source came from.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum VbaModuleKind {
    /// A standard module.
    Standard,
    /// A class module.
    Class,
    /// The code behind the workbook or a sheet.
    Document,
    /// The code behind a UserForm.
    Form,
}

/// One module of a workbook's VBA project.
#[derive(Debug, Clone)]
pub struct VbaModule {
    pub name: String,
    pub kind: VbaModuleKind,
    pub source: String,
    /// Some non-ASCII text could not be decoded (its code page needs the
    /// `legacy-formats` feature, or is not supported).
    pub lossy: bool,
}

/// The VBA modules of the workbook at `path`; empty when it has no macros.
pub fn read_vba_modules(path: &str) -> Result<Vec<VbaModule>, String> {
    let data = std::fs::read(path).map_err(|e| format!("cannot read '{path}': {e}"))?;
    if data.starts_with(b"PK") {
        let mut zip = zip::ZipArchive::new(std::io::Cursor::new(&data))
            .map_err(|e| format!("not a zip package: {e}"))?;
        let Some(name) = zip
            .file_names()
            .filter_map(Result::ok)
            .find(|n| n.eq_ignore_ascii_case("xl/vbaProject.bin"))
            .map(|n| n.into_owned())
        else {
            return Ok(Vec::new());
        };
        let entry = zip.by_name(&name).map_err(|e| e.to_string())?;
        let mut bin = Vec::new();
        entry
            .take(MAX_STREAM_BYTES as u64 + 1)
            .read_to_end(&mut bin)
            .map_err(|e| format!("cannot read {name}: {e}"))?;
        if bin.len() > MAX_STREAM_BYTES {
            return Err("vbaProject.bin is too large".to_string());
        }
        modules_in(&CompoundFile::parse(&bin)?, &[])
    } else if let Ok(file) = CompoundFile::parse(&data) {
        modules_in(&file, &["_VBA_PROJECT_CUR"])
    } else {
        Ok(Vec::new())
    }
}

fn modules_in(file: &CompoundFile<'_>, root: &[&str]) -> Result<Vec<VbaModule>, String> {
    let stream = |names: &[&str]| {
        let path: Vec<&str> = root.iter().chain(names).copied().collect();
        file.stream_at(&path, MAX_STREAM_BYTES as u64)
    };
    let Some(dir) = stream(&["VBA", "dir"])? else {
        return Ok(Vec::new());
    };
    let dir = decompress(&dir)?;
    // The PROJECT stream is the only place that tells the kinds apart.
    let kinds = stream(&["PROJECT"])?
        .map(|text| module_kinds(&text))
        .unwrap_or_default();
    let mut codepage = 1252u16;
    let mut modules = Vec::new();
    let (mut name, mut stream_name, mut offset) = (Vec::new(), Vec::new(), 0usize);
    let mut at = 0;
    while let (Some(id), Some(size)) = (u16_at(&dir, at), u32_at(&dir, at + 2)) {
        // PROJECTVERSION states 4 and then holds 6 bytes.
        let size = if id == 0x0009 { 6 } else { size as usize };
        let Some(data) = dir.get(at + 6..at.saturating_add(6).saturating_add(size)) else {
            break;
        };
        at += 6 + size;
        match id {
            0x0003 => codepage = u16_at(data, 0).unwrap_or(codepage),
            0x0019 => name = data.to_vec(),
            0x001A => stream_name = data.to_vec(),
            0x0031 => offset = u32_at(data, 0).unwrap_or(0) as usize,
            // The end of one module's records.
            0x002B => {
                let (stream_name, _) = decode(&stream_name, codepage);
                let (name, _) = decode(&name, codepage);
                let body = stream(&["VBA", &stream_name])?
                    .ok_or_else(|| format!("VBA module '{name}' is missing"))?;
                let body = body
                    .get(offset..)
                    .ok_or_else(|| format!("VBA module '{name}' is cut short"))?;
                let (source, lossy) = decode(&decompress(body)?, codepage);
                let kind = kinds
                    .get(&name.to_ascii_lowercase())
                    .copied()
                    .unwrap_or(VbaModuleKind::Standard);
                modules.push(VbaModule {
                    name,
                    kind,
                    source,
                    lossy,
                });
            }
            _ => {}
        }
    }
    Ok(modules)
}

fn module_kinds(project: &[u8]) -> HashMap<String, VbaModuleKind> {
    String::from_utf8_lossy(project)
        .lines()
        .filter_map(|line| {
            let (key, value) = line.split_once('=')?;
            let kind = match key {
                "Module" => VbaModuleKind::Standard,
                "Class" => VbaModuleKind::Class,
                "Document" => VbaModuleKind::Document,
                "BaseClass" => VbaModuleKind::Form,
                _ => return None,
            };
            let name = value.split('/').next()?.trim();
            Some((name.to_ascii_lowercase(), kind))
        })
        .collect()
}

/// The text in the project's code page, and whether anything was lost.
fn decode(bytes: &[u8], codepage: u16) -> (String, bool) {
    if let Ok(text) = std::str::from_utf8(bytes)
        && (text.is_ascii() || codepage == 65001)
    {
        return (text.to_string(), false);
    }
    #[cfg(feature = "legacy-formats")]
    {
        let encoding = match codepage {
            874 => Some(encoding_rs::WINDOWS_874),
            932 => Some(encoding_rs::SHIFT_JIS),
            936 => Some(encoding_rs::GBK),
            949 => Some(encoding_rs::EUC_KR),
            950 => Some(encoding_rs::BIG5),
            1250 => Some(encoding_rs::WINDOWS_1250),
            1251 => Some(encoding_rs::WINDOWS_1251),
            1252 => Some(encoding_rs::WINDOWS_1252),
            1253 => Some(encoding_rs::WINDOWS_1253),
            1254 => Some(encoding_rs::WINDOWS_1254),
            1255 => Some(encoding_rs::WINDOWS_1255),
            1256 => Some(encoding_rs::WINDOWS_1256),
            1257 => Some(encoding_rs::WINDOWS_1257),
            1258 => Some(encoding_rs::WINDOWS_1258),
            10000 => Some(encoding_rs::MACINTOSH),
            _ => None,
        };
        if let Some(encoding) = encoding {
            let (text, _, lossy) = encoding.decode(bytes);
            return (text.into_owned(), lossy);
        }
    }
    (String::from_utf8_lossy(bytes).into_owned(), true)
}

fn u16_at(buf: &[u8], at: usize) -> Option<u16> {
    Some(u16::from_le_bytes(buf.get(at..at + 2)?.try_into().ok()?))
}

fn u32_at(buf: &[u8], at: usize) -> Option<u32> {
    Some(u32::from_le_bytes(buf.get(at..at + 4)?.try_into().ok()?))
}

/// [MS-OVBA] 2.4.1: a signature byte, then chunks of up to 4,096 bytes each
/// that are literals and back-references within the chunk.
fn decompress(data: &[u8]) -> Result<Vec<u8>, String> {
    let bad = || "damaged compressed VBA stream".to_string();
    if data.first() != Some(&1) {
        return Err(bad());
    }
    let mut out = Vec::new();
    let mut at = 1;
    while let Some(header) = u16_at(data, at) {
        let end = (at + usize::from(header & 0x0FFF) + 3).min(data.len());
        at += 2;
        if header & 0x8000 == 0 {
            out.extend_from_slice(data.get(at..at + 4096).ok_or_else(bad)?);
            at += 4096;
            continue;
        }
        let start = out.len();
        while at < end {
            let flags = data[at];
            at += 1;
            for bit in 0..8 {
                if at >= end {
                    break;
                }
                if flags & (1 << bit) == 0 {
                    out.push(data[at]);
                    at += 1;
                    continue;
                }
                let token = u16_at(data, at).ok_or_else(bad)?;
                at += 2;
                let done = out.len() - start;
                if done == 0 || done > 4096 {
                    return Err(bad());
                }
                // How the token splits depends on how far into the chunk it is.
                let bits = (usize::BITS - (done - 1).leading_zeros()).max(4);
                let length = usize::from(token & (0xFFFF >> bits)) + 3;
                let offset = usize::from(token >> (16 - bits)) + 1;
                if offset > done {
                    return Err(bad());
                }
                for _ in 0..length {
                    out.push(out[out.len() - offset]);
                }
            }
            if out.len() > MAX_STREAM_BYTES {
                return Err("a VBA stream is too large".to_string());
            }
        }
        if out.len() > MAX_STREAM_BYTES {
            return Err("a VBA stream is too large".to_string());
        }
    }
    Ok(out)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[cfg(feature = "legacy-formats")]
    #[test]
    fn module_text_is_decoded_with_the_projects_code_page() {
        for codepage in [
            874, 932, 936, 949, 950, 1250, 1251, 1252, 1253, 1254, 1255, 1256, 1257, 1258, 10000,
        ] {
            let (text, _) = decode(b"Sub A\xc0()", codepage);
            assert!(text.starts_with("Sub A"), "{codepage}: {text}");
        }
        assert_eq!(decode("é".as_bytes(), 65001), ("é".to_string(), false));
        assert!(decode(b"\xff", 12345).1);
    }

    #[test]
    fn decompresses_the_specification_examples() {
        // [MS-OVBA] 3.2.1, no compression possible.
        let raw = [
            0x01, 0x19, 0xB0, 0x00, 0x61, 0x62, 0x63, 0x64, 0x65, 0x66, 0x67, 0x68, 0x00, 0x69,
            0x6A, 0x6B, 0x6C, 0x6D, 0x6E, 0x6F, 0x70, 0x00, 0x71, 0x72, 0x73, 0x74, 0x75, 0x76,
            0x2E,
        ];
        assert_eq!(decompress(&raw).unwrap(), b"abcdefghijklmnopqrstuv.");
        // 3.2.3, one literal repeated by a copy token.
        let run = [0x01, 0x03, 0xB0, 0x02, 0x61, 0x45, 0x00];
        assert_eq!(decompress(&run).unwrap(), vec![b'a'; 73]);
        assert!(decompress(&[0x01, 0x03, 0xB0, 0x02, 0x61, 0x45, 0x70]).is_err());
        assert!(decompress(b"PK").is_err());
    }
}
