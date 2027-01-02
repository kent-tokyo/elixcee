//! Minimal ZIP container writer for `writeWorkbook`.
//!
//! Every entry has the same fixed timestamp, so writing the same workbook
//! twice gives the same bytes.

use flate2::{Compress, Compression, Crc, FlushCompress, Status};

const DEFLATE: u16 = 8;
const STORED: u16 = 0;
const DOS_TIME: u16 = 0;
/// 2020-01-01.
const DOS_DATE: u16 = (40 << 9) | (1 << 5) | 1;

pub struct Entry {
    pub name: String,
    pub data: Vec<u8>,
}

fn deflate(data: &[u8]) -> Option<Vec<u8>> {
    let mut compress = Compress::new(Compression::new(6), false);
    let mut out = Vec::with_capacity(data.len() / 4 + 64);
    loop {
        let read = compress.total_in() as usize;
        let status = compress
            .compress_vec(&data[read..], &mut out, FlushCompress::Finish)
            .ok()?;
        if status == Status::StreamEnd {
            return Some(out);
        }
        // No gain from compressing; the caller stores the entry instead.
        if out.len() >= data.len() {
            return None;
        }
        out.reserve(out.len().max(1024));
    }
}

/// The fields shared by a local file header and its central directory record.
fn common_header(out: &mut Vec<u8>, method: u16, crc: u32, packed: u32, size: u32, name: usize) {
    for field in [20, 0, method, DOS_TIME, DOS_DATE] {
        out.extend_from_slice(&field.to_le_bytes());
    }
    for field in [crc, packed, size] {
        out.extend_from_slice(&field.to_le_bytes());
    }
    out.extend_from_slice(&(name as u16).to_le_bytes());
    out.extend_from_slice(&0u16.to_le_bytes());
}

/// Build the archive, or `None` when it would need ZIP64.
pub fn zip(entries: Vec<Entry>) -> Option<Vec<u8>> {
    let mut out = Vec::new();
    let mut central = Vec::new();
    let count = u16::try_from(entries.len()).ok()?;
    for Entry { name, data } in entries {
        let offset = u32::try_from(out.len()).ok()?;
        let size = u32::try_from(data.len()).ok()?;
        let mut crc = Crc::new();
        crc.update(&data);
        let crc = crc.sum();
        let packed = deflate(&data).filter(|packed| packed.len() < data.len());
        let method = if packed.is_some() { DEFLATE } else { STORED };
        let payload = packed.unwrap_or(data);
        let packed_size = payload.len() as u32;

        out.extend_from_slice(b"PK\x03\x04");
        common_header(&mut out, method, crc, packed_size, size, name.len());
        out.extend_from_slice(name.as_bytes());
        out.extend_from_slice(&payload);

        central.extend_from_slice(b"PK\x01\x02");
        central.extend_from_slice(&20u16.to_le_bytes());
        common_header(&mut central, method, crc, packed_size, size, name.len());
        // Comment length, disk number, internal and external attributes.
        central.extend_from_slice(&[0; 10]);
        central.extend_from_slice(&offset.to_le_bytes());
        central.extend_from_slice(name.as_bytes());
    }
    let start = u32::try_from(out.len()).ok()?;
    let size = u32::try_from(central.len()).ok()?;
    out.append(&mut central);
    out.extend_from_slice(b"PK\x05\x06");
    out.extend_from_slice(&[0; 4]);
    out.extend_from_slice(&count.to_le_bytes());
    out.extend_from_slice(&count.to_le_bytes());
    out.extend_from_slice(&size.to_le_bytes());
    out.extend_from_slice(&start.to_le_bytes());
    out.extend_from_slice(&[0; 2]);
    Some(out)
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::Read;

    #[test]
    fn another_zip_reader_gets_the_entries_back() {
        let long = "<row/>".repeat(50_000);
        let noise: Vec<u8> = (0u32..5000)
            .map(|i| (i.wrapping_mul(2_654_435_761) >> 24) as u8)
            .collect();
        let parts = [
            ("a/short.xml", b"x".to_vec()),
            ("empty", Vec::new()),
            ("long.xml", long.into_bytes()),
            ("noise.bin", noise),
        ];
        let bytes = zip(parts
            .iter()
            .map(|(name, data)| Entry {
                name: name.to_string(),
                data: data.clone(),
            })
            .collect())
        .unwrap();
        assert!(bytes.len() < 10_000);
        let mut archive = zip::ZipArchive::new(std::io::Cursor::new(bytes)).unwrap();
        assert_eq!(archive.len(), parts.len());
        for (i, (name, data)) in parts.iter().enumerate() {
            let mut entry = archive.by_index(i).unwrap();
            let mut read = Vec::new();
            entry.read_to_end(&mut read).unwrap();
            assert_eq!(read, *data, "{name}");
            assert_eq!(entry.name().unwrap(), *name);
        }
    }
}
