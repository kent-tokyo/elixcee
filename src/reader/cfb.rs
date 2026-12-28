//! Minimal reader for OLE compound files ([MS-CFB]), the container of
//! Excel 97-2003 `.xls` workbooks: finds one stream among the root storage's
//! children and returns its bytes. Every sector index, chain and size is
//! checked against the file, so a damaged or hostile file gives an error
//! rather than a panic or an endless loop.

const SIGNATURE: [u8; 8] = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];
const END_OF_CHAIN: u32 = 0xFFFF_FFFE;
const FREE_SECTOR: u32 = 0xFFFF_FFFF;
const NO_STREAM: u32 = 0xFFFF_FFFF;
const HEADER_DIFAT_ENTRIES: usize = 109;

pub(super) struct CompoundFile<'a> {
    data: &'a [u8],
    sector_size: usize,
    mini_sector_size: usize,
    mini_cutoff: u64,
    fat: Vec<u32>,
    mini_fat: Vec<u32>,
    entries: Vec<DirEntry>,
}

#[derive(Clone)]
struct DirEntry {
    name: String,
    kind: u8,
    left: u32,
    right: u32,
    child: u32,
    start: u32,
    size: u64,
}

fn u16_at(buf: &[u8], at: usize) -> Option<u16> {
    Some(u16::from_le_bytes(buf.get(at..at + 2)?.try_into().ok()?))
}

fn u32_at(buf: &[u8], at: usize) -> Option<u32> {
    Some(u32::from_le_bytes(buf.get(at..at + 4)?.try_into().ok()?))
}

fn u64_at(buf: &[u8], at: usize) -> Option<u64> {
    Some(u64::from_le_bytes(buf.get(at..at + 8)?.try_into().ok()?))
}

fn bad(what: &str) -> String {
    format!("damaged OLE compound file: {what}")
}

impl<'a> CompoundFile<'a> {
    pub(super) fn parse(data: &'a [u8]) -> Result<Self, String> {
        if !data.starts_with(&SIGNATURE) || data.len() < 512 {
            return Err("not an OLE compound file".to_string());
        }
        let major = u16_at(data, 0x1A).unwrap_or(0);
        let sector_shift = u16_at(data, 0x1E).unwrap_or(0);
        let mini_shift = u16_at(data, 0x20).unwrap_or(0);
        let sector_size = match (major, sector_shift) {
            (3, 9) => 512,
            (4, 12) => 4096,
            // Some writers pair a version with the other sector size.
            (_, 9) => 512,
            (_, 12) => 4096,
            _ => return Err(bad("unsupported sector size")),
        };
        if mini_shift != 6 {
            return Err(bad("unsupported mini sector size"));
        }
        let mut file = CompoundFile {
            data,
            sector_size,
            mini_sector_size: 64,
            mini_cutoff: u64::from(u32_at(data, 0x38).unwrap_or(4096)),
            fat: Vec::new(),
            mini_fat: Vec::new(),
            entries: Vec::new(),
        };
        let sector_count = data.len().div_ceil(sector_size).saturating_sub(1);

        // The FAT sectors are listed in the header's DIFAT, then in a chain
        // of DIFAT sectors whose last entry links to the next.
        let mut fat_sectors: Vec<u32> = (0..HEADER_DIFAT_ENTRIES)
            .filter_map(|i| u32_at(data, 0x4C + i * 4))
            .filter(|&s| s != FREE_SECTOR && s != END_OF_CHAIN)
            .collect();
        let mut difat = u32_at(data, 0x44).unwrap_or(END_OF_CHAIN);
        let per_sector = sector_size / 4;
        let mut visited = 0usize;
        while difat != END_OF_CHAIN && difat != FREE_SECTOR {
            visited += 1;
            if visited > sector_count {
                return Err(bad("DIFAT chain loops"));
            }
            let sector = file.sector(difat)?;
            for i in 0..per_sector - 1 {
                let s = u32_at(sector, i * 4).unwrap_or(FREE_SECTOR);
                if s != FREE_SECTOR && s != END_OF_CHAIN {
                    fat_sectors.push(s);
                }
            }
            difat = u32_at(sector, (per_sector - 1) * 4).unwrap_or(END_OF_CHAIN);
        }
        if fat_sectors.len() > sector_count {
            return Err(bad("more FAT sectors than the file holds"));
        }
        let mut fat = Vec::with_capacity(fat_sectors.len() * per_sector);
        for &s in &fat_sectors {
            let sector = file.sector(s)?;
            fat.extend(
                sector
                    .as_chunks::<4>()
                    .0
                    .iter()
                    .map(|b| u32::from_le_bytes(*b)),
            );
        }
        file.fat = fat;

        let dir = file.read_chain(u32_at(data, 0x30).unwrap_or(END_OF_CHAIN), None)?;
        file.entries = dir
            .as_chunks::<128>()
            .0
            .iter()
            .map(|entry| {
                let name_len = usize::from(u16_at(entry, 64).unwrap_or(0)).min(64);
                let units: Vec<u16> = entry[..name_len.saturating_sub(2)]
                    .as_chunks::<2>()
                    .0
                    .iter()
                    .map(|b| u16::from_le_bytes(*b))
                    .collect();
                let size = u64_at(entry, 120).unwrap_or(0);
                DirEntry {
                    name: String::from_utf16_lossy(&units),
                    kind: entry[66],
                    left: u32_at(entry, 68).unwrap_or(NO_STREAM),
                    right: u32_at(entry, 72).unwrap_or(NO_STREAM),
                    child: u32_at(entry, 76).unwrap_or(NO_STREAM),
                    start: u32_at(entry, 116).unwrap_or(END_OF_CHAIN),
                    // Version 3 files may leave junk in the high half.
                    size: if sector_size == 512 {
                        size & 0xFFFF_FFFF
                    } else {
                        size
                    },
                }
            })
            .collect();
        if file.entries.first().map(|e| e.kind) != Some(5) {
            return Err(bad("no root entry"));
        }
        let mini_fat = file.read_chain(u32_at(data, 0x3C).unwrap_or(END_OF_CHAIN), None)?;
        file.mini_fat = mini_fat
            .as_chunks::<4>()
            .0
            .iter()
            .map(|b| u32::from_le_bytes(*b))
            .collect();
        Ok(file)
    }

    fn sector(&self, index: u32) -> Result<&'a [u8], String> {
        let start = (index as usize)
            .checked_add(1)
            .and_then(|n| n.checked_mul(self.sector_size))
            .filter(|&start| start < self.data.len())
            .ok_or_else(|| bad("sector index past the end of the file"))?;
        // The last sector may be cut short by a writer that did not pad it.
        let end = (start + self.sector_size).min(self.data.len());
        Ok(&self.data[start..end])
    }

    /// The bytes of the sector chain starting at `start`, cut to `size`.
    fn read_chain(&self, start: u32, size: Option<u64>) -> Result<Vec<u8>, String> {
        let mut out = Vec::new();
        let mut sector = start;
        let mut count = 0usize;
        while sector != END_OF_CHAIN {
            count += 1;
            if count > self.fat.len().max(1) {
                return Err(bad("sector chain loops"));
            }
            out.extend_from_slice(self.sector(sector)?);
            if size.is_some_and(|size| out.len() as u64 >= size) {
                break;
            }
            sector = *self
                .fat
                .get(sector as usize)
                .ok_or_else(|| bad("sector chain leaves the FAT"))?;
        }
        if let Some(size) = size {
            if (out.len() as u64) < size {
                return Err(bad("stream is shorter than its directory entry says"));
            }
            out.truncate(size as usize);
        }
        Ok(out)
    }

    fn read_mini_chain(&self, start: u32, size: u64) -> Result<Vec<u8>, String> {
        let root = &self.entries[0];
        let container = self.read_chain(root.start, Some(root.size))?;
        let mut out = Vec::with_capacity(size as usize);
        let mut sector = start;
        let mut count = 0usize;
        while (out.len() as u64) < size {
            if sector == END_OF_CHAIN {
                return Err(bad("mini stream is shorter than its directory entry says"));
            }
            count += 1;
            if count > self.mini_fat.len().max(1) {
                return Err(bad("mini sector chain loops"));
            }
            let begin = sector as usize * self.mini_sector_size;
            let chunk = container
                .get(begin..begin + self.mini_sector_size)
                .ok_or_else(|| bad("mini sector past the end of the mini stream"))?;
            out.extend_from_slice(chunk);
            sector = *self
                .mini_fat
                .get(sector as usize)
                .ok_or_else(|| bad("mini sector chain leaves the mini FAT"))?;
        }
        out.truncate(size as usize);
        Ok(out)
    }

    /// The names of the root storage's direct children.
    fn root_children(&self) -> Vec<usize> {
        self.children(0)
    }

    /// The direct children of the storage in directory entry `parent`.
    fn children(&self, parent: usize) -> Vec<usize> {
        let mut found = Vec::new();
        let mut stack = vec![self.entries[parent].child];
        let mut seen = vec![false; self.entries.len()];
        while let Some(id) = stack.pop() {
            let Some(entry) = self.entries.get(id as usize) else {
                continue;
            };
            if std::mem::replace(&mut seen[id as usize], true) {
                continue;
            }
            found.push(id as usize);
            stack.push(entry.left);
            stack.push(entry.right);
        }
        found
    }

    /// Whether the root storage holds a stream or storage named `name`
    /// (compared case-insensitively, as the format does).
    pub(super) fn has(&self, name: &str) -> bool {
        self.root_children()
            .into_iter()
            .any(|i| self.entries[i].name.eq_ignore_ascii_case(name))
    }

    /// The bytes of the stream `name` in the root storage. `max_bytes` caps
    /// its declared size.
    pub(super) fn stream(&self, name: &str, max_bytes: u64) -> Result<Option<Vec<u8>>, String> {
        self.stream_at(&[name], max_bytes)
    }

    /// The bytes of the stream at `path`: the storages from the root down,
    /// then the stream's own name.
    pub(super) fn stream_at(
        &self,
        path: &[&str],
        max_bytes: u64,
    ) -> Result<Option<Vec<u8>>, String> {
        let mut at = 0;
        for name in path {
            let Some(child) = self
                .children(at)
                .into_iter()
                .find(|&i| self.entries[i].name.eq_ignore_ascii_case(name))
            else {
                return Ok(None);
            };
            at = child;
        }
        let entry = &self.entries[at];
        let name = entry.name.as_str();
        if entry.kind != 2 {
            return Ok(None);
        }
        if entry.size > max_bytes {
            return Err(format!(
                "the {name} stream is too large ({} bytes; maximum is {max_bytes}; \
                 raise ReadLimits::max_zip_entry_bytes to read it)",
                entry.size
            ));
        }
        if entry.size == 0 {
            return Ok(Some(Vec::new()));
        }
        if entry.size < self.mini_cutoff {
            self.read_mini_chain(entry.start, entry.size).map(Some)
        } else {
            self.read_chain(entry.start, Some(entry.size)).map(Some)
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn rejects_non_ole_and_truncated_input() {
        assert!(CompoundFile::parse(b"PK\x03\x04").is_err());
        let mut header = SIGNATURE.to_vec();
        header.resize(512, 0);
        assert!(CompoundFile::parse(&header).is_err());
    }

    #[test]
    fn reads_the_workbook_stream_of_a_real_file() {
        let path = format!(
            "{}/tests/fixtures/legacy/sample.xls",
            env!("CARGO_MANIFEST_DIR")
        );
        let bytes = std::fs::read(path).unwrap();
        let file = CompoundFile::parse(&bytes).unwrap();
        assert!(file.has("Workbook"));
        let stream = file.stream("Workbook", u64::MAX).unwrap().unwrap();
        // A BIFF8 BOF record.
        assert_eq!(&stream[..2], &[0x09, 0x08]);
        assert!(file.stream("Workbook", 16).is_err());
        assert!(file.stream("Missing", u64::MAX).unwrap().is_none());
    }
}
