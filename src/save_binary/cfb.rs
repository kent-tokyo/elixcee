//! A minimal OLE compound file ([MS-CFB]) holding one stream, the container
//! of an `.xls` workbook.

const SECTOR: usize = 512;
/// Streams shorter than this would have to live in the mini stream.
const MINI_CUTOFF: usize = 4096;
const END_OF_CHAIN: u32 = 0xFFFF_FFFE;
const FAT_SECTOR: u32 = 0xFFFF_FFFD;
const DIFAT_SECTOR: u32 = 0xFFFF_FFFC;
const FREE_SECTOR: u32 = 0xFFFF_FFFF;
const HEADER_DIFAT: usize = 109;
/// Entries of a DIFAT sector; the last links to the next.
const PER_DIFAT: usize = SECTOR / 4 - 1;

fn put_u32(out: &mut [u8], at: usize, value: u32) {
    out[at..at + 4].copy_from_slice(&value.to_le_bytes());
}

fn directory_entry(out: &mut [u8], name: &str, kind: u8, child: u32, start: u32, size: u32) {
    for (i, unit) in name.encode_utf16().enumerate() {
        out[i * 2..i * 2 + 2].copy_from_slice(&unit.to_le_bytes());
    }
    let name_bytes = if name.is_empty() {
        0
    } else {
        (name.len() as u16 + 1) * 2
    };
    out[64..66].copy_from_slice(&name_bytes.to_le_bytes());
    out[66] = kind;
    out[67] = 1; // black
    for at in [68, 72] {
        put_u32(out, at, FREE_SECTOR); // no siblings
    }
    put_u32(out, 76, child);
    put_u32(out, 116, start);
    put_u32(out, 120, size);
}

/// The file with `stream` as its `name` stream (ASCII, under 32 characters).
pub(super) fn single_stream(name: &str, mut stream: Vec<u8>) -> Result<Vec<u8>, String> {
    // Zero padding after the last record is ignored by readers.
    let length = stream.len().max(MINI_CUTOFF).next_multiple_of(SECTOR);
    let size = u32::try_from(length)
        .ok()
        .filter(|&size| size < 0x7FFF_FFFF)
        .ok_or_else(|| "the workbook is too large for .xls".to_string())?;
    stream.resize(length, 0);
    let stream_sectors = length / SECTOR;

    // Layout: header, DIFAT sectors, FAT sectors, directory, stream.
    let (mut fat_sectors, mut difat_sectors) = (1usize, 0usize);
    loop {
        let total = difat_sectors + fat_sectors + 1 + stream_sectors;
        let fat_needed = total.div_ceil(SECTOR / 4);
        let difat_needed = fat_needed.saturating_sub(HEADER_DIFAT).div_ceil(PER_DIFAT);
        if fat_needed == fat_sectors && difat_needed == difat_sectors {
            break;
        }
        (fat_sectors, difat_sectors) = (fat_needed, difat_needed);
    }
    let first_fat = difat_sectors as u32;
    let directory = first_fat + fat_sectors as u32;
    let first_stream = directory + 1;

    let mut header = vec![0u8; SECTOR];
    header[..8].copy_from_slice(&[0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1]);
    // Minor and major version, byte order, sector and mini sector shifts.
    for (at, value) in [(24, 0x3Eu16), (26, 3), (28, 0xFFFE), (30, 9), (32, 6)] {
        header[at..at + 2].copy_from_slice(&value.to_le_bytes());
    }
    put_u32(&mut header, 44, fat_sectors as u32);
    put_u32(&mut header, 48, directory);
    put_u32(&mut header, 56, MINI_CUTOFF as u32);
    put_u32(&mut header, 60, END_OF_CHAIN); // no mini FAT
    let first_difat = if difat_sectors == 0 { END_OF_CHAIN } else { 0 };
    put_u32(&mut header, 68, first_difat);
    put_u32(&mut header, 72, difat_sectors as u32);
    let fat_at = |i: usize| {
        if i < fat_sectors {
            first_fat + i as u32
        } else {
            FREE_SECTOR
        }
    };
    for i in 0..HEADER_DIFAT {
        put_u32(&mut header, 76 + i * 4, fat_at(i));
    }

    let mut out = header;
    for n in 0..difat_sectors {
        let mut sector = vec![0u8; SECTOR];
        for i in 0..PER_DIFAT {
            put_u32(&mut sector, i * 4, fat_at(HEADER_DIFAT + n * PER_DIFAT + i));
        }
        let next = if n + 1 < difat_sectors {
            n as u32 + 1
        } else {
            END_OF_CHAIN
        };
        put_u32(&mut sector, PER_DIFAT * 4, next);
        out.extend_from_slice(&sector);
    }

    let mut fat = vec![FREE_SECTOR; fat_sectors * SECTOR / 4];
    fat[..difat_sectors].fill(DIFAT_SECTOR);
    fat[difat_sectors..directory as usize].fill(FAT_SECTOR);
    fat[directory as usize] = END_OF_CHAIN;
    for i in 0..stream_sectors {
        let at = first_stream as usize + i;
        fat[at] = if i + 1 < stream_sectors {
            at as u32 + 1
        } else {
            END_OF_CHAIN
        };
    }
    out.extend(fat.iter().flat_map(|entry| entry.to_le_bytes()));

    let mut entries = vec![0u8; SECTOR];
    directory_entry(&mut entries[..128], "Root Entry", 5, 1, END_OF_CHAIN, 0);
    directory_entry(
        &mut entries[128..256],
        name,
        2,
        FREE_SECTOR,
        first_stream,
        size,
    );
    for at in [256, 384] {
        directory_entry(&mut entries[at..at + 128], "", 0, FREE_SECTOR, 0, 0);
    }
    out.extend_from_slice(&entries);
    out.append(&mut stream);
    Ok(out)
}
