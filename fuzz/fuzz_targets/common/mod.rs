//! Shared by the workbook reader targets.

use std::io::{Cursor, Read, Write};
use std::path::PathBuf;
use std::sync::OnceLock;

/// Reads `data` as a workbook whose file name ends in `.{extension}`. The
/// reader must return `Ok` or `Err`: never panic, hang or exhaust memory.
pub fn read(data: &[u8], extension: &str) {
    // One file per process, overwritten by each input.
    static FILE: OnceLock<(tempfile::TempDir, PathBuf)> = OnceLock::new();
    let (_, path) = FILE.get_or_init(|| {
        let dir = tempfile::tempdir().expect("temporary directory");
        let path = dir.path().join(format!("input.{extension}"));
        (dir, path)
    });
    std::fs::write(path, data).expect("write the input");
    let _ = elixcee::reader::read_workbook(path.to_str().expect("UTF-8 path"));
}

/// Mutates one part of a ZIP package and packs it again. Changing the bytes of
/// the ZIP itself almost always ends at a CRC or Deflate error, so the part
/// readers would never see the damage. Some inputs are still mutated as raw
/// bytes, and so is everything that is not a readable ZIP.
#[allow(dead_code)]
pub fn mutate_package(data: &mut [u8], size: usize, max_size: usize, seed: u32) -> usize {
    if seed % 16 != 0 {
        if let Some(packed) = mutate_part(&data[..size], max_size, seed as usize / 16) {
            data[..packed.len()].copy_from_slice(&packed);
            return packed.len();
        }
    }
    libfuzzer_sys::fuzzer_mutate(data, size, max_size)
}

#[allow(dead_code)]
fn mutate_part(package: &[u8], max_size: usize, pick: usize) -> Option<Vec<u8>> {
    let mut archive = zip::ZipArchive::new(Cursor::new(package)).ok()?;
    let mut parts = Vec::new();
    let mut total = 0;
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).ok()?;
        let mut content = Vec::new();
        let left = (max_size - total) as u64;
        entry
            .by_ref()
            .take(left + 1)
            .read_to_end(&mut content)
            .ok()?;
        total += content.len();
        if total > max_size {
            return None;
        }
        let name = entry.name().ok()?.into_owned();
        parts.push((name, content));
    }
    // Media, thumbnails and themes are not read; spend the time elsewhere.
    let targets: Vec<usize> = (0..parts.len())
        .filter(|&i| {
            let name = &parts[i].0;
            [".bin", ".xml", ".rels"]
                .iter()
                .any(|end| name.ends_with(end))
                && !name.contains("theme")
                && !name.contains("printerSettings")
        })
        .collect();
    let content = &mut parts[*targets.get(pick % targets.len().max(1))?].1;
    let old = content.len();
    let room = (max_size - total).min(4096);
    content.resize(old + room, 0);
    let new = libfuzzer_sys::fuzzer_mutate(content, old, old + room);
    content.truncate(new);

    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let stored =
        zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Stored);
    for (name, content) in &parts {
        writer.start_file(name.as_str(), stored).ok()?;
        writer.write_all(content).ok()?;
    }
    let packed = writer.finish().ok()?.into_inner();
    (packed.len() <= max_size).then_some(packed)
}
