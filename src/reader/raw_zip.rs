//! Raw zip entry passthrough for save.

use super::*;

/// Save-analysis XML/rels entry bytes and all entry names, keyed by entry name —
/// used only by `save_xlsx_impl` (`src/lib.rs`) at save time. Unneeded XML and
/// binary payloads are represented by an empty vector and reopened from the
/// source ZIP at output time, so images, VBA projects, drawings, and properties
/// do not occupy a large save-time memory copy. Not called from any read-only
/// path (`check`/`snapshot`/`diagnose`/`test-workbook` never write a workbook
/// back out), so those paths never pay this cost — see `docs/xlsx-architecture.md`.
#[cfg(test)]
pub(crate) fn read_raw_zip_entries(path: &str) -> Result<HashMap<String, Vec<u8>>, String> {
    let file = std::fs::File::open(path).map_err(|e| e.to_string())?;
    let mut archive = ZipArchive::new(file).map_err(|e| e.to_string())?;
    validate_zip_archive(&mut archive)?;
    read_raw_zip_entries_with_shells(&mut archive, &SheetShells::new())
}

/// Read save-path entries from an already validated source archive. Keeping the
/// archive open lets the writer reuse the same file handle for raw passthrough,
/// avoiding a second open and full validation while preserving the validated
/// source snapshot used by the save.
///
/// A worksheet's XML without its cells comes from `shells` (kept when it
/// was loaded) where the entry is still the same one, instead of being
/// decompressed again.
pub(crate) fn read_raw_zip_entries_with_shells<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
    shells: &SheetShells,
) -> Result<HashMap<String, Vec<u8>>, String> {
    let mut out = HashMap::new();
    for i in 0..archive.len() {
        let mut entry = archive.by_index(i).map_err(|e| e.to_string())?;
        if entry.is_dir() {
            continue;
        }
        let name = entry.name().map_err(|e| e.to_string())?.into_owned();
        let mut buf = Vec::new();
        // Relationship analysis and the writer's structural edits need these
        // XML families. Other XML parts are passed through on demand by the
        // save path, avoiding retention of large drawings/charts/properties.
        let needed_for_save = name.ends_with(".rels")
            || name == "[Content_Types].xml"
            || name == "xl/workbook.xml"
            || name == "xl/styles.xml"
            || name.starts_with("xl/worksheets/");
        let is_worksheet = name.starts_with("xl/worksheets/") && name.ends_with(".xml");
        let shell = shells.get(&name).filter(|shell| {
            shell.crc32 == entry.crc32()
                && shell.size == entry.size()
                && shell.compressed_size == entry.compressed_size()
        });
        if is_worksheet && let Some(shell) = shell {
            buf = shell.xml.clone();
        } else if is_worksheet {
            // The writer regenerates every cell, so only the elements around
            // `<sheetData>` are needed. Skipping the cells keeps a large
            // sheet's XML out of memory during save.
            buf = read_xml_without_sheet_data(&mut entry.by_ref().take(ZIP_ENTRY_MAX_BYTES))
                .map_err(|e| e.to_string())?;
        } else if needed_for_save {
            entry
                .by_ref()
                .take(ZIP_ENTRY_MAX_BYTES)
                .read_to_end(&mut buf)
                .map_err(|e| e.to_string())?;
        }
        out.insert(name, buf);
    }
    Ok(out)
}

/// Reads worksheet XML with the contents of its `<sheetData>` element
/// dropped (written back as `<sheetData/>`), streaming, so the cells are
/// never held in memory. Everything else is kept byte for byte. XML without
/// an unprefixed `<sheetData>` element is returned whole.
pub(crate) fn read_xml_without_sheet_data<R: Read>(reader: &mut R) -> std::io::Result<Vec<u8>> {
    const OPEN: &[u8] = b"<sheetData";
    const CLOSE: &[u8] = b"</sheetData>";
    let mut out = Vec::new();
    let mut chunk = vec![0u8; 64 * 1024];
    let mut scan_from = 0;
    // Phase 1: copy until the complete `<sheetData ...>` open tag is in `out`.
    let (open_at, body_at) = 'open: loop {
        loop {
            let Some(pos) = find_bytes(&out[scan_from..], OPEN).map(|p| p + scan_from) else {
                scan_from = out.len().saturating_sub(OPEN.len() - 1);
                break;
            };
            let after = pos + OPEN.len();
            let Some(gt) = out[after..].iter().position(|&b| b == b'>') else {
                scan_from = pos;
                break; // the tag continues in the next chunk
            };
            let gt = after + gt;
            if !matches!(out[after], b'>' | b'/' | b' ' | b'\t' | b'\r' | b'\n') {
                scan_from = after; // `<sheetDataX`: not our element
                continue;
            }
            if out[gt - 1] == b'/' {
                // `<sheetData/>`: no cells to drop.
                reader.read_to_end(&mut out)?;
                return Ok(out);
            }
            break 'open (pos, gt + 1);
        }
        let n = reader.read(&mut chunk)?;
        if n == 0 {
            return Ok(out);
        }
        out.extend_from_slice(&chunk[..n]);
    };
    let mut pending = out.split_off(body_at);
    out.truncate(open_at);
    out.extend_from_slice(b"<sheetData/>");
    // Phase 2: drop everything up to and including `</sheetData>`.
    loop {
        if let Some(pos) = find_bytes(&pending, CLOSE) {
            out.extend_from_slice(&pending[pos + CLOSE.len()..]);
            reader.read_to_end(&mut out)?;
            return Ok(out);
        }
        let keep = pending.len().min(CLOSE.len() - 1);
        pending.drain(..pending.len() - keep);
        let n = reader.read(&mut chunk)?;
        if n == 0 {
            // Unterminated `<sheetData>`: the source was malformed; keep what
            // surrounds it.
            return Ok(out);
        }
        pending.extend_from_slice(&chunk[..n]);
    }
}

pub(super) fn find_bytes(haystack: &[u8], needle: &[u8]) -> Option<usize> {
    memchr::memmem::find(haystack, needle)
}

/// Read one bounded ZIP entry, returning `None` when the entry is absent.
/// The archive is still fully validated before the lookup result is returned.
///
/// This is intentionally separate from `read_raw_zip_entries`: callers that need a
/// single small XML part (for example `xl/workbook.xml` for defined names) should not
/// pay the save-path analysis cost of reading worksheet/table XML as well.
pub(crate) fn read_raw_zip_entry_if_present(
    path: &str,
    name: &str,
) -> Result<Option<Vec<u8>>, String> {
    // `.xls`/`.xlsb` sources have no OOXML parts to look up.
    if is_legacy_path(path) {
        return Ok(None);
    }
    let file = std::fs::File::open(path).map_err(|e| e.to_string())?;
    let mut archive = ZipArchive::new(file).map_err(|e| e.to_string())?;
    validate_zip_archive(&mut archive)?;
    let Ok(mut entry) = archive.by_name(name) else {
        return Ok(None);
    };
    let mut buf = Vec::with_capacity(entry.size().min(ZIP_ENTRY_MAX_BYTES) as usize);
    entry
        .by_ref()
        .take(ZIP_ENTRY_MAX_BYTES)
        .read_to_end(&mut buf)
        .map_err(|e| e.to_string())?;
    if buf.len() as u64 != entry.size() {
        return Err(format!(
            "ZIP entry was truncated: {name} ({} of {} bytes)",
            buf.len(),
            entry.size()
        ));
    }
    Ok(Some(buf))
}

/// Read at most `limit` leading bytes of each named ZIP entry from one open
/// archive. Used for metadata that the schema places at the very start of a
/// part (a worksheet's `<sheetPr>`), so large sheets aren't fully inflated.
/// Missing entries yield `None`; legacy (`.xls`/`.xlsb`) sources yield all
/// `None`.
pub(crate) fn read_raw_zip_entry_prefixes(
    path: &str,
    names: &[&str],
    limit: u64,
) -> Result<Vec<Option<Vec<u8>>>, String> {
    if is_legacy_path(path) {
        return Ok(vec![None; names.len()]);
    }
    let file = std::fs::File::open(path).map_err(|e| e.to_string())?;
    let mut archive = ZipArchive::new(file).map_err(|e| e.to_string())?;
    validate_zip_archive(&mut archive)?;
    let mut out = Vec::with_capacity(names.len());
    for name in names {
        let Ok(mut entry) = archive.by_name(name) else {
            out.push(None);
            continue;
        };
        let mut buf = Vec::with_capacity(entry.size().min(limit) as usize);
        entry
            .by_ref()
            .take(limit)
            .read_to_end(&mut buf)
            .map_err(|e| e.to_string())?;
        out.push(Some(buf));
    }
    Ok(out)
}

/// Copy one deferred passthrough entry directly from an open source archive to
/// the destination writer. It never allocates a buffer proportional to the
/// entry payload.
pub(crate) fn copy_raw_zip_entry<R: Read + Seek, W: std::io::Write>(
    archive: &mut ZipArchive<R>,
    name: &str,
    out: &mut W,
) -> Result<(), String> {
    let mut entry = archive.by_name(name).map_err(|e| e.to_string())?;
    let expected = entry.size();
    let copied = std::io::copy(&mut entry.by_ref().take(ZIP_ENTRY_MAX_BYTES), out)
        .map_err(|e| e.to_string())?;
    if copied != expected {
        return Err(format!(
            "ZIP passthrough entry was truncated: {name} ({copied} of {expected} bytes)"
        ));
    }
    Ok(())
}

pub(crate) fn validate_raw_zip_archive<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
) -> Result<(), String> {
    validate_zip_archive(archive)
}
