//! Apple Numbers (`.numbers`) input.
//!
//! A `.numbers` file is a ZIP of `Index/*.iwa` parts, each a run of
//! Snappy-compressed chunks holding protobuf objects that refer to one another
//! by identifier. This reader takes each table's cell values (formulas give
//! their last computed result), date and duration formats and merged ranges.
//! A sheet with several tables becomes one worksheet per table, named
//! `Sheet - Table`. Other styles, charts and images are not read.

use std::io::{Cursor, Read, Seek};

use super::source::Source;
use super::*;

const DOCUMENT: u32 = 1;
const SHEET: u32 = 2;
const TABLE_INFO: u32 = 6000;
const TABLE_MODEL: u32 = 6001;
const TILE: u32 = 6002;
const DEFAULT_TILE_SIZE: u64 = 256;
/// Excel's sheet limits.
const MAX_ROW: u64 = 1_048_576;
const MAX_COLUMN: u64 = 16_384;
/// The most cells a merged range may cover and still be kept.
const MAX_MERGE_CELLS: u64 = 1_000_000;
/// The Excel serial of 2001-01-01, where Numbers counts dates from.
const EPOCH_SERIAL: f64 = 36_892.0;

fn damaged(path: &str) -> String {
    format!("{path}: the Numbers document is damaged")
}

// ── Snappy ──────────────────────────────────────────────────────────────────

fn varint(data: &[u8], at: &mut usize) -> Option<u64> {
    let mut value = 0u64;
    for shift in (0..64).step_by(7) {
        let byte = *data.get(*at)?;
        *at += 1;
        value |= u64::from(byte & 0x7F) << shift;
        if byte & 0x80 == 0 {
            return Some(value);
        }
    }
    None
}

/// Appends the decompression of one raw Snappy block to `out`, refusing to
/// grow it past `limit` bytes.
fn unsnappy(data: &[u8], out: &mut Vec<u8>, limit: usize) -> Option<()> {
    let mut at = 0;
    let length = usize::try_from(varint(data, &mut at)?).ok()?;
    let start = out.len();
    let end = start.checked_add(length).filter(|&end| end <= limit)?;
    while at < data.len() {
        let tag = data[at];
        at += 1;
        let extra = |at: &mut usize, bytes: usize| -> Option<usize> {
            let mut value = 0usize;
            for i in 0..bytes {
                value |= usize::from(*data.get(*at + i)?) << (8 * i);
            }
            *at += bytes;
            Some(value)
        };
        let (offset, count) = match tag & 3 {
            0 => {
                let mut count = usize::from(tag >> 2);
                if count >= 60 {
                    count = extra(&mut at, count - 59)?;
                }
                let count = count.checked_add(1)?;
                out.extend_from_slice(data.get(at..at.checked_add(count)?)?);
                at += count;
                if out.len() > end {
                    return None;
                }
                continue;
            }
            1 => (
                usize::from(tag >> 5) << 8 | extra(&mut at, 1)?,
                usize::from((tag >> 2) & 7) + 4,
            ),
            2 => (extra(&mut at, 2)?, usize::from(tag >> 2) + 1),
            _ => (extra(&mut at, 4)?, usize::from(tag >> 2) + 1),
        };
        if offset == 0 || offset > out.len() - start || out.len() + count > end {
            return None;
        }
        // The copy may overlap what it writes, repeating a run.
        for _ in 0..count {
            out.push(out[out.len() - offset]);
        }
    }
    (out.len() == end).then_some(())
}

// ── Protobuf ────────────────────────────────────────────────────────────────

enum Value<'a> {
    Int(u64),
    Bytes(&'a [u8]),
    Fixed32(u32),
    Fixed64,
}

/// The fields of one message. A damaged message ends early.
struct Fields<'a> {
    data: &'a [u8],
    at: usize,
}

impl<'a> Iterator for Fields<'a> {
    type Item = (u64, Value<'a>);

    fn next(&mut self) -> Option<Self::Item> {
        if self.at >= self.data.len() {
            return None;
        }
        let key = varint(self.data, &mut self.at)?;
        let value = match key & 7 {
            0 => Value::Int(varint(self.data, &mut self.at)?),
            1 => {
                self.data.get(self.at..self.at + 8)?;
                self.at += 8;
                Value::Fixed64
            }
            2 => {
                let length = usize::try_from(varint(self.data, &mut self.at)?).ok()?;
                let end = self.at.checked_add(length)?;
                let bytes = self.data.get(self.at..end)?;
                self.at = end;
                Value::Bytes(bytes)
            }
            5 => {
                let bytes = self.data.get(self.at..self.at + 4)?;
                self.at += 4;
                Value::Fixed32(u32::from_le_bytes(bytes.try_into().ok()?))
            }
            _ => return None,
        };
        Some((key >> 3, value))
    }
}

fn fields(data: &[u8]) -> Fields<'_> {
    Fields { data, at: 0 }
}

/// Every length-delimited value of field `number`.
fn all(data: &[u8], number: u64) -> impl Iterator<Item = &[u8]> {
    fields(data).filter_map(move |(n, value)| match value {
        Value::Bytes(bytes) if n == number => Some(bytes),
        _ => None,
    })
}

fn first(data: &[u8], number: u64) -> Option<&[u8]> {
    all(data, number).next()
}

fn int(data: &[u8], number: u64) -> Option<u64> {
    fields(data).find_map(|(n, value)| match value {
        Value::Int(v) if n == number => Some(v),
        Value::Fixed32(v) if n == number => Some(u64::from(v)),
        _ => None,
    })
}

/// The identifier in a `TSP.Reference` field.
fn reference(data: &[u8], number: u64) -> Option<u64> {
    int(first(data, number)?, 1)
}

// ── Objects ─────────────────────────────────────────────────────────────────

#[derive(Default)]
struct Objects {
    /// Identifier to message type and body.
    all: HashMap<u64, (u32, Vec<u8>)>,
}

impl Objects {
    fn get(&self, id: u64, kind: u32) -> Option<&[u8]> {
        self.all
            .get(&id)
            .filter(|(k, _)| *k == kind)
            .map(|(_, body)| body.as_slice())
    }

    fn body(&self, id: u64) -> Option<&[u8]> {
        self.all.get(&id).map(|(_, body)| body.as_slice())
    }

    /// Adds the objects of one `.iwa` part.
    fn add(&mut self, part: &[u8], budget: &mut ReadBudget) -> Option<Result<(), String>> {
        let limit = usize::try_from(budget.limits.max_zip_entry_bytes).unwrap_or(usize::MAX);
        let mut plain = Vec::new();
        let mut at = 0;
        while at < part.len() {
            let header = part.get(at..at + 4)?;
            if header[0] != 0 {
                return None;
            }
            let length = u32::from_le_bytes([header[1], header[2], header[3], 0]) as usize;
            let chunk = part.get(at + 4..at + 4 + length)?;
            unsnappy(chunk, &mut plain, limit)?;
            at += 4 + length;
        }
        if let Err(error) = budget.charge(plain.len() as u64, "Numbers part") {
            return Some(Err(error));
        }
        let mut at = 0;
        while at < plain.len() {
            let length = usize::try_from(varint(&plain, &mut at)?).ok()?;
            let info = plain.get(at..at.checked_add(length)?)?;
            at += length;
            let id = int(info, 1)?;
            // The object is the first message; any others amend it.
            for (n, message) in all(info, 2).enumerate() {
                let size = usize::try_from(int(message, 3)?).ok()?;
                let body = plain.get(at..at.checked_add(size)?)?;
                at += size;
                if n == 0 {
                    let kind = u32::try_from(int(message, 1)?).ok()?;
                    self.all.insert(id, (kind, body.to_vec()));
                }
            }
        }
        Some(Ok(()))
    }
}

fn load_parts<R: Read + Seek>(
    archive: &mut zip::ZipArchive<R>,
    path: &str,
    objects: &mut Objects,
    budget: &mut ReadBudget,
    nested: bool,
) -> Result<(), String> {
    limits::validate_zip_archive_with_budget(archive, budget)?;
    for index in 0..archive.len() {
        budget.check()?;
        let mut entry = archive
            .by_index(index)
            .map_err(|e| format!("{path}: {e}"))?;
        let name = entry
            .name()
            .map_err(|e| format!("{path}: {e}"))?
            .into_owned();
        if name.ends_with(".iwph") || name.ends_with(".iwpv2") {
            return Err(foreign::encrypted_workbook_error(path));
        }
        let is_index = !nested && name.ends_with("Index.zip");
        if !name.ends_with(".iwa") && !is_index {
            continue;
        }
        let mut bytes = Vec::new();
        entry
            .by_ref()
            .take(budget.limits.max_zip_entry_bytes)
            .read_to_end(&mut bytes)
            .map_err(|e| format!("{path}: {name}: {e}"))?;
        if is_index {
            // Older documents keep the parts in a ZIP inside the ZIP.
            let mut inner =
                zip::ZipArchive::new(Cursor::new(bytes)).map_err(|e| format!("{path}: {e}"))?;
            load_parts(&mut inner, path, objects, budget, true)?;
        } else {
            objects.add(&bytes, budget).ok_or_else(|| damaged(path))??;
        }
    }
    Ok(())
}

// ── Tables ──────────────────────────────────────────────────────────────────

/// The string and rich-text entries of a data list, by key.
fn data_list(objects: &Objects, id: Option<u64>) -> HashMap<u64, &[u8]> {
    let Some(list) = id.and_then(|id| objects.body(id)) else {
        return HashMap::new();
    };
    let segments = all(list, 4)
        .filter_map(|r| objects.body(int(r, 1)?))
        .flat_map(|segment| all(segment, 3));
    all(list, 3)
        .chain(segments)
        .filter_map(|entry| Some((int(entry, 1)?, entry)))
        .collect()
}

fn rich_text(objects: &Objects, entry: &[u8]) -> Option<String> {
    let payload = objects.body(reference(entry, 9)?)?;
    let storage = objects.body(reference(payload, 1)?)?;
    Some(
        all(storage, 3)
            .map(|text| String::from_utf8_lossy(text))
            .collect(),
    )
}

/// An IEEE 754 decimal128, as the nearest `f64`.
fn decimal128(bytes: &[u8]) -> Option<f64> {
    let bytes: [u8; 16] = bytes.try_into().ok()?;
    let exponent = (i32::from(bytes[15] & 0x7F) << 7 | i32::from(bytes[14] >> 1)) - 0x1820;
    let mut mantissa = u128::from(bytes[14] & 1);
    for &byte in bytes[..14].iter().rev() {
        mantissa = mantissa << 8 | u128::from(byte);
    }
    let sign = if bytes[15] & 0x80 != 0 { "-" } else { "" };
    format!("{sign}{mantissa}e{exponent}").parse().ok()
}

/// One cell's value and, for dates and durations, its number format.
fn cell(
    data: &[u8],
    path: &str,
    objects: &Objects,
    strings: &HashMap<u64, &[u8]>,
    rich: &HashMap<u64, &[u8]>,
) -> Result<Option<(SheetCell, Option<&'static str>)>, String> {
    let header = data.get(..12).ok_or_else(|| damaged(path))?;
    if header[0] != 5 {
        return Err(format!(
            "{path} was saved by an old version of Numbers; open and save it in a current one"
        ));
    }
    let flags = u32::from_le_bytes([header[8], header[9], header[10], header[11]]);
    let mut at = 12;
    let mut take = |present: u32, size: usize| -> Result<Option<&[u8]>, String> {
        if flags & present == 0 {
            return Ok(None);
        }
        let field = data.get(at..at + size).ok_or_else(|| damaged(path))?;
        at += size;
        Ok(Some(field))
    };
    let number = |field: Option<&[u8]>| {
        field
            .and_then(|b| b.try_into().ok())
            .map(f64::from_le_bytes)
    };
    let key = |field: Option<&[u8]>| {
        field
            .and_then(|b| b.try_into().ok())
            .map(|b| u64::from(u32::from_le_bytes(b)))
    };
    let decimal = take(0x1, 16)?.and_then(decimal128);
    let double = number(take(0x2, 8)?);
    let seconds = number(take(0x4, 8)?);
    let string = key(take(0x8, 4)?);
    let rich_id = key(take(0x10, 4)?);

    let text = |s: String| (!s.is_empty()).then(|| (SheetCell::Str(s.into()), None));
    Ok(match header[1] {
        // Numbers and currency amounts.
        2 | 10 => decimal.or(double).map(|v| (sheet::num_to_cell(v), None)),
        3 => string
            .and_then(|key| first(strings.get(&key)?, 3))
            .and_then(|s| text(String::from_utf8_lossy(s).into_owned())),
        5 => seconds.map(|seconds| {
            let serial = EPOCH_SERIAL + seconds / 86_400.0;
            let format = if serial.fract() == 0.0 {
                "yyyy-mm-dd"
            } else {
                "yyyy-mm-dd hh:mm:ss"
            };
            (sheet::num_to_cell(serial), Some(format))
        }),
        6 => double.map(|v| (SheetCell::Bool(v > 0.0), None)),
        7 => double.map(|v| (sheet::num_to_cell(v / 86_400.0), Some("[h]:mm:ss"))),
        8 => Some((SheetCell::Error(ExcelError::Value), None)),
        9 => rich_id
            .and_then(|key| rich_text(objects, rich.get(&key)?))
            .and_then(text),
        _ => None,
    })
}

/// Merged ranges, 1-based and inclusive, from the table's formula store or,
/// failing that, its merge region map.
fn merges(objects: &Objects, model: &[u8], store: &[u8]) -> Vec<MergeRect> {
    let mut found = Vec::new();
    let mut add = |top: u64, bottom: u64, left: u64, right: u64| {
        if top <= bottom
            && left <= right
            && bottom < MAX_ROW
            && right < MAX_COLUMN
            && (bottom - top + 1) * (right - left + 1) <= MAX_MERGE_CELLS
        {
            found.push((
                (top as u32 + 1, left as u32 + 1),
                (bottom as u32 + 1, right as u32 + 1),
            ));
        }
    };
    let formulas = first(model, 47).and_then(|owner| first(owner, 2));
    for pair in formulas.iter().flat_map(|store| all(store, 3)) {
        let tract = first(pair, 2)
            .and_then(|formula| first(formula, 1))
            .and_then(|nodes| first(nodes, 1))
            .and_then(|node| first(node, 40));
        let range = |number| {
            let range = first(tract?, number)?;
            let begin = int(range, 1)?;
            Some((begin, int(range, 2).unwrap_or(begin)))
        };
        if let (Some((left, right)), Some((top, bottom))) = (range(3), range(4)) {
            add(top, bottom, left, right);
        }
    }
    if found.is_empty()
        && let Some(map) = reference(store, 13).and_then(|id| objects.body(id))
    {
        for range in all(map, 1) {
            let packed = |number| first(range, number).and_then(|m| int(m, 1));
            if let (Some(origin), Some(size)) = (packed(1), packed(2)) {
                let (row, col) = (origin & 0xFFFF, origin >> 16);
                let (rows, cols) = (size & 0xFFFF, size >> 16);
                if rows > 0 && cols > 0 {
                    let (bottom, right) = (row + rows - 1, col + cols - 1);
                    if bottom < MAX_ROW && right < MAX_COLUMN && rows * cols <= MAX_MERGE_CELLS {
                        found.push((
                            (row as u32 + 1, col as u32 + 1),
                            (bottom as u32 + 1, right as u32 + 1),
                        ));
                    }
                }
            }
        }
    }
    found
}

struct Table {
    cells: HashMap<(u32, u32), SheetCell>,
    formats: HashMap<(u32, u32), String>,
    merges: Vec<MergeRect>,
}

fn table(
    path: &str,
    objects: &Objects,
    model: &[u8],
    budget: &mut ReadBudget,
) -> Result<Table, String> {
    let store = first(model, 4).ok_or_else(|| damaged(path))?;
    let columns = int(model, 7).unwrap_or(0).min(MAX_COLUMN) as usize;
    let strings = data_list(objects, reference(store, 4));
    let rich = data_list(objects, reference(store, 17));
    let mut table = Table {
        cells: HashMap::new(),
        formats: HashMap::new(),
        merges: merges(objects, model, store),
    };
    let tiles = first(store, 3).ok_or_else(|| damaged(path))?;
    let tile_size = int(tiles, 2)
        .filter(|&s| s > 0)
        .unwrap_or(DEFAULT_TILE_SIZE);
    for tile_ref in all(tiles, 1) {
        budget.check()?;
        let base = int(tile_ref, 1).unwrap_or(0).saturating_mul(tile_size);
        let tile = reference(tile_ref, 2)
            .and_then(|id| objects.get(id, TILE))
            .ok_or_else(|| damaged(path))?;
        for row_info in all(tile, 5) {
            let row = base.saturating_add(int(row_info, 1).unwrap_or(0));
            let (Some(buffer), Some(offsets)) = (first(row_info, 6), first(row_info, 7)) else {
                return Err(format!(
                    "{path} was saved by an old version of Numbers; open and save it in a current one"
                ));
            };
            if row >= MAX_ROW {
                return Err(format!("{path}: a table goes past row {MAX_ROW}"));
            }
            let scale = if int(row_info, 8) == Some(1) { 4 } else { 1 };
            for (col, offset) in offsets.as_chunks::<2>().0.iter().take(columns).enumerate() {
                // -1 marks a column with no cell.
                let Ok(offset) = usize::try_from(i16::from_le_bytes(*offset)) else {
                    continue;
                };
                let data = buffer.get(offset * scale..).ok_or_else(|| damaged(path))?;
                let Some((value, format)) = cell(data, path, objects, &strings, &rich)? else {
                    continue;
                };
                if table.cells.len() >= budget.limits.max_sheet_cells {
                    return Err(format!(
                        "{path}: a table has more than {} cells",
                        budget.limits.max_sheet_cells
                    ));
                }
                let position = (row as u32 + 1, col as u32 + 1);
                if let Some(format) = format {
                    table.formats.insert(position, format.to_string());
                }
                table.cells.insert(position, value);
            }
        }
    }
    Ok(table)
}

/// A worksheet name Excel accepts, different from those in `used`.
pub(super) fn sheet_name(wanted: &str, used: &mut Vec<String>) -> String {
    let clean: String = wanted
        .chars()
        .map(|c| if "[]:*?/\\".contains(c) { '_' } else { c })
        .collect();
    let clean = clean.trim_matches('\'');
    let clean = if clean.is_empty() { "Sheet" } else { clean };
    let mut number = 1;
    loop {
        let suffix = if number == 1 {
            String::new()
        } else {
            format!(" ({number})")
        };
        // Excel's limit is 31 characters.
        let name: String = clean
            .chars()
            .take(31 - suffix.len())
            .chain(suffix.chars())
            .collect();
        let lower = name.to_lowercase();
        if !used.contains(&lower) {
            used.push(lower);
            return name;
        }
        number += 1;
    }
}

pub(super) fn read_numbers(
    source: &Source<'_>,
    options: &ReadOptions,
) -> Result<Vec<WorkbookSheet>, String> {
    let mut budget = ReadBudget::new(options)?;
    budget.check()?;
    let path = &source.to_string();
    let file = source.open().map_err(|e| format!("{path}: {e}"))?;
    let mut archive =
        zip::ZipArchive::new(file).map_err(|e| format!("{path} is not a Numbers document: {e}"))?;
    let mut objects = Objects::default();
    load_parts(&mut archive, path, &mut objects, &mut budget, false)?;

    let document = objects
        .all
        .values()
        .find(|(kind, _)| *kind == DOCUMENT)
        .map(|(_, body)| body.as_slice())
        .ok_or_else(|| format!("{path} is not a Numbers document"))?;
    let mut sheets = Vec::new();
    let mut used = Vec::new();
    for sheet_ref in all(document, 1) {
        let Some(sheet) = int(sheet_ref, 1).and_then(|id| objects.get(id, SHEET)) else {
            continue;
        };
        let name = String::from_utf8_lossy(first(sheet, 1).unwrap_or_default()).into_owned();
        let models: Vec<&[u8]> = all(sheet, 2)
            .filter_map(|r| objects.get(int(r, 1)?, TABLE_INFO))
            .filter_map(|info| objects.get(reference(info, 2)?, TABLE_MODEL))
            .collect();
        let several = models.len() > 1;
        // A sheet with no table (only charts or text) stays, empty.
        let empty = models.is_empty().then_some(None);
        for model in models.into_iter().map(Some).chain(empty) {
            let (wanted, found) = match model {
                Some(model) => {
                    let title = String::from_utf8_lossy(first(model, 8).unwrap_or_default());
                    let wanted = if several {
                        format!("{name} - {title}")
                    } else {
                        name.clone()
                    };
                    (wanted, Some(table(path, &objects, model, &mut budget)?))
                }
                None => (name.clone(), None),
            };
            let found = found.unwrap_or_else(|| Table {
                cells: HashMap::new(),
                formats: HashMap::new(),
                merges: Vec::new(),
            });
            let name = sheet_name(&wanted, &mut used);
            validate_sheet_model_within(
                &name,
                found.cells.len(),
                found.merges.len(),
                &budget.limits,
            )?;
            sheets.push(foreign::plain_sheet(
                name,
                found.cells,
                found.merges,
                found.formats,
            ));
        }
        validate_workbook_model_count(sheets.len())?;
    }
    if sheets.is_empty() {
        return Err(format!("{path}: the Numbers document has no sheets"));
    }
    Ok(sheets)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn snappy_copies_may_overlap_and_are_bounded() {
        // Length 8, literal "ab", then copy 6 bytes from 2 back.
        let block = [8, 0x04, b'a', b'b', 0x09, 0x02];
        let mut out = Vec::new();
        assert!(unsnappy(&block, &mut out, 100).is_some());
        assert_eq!(out, b"abababab");
        assert!(unsnappy(&block, &mut Vec::new(), 7).is_none());
        // A copy from before the start.
        assert!(unsnappy(&[4, 0x01, 0x05], &mut Vec::new(), 100).is_none());
    }

    #[test]
    fn damaged_parts_do_not_panic() {
        let path = format!(
            "{}/tests/fixtures/numbers/tables.numbers",
            env!("CARGO_MANIFEST_DIR")
        );
        let mut archive = zip::ZipArchive::new(std::fs::File::open(path).unwrap()).unwrap();
        let mut budget = ReadBudget::new(&ReadOptions::default()).unwrap();
        for index in 0..archive.len() {
            let mut part = Vec::new();
            archive
                .by_index(index)
                .unwrap()
                .read_to_end(&mut part)
                .unwrap();
            for at in (0..part.len()).step_by(part.len() / 300 + 1) {
                let mut damaged = part.clone();
                damaged[at] ^= 0xA5;
                let mut objects = Objects::default();
                let _ = objects.add(&damaged, &mut budget);
                let _ = objects.add(&part[..at], &mut budget);
                for (_, body) in objects.all.values() {
                    let _ = fields(body).count();
                }
            }
        }
    }
}
