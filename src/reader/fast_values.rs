//! Byte-level worksheet scanner: the values-only reader behind
//! `elixcee.read_values`, and the fast path of the normal load.
//!
//! `load_workbook` builds an editable workbook: styles, formulas, merges,
//! tables and everything else a later save needs, stored in per-cell hash
//! maps. A caller that only wants the cell values pays for all of that. This
//! module reads one worksheet's values straight into a flat, row-major cell
//! list, skipping styles and every optional worksheet feature.
//!
//! The values it returns are exactly the values `load_workbook(path)` followed
//! by `get_range("A1:<last cell>")` would return. To keep that true without a
//! second copy of every parsing rule, the byte scanner below only accepts the
//! plain shapes that real writers emit (`<c r=".." t=".."><v>..</v></c>`,
//! inline strings with a single `<t>`, formulas with a cached value). On
//! anything else (namespace prefixes, rich inline text, CDATA, comments,
//! a missing cell reference, an out-of-range shared-string index, ...) it
//! gives up and the worksheet is parsed again by the full reader
//! (`xlsx_sheet_cells_validated`), so unusual input gets the full reader's
//! values and the full reader's errors.
//!
//! The load path (`read_workbook_from_archive`) uses the same scanner in
//! "full" mode (`sheet_cells_fast`), which also collects formulas, style
//! indices and row properties, and parses everything outside `<sheetData>`
//! with the full reader.

use super::{
    ExcelError, ReadBudget, ReadOptions, SheetCell, XML_MAX_ATTRIBUTE_VALUE_BYTES,
    XML_MAX_TEXT_NODE_BYTES, XlsxSheetData, XlsxStyles, XmlBudgetValidator, XmlIter,
    decode_xstring, num_to_cell, parse_cell_ref, resolve_xlsx_target,
    validate_shared_strings_within, validate_sheet_model_within, validate_workbook_model_count,
    validate_workbook_sheet_elements, validate_workbook_sheets, validate_xml_preamble,
    validate_zip_archive_with_budget, xlsx_parse_cell, xlsx_shared_strings, xlsx_sheet_cells_impl,
    xlsx_sheet_cells_validated, xlsx_styles, xlsx_workbook_date1904, xlsx_workbook_sheets,
    xlsx_worksheet_rels, xml_unescape_cow, zip_part_name, zip_read_text_with_budget,
};
use elixcee_types::Text;
use std::borrow::Cow;
use std::collections::HashMap;
use zip::ZipArchive;

/// Largest dense grid `read_values` will build (rows × columns of the used
/// range, empty cells included). A single far-away cell such as XFD1048576
/// would otherwise ask for billions of `None`s.
pub(crate) const VALUES_GRID_MAX_CELLS: u64 = 50_000_000;

/// One non-empty cell value. Text is kept as a byte range into the worksheet
/// XML whenever it needed no entity decoding, so plain strings are never
/// copied before they become Python strings.
#[derive(Debug, Clone, PartialEq)]
pub(crate) enum FastCell {
    Int(i64),
    Float(f64),
    /// Index into `SheetValues::shared`.
    Shared(u32),
    /// `SheetValues::xml[start..end]`.
    Slice {
        start: u32,
        end: u32,
    },
    /// Index into `SheetValues::owned`.
    Owned(u32),
    Bool(bool),
    Error(ExcelError),
    /// A number shown with a date or time format (typed reads only): the
    /// serial as stored, in the workbook's own date system.
    Date(f64),
}

/// One cell value borrowed from a [`SheetValues`].
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum CellValueRef<'a> {
    Int(i64),
    Float(f64),
    Str(&'a str),
    Bool(bool),
    Error(&'a ExcelError),
}

/// One cell value of a typed read ([`read_typed_values`]): like
/// [`CellValueRef`], with numbers shown as dates or times kept apart.
#[derive(Debug, Clone, Copy, PartialEq)]
#[non_exhaustive]
pub enum TypedValueRef<'a> {
    Int(i64),
    Float(f64),
    Str(&'a str),
    Bool(bool),
    Error(&'a ExcelError),
    /// A number whose cell format is a date or time format.
    DateTime(ExcelDateTime),
}

/// A date and/or time cell value: an Excel serial in the 1900 date system
/// (a `date1904` workbook's serials are already converted), so serial 1 is
/// 1900-01-01 and the fraction is the time of day.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct ExcelDateTime {
    serial: f64,
}

impl ExcelDateTime {
    /// Wrap a 1900-system serial.
    pub fn from_serial(serial: f64) -> Self {
        Self { serial }
    }

    /// The 1900-system serial (`46327.0` for 2026-11-01).
    pub fn serial(&self) -> f64 {
        self.serial
    }

    /// Whether the value has no date part (a time of day such as `0.5`).
    pub fn is_time_only(&self) -> bool {
        (0.0..1.0).contains(&self.serial)
    }

    /// `(year, month, day)` of the date part, or `None` before serial 1.
    /// Serial 60 is Excel's fictitious 1900-02-29.
    pub fn date(&self) -> Option<(i32, u32, u32)> {
        let (days, _) = self.split()?;
        (days >= 1).then(|| crate::types::serial_to_ymd(days))
    }

    /// `(hour, minute, second, nanosecond)` of the time part, rounded to
    /// the millisecond as Excel stores it.
    pub fn time(&self) -> Option<(u32, u32, u32, u32)> {
        let (_, millis) = self.split()?;
        let secs = (millis / 1000) as u32;
        Some((
            secs / 3600,
            secs / 60 % 60,
            secs % 60,
            (millis % 1000) as u32 * 1_000_000,
        ))
    }

    /// Whole days and milliseconds into the day.
    fn split(&self) -> Option<(i64, i64)> {
        if !self.serial.is_finite() || self.serial < 0.0 || self.serial >= 3_000_000.0 {
            return None;
        }
        let total = (self.serial * 86_400_000.0).round() as i64;
        Some((total / 86_400_000, total % 86_400_000))
    }
}

/// The values of one worksheet, sorted by `(row, col)` with no duplicates.
///
/// Returned by [`read_values`]. Cells are 1-based; empty cells are not stored.
pub struct SheetValues {
    xml: String,
    pub(crate) shared: Vec<Text>,
    owned: Vec<String>,
    /// `(row, col, value)`, 1-based, sorted, unique.
    pub(crate) cells: Vec<(u32, u32, FastCell)>,
    /// Last used row / column (0 for an empty sheet). The grid starts at A1.
    pub(crate) rows: u32,
    pub(crate) cols: u32,
    /// The workbook uses the 1904 date system.
    date1904: bool,
}

impl SheetValues {
    /// Last used row (1-based; 0 for an empty sheet). The used range starts at A1.
    pub fn rows(&self) -> u32 {
        self.rows
    }

    /// Last used column (1-based; 0 for an empty sheet).
    pub fn cols(&self) -> u32 {
        self.cols
    }

    /// Number of non-empty cells.
    pub fn len(&self) -> usize {
        self.cells.len()
    }

    /// Whether the sheet has no non-empty cells.
    pub fn is_empty(&self) -> bool {
        self.cells.is_empty()
    }

    /// Whether the workbook uses the 1904 date system. Only known for typed
    /// reads ([`read_typed_values`]); `false` otherwise.
    pub fn date1904(&self) -> bool {
        self.date1904
    }

    /// The non-empty cells with dates and times told apart from numbers.
    /// Cells come back as [`TypedValueRef::DateTime`] only from a typed read
    /// ([`read_typed_values`]); after [`read_values`] every number is a number.
    pub fn iter_typed(&self) -> impl Iterator<Item = (u32, u32, TypedValueRef<'_>)> + '_ {
        let offset = if self.date1904 { 1462.0 } else { 0.0 };
        self.cells.iter().map(move |(row, col, cell)| {
            let value = match cell {
                FastCell::Date(serial) => {
                    TypedValueRef::DateTime(ExcelDateTime::from_serial(serial + offset))
                }
                other => match self.value(other) {
                    CellValueRef::Int(n) => TypedValueRef::Int(n),
                    CellValueRef::Float(f) => TypedValueRef::Float(f),
                    CellValueRef::Str(s) => TypedValueRef::Str(s),
                    CellValueRef::Bool(b) => TypedValueRef::Bool(b),
                    CellValueRef::Error(e) => TypedValueRef::Error(e),
                },
            };
            (*row, *col, value)
        })
    }

    /// The non-empty cells as `(row, col, value)`, 1-based, in row-major order.
    pub fn iter(&self) -> impl Iterator<Item = (u32, u32, CellValueRef<'_>)> + '_ {
        self.cells
            .iter()
            .map(move |(row, col, cell)| (*row, *col, self.value(cell)))
    }

    fn value<'a>(&'a self, cell: &'a FastCell) -> CellValueRef<'a> {
        match cell {
            FastCell::Int(n) => CellValueRef::Int(*n),
            FastCell::Float(f) => CellValueRef::Float(*f),
            FastCell::Bool(b) => CellValueRef::Bool(*b),
            FastCell::Error(e) => CellValueRef::Error(e),
            FastCell::Date(f) => match num_to_cell(*f) {
                SheetCell::Integer(n) => CellValueRef::Int(n),
                _ => CellValueRef::Float(*f),
            },
            FastCell::Shared(_) | FastCell::Slice { .. } | FastCell::Owned(_) => {
                CellValueRef::Str(self.text(cell))
            }
        }
    }

    /// The text of a `Slice` or `Owned` cell (`""` for other variants).
    pub(crate) fn text(&self, cell: &FastCell) -> &str {
        match cell {
            FastCell::Slice { start, end } => &self.xml[*start as usize..*end as usize],
            FastCell::Owned(index) => &self.owned[*index as usize],
            FastCell::Shared(index) => &self.shared[*index as usize],
            _ => "",
        }
    }

    /// `is_date(row, col)` marks the numbers shown as dates (typed reads).
    fn from_sheet_cells(
        cells: HashMap<(u32, u32), SheetCell>,
        shared: Vec<Text>,
        is_date: impl Fn(u32, u32) -> bool,
    ) -> Self {
        let mut owned = Vec::new();
        let mut list: Vec<(u32, u32, FastCell)> = cells
            .into_iter()
            .map(|((row, col), cell)| {
                let value = match cell {
                    SheetCell::Integer(n) if is_date(row, col) => FastCell::Date(n as f64),
                    SheetCell::Float(f) if is_date(row, col) => FastCell::Date(f),
                    SheetCell::Integer(n) => FastCell::Int(n),
                    SheetCell::Float(f) => FastCell::Float(f),
                    SheetCell::Bool(b) => FastCell::Bool(b),
                    SheetCell::Error(e) => FastCell::Error(e),
                    SheetCell::Str(s) => {
                        owned.push(s.into());
                        FastCell::Owned((owned.len() - 1) as u32)
                    }
                };
                (row, col, value)
            })
            .collect();
        list.sort_unstable_by_key(|(row, col, _)| (*row, *col));
        let mut values = SheetValues {
            xml: String::new(),
            shared,
            owned,
            cells: list,
            rows: 0,
            cols: 0,
            date1904: false,
        };
        values.compute_extent();
        values
    }

    fn compute_extent(&mut self) {
        self.rows = self.cells.last().map_or(0, |(row, _, _)| *row);
        self.cols = self.cells.iter().map(|(_, col, _)| *col).max().unwrap_or(0);
    }

    fn check_grid_size(&self) -> Result<(), String> {
        let total = u64::from(self.rows) * u64::from(self.cols);
        if total > VALUES_GRID_MAX_CELLS {
            return Err(format!(
                "used range is too large for read_values: {} rows x {} columns \
                 (maximum is {} cells); use load_workbook(...).get_range or open_stream",
                self.rows, self.cols, VALUES_GRID_MAX_CELLS
            ));
        }
        Ok(())
    }
}

/// Read the cell values of one worksheet (`sheet` matched case-insensitively,
/// default the first sheet) from an `.xlsx`/`.xlsm`/`.ods` file, with the
/// default read limits.
///
/// This is the values-only reader behind Python's `elixcee.read_values`: it
/// skips styles, formulas text and every other part an editable workbook
/// needs. Use [`crate::vm::Vm::load_workbook_file`] to edit and save.
///
/// ```no_run
/// use elixcee::reader::{CellValueRef, read_values};
/// let values = read_values("book.xlsx", None).unwrap();
/// for (row, col, value) in values.iter() {
///     if let CellValueRef::Float(f) = value {
///         println!("{row},{col}: {f}");
///     }
/// }
/// ```
pub fn read_values(path: &str, sheet: Option<&str>) -> Result<SheetValues, String> {
    read_sheet_values(path, sheet, &ReadOptions::default())
}

/// [`read_values`] with explicit read limits.
pub fn read_sheet_values(
    path: &str,
    sheet: Option<&str>,
    options: &ReadOptions,
) -> Result<SheetValues, String> {
    read_values_impl(path, sheet, options, false)
}

/// [`read_values`] that also reads each cell's number format, so numbers
/// shown as dates or times come back as [`TypedValueRef::DateTime`] from
/// [`SheetValues::iter_typed`] (with the workbook's `date1904` flag applied).
/// A cell is a date when its format has a date or time part: the built-in
/// date formats (ids 14–22, 27–36, 45–47, 50–58) and custom codes such as
/// `yyyy/mm/dd`, `ggge"年"m"月"d"日"` or `[DBNum1][$-411]yyyy"年"m"月"d"日"`.
///
/// ```no_run
/// use elixcee::reader::{TypedValueRef, read_typed_values};
/// let values = read_typed_values("book.xlsx", None).unwrap();
/// for (row, col, value) in values.iter_typed() {
///     if let TypedValueRef::DateTime(when) = value {
///         println!("{row},{col}: {:?} {:?}", when.date(), when.time());
///     }
/// }
/// ```
pub fn read_typed_values(path: &str, sheet: Option<&str>) -> Result<SheetValues, String> {
    read_sheet_typed_values(path, sheet, &ReadOptions::default())
}

/// [`read_typed_values`] with explicit read limits.
pub fn read_sheet_typed_values(
    path: &str,
    sheet: Option<&str>,
    options: &ReadOptions,
) -> Result<SheetValues, String> {
    read_values_impl(path, sheet, options, true)
}

/// Built-in number formats (ids without a `<numFmt>` entry) that show dates
/// or times, including the East Asian ones (27–36, 50–58).
fn builtin_format_is_date(id: u32) -> bool {
    matches!(id, 14..=22 | 27..=36 | 45..=47 | 50..=58)
}

/// Whether the number format `id` (custom codes in `custom`) shows a date.
pub(super) fn format_id_is_date(id: u32, custom: &HashMap<u32, String>) -> bool {
    match custom.get(&id) {
        Some(code) => crate::formula::is_date_format(code),
        None => builtin_format_is_date(id),
    }
}

fn read_values_impl(
    path: &str,
    sheet: Option<&str>,
    options: &ReadOptions,
    typed: bool,
) -> Result<SheetValues, String> {
    let mut budget = ReadBudget::new(options)?;
    budget.check()?;
    let extension = std::path::Path::new(path)
        .extension()
        .and_then(|value| value.to_str());
    if !extension.is_some_and(|value| {
        ["xlsx", "xlsm", "xltx", "xltm"]
            .iter()
            .any(|known| value.eq_ignore_ascii_case(known))
    }) || !super::foreign::starts_like_zip(path)?
    {
        // .ods, .xls/.xlsb, an unsupported extension (same error), or an
        // .xlsx that is not a ZIP package (judged by its content).
        let mut sheets = super::read_workbook_with_options(path, options)?;
        let chosen = choose_sheet(sheets.iter().map(|s| s.name.as_str()), sheet)?;
        let ws = sheets.swap_remove(chosen);
        let formats = ws.cell_number_formats;
        let values = SheetValues::from_sheet_cells(ws.cells, Vec::new(), |row, col| {
            typed
                && formats
                    .get(&(row, col))
                    .is_some_and(|code| crate::formula::is_date_format(code))
        });
        values.check_grid_size()?;
        return Ok(values);
    }
    let file = std::fs::File::open(path).map_err(|e| e.to_string())?;
    let mut archive = ZipArchive::new(file).map_err(|e| e.to_string())?;
    validate_zip_archive_with_budget(&mut archive, &mut budget)?;
    budget.check()?;
    let wb_xml = zip_read_text_with_budget(&mut archive, "xl/workbook.xml", &budget)?;
    validate_workbook_sheet_elements(&wb_xml)?;
    let date1904 = typed && xlsx_workbook_date1904(&wb_xml);
    let sheet_refs = xlsx_workbook_sheets(&wb_xml);
    validate_workbook_sheets(&sheet_refs)?;
    validate_workbook_model_count(sheet_refs.len())?;
    let rels_xml = zip_read_text_with_budget(&mut archive, "xl/_rels/workbook.xml.rels", &budget)?;
    let rels = xlsx_worksheet_rels(&rels_xml)?;
    let other_sheets = super::xlsx_non_worksheet_sheet_rels(&rels_xml);
    let sheet_refs: Vec<_> = sheet_refs
        .into_iter()
        .filter(|(_, rid, ..)| rels.contains_key(rid) || !other_sheets.contains(rid))
        .collect();
    let chosen = choose_sheet(sheet_refs.iter().map(|(name, ..)| name.as_str()), sheet)?;
    let (name, rid, _, _) = &sheet_refs[chosen];
    let target = rels
        .get(rid)
        .ok_or_else(|| format!("worksheet relationship is missing for {name} ({rid})"))?;
    let zip_path = resolve_xlsx_target(target)?;
    let Some(zip_path) = zip_part_name(&archive, &zip_path) else {
        return Err(format!("worksheet part is missing: {zip_path}"));
    };

    let shared: Vec<Text> = if zip_part_name(&archive, "xl/sharedStrings.xml").is_some() {
        let xml = zip_read_text_with_budget(&mut archive, "xl/sharedStrings.xml", &budget)?;
        budget.check()?;
        let strings = xlsx_shared_strings(&xml);
        validate_shared_strings_within(&strings, &budget.limits)?;
        strings
    } else {
        Vec::new()
    };

    // Typed reads: which cellXfs entries (a cell's `s`) show dates.
    let styles = if typed && zip_part_name(&archive, "xl/styles.xml").is_some() {
        let xml = zip_read_text_with_budget(&mut archive, "xl/styles.xml", &budget)?;
        budget.check()?;
        xlsx_styles(&xml)
    } else {
        XlsxStyles::default()
    };
    let date_xfs: Vec<bool> = styles
        .cell_xfs
        .iter()
        .map(|id| id.is_some_and(|id| format_id_is_date(id, &styles.number_formats)))
        .collect();

    let (xml, prescan) = {
        let entry = super::zip_entry_by_part_name(&mut archive, &zip_path)?;
        let size = entry.size();
        let setup = ScanSetup {
            shared_len: shared.len(),
            date_xfs: &date_xfs,
            cell_xfs: None,
        };
        read_worksheet_scanning(entry, size, &budget, setup)?
    };
    budget.check()?;
    let mut values =
        match scan_worksheet(&zip_path, &xml, prescan, shared.len(), &budget, &date_xfs)? {
            Some(scan) => {
                let mut values = SheetValues {
                    xml,
                    shared,
                    owned: scan.owned,
                    cells: scan.cells,
                    rows: 0,
                    cols: 0,
                    date1904: false,
                };
                if !scan.sorted {
                    normalise_order(&mut values.cells);
                }
                values.compute_extent();
                values
            }
            None => {
                let data = xlsx_sheet_cells_validated(
                    &zip_path,
                    &xml,
                    &shared,
                    &styles.cell_xfs,
                    &budget,
                )?;
                let style_ids = data.style_ids;
                SheetValues::from_sheet_cells(data.cells, shared, |row, col| {
                    style_ids
                        .get(&(row, col))
                        .is_some_and(|id| format_id_is_date(*id, &styles.number_formats))
                })
            }
        };
    values.date1904 = date1904;
    validate_sheet_model_within(name, values.cells.len(), 0, &budget.limits)?;
    values.check_grid_size()?;
    Ok(values)
}

fn choose_sheet<'a>(
    mut names: impl Iterator<Item = &'a str>,
    wanted: Option<&str>,
) -> Result<usize, String> {
    match wanted {
        None => names
            .next()
            .map(|_| 0)
            .ok_or_else(|| "Workbook has no sheets".to_string()),
        Some(wanted) => {
            let wanted_lower = wanted.to_lowercase();
            names
                .position(|name| name.to_lowercase() == wanted_lower)
                .ok_or_else(|| format!("sheet not found: {wanted}"))
        }
    }
}

/// Sort by `(row, col)` keeping the LAST value written for a repeated cell,
/// matching the full reader's `HashMap::insert` overwrite.
fn normalise_order(cells: &mut Vec<(u32, u32, FastCell)>) {
    // Stable sort keeps document order among duplicates.
    cells.sort_by_key(|(row, col, _)| (*row, *col));
    let mut out: Vec<(u32, u32, FastCell)> = Vec::with_capacity(cells.len());
    for cell in cells.drain(..) {
        if let Some(last) = out.last_mut()
            && last.0 == cell.0
            && last.1 == cell.1
        {
            *last = cell;
        } else {
            out.push(cell);
        }
    }
    *cells = out;
}

struct Scan {
    cells: Vec<(u32, u32, FastCell)>,
    owned: Vec<String>,
    sorted: bool,
}

/// Below this much worksheet XML a second thread is not worth it.
const PARALLEL_MIN_BYTES: usize = 4 << 20;
/// Worksheet XML per chunk of a parallel scan.
const PARALLEL_CHUNK_BYTES: usize = 1 << 20;

/// The start of the first `<row` element at or after `from`.
fn next_row_start(b: &[u8], mut from: usize) -> Option<usize> {
    while from < b.len() {
        let at = from + memchr::memmem::find(&b[from..], b"<row")?;
        if b.get(at + 4)
            .is_some_and(|&b| b == b'>' || b == b'/' || is_ws(b))
        {
            return Some(at);
        }
        from = at + 4;
    }
    None
}

/// One chunk's scan, owning everything it found. Positions are absolute.
struct ScanOut {
    cells: Vec<(u32, u32, FastCell)>,
    owned: Vec<String>,
    sorted: bool,
    last: (u32, u32),
    elements: usize,
    attributes: usize,
    end: usize,
    full: Option<FullState<'static>>,
}

/// The rows of a worksheet from `start` (at a `<row`) to the end of
/// `<sheetData>`, scanned in chunks while the worksheet was still being
/// decompressed and joined in order. The text before `start` is scanned
/// afterwards.
pub(super) struct Prescan {
    start: usize,
    tail: ScanOut,
}

impl ScanOut {
    /// Append the chunk that follows this one. `false`: it holds a row
    /// numbered from the rows before it, so the body needs one pass.
    fn append(&mut self, mut next: ScanOut) -> bool {
        if let Some(next_full) = next.full.take() {
            if next_full.unanchored_row {
                return false;
            }
            if let Some(full) = self.full.as_mut() {
                full.append(next_full);
            }
        }
        if let Some(&(row, col, _)) = next.cells.first()
            && (row, col) <= self.last
        {
            self.sorted = false;
        }
        self.sorted &= next.sorted;
        if !next.cells.is_empty() {
            self.last = next.last;
        }
        self.elements += next.elements;
        self.attributes += next.attributes;
        self.end = next.end;
        let offset = self.owned.len() as u32;
        self.cells
            .extend(next.cells.into_iter().map(|(row, col, cell)| {
                let cell = match cell {
                    FastCell::Owned(index) => FastCell::Owned(index + offset),
                    other => other,
                };
                (row, col, cell)
            }));
        self.owned.extend(next.owned);
        true
    }

    /// Put `head`, the chunk before this one, in front: the same result as
    /// `head.append(self)`, without copying this (large) list.
    fn prepend(mut self, mut head: ScanOut) -> Option<ScanOut> {
        let mut full = head.full.take();
        if let Some(next_full) = self.full.take() {
            if next_full.unanchored_row {
                return None;
            }
            if let Some(full) = full.as_mut() {
                full.append(next_full);
            }
        }
        let mut sorted = head.sorted && self.sorted;
        if let (Some(&(row, col, _)), Some(_)) = (self.cells.first(), head.cells.first())
            && (row, col) <= head.last
        {
            sorted = false;
        }
        let last = if self.cells.is_empty() {
            head.last
        } else {
            self.last
        };
        let offset = head.owned.len() as u32;
        if offset > 0 {
            for (_, _, cell) in &mut self.cells {
                if let FastCell::Owned(index) = cell {
                    *index += offset;
                }
            }
            head.owned.append(&mut self.owned);
            self.owned = head.owned;
        }
        self.cells.splice(0..0, head.cells);
        Some(ScanOut {
            cells: self.cells,
            owned: self.owned,
            sorted,
            last,
            elements: head.elements + self.elements,
            attributes: head.attributes + self.attributes,
            end: self.end,
            full,
        })
    }
}

/// What a chunk scan needs besides its text.
#[derive(Clone, Copy)]
pub(super) struct ScanSetup<'s> {
    pub(super) shared_len: usize,
    pub(super) date_xfs: &'s [bool],
    /// `Some` for the load path's full scan (`sheet_cells_fast`).
    pub(super) cell_xfs: Option<&'s [Option<u32>]>,
}

/// Read a worksheet part as text, like `zip_read_text_unvalidated_with_budget`,
/// and scan its rows while the rest is still being decompressed: whole
/// chunks of rows go to helper threads as soon as they are in. Small
/// worksheets, or ones without a declared size to fill, are read as before
/// with no prescan.
pub(super) fn read_worksheet_scanning<R: std::io::Read>(
    entry: R,
    declared_size: u64,
    budget: &ReadBudget,
    setup: ScanSetup<'_>,
) -> Result<(String, Option<Prescan>), String> {
    use std::io::Read as _;
    let max_bytes = budget.limits.max_zip_entry_bytes;
    let mut reader = super::BudgetedRead {
        inner: entry.take(max_bytes),
        budget,
    };
    let declared = declared_size.min(max_bytes) as usize;
    let threads = std::thread::available_parallelism().map_or(1, |n| n.get().min(8));
    if cfg!(target_family = "wasm") || threads < 2 || declared < PARALLEL_MIN_BYTES {
        let mut bytes = Vec::with_capacity(declared);
        reader.read_to_end(&mut bytes).map_err(|e| e.to_string())?;
        return Ok((super::decode_xml_part(bytes)?, None));
    }
    let mut buf = vec![0u8; declared];
    let mut total = 0usize;
    let mut extra = Vec::new();
    let mut joined: Option<Prescan> = None;
    type Job<'b> = (usize, usize, &'b [u8], bool);
    // The channels borrow `buf` only inside this block.
    let read_result = {
        let (job_tx, job_rx) = std::sync::mpsc::channel::<Job<'_>>();
        let job_rx = std::sync::Mutex::new(job_rx);
        let (done_tx, done_rx) = std::sync::mpsc::channel::<(usize, usize, Option<ScanOut>)>();
        std::thread::scope(|scope| -> std::io::Result<()> {
            let mut workers = Vec::new();
            for _ in 0..threads - 1 {
                let (job_rx, done_tx) = (&job_rx, done_tx.clone());
                let spawned = std::thread::Builder::new()
                    .name("elixcee-scan".into())
                    .spawn_scoped(scope, move || {
                        loop {
                            let job = job_rx.lock().ok().and_then(|rx| rx.recv().ok());
                            let Some((index, base, piece, last)) = job else {
                                return;
                            };
                            // The first chunk's list will hold every cell.
                            let capacity = piece.len() / 32;
                            let out = scan_piece(piece, base, last, capacity, budget, setup);
                            if done_tx.send((index, base, out)).is_err() {
                                return;
                            }
                        }
                    });
                if let Ok(worker) = spawned {
                    workers.push(worker);
                }
            }
            drop(done_tx);
            // No helper: nothing is sent and the worksheet is scanned later.
            let scanning = !workers.is_empty();
            // Joins the chunks in order as they come in, so they are not all
            // held at once.
            // The list of every cell is allocated here, on the calling
            // thread: freed later, its memory is then not left with a
            // helper thread's allocator arena.
            let mut all_cells = Some(Vec::with_capacity(declared / 32));
            let joiner = scope.spawn(move || -> Option<Prescan> {
                let mut pending = std::collections::BTreeMap::new();
                let mut next = 0usize;
                let mut joined: Option<Prescan> = None;
                let mut failed = false;
                for (index, base, out) in done_rx {
                    if failed {
                        continue;
                    }
                    pending.insert(index, (base, out));
                    while let Some((base, out)) = pending.remove(&next) {
                        next += 1;
                        let Some(out) = out else {
                            failed = true;
                            break;
                        };
                        match joined.as_mut() {
                            None => {
                                let mut out = out;
                                if let Some(mut cells) = all_cells.take() {
                                    cells.append(&mut out.cells);
                                    out.cells = cells;
                                }
                                joined = Some(Prescan {
                                    start: base,
                                    tail: out,
                                })
                            }
                            Some(prescan) => {
                                if !prescan.tail.append(out) {
                                    failed = true;
                                    break;
                                }
                            }
                        }
                    }
                }
                if failed || !pending.is_empty() {
                    return None;
                }
                joined
            });
            let mut rest: &mut [u8] = &mut buf;
            let mut base = 0usize;
            let mut filled = 0usize;
            // Rows start after `<sheetData`; until it is seen, no chunk starts.
            let mut body_from: Option<usize> = None;
            let mut search_from = 0usize;
            let mut sent = 0usize;
            loop {
                if filled == rest.len() {
                    break;
                }
                let n = reader.read(&mut rest[filled..])?;
                if n == 0 {
                    break;
                }
                filled += n;
                if !scanning {
                    continue;
                }
                loop {
                    if body_from.is_none() {
                        // `rest` still starts at the document's start here.
                        body_from = memchr::memmem::find(&rest[..filled], b"<sheetData")
                            .map(|at| at + "<sheetData".len());
                        if body_from.is_none() {
                            break;
                        }
                    }
                    let min = if sent == 0 {
                        body_from.unwrap_or(0).max(PARALLEL_CHUNK_BYTES)
                    } else {
                        PARALLEL_CHUNK_BYTES
                    };
                    let from = search_from.max(min);
                    if from + 5 > filled {
                        break;
                    }
                    let Some(at) = next_row_start(&rest[..filled], from) else {
                        // Look again from here once more is in (a `<row` may
                        // be cut at the end).
                        search_from = filled.saturating_sub(4);
                        break;
                    };
                    // Split off everything before `at`: the head (before the
                    // first chunk) stays for later, any other chunk is scanned.
                    let whole = std::mem::take(&mut rest);
                    let (piece, tail) = whole.split_at_mut(at);
                    if sent > 0 {
                        let _ = job_tx.send((sent - 1, base, &*piece, false));
                    }
                    rest = tail;
                    base += at;
                    filled -= at;
                    search_from = 0;
                    sent += 1;
                }
            }
            total = base + filled;
            if filled == rest.len() {
                // The declared size was too small: keep what follows, and scan
                // nothing ahead (offsets past the buffer are not chunked).
                reader.read_to_end(&mut extra)?;
            }
            if scanning && sent > 0 && extra.is_empty() {
                let last: &[u8] = &rest[..filled];
                let _ = job_tx.send((sent - 1, base, last, true));
            }
            drop(job_tx);
            for worker in workers {
                let _ = worker.join();
            }
            joined = joiner.join().ok().flatten();
            Ok(())
        })
    };
    read_result.map_err(|e| e.to_string())?;
    buf.truncate(total);
    buf.extend_from_slice(&extra);
    let has_bom = buf.starts_with("\u{feff}".as_bytes());
    let mut s = match String::from_utf8(buf) {
        Ok(s) if !super::xml_looks_utf16(s.as_bytes()) => s,
        // UTF-16 or a legacy encoding: decoded text has other offsets than
        // the prescan saw.
        Ok(s) => return Ok((super::decode_xml_part(s.into_bytes())?, None)),
        Err(error) => return Ok((super::decode_xml_part(error.into_bytes())?, None)),
    };
    if has_bom || !extra.is_empty() {
        // Offsets would shift with the mark removed: scan afterwards.
        super::strip_utf8_bom(&mut s);
        return Ok((s, None));
    }
    Ok((s, joined))
}

/// Scan one chunk of rows, its own slice starting at `base` in the
/// worksheet; the last chunk runs to the end of `<sheetData>`.
fn scan_piece(
    piece: &[u8],
    base: usize,
    last: bool,
    capacity: usize,
    budget: &ReadBudget,
    setup: ScanSetup<'_>,
) -> Option<ScanOut> {
    let text = std::str::from_utf8(piece).ok()?;
    let mut chunk = Scanner::with_capacity(text, 0, setup.shared_len, budget, capacity);
    chunk.elements = 0;
    chunk.date_xfs = setup.date_xfs;
    chunk.full = setup.cell_xfs.map(FullState::new);
    let stop = (!last).then_some(text.len());
    chunk.sheet_data(stop).ok()??;
    Some(chunk.into_out(base))
}

/// Validate the parts of the worksheet outside `<sheetData>` with the full
/// XML validator and scan `<sheetData>` itself with the byte scanner.
/// `Ok(None)` means "not a shape the scanner handles; use the full reader".
fn scan_worksheet(
    name: &str,
    xml: &str,
    prescan: Option<Prescan>,
    shared_len: usize,
    budget: &ReadBudget,
    date_xfs: &[bool],
) -> Result<Option<Scan>, String> {
    Ok(
        scan_sheet_data(name, xml, prescan, shared_len, budget, None, date_xfs)?.map(
            |(scanner, _)| Scan {
                cells: scanner.cells,
                owned: scanner.owned,
                sorted: scanner.sorted,
            },
        ),
    )
}

/// Shared by both modes: returns the finished scanner and the worksheet with
/// its `<sheetData>` body replaced by `<sheetData/>` (already validated).
fn scan_sheet_data<'a>(
    name: &str,
    xml: &'a str,
    prescan: Option<Prescan>,
    shared_len: usize,
    budget: &'a ReadBudget,
    full: Option<FullState<'a>>,
    date_xfs: &'a [bool],
) -> Result<Option<(Scanner<'a>, String)>, String> {
    // Control characters and DTD/entity declarations are rejected anywhere in
    // the document, cell text included, exactly as the full reader does.
    check_preamble(name, xml)?;
    let Some(open) = xml.find("<sheetData") else {
        return Ok(None);
    };
    let after_name = open + "<sheetData".len();
    let Some(&delim) = xml.as_bytes().get(after_name) else {
        return Ok(None);
    };
    if !matches!(delim, b'>' | b'/' | b' ' | b'\t' | b'\r' | b'\n') {
        return Ok(None);
    }
    // A prescan brings its own list of (nearly) every cell.
    let capacity = if prescan.is_some() { 0 } else { xml.len() / 32 };
    let mut scanner = Scanner::with_capacity(xml, after_name, shared_len, budget, capacity);
    scanner.full = full;
    scanner.date_xfs = date_xfs;
    let Some((self_close, attrs)) = scanner.tag_attrs() else {
        return Ok(None);
    };
    scanner.attributes += attrs;
    let body_end = if self_close {
        scanner.pos
    } else {
        match scanner.sheet_data_parallel(prescan)? {
            Some(end) => end,
            None => return Ok(None),
        }
    };
    let prefix = &xml[..open];
    let suffix = &xml[body_end..];
    // A second sheetData is something the full reader would still pick up;
    // leave such files to it.
    if suffix.contains("sheetData") || prefix.contains("sheetData") {
        return Ok(None);
    }
    let mut outer = String::with_capacity(prefix.len() + suffix.len() + 12);
    outer.push_str(prefix);
    outer.push_str("<sheetData/>");
    outer.push_str(suffix);
    let mut validator = XmlBudgetValidator::within(name, &outer, &budget.limits)?;
    let mut iter = XmlIter::new(&outer);
    while let Some(event) = iter.next_ev() {
        validator.observe(&event)?;
    }
    let outer_elements = validator.elements;
    let outer_attributes = validator.attributes;
    validator.finish(iter.malformed)?;
    let limits = &budget.limits;
    if scanner.elements.saturating_add(outer_elements) > limits.max_xml_elements
        || scanner.attributes.saturating_add(outer_attributes) > limits.max_xml_attributes
        || scanner.cells.len() > limits.max_sheet_cells
    {
        // Over a structural limit: let the full reader produce its error.
        return Ok(None);
    }
    Ok(Some((scanner, outer)))
}

/// `validate_xml_preamble` on a whole worksheet, without decoding every
/// character: a branch-free pass over 64-byte blocks flags any block holding
/// a byte that could start a forbidden control character (C0 other than tab,
/// LF and CR; DEL; the `0xC2` lead byte of C1 controls) or a `!` (for
/// `<!DOCTYPE`/`<!ENTITY`). Only if some block is flagged does the exact
/// check run, so its verdict and error text are unchanged.
fn check_preamble(name: &str, xml: &str) -> Result<(), String> {
    fn suspicious(b: u8) -> bool {
        (b < 0x20 && b != b'\t' && b != b'\n' && b != b'\r')
            | (b == 0x7F)
            | (b == 0xC2)
            | (b == b'!')
    }
    let bytes = xml.as_bytes();
    let (blocks, remainder) = bytes.as_chunks::<64>();
    let flagged = blocks
        .iter()
        .any(|block| block.iter().fold(false, |acc, &b| acc | suspicious(b)))
        || remainder.iter().any(|&b| suspicious(b));
    if flagged {
        validate_xml_preamble(name, xml)
    } else {
        Ok(())
    }
}

struct Scanner<'a> {
    s: &'a str,
    b: &'a [u8],
    pos: usize,
    shared_len: usize,
    budget: &'a ReadBudget,
    event_checks: bool,
    cells: Vec<(u32, u32, FastCell)>,
    owned: Vec<String>,
    sorted: bool,
    last: (u32, u32),
    elements: usize,
    attributes: usize,
    /// Load-path mode: also collect formulas, style indices and row
    /// properties (`sheet_cells_fast`). Off for `read_values`.
    full: Option<FullState<'a>>,
    /// Typed reads: `date_xfs[s]` marks a cell style that shows dates, so
    /// its numbers become `FastCell::Date`. Empty otherwise.
    date_xfs: &'a [bool],
    /// Streaming rows ([`scan_rows`]): each pushed cell's `(style, iso_date,
    /// error)`, parallel to `cells`; `t="d"` cells are then kept as text.
    row_meta: Option<Vec<RowCellMeta>>,
}

/// What the full reader records from `<sheetData>` besides values, with the
/// same rules (`xlsx_sheet_cells_impl`).
struct FullState<'a> {
    cell_xfs: &'a [Option<u32>],
    cur_row: u32,
    /// Whether the first `<row>` seen was hidden (`None`: no row yet), for
    /// joining hidden-row runs across parallel chunks.
    first_row_hidden: Option<bool>,
    /// A `<row>` without `r` came before any row number was known: its
    /// number depends on the rows before this chunk.
    unanchored_row: bool,
    first_row: Option<u32>,
    pending_hidden_row_run: Option<(u32, u32)>,
    hidden_rows: Vec<(u32, u32)>,
    /// Some `<row>` carries outline attributes.
    row_outline: bool,
    row_heights: HashMap<u32, f64>,
    row_styles: HashMap<u32, u32>,
    formulas: HashMap<(u32, u32), String>,
    array_formulas: std::collections::HashSet<(u32, u32)>,
    style_ids: HashMap<(u32, u32), u32>,
    raw_style_indices: HashMap<(u32, u32), u32>,
}

/// A `<c>` start tag: its position, style and type attributes.
#[derive(Default)]
struct CellStart<'a> {
    self_close: bool,
    r: Option<&'a str>,
    s: Option<&'a str>,
    t: Option<&'a str>,
    /// Number of attributes, for the read budget.
    count: usize,
}

/// The attributes of a `<c>` (or `<v>`/`<t>`) start tag this reader cares
/// about. `None` inside means absent.
#[derive(Default)]
struct CellAttrs<'a> {
    r: Option<&'a str>,
    t: Option<&'a str>,
    s: Option<&'a str>,
    space: Option<&'a str>,
    hidden: Option<&'a str>,
    ht: Option<&'a str>,
    custom_height: Option<&'a str>,
    custom_format: Option<&'a str>,
    /// Has `outlineLevel` or `collapsed`.
    outline: bool,
}

/// `attr_is_true`'s xsd:boolean "true" literals.
fn is_true(value: Option<&str>) -> bool {
    matches!(value, Some("1") | Some("true") | Some("TRUE"))
}

fn is_ws(b: u8) -> bool {
    matches!(b, b' ' | b'\t' | b'\r' | b'\n')
}

/// `str::trim`, skipping the Unicode scan when both ends are printable ASCII.
#[inline]
fn trim_fast(s: &str) -> &str {
    match s.as_bytes() {
        [first, .., last] if first.is_ascii_graphic() && last.is_ascii_graphic() => s,
        _ => s.trim(),
    }
}

/// `str::parse::<f64>`, with a shortcut for the plain integers that make up
/// most cells (up to 15 digits, so the conversion is exact).
#[inline]
fn parse_number(raw: &str) -> Result<f64, std::num::ParseFloatError> {
    let b = raw.as_bytes();
    let (negative, digits) = match b.split_first() {
        Some((b'-', rest)) => (true, rest),
        _ => (false, b),
    };
    if digits.is_empty() || digits.len() > 15 {
        return raw.parse();
    }
    let mut n = 0u64;
    for &d in digits {
        let d = d.wrapping_sub(b'0');
        if d > 9 {
            return raw.parse();
        }
        n = n * 10 + u64::from(d);
    }
    let value = n as f64;
    Ok(if negative { -value } else { value })
}

/// Whether `s` may hold an `_xHHHH_` escape.
#[inline]
fn has_xstring_escape(s: &str) -> bool {
    memchr::memchr(b'_', s.as_bytes()).is_some() && s.contains("_x")
}

impl<'a> Scanner<'a> {
    fn with_capacity(
        s: &'a str,
        pos: usize,
        shared_len: usize,
        budget: &'a ReadBudget,
        cells: usize,
    ) -> Self {
        Scanner {
            s,
            b: s.as_bytes(),
            pos,
            shared_len,
            budget,
            event_checks: budget.needs_event_checks(),
            cells: Vec::with_capacity(cells),
            owned: Vec::new(),
            sorted: true,
            last: (0, 0),
            elements: 1,
            attributes: 0,
            full: None,
            date_xfs: &[],
            row_meta: None,
        }
    }

    fn skip_ws(&mut self) {
        while self.pos < self.b.len() && is_ws(self.b[self.pos]) {
            self.pos += 1;
        }
    }

    /// Skip whitespace; `None` when anything else precedes the next tag.
    fn skip_to_tag(&mut self) -> Option<()> {
        self.skip_ws();
        (self.b.get(self.pos) == Some(&b'<')).then_some(())
    }

    /// At `pos` right after `<name`: does the name end here?
    fn name_ends(&self) -> bool {
        self.b
            .get(self.pos)
            .is_some_and(|&b| b == b'>' || b == b'/' || is_ws(b))
    }

    /// Try to consume `lit` at `pos`.
    #[inline(always)]
    fn eat(&mut self, lit: &[u8]) -> bool {
        if self.b[self.pos..].starts_with(lit) {
            self.pos += lit.len();
            true
        } else {
            false
        }
    }

    /// Consume `</name` + optional whitespace + `>`.
    #[inline(always)]
    fn close_tag(&mut self, name: &[u8]) -> Option<()> {
        if !self.eat(b"</") || !self.eat(name) {
            return None;
        }
        self.skip_ws();
        self.eat(b">").then_some(())
    }

    /// Parse the attributes of a start tag whose name was just consumed,
    /// through its closing `>` or `/>`. Returns `(self_closing, attribute
    /// count)`. Rejects (`None`) anything the strict attribute parser and
    /// the XML budget validator would reject.
    fn tag_attrs(&mut self) -> Option<(bool, usize)> {
        self.cell_attrs()
            .map(|(self_close, _, count)| (self_close, count))
    }

    /// One `name="value"`; returns borrowed (name, value).
    fn attr(&mut self) -> Option<(&'a str, &'a str)> {
        let b = self.b;
        let start = self.pos;
        let mut i = start;
        // `check_preamble` already rejected control characters other than
        // tab/LF/CR, so `<= b' '` is exactly XML whitespace here.
        while let Some(&c) = b.get(i) {
            if c == b'=' || c <= b' ' || matches!(c, b'<' | b'>' | b'/' | b'"' | b'\'') {
                break;
            }
            i += 1;
        }
        if i == start {
            return None;
        }
        let name = &self.s[start..i];
        self.pos = i;
        self.skip_ws();
        if !self.eat(b"=") {
            return None;
        }
        self.skip_ws();
        let quote = *b.get(self.pos)?;
        if quote != b'"' && quote != b'\'' {
            return None;
        }
        let value_start = self.pos + 1;
        let mut j = value_start;
        loop {
            let c = *b.get(j)?;
            if c == quote {
                break;
            }
            if c == b'<' {
                return None;
            }
            j += 1;
        }
        if j - value_start > XML_MAX_ATTRIBUTE_VALUE_BYTES {
            return None;
        }
        self.pos = j + 1;
        Some((name, &self.s[value_start..j]))
    }

    /// Like `tag_attrs`, but captures `r`, `t` and `xml:space`. Any
    /// ambiguity in those (a prefixed alias, a repeat, an entity) gives up.
    fn cell_attrs(&mut self) -> Option<(bool, CellAttrs<'a>, usize)> {
        let mut attrs = CellAttrs::default();
        let mut names: [&str; 8] = [""; 8];
        let mut count = 0;
        loop {
            self.skip_ws();
            match self.b.get(self.pos)? {
                b'>' => {
                    self.pos += 1;
                    return Some((false, attrs, count));
                }
                b'/' => {
                    self.pos += 1;
                    return self.eat(b">").then_some((true, attrs, count));
                }
                _ => {
                    let (name, value) = self.attr()?;
                    if count == names.len() {
                        return None;
                    }
                    names[count] = name;
                    count += 1;
                    let slot = match name {
                        "r" => &mut attrs.r,
                        "t" => &mut attrs.t,
                        "s" => &mut attrs.s,
                        "xml:space" => &mut attrs.space,
                        "hidden" => &mut attrs.hidden,
                        "ht" => &mut attrs.ht,
                        "customHeight" => &mut attrs.custom_height,
                        "customFormat" => &mut attrs.custom_format,
                        _ => {
                            if names[..count - 1].contains(&name) {
                                return None;
                            }
                            attrs.outline |=
                                name.ends_with("outlineLevel") || name.ends_with("collapsed");
                            // `attr_get` also matches a prefixed name by its
                            // local part; don't guess which one it would pick.
                            let local = name.rsplit(':').next().unwrap_or(name);
                            if matches!(
                                local,
                                "r" | "t"
                                    | "s"
                                    | "space"
                                    | "hidden"
                                    | "ht"
                                    | "customHeight"
                                    | "customFormat"
                            ) {
                                return None;
                            }
                            continue;
                        }
                    };
                    if slot.is_some() || value.contains('&') {
                        return None;
                    }
                    *slot = Some(value);
                }
            }
        }
    }

    /// The attributes of a `<c` start tag: [`Self::cell_attrs`] with a
    /// shortcut for the form nearly every writer produces.
    #[inline(always)]
    fn cell_start(&mut self) -> Option<CellStart<'a>> {
        if let Some(start) = self.plain_cell_start() {
            return Some(start);
        }
        let (self_close, attrs, count) = self.cell_attrs()?;
        Some(CellStart {
            self_close,
            r: attrs.r,
            s: attrs.s,
            t: attrs.t,
            count,
        })
    }

    /// Only `r`, `s` and `t`, each at most once, written ` name="value"` with
    /// a short value free of entities. Anything else is `None` with nothing
    /// consumed, for `cell_attrs` to judge.
    #[inline(always)]
    fn plain_cell_start(&mut self) -> Option<CellStart<'a>> {
        const MAX_VALUE: usize = 24;
        let b = self.b;
        let mut i = self.pos;
        let mut start = CellStart::default();
        loop {
            match b.get(i..)? {
                [b'>', ..] => {
                    self.pos = i + 1;
                    return Some(start);
                }
                [b'/', b'>', ..] => {
                    self.pos = i + 2;
                    start.self_close = true;
                    return Some(start);
                }
                [b' ', name, b'=', b'"', value @ ..] => {
                    let slot = match name {
                        b'r' => &mut start.r,
                        b's' => &mut start.s,
                        b't' => &mut start.t,
                        _ => return None,
                    };
                    let len = value
                        .iter()
                        .take(MAX_VALUE)
                        .position(|&c| matches!(c, b'"' | b'&' | b'<'))?;
                    if value[len] != b'"' || slot.is_some() {
                        return None;
                    }
                    let from = i + 4;
                    *slot = Some(&self.s[from..from + len]);
                    start.count += 1;
                    i = from + len + 1;
                }
                _ => return None,
            }
        }
    }

    /// The rest of a start tag that usually has no attributes (`<v>`, `<is>`,
    /// `<t>`): `(self_closing, has_r_or_t, preserve_space)`.
    #[inline(always)]
    fn value_start(&mut self) -> Option<(bool, bool, bool)> {
        if self.eat(b">") {
            return Some((false, false, false));
        }
        let (self_close, attrs, count) = self.cell_attrs()?;
        self.attributes += count;
        Some((
            self_close,
            attrs.r.is_some() || attrs.t.is_some(),
            attrs.space == Some("preserve"),
        ))
    }

    /// Text up to the next `<`, as a byte range.
    fn text(&mut self) -> Option<(usize, usize)> {
        let start = self.pos;
        let len = memchr::memchr(b'<', &self.b[start..])?;
        self.pos = start + len;
        if len > XML_MAX_TEXT_NODE_BYTES {
            return None;
        }
        Some((start, start + len))
    }

    /// [`Self::sheet_data`], split across threads for a large values-only
    /// scan: the body is cut into chunks that each start at a `<row` tag,
    /// every chunk is scanned on its own and the results are joined in
    /// order. The chunks must tile the body exactly (each ends where the
    /// next begins, outside any row); otherwise, as for anything else the
    /// scanner does not handle, the result is `None`. A scan that succeeds
    /// therefore sees the same tags in the same states as a single pass.
    ///
    /// Chunks are scanned a wave (one per thread) at a time and each wave
    /// is joined before the next starts, so only one wave's cells exist
    /// twice over: the extra memory stays a small fraction of the result.
    fn sheet_data_parallel(&mut self, prescan: Option<Prescan>) -> Result<Option<usize>, String> {
        let body_start = self.pos;
        let before = (self.elements, self.attributes);
        let cell_xfs = self.full.as_ref().map(|full| full.cell_xfs);
        if let Some(prescan) = prescan
            && prescan.start > body_start
        {
            // Everything from `start` on was scanned while the worksheet
            // was decompressed; scan the head of the body now.
            let mut head = self.chunk_scanner(body_start, 0);
            if head.sheet_data(Some(prescan.start))?.is_none() {
                return Ok(None);
            }
            let Some(whole) = prescan.tail.prepend(head.into_out(0)) else {
                return self.rescan(body_start, before, cell_xfs);
            };
            self.join(whole, true);
            return Ok(Some(self.pos));
        }
        let body_len = self.b.len() - body_start;
        let threads = if cfg!(target_family = "wasm") || body_len < PARALLEL_MIN_BYTES {
            1
        } else {
            std::thread::available_parallelism().map_or(1, |n| n.get().min(8))
        };
        if threads < 2 {
            return self.sheet_data(None);
        }
        let mut starts = vec![body_start];
        let mut from = body_start + PARALLEL_CHUNK_BYTES;
        while from < self.b.len() {
            let Some(at) = next_row_start(self.b, from) else {
                break;
            };
            starts.push(at);
            from = at + PARALLEL_CHUNK_BYTES;
        }
        if starts.len() < 2 {
            return self.sheet_data(None);
        }
        let this = &*self;
        let starts = &starts;
        let scan_chunk = move |index: usize| -> Result<Option<ScanOut>, String> {
            let start = starts[index];
            let stop = starts.get(index + 1).copied();
            // Chunk 0's list will hold every cell: reserve (untouched) room
            // for them all up front rather than growing it while joining.
            let len = match index {
                0 => this.b.len() - start,
                _ => stop.unwrap_or(this.b.len()) - start,
            };
            let mut chunk = this.chunk_scanner(start, len / 32);
            Ok(chunk.sheet_data(stop)?.map(|_| chunk.into_out(0)))
        };
        let mut joined: Vec<Option<ScanOut>> = Vec::with_capacity(starts.len());
        let mut next = 0;
        // Results are joined after all waves (below, on `self`), so a
        // wave's results wait here; each holds only its own chunk's cells.
        let mut results_all: Vec<Result<Option<ScanOut>, String>> = Vec::new();
        while next < starts.len() {
            let wave = next..(next + threads).min(starts.len());
            next = wave.end;
            let results: Vec<Result<Option<ScanOut>, String>> = std::thread::scope(|scope| {
                let handles: Vec<_> = wave
                    .clone()
                    .skip(1)
                    .map(|index| {
                        (
                            index,
                            std::thread::Builder::new()
                                .name("elixcee-scan".into())
                                .spawn_scoped(scope, move || scan_chunk(index)),
                        )
                    })
                    .collect();
                let mut results = vec![scan_chunk(wave.start)];
                for (index, handle) in handles {
                    results.push(match handle {
                        Ok(handle) => handle
                            .join()
                            .unwrap_or_else(|_| Err("worksheet scan thread panicked".to_string())),
                        // No thread: scan this chunk here.
                        Err(_) => scan_chunk(index),
                    });
                }
                results
            });
            results_all.extend(results);
            // Stop early on a chunk the scanner cannot handle.
            if results_all.iter().any(|r| matches!(r, Ok(None) | Err(_))) {
                break;
            }
        }
        for result in results_all {
            joined.push(result?);
        }
        if joined.len() < starts.len() {
            return Ok(None);
        }
        self.cells = Vec::new();
        for (index, out) in joined.into_iter().enumerate() {
            let Some(out) = out else {
                return Ok(None);
            };
            if !self.join(out, index == 0) {
                return self.rescan(body_start, before, cell_xfs);
            }
        }
        Ok(Some(self.pos))
    }

    /// A scanner for one chunk of this scanner's body, starting at `start`.
    fn chunk_scanner(&self, start: usize, capacity: usize) -> Scanner<'a> {
        let mut chunk =
            Scanner::with_capacity(self.s, start, self.shared_len, self.budget, capacity);
        chunk.elements = 0;
        chunk.date_xfs = self.date_xfs;
        chunk.full = self.full.as_ref().map(|full| FullState::new(full.cell_xfs));
        chunk
    }

    /// Append the next chunk's result. `false`: the chunk holds a row
    /// numbered from the rows before it, so the body needs one pass.
    fn join(&mut self, mut chunk: ScanOut, first: bool) -> bool {
        if first {
            // Chunk 0's list (and row state) becomes the result.
            if let Some(mut full) = chunk.full.take() {
                if let Some(own) = self.full.as_ref() {
                    full.cell_xfs = own.cell_xfs;
                }
                self.full = Some(full);
            }
            self.cells = chunk.cells;
            self.owned = chunk.owned;
            self.sorted = chunk.sorted;
            self.last = chunk.last;
            self.elements += chunk.elements;
            self.attributes += chunk.attributes;
            self.pos = chunk.end;
            return true;
        }
        let mut acc = ScanOut {
            cells: std::mem::take(&mut self.cells),
            owned: std::mem::take(&mut self.owned),
            sorted: self.sorted,
            last: self.last,
            elements: 0,
            attributes: 0,
            end: self.pos,
            full: None,
        };
        // Row state joins on `self.full`, which keeps its style table.
        if let Some(next) = chunk.full.take() {
            if next.unanchored_row {
                return false;
            }
            if let Some(full) = self.full.as_mut() {
                full.append(next);
            }
        }
        let fits = acc.append(chunk);
        self.cells = acc.cells;
        self.owned = acc.owned;
        self.sorted = acc.sorted;
        self.last = acc.last;
        self.elements += acc.elements;
        self.attributes += acc.attributes;
        self.pos = acc.end;
        fits
    }

    /// Scan the body again in one pass, from `body_start`.
    fn rescan(
        &mut self,
        body_start: usize,
        (elements, attributes): (usize, usize),
        cell_xfs: Option<&'a [Option<u32>]>,
    ) -> Result<Option<usize>, String> {
        self.pos = body_start;
        self.cells = Vec::new();
        self.owned = Vec::new();
        self.sorted = true;
        self.last = (0, 0);
        self.elements = elements;
        self.attributes = attributes;
        self.full = cell_xfs.map(FullState::new);
        self.sheet_data(None)
    }

    /// This chunk's result, its text positions moved by `base` (a chunk
    /// scanned as a slice of its own).
    fn into_out(self, base: usize) -> ScanOut {
        let cells = if base == 0 {
            self.cells
        } else {
            let base = base as u32;
            self.cells
                .into_iter()
                .map(|(row, col, cell)| {
                    let cell = match cell {
                        FastCell::Slice { start, end } => FastCell::Slice {
                            start: start + base,
                            end: end + base,
                        },
                        other => other,
                    };
                    (row, col, cell)
                })
                .collect()
        };
        ScanOut {
            cells,
            owned: self.owned,
            sorted: self.sorted,
            last: self.last,
            elements: self.elements,
            attributes: self.attributes,
            end: base + self.pos,
            full: self.full.map(FullState::detach),
        }
    }

    /// Scan the body of `<sheetData>`. Returns the byte offset just past
    /// `</sheetData>`, or `None` to fall back to the full reader. With
    /// `stop`, scan only up to that offset, which must be reached outside
    /// any row (it then returns `stop`), and never reach `</sheetData>`.
    fn sheet_data(&mut self, stop: Option<usize>) -> Result<Option<usize>, String> {
        let mut in_row = false;
        loop {
            if self.skip_to_tag().is_none() {
                // A chunk scanned as a slice of its own ends at its end.
                if !in_row && stop == Some(self.b.len()) && self.pos == self.b.len() {
                    return Ok(stop);
                }
                return Ok(None);
            }
            if let Some(stop) = stop
                && !in_row
                && self.pos >= stop
            {
                return Ok((self.pos == stop).then_some(stop));
            }
            self.pos += 1;
            match self.b.get(self.pos) {
                Some(b'c') => {
                    self.pos += 1;
                    if !in_row || !self.name_ends() {
                        return Ok(None);
                    }
                    if self.cell().is_none() {
                        return Ok(None);
                    }
                    if self.event_checks && self.cells.len().is_multiple_of(4096) {
                        self.budget.check()?;
                    }
                }
                Some(b'r') => {
                    if !self.eat(b"row") || in_row || !self.name_ends() {
                        return Ok(None);
                    }
                    let Some((self_close, attrs, count)) = self.cell_attrs() else {
                        return Ok(None);
                    };
                    self.elements += 1;
                    self.attributes += count;
                    in_row = !self_close;
                    if let Some(full) = self.full.as_mut() {
                        full.row(&attrs);
                    }
                }
                Some(b'/') => {
                    self.pos -= 1;
                    if in_row {
                        if self.close_tag(b"row").is_none() {
                            return Ok(None);
                        }
                        in_row = false;
                    } else {
                        if stop.is_some() || self.close_tag(b"sheetData").is_none() {
                            return Ok(None);
                        }
                        return Ok(Some(self.pos));
                    }
                }
                _ => return Ok(None),
            }
        }
    }

    /// One `<c ...>...</c>`, the `<c` already consumed.
    fn cell(&mut self) -> Option<()> {
        let attrs = self.cell_start()?;
        self.elements += 1;
        self.attributes += attrs.count;
        let (row, col) = parse_cell_ref(attrs.r?)?;
        if row == 0 || col == 0 {
            return None;
        }
        let kind = attrs.t.unwrap_or("");
        if let Some(full) = self.full.as_mut() {
            full.cur_row = row;
            if let Some(index) = attrs.s.and_then(|s| s.parse::<usize>().ok()) {
                full.raw_style_indices.insert((row, col), index as u32);
                if let Some(Some(fmt_id)) = full.cell_xfs.get(index)
                    && *fmt_id != 0
                {
                    full.style_ids.insert((row, col), *fmt_id);
                }
            }
        }
        if attrs.self_close {
            return Some(());
        }
        let mut value: Option<(usize, usize, bool)> = None; // <v> text range, preserve
        let mut inline: Option<(usize, usize)> = None; // <is><t> text range
        loop {
            self.skip_to_tag()?;
            self.pos += 1;
            match *self.b.get(self.pos)? {
                b'/' => {
                    self.pos -= 1;
                    self.close_tag(b"c")?;
                    break;
                }
                b'v' => {
                    self.pos += 1;
                    if value.is_some() || inline.is_some() || !self.name_ends() {
                        return None;
                    }
                    let (self_close, typed, preserve) = self.value_start()?;
                    self.elements += 1;
                    if self_close || typed {
                        return None;
                    }
                    let (start, end) = self.text()?;
                    self.close_tag(b"v")?;
                    value = Some((start, end, preserve));
                }
                b'f' => {
                    self.pos += 1;
                    if !self.name_ends() {
                        return None;
                    }
                    let attrs_start = self.pos;
                    let (self_close, count) = self.tag_attrs()?;
                    self.elements += 1;
                    self.attributes += count;
                    let attrs = &self.s[attrs_start..self.pos];
                    if (attrs.contains("t=\"array\"") || attrs.contains("t='array'"))
                        && let Some(full) = self.full.as_mut()
                    {
                        full.array_formulas.insert((row, col));
                    }
                    if !self_close {
                        let (start, end) = self.text()?;
                        self.close_tag(b"f")?;
                        if let Some(full) = self.full.as_mut()
                            && start < end
                        {
                            let text = xml_unescape_cow(&self.s[start..end]).into_owned();
                            full.formulas.insert((row, col), text);
                        }
                    }
                }
                b'i' => {
                    if !self.eat(b"is") || !self.name_ends() {
                        return None;
                    }
                    if kind != "inlineStr" || value.is_some() || inline.is_some() {
                        return None;
                    }
                    let (self_close, ..) = self.value_start()?;
                    self.elements += 1;
                    if self_close {
                        return None;
                    }
                    self.skip_to_tag()?;
                    if !self.eat(b"<t") || !self.name_ends() {
                        return None;
                    }
                    let (t_close, typed, _) = self.value_start()?;
                    self.elements += 1;
                    if t_close || typed {
                        return None;
                    }
                    inline = Some(self.text()?);
                    self.close_tag(b"t")?;
                    self.skip_to_tag()?;
                    self.close_tag(b"is")?;
                }
                _ => return None,
            }
        }
        let mut iso_date = false;
        let cell = if let Some((start, end)) = inline {
            let raw = &self.s[start..end];
            self.text_cell(raw, start)
        } else if let Some((start, end, preserve)) = value {
            let decoded = xml_unescape_cow(&self.s[start..end]);
            // A text formula's cached result keeps its spaces.
            let raw: &str = if preserve || kind == "str" {
                decoded.as_ref()
            } else {
                trim_fast(decoded.as_ref())
            };
            match kind {
                "s" => {
                    let index: usize = raw.parse().ok()?;
                    if index >= self.shared_len {
                        return None;
                    }
                    FastCell::Shared(index as u32)
                }
                "" | "n" => match parse_number(raw) {
                    Ok(f)
                        if !self.date_xfs.is_empty()
                            && attrs
                                .s
                                .and_then(|s| s.parse::<usize>().ok())
                                .and_then(|index| self.date_xfs.get(index))
                                .copied()
                                .unwrap_or(false) =>
                    {
                        FastCell::Date(f)
                    }
                    Ok(f) => match num_to_cell(f) {
                        SheetCell::Integer(n) => FastCell::Int(n),
                        SheetCell::Float(f) => FastCell::Float(f),
                        _ => return None,
                    },
                    Err(_) if raw.is_empty() => return Some(()),
                    // Text in a number cell (invalid): kept as text, as by
                    // `xlsx_parse_cell`.
                    Err(_) => self.str_cell(raw, matches!(decoded, Cow::Borrowed(_))),
                },
                // ISO 8601 date text, kept as text for streaming rows (the
                // other readers skip it).
                "d" if self.row_meta.is_some() => {
                    if raw.is_empty() {
                        return Some(());
                    }
                    iso_date = true;
                    self.str_cell(raw, matches!(decoded, Cow::Borrowed(_)))
                }
                _ => match xlsx_parse_cell(raw, kind, &[]) {
                    None => return Some(()),
                    Some(SheetCell::Integer(n)) => FastCell::Int(n),
                    Some(SheetCell::Float(f)) => FastCell::Float(f),
                    Some(SheetCell::Bool(b)) => FastCell::Bool(b),
                    Some(SheetCell::Error(e)) => FastCell::Error(e),
                    // An opaque error needs the full reader's save metadata.
                    Some(SheetCell::Str(_)) if kind == "e" && self.full.is_some() => return None,
                    Some(SheetCell::Str(_)) => {
                        self.str_cell(raw, matches!(decoded, Cow::Borrowed(_)))
                    }
                },
            }
        } else {
            return Some(());
        };
        if (row, col) <= self.last {
            self.sorted = false;
        }
        self.last = (row, col);
        self.cells.push((row, col, cell));
        if let Some(meta) = self.row_meta.as_mut() {
            // Like the full reader's `raw_style_indices`: an `s` that is not
            // a number counts as absent.
            let style = attrs.s.and_then(|s| s.parse::<u32>().ok()).unwrap_or(0);
            meta.push((style, iso_date, kind == "e"));
        }
        Some(())
    }

    /// A `<v>` text value: `raw` (entities decoded; a slice of the XML when
    /// `in_xml`) with `_xHHHH_` escapes decoded, borrowed from the XML when
    /// unchanged.
    fn str_cell(&mut self, raw: &str, in_xml: bool) -> FastCell {
        if has_xstring_escape(raw) {
            self.owned.push(decode_xstring(raw).into_owned());
            return FastCell::Owned((self.owned.len() - 1) as u32);
        }
        if in_xml {
            let offset = raw.as_ptr() as usize - self.s.as_ptr() as usize;
            FastCell::Slice {
                start: offset as u32,
                end: (offset + raw.len()) as u32,
            }
        } else {
            self.owned.push(raw.to_string());
            FastCell::Owned((self.owned.len() - 1) as u32)
        }
    }

    /// An inline-string cell's text (not trimmed, entities decoded).
    fn text_cell(&mut self, raw: &str, start: usize) -> FastCell {
        if has_xstring_escape(raw) {
            let text = decode_xstring(&xml_unescape_cow(raw)).into_owned();
            self.owned.push(text);
            return FastCell::Owned((self.owned.len() - 1) as u32);
        }
        match xml_unescape_cow(raw) {
            Cow::Borrowed(_) => FastCell::Slice {
                start: start as u32,
                end: (start + raw.len()) as u32,
            },
            Cow::Owned(text) => {
                self.owned.push(text);
                FastCell::Owned((self.owned.len() - 1) as u32)
            }
        }
    }
}

impl<'a> FullState<'a> {
    /// `<row>` attributes, as `xlsx_sheet_cells_impl` handles them.
    /// The collected state without the style table, which only scanning
    /// needs.
    fn detach(self) -> FullState<'static> {
        FullState {
            cell_xfs: &[],
            cur_row: self.cur_row,
            first_row_hidden: self.first_row_hidden,
            unanchored_row: self.unanchored_row,
            first_row: self.first_row,
            pending_hidden_row_run: self.pending_hidden_row_run,
            hidden_rows: self.hidden_rows,
            row_outline: self.row_outline,
            row_heights: self.row_heights,
            row_styles: self.row_styles,
            formulas: self.formulas,
            array_formulas: self.array_formulas,
            style_ids: self.style_ids,
            raw_style_indices: self.raw_style_indices,
        }
    }

    fn new(cell_xfs: &'a [Option<u32>]) -> Self {
        FullState {
            cell_xfs,
            cur_row: 0,
            first_row_hidden: None,
            unanchored_row: false,
            first_row: None,
            pending_hidden_row_run: None,
            hidden_rows: Vec::new(),
            row_outline: false,
            row_heights: HashMap::new(),
            row_styles: HashMap::new(),
            formulas: HashMap::new(),
            array_formulas: Default::default(),
            style_ids: HashMap::new(),
            raw_style_indices: HashMap::new(),
        }
    }

    /// Fold in the state of the chunk that follows this one, with the
    /// result a single pass over both would have. The chunk must not hold
    /// an unanchored row.
    fn append(&mut self, next: FullState<'a>) {
        self.row_outline |= next.row_outline;
        let Some(next_first_hidden) = next.first_row_hidden else {
            // No rows: the chunk's cells set nothing that carries over.
            self.formulas.extend(next.formulas);
            self.array_formulas.extend(next.array_formulas);
            self.style_ids.extend(next.style_ids);
            self.raw_style_indices.extend(next.raw_style_indices);
            if next.cur_row != 0 {
                self.cur_row = next.cur_row;
            }
            return;
        };
        if self.first_row_hidden.is_none() {
            self.first_row_hidden = Some(next_first_hidden);
        }
        if self.first_row.is_none() {
            self.first_row = next.first_row;
        }
        let mut runs = next.hidden_rows;
        let mut pending = next.pending_hidden_row_run;
        if let Some((start, end)) = self.pending_hidden_row_run.take() {
            // The chunk's first row continues this run when it is hidden
            // and next in number; any other first row ends the run.
            let first_run = runs.first_mut().or(pending.as_mut());
            match first_run {
                Some(run) if next_first_hidden && end + 1 == run.0 => run.0 = start,
                _ => self.hidden_rows.push((start, end)),
            }
        }
        self.hidden_rows.append(&mut runs);
        self.pending_hidden_row_run = pending.take();
        self.row_heights.extend(next.row_heights);
        self.row_styles.extend(next.row_styles);
        self.formulas.extend(next.formulas);
        self.array_formulas.extend(next.array_formulas);
        self.style_ids.extend(next.style_ids);
        self.raw_style_indices.extend(next.raw_style_indices);
        self.cur_row = next.cur_row;
    }

    fn row(&mut self, attrs: &CellAttrs<'_>) {
        self.row_outline |= attrs.outline;
        if self.first_row_hidden.is_none() {
            self.first_row_hidden = Some(is_true(attrs.hidden));
            self.unanchored_row = attrs.r.is_none() && self.cur_row == 0;
        }
        if let Some(r) = attrs.r {
            self.cur_row = r.parse().unwrap_or(0);
            if self.first_row.is_none() && self.cur_row != 0 {
                self.first_row = Some(self.cur_row);
            }
        } else {
            self.cur_row = self.cur_row.saturating_add(1);
        }
        let cur_row = self.cur_row;
        if is_true(attrs.hidden) {
            self.pending_hidden_row_run = Some(match self.pending_hidden_row_run {
                Some((start, end)) if end + 1 == cur_row => (start, cur_row),
                _ => {
                    if let Some(run) = self.pending_hidden_row_run {
                        self.hidden_rows.push(run);
                    }
                    (cur_row, cur_row)
                }
            });
        } else if let Some(run) = self.pending_hidden_row_run.take() {
            self.hidden_rows.push(run);
        }
        if is_true(attrs.custom_height)
            && let Some(ht) = attrs.ht.and_then(|s| s.parse().ok())
        {
            self.row_heights.insert(cur_row, ht);
        }
        if is_true(attrs.custom_format)
            && let Some(s) = attrs.s.and_then(|s| s.parse().ok())
        {
            self.row_styles.insert(cur_row, s);
        }
    }
}

/// What [`sheet_cells_fast`] read.
pub(super) struct FastSheet {
    pub(super) data: XlsxSheetData,
    /// The worksheet without its `<sheetData>` body.
    pub(super) outer: String,
    pub(super) list: Option<CellList>,
    /// Some `<row>` in the dropped body has outline attributes. (Rich inline
    /// strings can't be in it: the scanner leaves those to the full reader.)
    pub(super) row_outline: bool,
}

/// The load path's worksheet parse (`read_workbook_from_archive`): the same
/// `XlsxSheetData` as `xlsx_sheet_cells_validated`, with `<sheetData>`
/// scanned by the byte scanner and everything outside it (columns, merges,
/// dimension, ...) parsed by the full reader. `Ok(None)` means the sheet
/// needs the full reader.
pub(super) fn sheet_cells_fast(
    name: &str,
    xml: &str,
    prescan: Option<Prescan>,
    shared: &[Text],
    cell_xfs: &[Option<u32>],
    budget: &ReadBudget,
    list_cells: bool,
) -> Result<Option<FastSheet>, String> {
    let full = FullState::new(cell_xfs);
    let Some((scanner, outer)) =
        scan_sheet_data(name, xml, prescan, shared.len(), budget, Some(full), &[])?
    else {
        return Ok(None);
    };
    let outer_data = xlsx_sheet_cells_impl(&outer, shared, cell_xfs, None, None)?;
    // Row or cell markup outside <sheetData> is legal-looking but odd; the
    // full reader folds it in with document-order state, so leave it to it.
    if !outer_data.cells.is_empty()
        || !outer_data.formulas.is_empty()
        || !outer_data.raw_style_indices.is_empty()
        || !outer_data.row_heights.is_empty()
        || !outer_data.row_styles.is_empty()
        || !outer_data.hidden_rows.is_empty()
        || outer_data.first_row.is_some()
    {
        return Ok(None);
    }
    let Scanner {
        cells: fast_cells,
        owned,
        full,
        s: sheet_xml,
        sorted: scanner_sorted,
        ..
    } = scanner;
    let mut full = full.expect("full mode");
    let row_outline = full.row_outline;
    if let Some(run) = full.pending_hidden_row_run.take() {
        full.hidden_rows.push(run);
    }
    // Each cell will hold its own copy of its shared string.
    let mut text_budget = super::SheetTextBudget::new(&budget.limits);
    for (_, _, cell) in &fast_cells {
        if let FastCell::Shared(index) = cell {
            text_budget.charge(shared[*index as usize].len())?;
        }
    }
    let sorted = scanner_sorted;
    let mut fast_cells = fast_cells;
    if !sorted && list_cells {
        // A list must hold each cell once, with its last value.
        normalise_order(&mut fast_cells);
    }
    let list = CellList::new(fast_cells, shared, owned, sheet_xml);
    let (cells, list) = if list_cells {
        (HashMap::new(), Some(list))
    } else {
        (list.into_cells().collect::<HashMap<_, _>>(), None)
    };
    let data = XlsxSheetData {
        cells,
        first_row: full.first_row,
        merged_ranges: outer_data.merged_ranges,
        hidden_rows: full.hidden_rows,
        hidden_columns: outer_data.hidden_columns,
        row_heights: full.row_heights,
        column_widths: outer_data.column_widths,
        row_styles: full.row_styles,
        column_styles: outer_data.column_styles,
        formulas: full.formulas,
        dimension: outer_data.dimension,
        style_ids: full.style_ids,
        raw_style_indices: full.raw_style_indices,
        opaque_errors: Default::default(),
        array_formulas: full.array_formulas,
    };
    Ok(Some(FastSheet {
        data,
        outer,
        list,
        row_outline,
    }))
}

/// A sheet's cells as the scanner found them, unique and sorted, kept in
/// place of `WorkbookSheet::cells` (see `read_workbook_for_vm`). The VM
/// turns them into its own cells one by one, so no second full-size list
/// of converted values is ever built.
pub(crate) struct CellList {
    cells: Vec<(u32, u32, FastCell)>,
    shared: Vec<Text>,
    owned: Vec<String>,
}

impl CellList {
    /// Text held as a slice of `xml` is copied out now, so the worksheet
    /// text can be freed before the cells are converted.
    fn new(
        mut cells: Vec<(u32, u32, FastCell)>,
        shared: &[Text],
        mut owned: Vec<String>,
        xml: &str,
    ) -> Self {
        for (_, _, cell) in &mut cells {
            if let FastCell::Slice { start, end } = *cell {
                owned.push(xml[start as usize..end as usize].to_string());
                *cell = FastCell::Owned((owned.len() - 1) as u32);
            }
        }
        CellList {
            cells,
            shared: shared.to_vec(),
            owned,
        }
    }

    pub(crate) fn len(&self) -> usize {
        self.cells.len()
    }

    /// The cells with their values, in row, then column order.
    pub(crate) fn into_cells(self) -> impl Iterator<Item = ((u32, u32), SheetCell)> {
        let CellList {
            cells,
            shared,
            mut owned,
        } = self;
        cells.into_iter().map(move |(row, col, cell)| {
            let value = match cell {
                FastCell::Int(n) => SheetCell::Integer(n),
                FastCell::Float(f) => SheetCell::Float(f),
                FastCell::Bool(b) => SheetCell::Bool(b),
                FastCell::Error(e) => SheetCell::Error(e),
                FastCell::Date(f) => num_to_cell(f),
                FastCell::Shared(index) => SheetCell::Str(shared[index as usize].clone()),
                FastCell::Slice { .. } => unreachable!("copied out in CellList::new"),
                FastCell::Owned(index) => {
                    SheetCell::Str(Text::from(std::mem::take(&mut owned[index as usize])))
                }
            };
            ((row, col), value)
        })
    }
}

/// What a cell carries besides its value: its `s` (0 when absent), whether
/// it is a `t="d"` cell (its ISO 8601 text kept as a string), and whether it
/// is a `t="e"` one (an error code, classic or not).
type RowCellMeta = (u32, bool, bool);

/// A row from [`scan_rows`].
#[cfg(not(target_family = "wasm"))]
pub(super) struct ScannedRow {
    pub(super) number: u32,
    /// Its widest column, 0 without cells.
    pub(super) max_col: u32,
    /// Its cells in [`ScannedRows::cells`], in document order.
    pub(super) cells: std::ops::Range<usize>,
}

/// The rows of one batch, decoded by the byte scanner. Values point into the
/// scanned text, `owned` or the shared strings, so nothing is allocated per
/// cell except for text with entities or escapes.
#[cfg(not(target_family = "wasm"))]
#[derive(Default)]
pub(super) struct ScannedRows {
    /// One per row given to [`scan_rows`]; `None` for a row that needs the
    /// full reader.
    pub(super) rows: Vec<Option<ScannedRow>>,
    /// `(row, column, value)` of every cell.
    pub(super) cells: Vec<(u32, u32, FastCell)>,
    /// Parallel to `cells`.
    pub(super) meta: Vec<RowCellMeta>,
    /// Decoded strings `FastCell::Owned` points into.
    pub(super) owned: Vec<String>,
}

/// Fast path of the streaming row reader ([`super::rows::RowReader`]): the
/// `<row r="N">…</row>` elements at `ranges` of `xml`, decoded by the byte
/// scanner.
///
/// A row comes back as `None` whenever it is anything but the plain shape the
/// scanner handles: no or non-numeric `r`, a cell of another row, any
/// unusual markup, control characters or `<!`, a shared-string index out of
/// range. The caller then parses the row with the full reader, which gives
/// the same values for every row accepted here and its own errors for the
/// rest.
#[cfg(not(target_family = "wasm"))]
pub(super) fn scan_rows(
    xml: &str,
    ranges: impl ExactSizeIterator<Item = (usize, usize)>,
    shared_len: usize,
) -> ScannedRows {
    let budget = ReadBudget {
        max_work_units: None,
        deadline: None,
        cancellation: None,
        consumed: 0,
        limits: super::ReadLimits::default(),
    };
    let mut rows = Vec::with_capacity(ranges.len());
    let mut sc = Scanner::with_capacity(xml, 0, shared_len, &budget, 0);
    sc.row_meta = Some(Vec::new());
    for (start, end) in ranges {
        let (cells, owned) = (sc.cells.len(), sc.owned.len());
        // Offsets stay relative to `xml`; the row's end is the scanner's.
        sc.s = &xml[..end];
        sc.b = sc.s.as_bytes();
        sc.pos = start;
        let row = sc.stream_row(cells);
        if row.is_none() {
            sc.cells.truncate(cells);
            sc.owned.truncate(owned);
            if let Some(meta) = sc.row_meta.as_mut() {
                meta.truncate(cells);
            }
        }
        rows.push(row);
    }
    ScannedRows {
        rows,
        cells: sc.cells,
        meta: sc.row_meta.unwrap_or_default(),
        owned: sc.owned,
    }
}

#[cfg(not(target_family = "wasm"))]
impl Scanner<'_> {
    /// The `<row>` element from `pos` to the end of the text, for
    /// [`scan_rows`]; its cells are pushed from index `first_cell` on.
    fn stream_row(&mut self, first_cell: usize) -> Option<ScannedRow> {
        // No `!` here, unlike `check_preamble`: error codes such as `#SPILL!`
        // contain one, and the scanner itself gives up at any `<!` (comments,
        // CDATA).
        fn suspicious(b: u8) -> bool {
            (b < 0x20 && b != b'\t' && b != b'\n' && b != b'\r') | (b == 0x7F) | (b == 0xC2)
        }
        let (blocks, remainder) = self.b[self.pos..].as_chunks::<64>();
        if blocks
            .iter()
            .any(|block| block.iter().fold(false, |acc, &b| acc | suspicious(b)))
            || remainder.iter().any(|&b| suspicious(b))
        {
            return None;
        }
        self.skip_ws();
        if !self.eat(b"<row") || !self.name_ends() {
            return None;
        }
        let (self_close, attrs, _) = self.cell_attrs()?;
        let r = attrs.r?;
        if r.is_empty() || !r.bytes().all(|b| b.is_ascii_digit()) {
            return None;
        }
        let number: u32 = r.parse().ok()?;
        if number == 0 {
            return None;
        }
        if !self_close {
            loop {
                self.skip_to_tag()?;
                self.pos += 1;
                match self.b.get(self.pos) {
                    Some(b'c') => {
                        self.pos += 1;
                        if !self.name_ends() {
                            return None;
                        }
                        self.cell()?;
                    }
                    Some(b'/') => {
                        self.pos -= 1;
                        self.close_tag(b"row")?;
                        break;
                    }
                    _ => return None,
                }
            }
        }
        self.skip_ws();
        if self.pos != self.b.len() {
            return None;
        }
        let mut max_col = 0;
        for &(row, col, _) in &self.cells[first_cell..] {
            if row != number {
                return None;
            }
            max_col = max_col.max(col);
        }
        Some(ScannedRow {
            number,
            max_col,
            cells: first_cell..self.cells.len(),
        })
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::reader::xlsx_sheet_cells;

    fn scan(xml: &str, shared: &[Text]) -> Option<SheetValues> {
        let budget = ReadBudget::new(&ReadOptions::default()).unwrap();
        let scan = scan_worksheet("sheet.xml", xml, None, shared.len(), &budget, &[]).unwrap()?;
        let mut values = SheetValues {
            xml: xml.to_string(),
            shared: shared.to_vec(),
            owned: scan.owned,
            cells: scan.cells,
            rows: 0,
            cols: 0,
            date1904: false,
        };
        if !scan.sorted {
            normalise_order(&mut values.cells);
        }
        values.compute_extent();
        Some(values)
    }

    /// Render values as the full reader's `SheetCell` map for comparison.
    fn as_map(values: &SheetValues) -> Vec<((u32, u32), String)> {
        values
            .cells
            .iter()
            .map(|(row, col, cell)| {
                let v = match cell {
                    FastCell::Int(n) => SheetCell::Integer(*n),
                    FastCell::Float(f) => SheetCell::Float(*f),
                    FastCell::Bool(b) => SheetCell::Bool(*b),
                    FastCell::Error(e) => SheetCell::Error(e.clone()),
                    FastCell::Date(f) => num_to_cell(*f),
                    other => SheetCell::Str(values.text(other).to_string().into()),
                };
                ((*row, *col), v)
            })
            .map(|(pos, cell)| (pos, show(&cell)))
            .collect()
    }

    fn show(cell: &SheetCell) -> String {
        match cell {
            SheetCell::Integer(n) => format!("int {n}"),
            SheetCell::Float(f) => format!("float {f:?}"),
            SheetCell::Str(s) => format!("str {s:?}"),
            SheetCell::Bool(b) => format!("bool {b}"),
            SheetCell::Error(e) => format!("error {e:?}"),
        }
    }

    fn full_map(cells: HashMap<(u32, u32), SheetCell>) -> Vec<((u32, u32), String)> {
        let mut out: Vec<_> = cells.iter().map(|(pos, cell)| (*pos, show(cell))).collect();
        out.sort();
        out
    }

    fn wrap(body: &str) -> String {
        format!(
            "<?xml version=\"1.0\"?><worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><dimension ref=\"A1\"/><sheetData>{body}</sheetData><pageMargins left=\"0.7\"/></worksheet>"
        )
    }

    fn assert_same(body: &str, shared: &[Text]) {
        let xml = wrap(body);
        let fast = scan(&xml, shared).unwrap_or_else(|| panic!("fell back for {body}"));
        let full = full_map(xlsx_sheet_cells(&xml, shared, &[]).cells);
        assert_eq!(as_map(&fast), full, "{body}");
    }

    /// The `<c` shortcut agrees with the general attribute parser wherever
    /// it applies, and leaves everything unusual to it.
    #[test]
    fn plain_cell_starts_match_the_general_parser() {
        let budget = ReadBudget::new(&ReadOptions::default()).unwrap();
        let cases = [
            (r#" r="A1">"#, true),
            (r#" r="A1" s="12" t="inlineStr"/>"#, true),
            (r#" t="s" r="A1">"#, true),
            (">", true),
            (r#" r="" s="">"#, true),
            (r#" r="A1"  s="1">"#, false),
            (r#" r='A1'>"#, false),
            (r#" r = "A1">"#, false),
            (r#" r="A1" cm="1">"#, false),
            (r#" r="A1" r="A2">"#, false),
            (r#" r="&#65;1">"#, false),
            (r#" r="A<1">"#, false),
            (r#" r="A1" />"#, false),
            (r#" s="1234567890123456789012345">"#, false),
            (r#" r="A1"#, false),
            (r#" r="A1" /x>"#, false),
            (r#" x:r="A1">"#, false),
        ];
        for (tag, plain) in cases {
            let scanner = || Scanner::with_capacity(tag, 0, 0, &budget, 0);
            let mut fast = scanner();
            let start = fast.plain_cell_start();
            assert_eq!(start.is_some(), plain, "{tag}");
            let mut general = scanner();
            let attrs = general.cell_attrs();
            match start {
                Some(start) => {
                    let (self_close, attrs, count) = attrs.unwrap();
                    assert_eq!(
                        (start.self_close, start.r, start.s, start.t, start.count),
                        (self_close, attrs.r, attrs.s, attrs.t, count),
                        "{tag}"
                    );
                    assert_eq!(fast.pos, general.pos, "{tag}");
                }
                None => assert_eq!(fast.pos, 0, "{tag}"),
            }
        }
    }

    #[test]
    fn plain_shapes_match_the_full_reader() {
        let shared: Vec<Text> = vec!["zero".into(), "one &amp; two".into()];
        assert_same(
            r#"<row r="1" spans="1:3"><c r="A1" t="s"><v>0</v></c><c r="B1"><v>1.5</v></c><c r="C1" s="3"><v>42</v></c></row>"#,
            &shared,
        );
        assert_same(
            r#"<row r="2"><c r="A2" t="inlineStr"><is><t xml:space="preserve"> a &lt; b </t></is></c><c r="B2" t="str"><v>x&amp;y</v></c><c r="C2" t="b"><v>1</v></c><c r="D2" t="e"><v>#DIV/0!</v></c><c r="E2" t="e"><v>#SPILL!</v></c></row>"#,
            &shared,
        );
        assert_same(
            r#"<row r="3"><c r="A3"><f>1+1</f><v>2</v></c><c r="B3" t="str"><f t="shared" si="0"/><v> padded </v></c><c r="C3" t="str"><v xml:space="preserve"> kept </v></c><c r="D3"/><c r="E3"><v>abc</v></c><c r="F3" t="str"><v></v></c><c r="G3"><v>1E3</v></c><c r="H3" t="d"><v>2020-01-01</v></c></row><row r="5"/>"#,
            &shared,
        );
        assert_same(
            "<row r=\"1\">\n  <c r=\"A1\" t=\"inlineStr\">\n    <is>\n      <t>x</t>\n    </is>\n  </c>\n</row >",
            &shared,
        );
    }

    /// A body over the parallel scan's size threshold.
    fn large_body(rows: std::ops::RangeInclusive<u32>, rev: bool) -> String {
        let mut rows: Vec<u32> = rows.collect();
        if rev {
            rows.reverse();
        }
        let mut body = String::new();
        for r in rows {
            body.push_str(&format!(
                "<row r=\"{r}\"><c r=\"A{r}\"><v>{r}</v></c><c r=\"B{r}\" t=\"s\"><v>{}</v></c><c r=\"C{r}\" t=\"inlineStr\"><is><t>x &amp; {r}</t></is></c><c r=\"D{r}\" t=\"str\"><v>plain {r}</v></c><c r=\"E{r}\"><v>{r}.25</v></c></row>\n",
                r % 2
            ));
        }
        body
    }

    #[test]
    fn a_large_sheet_scanned_in_chunks_matches_the_full_reader() {
        let shared: Vec<Text> = vec!["zero".into(), "one".into()];
        let body = large_body(1..=40_000, false);
        assert!(body.len() > 4 << 20);
        assert_same(&body, &shared);
        let xml = wrap(&body);
        let values = scan(&xml, &shared).unwrap();
        assert_eq!(values.len(), 200_000);
        assert_eq!((values.rows, values.cols), (40_000, 5));
    }

    #[test]
    fn chunks_out_of_order_or_repeating_cells_keep_the_last_value() {
        let shared: Vec<Text> = vec!["zero".into(), "one".into()];
        assert_same(&large_body(1..=40_000, true), &shared);
        let mut body = large_body(1..=40_000, false);
        body.push_str(r#"<row r="1"><c r="A1"><v>-1</v></c></row>"#);
        assert_same(&body, &shared);
        let xml = wrap(&body);
        assert_eq!(
            scan(&xml, &shared).unwrap().cells[0],
            (1, 1, FastCell::Int(-1))
        );
    }

    #[test]
    fn a_large_sheet_with_an_unusual_shape_still_falls_back() {
        let mut body = large_body(1..=40_000, false);
        let middle = body.len() / 2;
        let at = middle + body[middle..].find("<row").unwrap();
        body.insert_str(at, "<!-- note -->");
        assert!(scan(&wrap(&body), &[]).is_none());
        // A row left open where a chunk would end.
        let mut body = large_body(1..=40_000, false);
        let at = middle + body[middle..].find("</row>").unwrap();
        body.replace_range(at..at + "</row>".len(), "");
        assert!(scan(&wrap(&body), &[]).is_none());
    }

    #[test]
    fn out_of_order_and_repeated_cells_keep_the_last_value() {
        assert_same(
            r#"<row r="2"><c r="B2"><v>1</v></c></row><row r="1"><c r="A1"><v>2</v></c><c r="A1"><v>3</v></c></row>"#,
            &[],
        );
        let xml = wrap(
            r#"<row r="2"><c r="B2"><v>1</v></c></row><row r="1"><c r="A1"><v>2</v></c><c r="A1"><v>3</v></c></row>"#,
        );
        let values = scan(&xml, &[]).unwrap();
        assert_eq!(
            values.cells,
            vec![(1, 1, FastCell::Int(3)), (2, 2, FastCell::Int(1))]
        );
        assert_eq!((values.rows, values.cols), (2, 2));
    }

    #[test]
    fn unusual_shapes_fall_back_to_the_full_reader() {
        for body in [
            // rich inline text
            r#"<row r="1"><c r="A1" t="inlineStr"><is><r><t>a</t></r><r><t>b</t></r></is></c></row>"#,
            // missing cell reference
            r#"<row r="1"><c><v>1</v></c></row>"#,
            // CDATA and comments
            r#"<row r="1"><c r="A1" t="str"><v><![CDATA[x]]></v></c></row>"#,
            r#"<row r="1"><!-- note --><c r="A1"><v>1</v></c></row>"#,
            // namespace-prefixed cell
            r#"<row r="1"><x:c r="A1"><x:v>1</x:v></x:c></row>"#,
            // out-of-range shared string
            r#"<row r="1"><c r="A1" t="s"><v>7</v></c></row>"#,
            // entity in the cell reference
            r#"<row r="1"><c r="&#65;1"><v>1</v></c></row>"#,
            // unknown child
            r#"<row r="1"><c r="A1"><extLst/><v>1</v></c></row>"#,
        ] {
            assert!(scan(&wrap(body), &[]).is_none(), "should fall back: {body}");
        }
    }

    #[test]
    fn malformed_markup_outside_sheet_data_is_still_rejected() {
        let xml = "<worksheet><sheetData><row r=\"1\"><c r=\"A1\"><v>1</v></c></row></sheetData><pageMargins></worksheet>";
        let budget = ReadBudget::new(&ReadOptions::default()).unwrap();
        assert!(scan_worksheet("sheet.xml", xml, None, 0, &budget, &[]).is_err());
        let xml = "<worksheet><sheetData><row r=\"1\"><c r=\"A1\" t=\"str\"><v>a\u{1}b</v></c></row></sheetData></worksheet>";
        assert!(scan_worksheet("sheet.xml", xml, None, 0, &budget, &[]).is_err());
    }

    #[test]
    fn number_shortcut_matches_std_parse() {
        for text in [
            "0",
            "-0",
            "7",
            "007",
            "-42",
            "999999999999999",
            "-999999999999999",
            "1234567890123456789",
            "1.5",
            "-1.25e3",
            "+5",
            "-",
            "",
            "1a",
            "inf",
        ] {
            assert_eq!(
                parse_number(text).ok().map(f64::to_bits),
                text.parse::<f64>().ok().map(f64::to_bits),
                "{text:?}"
            );
        }
    }

    #[test]
    fn empty_sheet_data_has_no_cells() {
        let values = scan("<worksheet><sheetData/></worksheet>", &[]).unwrap();
        assert!(values.cells.is_empty());
        assert_eq!((values.rows, values.cols), (0, 0));
    }

    fn full_summary(data: &XlsxSheetData) -> String {
        fn sorted<K: Ord + Clone + std::fmt::Debug, V: std::fmt::Debug>(
            map: &HashMap<K, V>,
        ) -> String {
            let mut items: Vec<_> = map.iter().collect();
            items.sort_by(|a, b| a.0.cmp(b.0));
            format!("{items:?}")
        }
        let cells: HashMap<(u32, u32), String> =
            data.cells.iter().map(|(k, v)| (*k, show(v))).collect();
        format!(
            "cells {}\nfirst_row {:?}\nmerges {:?}\nhidden_rows {:?}\nhidden_cols {:?}\nheights {}\nwidths {:?}\nrow_styles {}\ncol_styles {:?}\nformulas {}\ndimension {:?}\nstyle_ids {}\nraw_styles {}",
            sorted(&cells),
            data.first_row,
            data.merged_ranges,
            data.hidden_rows,
            data.hidden_columns,
            sorted(&data.row_heights),
            data.column_widths,
            sorted(&data.row_styles),
            data.column_styles,
            sorted(&data.formulas),
            data.dimension,
            sorted(&data.style_ids),
            sorted(&data.raw_style_indices),
        )
    }

    /// `Some(true)` when the fast path handled `xml` and matched the full
    /// reader; `Some(false)` when it fell back; panics on a mismatch.
    fn compare_full(xml: &str, shared: &[Text], cell_xfs: &[Option<u32>]) -> bool {
        let budget = ReadBudget::new(&ReadOptions::default()).unwrap();
        let full = xlsx_sheet_cells_validated("sheet.xml", xml, shared, cell_xfs, &budget);
        // The list form must hold the same cells as the map form.
        if let Ok(Some(FastSheet {
            data: map_form,
            list: None,
            ..
        })) = sheet_cells_fast("sheet.xml", xml, None, shared, cell_xfs, &budget, false)
            && let Ok(Some(FastSheet {
                list: Some(list), ..
            })) = sheet_cells_fast("sheet.xml", xml, None, shared, cell_xfs, &budget, true)
        {
            let list: Vec<_> = list.into_cells().collect();
            let mut keys: Vec<_> = list.iter().map(|(k, _)| *k).collect();
            assert!(
                keys.windows(2).all(|w| w[0] < w[1]),
                "list sorted and unique"
            );
            keys.sort();
            let listed: HashMap<_, _> = list.into_iter().collect();
            assert_eq!(listed.len(), map_form.cells.len());
            for (key, value) in &map_form.cells {
                assert_eq!(show(&listed[key]), show(value));
            }
        }
        let fast = sheet_cells_fast("sheet.xml", xml, None, shared, cell_xfs, &budget, false);
        match (fast, full) {
            (Ok(Some(FastSheet { data: fast, .. })), Ok(full)) => {
                assert_eq!(full_summary(&fast), full_summary(&full), "{xml}");
                true
            }
            (Ok(None), _) => false,
            (Err(fast), Err(full)) => {
                assert_eq!(fast, full, "{xml}");
                true
            }
            (fast, full) => panic!(
                "fast {:?} vs full {:?} for {xml}",
                fast.map(|d| d.map(|sheet| full_summary(&sheet.data))),
                full.map(|d| full_summary(&d))
            ),
        }
    }

    #[test]
    fn load_path_scan_matches_the_full_reader() {
        let shared: Vec<Text> = vec!["zero".into(), "one".into()];
        let cell_xfs = vec![None, Some(14), Some(0), None];
        let outer_before = r#"<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:F9"/><cols><col min="1" max="2" width="12.5" customWidth="1"/><col min="3" max="3" hidden="1" style="2"/></cols>"#;
        let outer_after = r#"<mergeCells count="1"><mergeCell ref="A8:B9"/></mergeCells><pageMargins left="0.7"/></worksheet>"#;
        for body in [
            r#"<row r="1" spans="1:6"><c r="A1" s="1" t="s"><v>0</v></c><c r="B1" s="2"><v>1.5</v></c><c r="C1" s="3"/><c r="D1" s="9"><v>4</v></c></row>"#,
            r#"<row r="2" hidden="1"><c r="A2"><f>SUM(A1:B1)</f><v>1.5</v></c></row><row r="3" hidden="true"/><row r="5" hidden="1" customHeight="1" ht="30.5"/><row r="6" customFormat="1" s="2" ht="9"/>"#,
            r#"<row r="2"><c r="B2" t="str"><f t="shared" ref="B2:B4" si="0">A2&amp;"x"</f><v>ax</v></c><c r="C2"><f t="shared" si="0"/><v>1</v></c><c r="D2"><f>1+1</f></c><c r="E2"><f></f><v>3</v></c></row>"#,
            r#"<row r="4" customHeight="0" ht="20"><c r="A4" t="inlineStr" s="1"><is><t>x &lt; y</t></is></c><c r="B4" t="b"><v>0</v></c><c r="C4" t="e"><v>#N/A</v></c></row>"#,
            r#"<row r="9"><c r="F9"><v>9</v></c></row><row r="7"><c r="A7"><v>7</v></c><c r="A7" s="1"><v>8</v></c></row>"#,
            r#"<row><c r="A1"><v>1</v></c></row><row hidden="1"><c r="A2"><v>2</v></c></row>"#,
            r#"<row r="x"><c r="A1"><v>1</v></c></row>"#,
            "",
        ] {
            let xml = format!("{outer_before}<sheetData>{body}</sheetData>{outer_after}");
            assert!(compare_full(&xml, &shared, &cell_xfs), "fell back: {body}");
        }
        // Shapes the scanner hands to the full reader still agree.
        for body in [
            r#"<row r="1"><c r="A1" t="inlineStr"><is><r><t>a</t></r></is></c></row>"#,
            r#"<row r="1"><c r="A1" t="s"><v>9</v></c></row>"#,
        ] {
            let xml = format!("{outer_before}<sheetData>{body}</sheetData>{outer_after}");
            compare_full(&xml, &shared, &cell_xfs);
        }
        // Cell markup outside sheetData is left to the full reader.
        let xml = format!(
            "{outer_before}<sheetData/><extLst><c r=\"A1\"><v>1</v></c></extLst></worksheet>"
        );
        assert!(!compare_full(&xml, &shared, &cell_xfs));
    }

    /// A large body with row properties, formulas and styles: hidden rows
    /// come in long runs, so chunk boundaries fall inside them.
    fn large_full_body(rows: u32, row_numbers: bool, rev: bool) -> String {
        let mut order: Vec<u32> = (1..=rows).collect();
        if rev {
            order.reverse();
        }
        let mut body = String::new();
        for r in order {
            let mut attrs = String::new();
            if row_numbers || r % 1000 == 1 {
                attrs.push_str(&format!(" r=\"{r}\""));
            }
            if r % 50 != 0 {
                attrs.push_str(" hidden=\"1\"");
            }
            if r % 13 == 0 {
                attrs.push_str(&format!(" customHeight=\"1\" ht=\"{}.5\"", r % 40));
            }
            if r % 17 == 0 {
                attrs.push_str(" customFormat=\"1\" s=\"2\"");
            }
            body.push_str(&format!(
                "<row{attrs}><c r=\"A{r}\" s=\"1\"><v>{r}</v></c><c r=\"B{r}\" t=\"s\"><v>{}</v></c><c r=\"C{r}\"><f>A{r}*2</f><v>{}</v></c><c r=\"D{r}\" s=\"3\" t=\"str\"><v>plain {r}</v></c></row>\n",
                r % 2,
                r * 2
            ));
        }
        body
    }

    #[test]
    fn a_large_sheet_with_row_properties_scanned_in_chunks_matches_the_full_reader() {
        let shared: Vec<Text> = vec!["zero".into(), "one".into()];
        let cell_xfs = vec![None, Some(14), Some(0), Some(49)];
        for (row_numbers, rev) in [(true, false), (true, true), (false, false)] {
            let body = large_full_body(50_000, row_numbers, rev);
            assert!(body.len() > 4 << 20);
            let xml = format!(
                "<?xml version=\"1.0\"?><worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>{body}</sheetData></worksheet>"
            );
            assert!(
                compare_full(&xml, &shared, &cell_xfs),
                "fell back: row numbers {row_numbers}, reversed {rev}"
            );
        }
    }

    /// Hands out at most 64 KiB per read, as a decompressor does.
    struct Trickle<'b>(&'b [u8]);

    impl std::io::Read for Trickle<'_> {
        fn read(&mut self, out: &mut [u8]) -> std::io::Result<usize> {
            let n = out.len().min(self.0.len()).min(64 * 1024);
            out[..n].copy_from_slice(&self.0[..n]);
            self.0 = &self.0[n..];
            Ok(n)
        }
    }

    fn read_scanning(xml: &str, declared: u64, setup: ScanSetup<'_>) -> (String, Option<Prescan>) {
        let budget = ReadBudget::new(&ReadOptions::default()).unwrap();
        let (text, prescan) =
            read_worksheet_scanning(Trickle(xml.as_bytes()), declared, &budget, setup).unwrap();
        assert_eq!(text, xml);
        (text, prescan)
    }

    #[test]
    fn a_worksheet_scanned_while_it_decompresses_matches_a_scan_afterwards() {
        let shared: [Text; 2] = ["zero".into(), "one".into()];
        let budget = ReadBudget::new(&ReadOptions::default()).unwrap();
        let threads = std::thread::available_parallelism().map_or(1, |n| n.get());
        let setup = ScanSetup {
            shared_len: shared.len(),
            date_xfs: &[],
            cell_xfs: None,
        };
        for body in [large_body(1..=60_000, false), large_body(1..=60_000, true)] {
            let xml = wrap(&body);
            let len = xml.len() as u64;
            let after = scan_worksheet("s", &xml, None, 2, &budget, &[])
                .unwrap()
                .unwrap();
            // Declared sizes that are right, too large and too small.
            for declared in [len, len + 1000, len - 1000] {
                let (text, prescan) = read_scanning(&xml, declared, setup);
                assert_eq!(
                    prescan.is_some(),
                    threads > 1 && declared >= len,
                    "{declared}"
                );
                let during = scan_worksheet("s", &text, prescan, 2, &budget, &[])
                    .unwrap()
                    .unwrap();
                assert_eq!(during.sorted, after.sorted);
                assert_eq!(during.owned, after.owned);
                assert!(during.cells == after.cells, "cells differ ({declared})");
            }
        }
        // Small worksheets are read whole and scanned afterwards.
        let small = wrap(&large_body(1..=10, false));
        assert!(read_scanning(&small, small.len() as u64, setup).1.is_none());
        // A byte order mark is dropped, as before.
        let marked = format!("\u{feff}{}", wrap(&large_body(1..=60_000, false)));
        let budget = ReadBudget::new(&ReadOptions::default()).unwrap();
        let (text, prescan) = read_worksheet_scanning(
            Trickle(marked.as_bytes()),
            marked.len() as u64,
            &budget,
            setup,
        )
        .unwrap();
        assert_eq!(text, marked["\u{feff}".len()..]);
        assert!(prescan.is_none());
        // Invalid UTF-8 fails as reading the text whole did.
        let mut broken = wrap(&large_body(1..=60_000, false)).into_bytes();
        let middle = broken.len() / 2;
        broken[middle] = 0xff;
        let error = read_worksheet_scanning(Trickle(&broken), broken.len() as u64, &budget, setup)
            .err()
            .unwrap();
        assert_eq!(error, "stream did not contain valid UTF-8");
    }

    #[test]
    fn the_load_scan_while_decompressing_matches_the_full_reader() {
        let shared: Vec<Text> = vec!["zero".into(), "one".into()];
        let cell_xfs = vec![None, Some(14), Some(0), Some(49)];
        let budget = ReadBudget::new(&ReadOptions::default()).unwrap();
        let setup = ScanSetup {
            shared_len: shared.len(),
            date_xfs: &[],
            cell_xfs: Some(&cell_xfs),
        };
        for (row_numbers, rev) in [(true, false), (true, true), (false, false)] {
            let body = large_full_body(50_000, row_numbers, rev);
            let xml = format!(
                "<?xml version=\"1.0\"?><worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>{body}</sheetData></worksheet>"
            );
            let (text, prescan) = read_scanning(&xml, xml.len() as u64, setup);
            let during = sheet_cells_fast("s", &text, prescan, &shared, &cell_xfs, &budget, false)
                .unwrap()
                .unwrap();
            let full = xlsx_sheet_cells_validated("s", &xml, &shared, &cell_xfs, &budget).unwrap();
            assert_eq!(
                full_summary(&during.data),
                full_summary(&full),
                "row numbers {row_numbers}, reversed {rev}"
            );
        }
    }

    #[test]
    fn full_state_joins_hidden_row_runs_like_one_pass() {
        fn state(rows: &[(Option<u32>, bool)], start_row: u32) -> FullState<'static> {
            let mut full = FullState::new(&[]);
            full.cur_row = start_row;
            for &(r, hidden) in rows {
                let r = r.map(|r| r.to_string());
                let attrs = CellAttrs {
                    r: r.as_deref(),
                    hidden: hidden.then_some("1"),
                    ..CellAttrs::default()
                };
                full.row(&attrs);
            }
            full
        }
        let cases: &[&[(Option<u32>, bool)]] = &[
            &[
                (Some(1), true),
                (Some(2), true),
                (Some(3), true),
                (Some(4), false),
            ],
            &[
                (Some(5), true),
                (Some(3), false),
                (Some(6), true),
                (Some(7), true),
            ],
            &[
                (Some(1), true),
                (Some(2), true),
                (Some(4), true),
                (Some(5), true),
            ],
            &[
                (Some(1), false),
                (Some(2), true),
                (Some(3), false),
                (Some(4), true),
            ],
        ];
        for rows in cases {
            for split in 0..=rows.len() {
                let whole = state(rows, 0);
                let mut joined = state(&rows[..split], 0);
                joined.append(state(&rows[split..], 0));
                let finish = |mut full: FullState<'_>| {
                    if let Some(run) = full.pending_hidden_row_run.take() {
                        full.hidden_rows.push(run);
                    }
                    (full.hidden_rows, full.first_row)
                };
                assert_eq!(finish(joined), finish(whole), "{rows:?} split at {split}");
            }
        }
    }

    #[test]
    fn load_path_scan_matches_the_full_reader_on_repository_workbooks() {
        use std::io::Read;
        let root = std::path::Path::new(env!("CARGO_MANIFEST_DIR"));
        let mut files = Vec::new();
        for dir in [
            "compat/corpus/workbooks",
            "tests/fixtures/e2e",
            "compat/oracle-excel-com/fixtures/pristine",
        ] {
            for entry in std::fs::read_dir(root.join(dir)).unwrap() {
                let path = entry.unwrap().path();
                if path.extension().is_some_and(|e| e == "xlsx" || e == "xlsm") {
                    files.push(path);
                }
            }
        }
        assert!(!files.is_empty());
        let mut fast_count = 0;
        for path in files {
            let mut archive = ZipArchive::new(std::fs::File::open(&path).unwrap()).unwrap();
            let shared = match archive.by_name("xl/sharedStrings.xml") {
                Ok(mut entry) => {
                    let mut xml = String::new();
                    entry.read_to_string(&mut xml).unwrap();
                    xlsx_shared_strings(&xml)
                }
                Err(_) => Vec::new(),
            };
            let names: Vec<String> = archive
                .file_names()
                .filter_map(|n| n.ok().map(|n| n.into_owned()))
                .filter(|n| n.starts_with("xl/worksheets/") && n.ends_with(".xml"))
                .collect();
            for name in names {
                let mut xml = String::new();
                archive
                    .by_name(&name)
                    .unwrap()
                    .read_to_string(&mut xml)
                    .unwrap();
                if compare_full(&xml, &shared, &[None, Some(14), Some(0)]) {
                    fast_count += 1;
                }
            }
        }
        assert!(fast_count > 0);
    }
}
