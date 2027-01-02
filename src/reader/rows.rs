//! Forward-only row reader: one worksheet of an `.xlsx`/`.xlsm`/`.xlsb`, one
//! row at a time, in memory bounded by the longest row rather than by the sheet.
//!
//! A worker thread owns the ZIP entry, inflates it and cuts it into `<row>`
//! elements, which reach the caller in batches of up to 128 rows, a few
//! batches in flight. From the second batch on, one other thread (two on four
//! or more cores, taking the batches in turn) scans the cells of each batch on
//! the way; the caller's thread then only builds the values of each row as the
//! iterator advances. A sheet of any length streams in constant memory (the
//! shared strings table is still read whole, as every row may refer to any
//! entry).
//! Python's `elixcee.open_stream` is built on this reader.

use elixcee_types::Text;
use std::borrow::Cow;
use std::fs::File;
use std::io::{BufRead, BufReader, Cursor, Read, Seek};
use std::path::Path;
use std::sync::{
    Arc, OnceLock,
    atomic::{AtomicBool, Ordering},
    mpsc::{self, Receiver, RecvTimeoutError, SyncSender},
};
use std::time::Duration;

use super::fast_values::{FastCell, ScannedRows, format_id_is_date, scan_rows};
use super::xlsb;
use super::{
    Ev, ReadBudget, ReadLimits, ReadOptions, SheetCell, XlsxStyles, XmlIter, attr_get,
    parse_cell_ref, resolve_xlsx_target, validate_shared_string_refs,
    validate_workbook_sheet_elements, validate_workbook_sheets_with,
    validate_zip_archive_with_budget, validate_zip_listing, xlsx_shared_strings_each,
    xlsx_sheet_cells, xlsx_styles, xlsx_workbook_date1904, xlsx_workbook_sheets,
    xlsx_worksheet_rels, zip_part_name, zip_read_text_with_budget,
};

const STREAM_BUFFER_BYTES: usize = 64 * 1024;
/// Rows per channel message from the worker.
const BATCH_ROWS: usize = 128;
/// A batch is also sent once its XML reaches this size, so long rows don't
/// pile up 128 at a time.
const BATCH_BYTES: usize = 256 * 1024;
/// Default cap on one row's XML. Keeps an unterminated or hostile row from
/// growing without bound.
pub const DEFAULT_MAX_ROW_BYTES: usize = 16 * 1024 * 1024;
/// Default cap on one row's width: Excel's 16,384 columns.
pub const DEFAULT_MAX_COLUMNS: usize = 16_384;

/// Limits for [`RowReader`].
#[derive(Clone)]
pub struct RowReaderOptions {
    /// Stop after this many rows (the iterator then ends and
    /// [`RowReader::limit_reached`] is true). `None` reads every row.
    pub max_rows: Option<usize>,
    /// Largest XML of one row, in bytes.
    pub max_row_bytes: usize,
    /// Widest row, in columns.
    pub max_columns: usize,
    /// Set to `true` from any thread to stop the reader; the next row is an
    /// error starting with `READER_CANCELED:`.
    pub cancellation: Option<Arc<AtomicBool>>,
    /// Package limits (ZIP entry sizes, shared strings). The worksheet itself
    /// is streamed, so only its compressed size and ratio matter; raise
    /// `max_zip_entry_bytes` / `max_zip_total_bytes` for sheets over 256 MiB
    /// of XML.
    pub limits: ReadLimits,
}

impl Default for RowReaderOptions {
    fn default() -> Self {
        Self {
            max_rows: None,
            max_row_bytes: DEFAULT_MAX_ROW_BYTES,
            max_columns: DEFAULT_MAX_COLUMNS,
            cancellation: None,
            limits: ReadLimits::default(),
        }
    }
}

impl RowReaderOptions {
    fn validate(&self) -> Result<(), String> {
        if self.max_rows == Some(0) {
            return Err("max_rows must be greater than zero".to_string());
        }
        if self.max_row_bytes == 0 {
            return Err("max_row_bytes must be greater than zero".to_string());
        }
        if self.max_columns == 0 {
            return Err("max_columns must be greater than zero".to_string());
        }
        Ok(())
    }
}

/// One worksheet row: its 1-based number and its cells from column A to the
/// last non-empty one (`None` for an empty cell).
#[derive(Debug, Clone, PartialEq)]
pub struct SheetRow {
    pub row: u32,
    pub cells: Vec<Option<SheetCell>>,
}

/// A batch of `<row>` elements cut from the worksheet by the worker thread.
/// Their markup may be scanned on a helper thread, but the values are built on
/// the caller's thread, so the cell strings are allocated and freed on one
/// thread (cross-thread frees contend on the allocator's locks).
#[derive(Default)]
pub(crate) struct RawRows {
    xml: Vec<u8>,
    /// `(start, end, wrap_in_sheet_data)` of each row in `xml`.
    rows: Vec<(usize, usize, bool)>,
    /// Rows already handed out.
    next: usize,
    /// The rows are `.xlsb` records, not XML.
    binary: bool,
    /// `xml` as text (moved out of it) and its scanned rows, once
    /// [`RawRows::scan`] ran on valid UTF-8.
    scanned: Option<(String, ScannedRows)>,
}

impl RawRows {
    /// Run the byte scanner over the rows. A batch that is not UTF-8 stays as
    /// it is: the row to blame reports the error when its turn comes.
    fn scan(&mut self, shared_len: usize) {
        if self.binary {
            return;
        }
        match String::from_utf8(std::mem::take(&mut self.xml)) {
            Ok(text) => {
                let ranges = self.rows.iter().map(|&(start, end, _)| (start, end));
                let scanned = scan_rows(&text, ranges, shared_len);
                self.scanned = Some((text, scanned));
            }
            Err(error) => self.xml = error.into_bytes(),
        }
    }

    fn bytes(&self) -> &[u8] {
        self.scanned
            .as_ref()
            .map_or(&self.xml, |(text, _)| text.as_bytes())
    }

    /// Decode row `index`. A row without an `r` attribute is the one after
    /// `previous_row`. `meta` receives each cell's [`CellMeta`].
    fn decode(
        &self,
        index: usize,
        shared: &SharedStrings,
        max_columns: usize,
        previous_row: u32,
        formulas: bool,
        meta: &mut Vec<CellMeta>,
    ) -> Result<SheetRow, String> {
        meta.clear();
        if self.binary {
            let (start, end, _) = self.rows[index];
            let row = &self.xml[start..end];
            return xlsb::rows::decode_row(row, shared, max_columns, formulas, meta);
        }
        if let Some((text, scanned)) = &self.scanned
            && let Some(row) = &scanned.rows[index]
        {
            check_columns(row.max_col, max_columns)?;
            let mut cells = vec![None; row.max_col as usize];
            meta.resize(row.max_col as usize, CellMeta::default());
            let values = &scanned.cells[row.cells.clone()];
            let details = &scanned.meta[row.cells.clone()];
            for ((_, col, value), &(style, iso_date, error)) in values.iter().zip(details) {
                let slot = (col - 1) as usize;
                cells[slot] = Some(match *value {
                    FastCell::Int(n) => SheetCell::Integer(n),
                    FastCell::Float(f) | FastCell::Date(f) => SheetCell::Float(f),
                    FastCell::Shared(index) => {
                        SheetCell::Str(Text::from(shared.get(index as usize)))
                    }
                    FastCell::Slice { start, end } => {
                        SheetCell::Str(Text::from(&text[start as usize..end as usize]))
                    }
                    FastCell::Owned(index) => {
                        SheetCell::Str(Text::from(scanned.owned[index as usize].as_str()))
                    }
                    FastCell::Bool(b) => SheetCell::Bool(b),
                    FastCell::Error(ref e) => SheetCell::Error(e.clone()),
                });
                meta[slot] = CellMeta {
                    style,
                    iso_date,
                    error,
                    ..CellMeta::default()
                };
            }
            return Ok(SheetRow {
                row: row.number,
                cells,
            });
        }
        let (start, end, wrap_in_sheet_data) = self.rows[index];
        let xml = std::str::from_utf8(&self.bytes()[start..end])
            .map_err(|_| "worksheet row is not valid UTF-8".to_string())?;
        parse_row_full(
            xml,
            shared.list(),
            max_columns,
            wrap_in_sheet_data,
            previous_row,
            meta,
        )
    }
}

/// How many threads scan batches. A second one pays off only with cores to
/// spare beside the worker and the caller.
fn scanner_count(cores: usize) -> usize {
    match cores {
        0 | 1 => 0,
        2 | 3 => 1,
        _ => 2,
    }
}

/// Where the worker's events go: the caller, or the scanning threads, one
/// batch each in turn.
struct Output {
    senders: Vec<SyncSender<RowEvent>>,
    next: usize,
}

impl Output {
    /// `false` once the receiving side is gone.
    fn send(&mut self, event: RowEvent) -> bool {
        let sender = &self.senders[self.next];
        self.next = (self.next + 1) % self.senders.len();
        sender.send(event).is_ok()
    }
}

/// Start `count` threads (one or two) that scan batches between the worker
/// and the caller. Events sent to the returned channels, one each in turn and
/// starting with the first, reach `out` in the order sent. `None` (no thread
/// to be had) leaves the scanning to the caller.
fn spawn_scanners(
    out: &SyncSender<RowEvent>,
    shared_len: usize,
    count: usize,
) -> Option<Vec<SyncSender<RowEvent>>> {
    if count == 2 {
        // The turn to send to `out` passes back and forth between the two.
        let (first_turn, first_waits) = mpsc::sync_channel(1);
        let (second_turn, second_waits) = mpsc::sync_channel(1);
        first_turn.send(()).ok()?;
        let first = spawn_scanner(out, shared_len, Some((first_waits, second_turn)))?;
        // If the second cannot start, `first` is dropped here, which ends its
        // thread.
        let second = spawn_scanner(out, shared_len, Some((second_waits, first_turn)))?;
        return Some(vec![first, second]);
    }
    if count == 0 {
        return None;
    }
    Some(vec![spawn_scanner(out, shared_len, None)?])
}

/// One scanning thread. With `turn`, it waits for its turn before sending each
/// event on and then passes the turn to the other scanner.
fn spawn_scanner(
    out: &SyncSender<RowEvent>,
    shared_len: usize,
    turn: Option<(Receiver<()>, SyncSender<()>)>,
) -> Option<SyncSender<RowEvent>> {
    let (tx, rx) = mpsc::sync_channel::<RowEvent>(1);
    let out = out.clone();
    std::thread::Builder::new()
        .name("elixcee-row-scan".into())
        .spawn(move || {
            for event in rx {
                let event = match event {
                    RowEvent::Rows(mut rows) => {
                        match std::panic::catch_unwind(move || {
                            rows.scan(shared_len);
                            rows
                        }) {
                            Ok(rows) => RowEvent::Rows(rows),
                            Err(payload) => internal_error(payload.as_ref()),
                        }
                    }
                    other => other,
                };
                // A closed turn channel: the other scanner has ended, so
                // nothing after this event is wanted.
                if let Some((mine, _)) = &turn
                    && mine.recv().is_err()
                {
                    return;
                }
                let more = matches!(event, RowEvent::Rows(_));
                if out.send(event).is_err() || !more {
                    return;
                }
                if let Some((_, theirs)) = &turn
                    && theirs.send(()).is_err()
                {
                    return;
                }
            }
        })
        .ok()?;
    Some(tx)
}

fn internal_error(payload: &(dyn std::any::Any + Send)) -> RowEvent {
    RowEvent::Internal(format!(
        "elixcee internal error while streaming worksheet rows: {}",
        crate::panic_payload_message(payload)
    ))
}

/// What the most recently returned row's cells carry besides their values:
/// see [`RowReader::row_meta`].
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
#[non_exhaustive]
pub struct CellMeta {
    /// The cell's style: its `s` attribute, an index into the workbook's
    /// cell formats (`0`, the default style, when absent). Pass it to
    /// [`RowReader::number_format`] or [`RowReader::is_date_style`].
    pub style: u32,
    /// The cell is a `t="d"` cell: its value is ISO 8601 date/time text
    /// (such as `2026-12-17T09:30:00`), returned as [`SheetCell::Str`].
    pub iso_date: bool,
    /// The cell is a `t="e"` error cell. The seven classic codes are
    /// [`SheetCell::Error`]; newer ones (`#SPILL!`, `#CALC!`, `#BUSY!`, ...)
    /// have no `ExcelError` value and come back as
    /// [`SheetCell::Str`] with this flag set, so they can be told from text.
    pub error: bool,
    /// A formula element was present, including shared-formula followers.
    /// Populated after [`RowReader::enable_formula_metadata`] is called.
    pub formula: bool,
    /// The formula cell has a cached value element containing a value.
    /// Populated after [`RowReader::enable_formula_metadata`] is called.
    pub formula_cached: bool,
}

/// The number format of a cell style ([`RowReader::number_format`]).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub struct NumberFormat<'a> {
    /// `numFmtId` (`0`, General, when the style names none). Ids below 164
    /// without a `code` are Excel's built-in formats (14–22, 27–36, 45–47
    /// and 50–58 show dates or times).
    pub id: u32,
    /// The format code from `<numFmts>` (such as `[$-411]ggge"年"m"月"d"日"`),
    /// or `None` for a built-in format.
    pub code: Option<&'a str>,
}

/// The shared strings table, kept in one buffer: one `String` per entry
/// costs about 50 bytes of overhead each.
pub(crate) struct SharedStrings {
    text: String,
    /// End of each entry in `text`; entry `i` starts where `i - 1` ends.
    ends: Vec<usize>,
    /// The table as separate strings, built only if a row needs the full
    /// reader.
    list: OnceLock<Vec<Text>>,
}

impl SharedStrings {
    /// Parse `xl/sharedStrings.xml`, within `limits` (same checks and
    /// errors as the other readers).
    fn from_xml(xml: &str, limits: &ReadLimits) -> Result<Self, String> {
        let mut text = String::new();
        let mut ends = Vec::new();
        xlsx_shared_strings_each(xml, |entry: Cow<'_, str>| {
            text.push_str(&entry);
            ends.push(text.len());
        });
        if ends.len() > limits.max_shared_strings {
            return Err(format!(
                "shared strings table is too large ({}; maximum is {})",
                ends.len(),
                limits.max_shared_strings
            ));
        }
        if text.len() > limits.max_shared_strings_bytes {
            return Err(format!(
                "shared strings table is too large ({} bytes; maximum is {} bytes)",
                text.len(),
                limits.max_shared_strings_bytes
            ));
        }
        text.shrink_to_fit();
        ends.shrink_to_fit();
        Ok(Self {
            text,
            ends,
            list: OnceLock::new(),
        })
    }

    /// A table of `strings`, without the separate copy `list` keeps.
    pub(crate) fn from_entries(strings: Vec<String>) -> Self {
        let mut text = String::with_capacity(strings.iter().map(String::len).sum());
        let mut ends = Vec::with_capacity(strings.len());
        for entry in strings {
            text.push_str(&entry);
            ends.push(text.len());
        }
        Self {
            text,
            ends,
            list: OnceLock::new(),
        }
    }

    pub(crate) fn len(&self) -> usize {
        self.ends.len()
    }

    /// Entry `index` (which must be in range).
    pub(crate) fn get(&self, index: usize) -> &str {
        let start = if index == 0 { 0 } else { self.ends[index - 1] };
        &self.text[start..self.ends[index]]
    }

    /// The table as separate strings, for the full reader.
    fn list(&self) -> &[Text] {
        self.list
            .get_or_init(|| (0..self.len()).map(|i| Text::from(self.get(i))).collect())
    }
}

impl From<Vec<String>> for SharedStrings {
    fn from(strings: Vec<String>) -> Self {
        let mut text = String::new();
        let mut ends = Vec::with_capacity(strings.len());
        for entry in &strings {
            text.push_str(entry);
            ends.push(text.len());
        }
        Self {
            text,
            ends,
            list: OnceLock::from(strings.into_iter().map(Text::from).collect::<Vec<_>>()),
        }
    }
}

/// Names of the worksheets of the `.xlsx`/`.xlsm` at `path`, in workbook
/// order, without reading any worksheet, however large. The default size
/// limits apply only to `xl/workbook.xml`.
///
/// Names that differ only in case (`Data` and `data`) are allowed here;
/// exact duplicates are an error.
pub fn sheet_names(path: impl AsRef<Path>) -> Result<Vec<String>, String> {
    sheet_names_from_reader(open_package(path.as_ref())?)
}

/// Open `path` (which need not be UTF-8) after checking that it is a ZIP
/// package; anything else gets the error naming what the file is.
fn open_package(path: &Path) -> Result<File, String> {
    let mut file = File::open(path).map_err(|e| format!("{}: {e}", path.display()))?;
    let mut head = Vec::with_capacity(4);
    (&mut file)
        .take(4)
        .read_to_end(&mut head)
        .map_err(|e| e.to_string())?;
    if !super::foreign::ZIP_MAGIC
        .iter()
        .any(|magic| head.starts_with(magic))
    {
        match path.to_str() {
            Some(text) => super::foreign::require_zip_package(&super::Source::path(text))?,
            None => {
                return Err(format!(
                    "{} is not an Office Open XML package (.xlsx/.xlsm)",
                    path.display()
                ));
            }
        }
    }
    file.rewind().map_err(|e| e.to_string())?;
    Ok(file)
}

/// The sheet `name` picks: the exact (case-sensitive) match, otherwise the
/// first one equal ignoring case.
fn pick_sheet<'a, T>(
    refs: &'a [(String, T, Option<String>, Option<String>)],
    name: &str,
) -> Option<&'a (String, T, Option<String>, Option<String>)> {
    refs.iter().find(|r| r.0 == name).or_else(|| {
        let folded = name.to_lowercase();
        refs.iter().find(|r| r.0.to_lowercase() == folded)
    })
}

/// [`sheet_names`] for a workbook held in memory or any other reader.
pub fn sheet_names_from_reader<R: Read + Seek>(reader: R) -> Result<Vec<String>, String> {
    sheet_names_within(reader, ReadLimits::default())
}

fn sheet_names_within<R: Read + Seek>(
    reader: R,
    limits: ReadLimits,
) -> Result<Vec<String>, String> {
    let options = ReadOptions {
        limits,
        ..ReadOptions::default()
    };
    let mut budget = ReadBudget::new(&options)?;
    budget.max_work_units = None;
    let mut archive = zip::ZipArchive::new(reader).map_err(|e| e.to_string())?;
    if is_xlsb(&archive) {
        validate_zip_listing(&mut archive, "xl/workbook.bin", &budget)?;
        let package = xlsb::rows::package(&mut archive, &budget)?;
        return Ok(package.sheets.into_iter().map(|(name, _)| name).collect());
    }
    validate_zip_listing(&mut archive, "xl/workbook.xml", &budget)?;
    let workbook = zip_read_text_with_budget(&mut archive, "xl/workbook.xml", &budget)?;
    validate_workbook_sheet_elements(&workbook)?;
    let refs = xlsx_workbook_sheets(&workbook);
    validate_workbook_sheets_with(&refs, false)?;
    Ok(refs.into_iter().map(|r| r.0).collect())
}

/// What [`RowReader`] needs before it streams a worksheet.
struct SheetPlan {
    zip_path: String,
    shared: SharedStrings,
    styles: XlsxStyles,
    date1904: bool,
    sheet_names: Vec<String>,
    binary: bool,
}

fn is_xlsb<R: Read + Seek>(archive: &zip::ZipArchive<R>) -> bool {
    zip_part_name(archive, "xl/workbook.xml").is_none()
        && zip_part_name(archive, "xl/workbook.bin").is_some()
}

fn xlsx_plan<R: Read + Seek>(
    archive: &mut zip::ZipArchive<R>,
    sheet: Option<&str>,
    budget: &ReadBudget,
) -> Result<SheetPlan, String> {
    let workbook = zip_read_text_with_budget(archive, "xl/workbook.xml", budget)?;
    validate_workbook_sheet_elements(&workbook)?;
    let refs = xlsx_workbook_sheets(&workbook);
    validate_workbook_sheets_with(&refs, false)?;
    let rels_xml = zip_read_text_with_budget(archive, "xl/_rels/workbook.xml.rels", budget)?;
    let rels = xlsx_worksheet_rels(&rels_xml)?;
    let other_sheets = super::xlsx_non_worksheet_sheet_rels(&rels_xml);
    let refs: Vec<_> = refs
        .into_iter()
        .filter(|(_, rid, ..)| rels.contains_key(rid) || !other_sheets.contains(rid))
        .collect();
    let chosen = match sheet {
        Some(name) => pick_sheet(&refs, name).ok_or_else(|| format!("unknown sheet: {name}"))?,
        None => refs
            .first()
            .ok_or_else(|| "Workbook has no sheets".to_string())?,
    };
    let target = rels
        .get(&chosen.1)
        .ok_or_else(|| format!("worksheet relationship is missing for {}", chosen.0))?;
    let zip_path = worksheet_part(archive, target)?;
    let shared = if zip_part_name(archive, "xl/sharedStrings.xml").is_some() {
        let xml = zip_read_text_with_budget(archive, "xl/sharedStrings.xml", budget)?;
        SharedStrings::from_xml(&xml, &budget.limits)?
    } else {
        SharedStrings::from(Vec::new())
    };
    let styles = match zip_part_name(archive, "xl/styles.xml") {
        Some(name) => xlsx_styles(&zip_read_text_with_budget(archive, &name, budget)?),
        None => XlsxStyles::default(),
    };
    Ok(SheetPlan {
        zip_path,
        shared,
        styles,
        date1904: xlsx_workbook_date1904(&workbook),
        sheet_names: refs.into_iter().map(|r| r.0).collect(),
        binary: false,
    })
}

fn xlsb_plan<R: Read + Seek>(
    archive: &mut zip::ZipArchive<R>,
    sheet: Option<&str>,
    budget: &ReadBudget,
) -> Result<SheetPlan, String> {
    let package = xlsb::rows::package(archive, budget)?;
    let refs: Vec<_> = package
        .sheets
        .into_iter()
        .map(|(name, target)| (name, target, None, None))
        .collect();
    let chosen = match sheet {
        Some(name) => pick_sheet(&refs, name).ok_or_else(|| format!("unknown sheet: {name}"))?,
        None => refs
            .first()
            .ok_or_else(|| "Workbook has no sheets".to_string())?,
    };
    let zip_path = worksheet_part(archive, &chosen.1)?;
    Ok(SheetPlan {
        zip_path,
        shared: xlsb::rows::shared_strings(archive, budget)?,
        styles: xlsb::rows::styles(archive, budget)?,
        date1904: package.date1904,
        sheet_names: refs.into_iter().map(|r| r.0).collect(),
        binary: true,
    })
}

fn worksheet_part<R: Read + Seek>(
    archive: &zip::ZipArchive<R>,
    target: &str,
) -> Result<String, String> {
    let wanted = resolve_xlsx_target(target)?;
    zip_part_name(archive, &wanted).ok_or_else(|| format!("worksheet part is missing: {wanted}"))
}

/// Cuts the worksheet stream into rows.
enum Cutter<S: BufRead> {
    Xml(RowScanner<RowInput<S>>),
    Binary(xlsb::rows::Framer<S>),
}

impl<S: BufRead> Cutter<S> {
    /// See [`RowScanner::next_row_into`].
    fn next_row_into(&mut self, buf: &mut Vec<u8>) -> Result<Option<bool>, String> {
        match self {
            Self::Xml(scanner) => scanner.next_row_into(buf),
            Self::Binary(framer) => Ok(framer.next_row_into(buf)?.then_some(false)),
        }
    }
}

pub(crate) enum RowEvent {
    Row(SheetRow),
    /// Undecoded rows in order, as the threads send them;
    /// [`RowReader::next_event`] decodes and hands them out one
    /// [`RowEvent::Row`] at a time.
    Rows(RawRows),
    Error(String),
    /// The worker panicked; the message is for an internal-error report.
    Internal(String),
    Done,
}

/// Iterator over the rows of one worksheet, opened by [`RowReader::open`].
///
/// ```no_run
/// use elixcee::reader::rows::{RowReader, RowReaderOptions};
/// let rows = RowReader::open("big.xlsx", None, RowReaderOptions::default()).unwrap();
/// for row in rows {
///     let row = row.unwrap();
///     println!("{}: {} cells", row.row, row.cells.len());
/// }
/// ```
pub struct RowReader {
    receiver: Option<Receiver<RowEvent>>,
    /// Rows received in a batch and not yet returned.
    pending: RawRows,
    shared: SharedStrings,
    max_columns: usize,
    /// [`CellMeta`] of the row last returned.
    meta: Vec<CellMeta>,
    collect_formula_metadata: bool,
    date1904: bool,
    sheet_names: Vec<String>,
    styles: XlsxStyles,
    /// Number of the previous row, for rows without an `r` attribute.
    previous_row: u32,
    max_rows: Option<usize>,
    rows_read: usize,
    limit_reached: bool,
    stop: Arc<AtomicBool>,
}

impl RowReader {
    /// Open `sheet` (default the first sheet) of the `.xlsx`/`.xlsm` at
    /// `path`, which need not be UTF-8. A sheet name picks the exact
    /// (case-sensitive) match, otherwise the first sheet equal to it ignoring
    /// case; sheets whose names differ only in case are allowed. The workbook, relationships and shared
    /// strings are read before this returns; rows are decoded as the
    /// iterator is advanced.
    pub fn open(
        path: impl AsRef<Path>,
        sheet: Option<&str>,
        options: RowReaderOptions,
    ) -> Result<Self, String> {
        options.validate()?;
        let file = open_package(path.as_ref())?;
        Self::open_reader(file, sheet, options)
    }

    /// [`Self::open`] for a workbook already in memory, such as one
    /// decrypted from a password-protected file.
    pub fn open_bytes(
        bytes: Vec<u8>,
        sheet: Option<&str>,
        options: RowReaderOptions,
    ) -> Result<Self, String> {
        Self::open_reader(Cursor::new(bytes), sheet, options)
    }

    /// [`Self::open`] for a workbook read from `reader` (moved to the worker
    /// thread that streams the worksheet).
    pub fn open_reader<R: Read + Seek + Send + 'static>(
        mut reader: R,
        sheet: Option<&str>,
        options: RowReaderOptions,
    ) -> Result<Self, String> {
        options.validate()?;
        let mut head = [0u8; 4];
        let start = reader.stream_position().map_err(|e| e.to_string())?;
        let read = reader.read(&mut head).map_err(|e| e.to_string())?;
        reader
            .seek(std::io::SeekFrom::Start(start))
            .map_err(|e| e.to_string())?;
        if !super::foreign::ZIP_MAGIC
            .iter()
            .any(|magic| head[..read].starts_with(magic))
        {
            return Err("workbook is not an Office Open XML package (.xlsx/.xlsm)".to_string());
        }
        let read_options = ReadOptions {
            cancellation: options.cancellation.clone(),
            limits: options.limits,
            ..ReadOptions::default()
        };
        let mut budget = ReadBudget::new(&read_options)?;
        // Every row is charged as it streams past; the work-unit budget is
        // for whole-file reads.
        budget.max_work_units = None;
        budget.check()?;
        let mut archive = zip::ZipArchive::new(reader).map_err(|e| e.to_string())?;
        validate_zip_archive_with_budget(&mut archive, &mut budget)?;
        let SheetPlan {
            zip_path,
            shared,
            styles,
            date1904,
            sheet_names,
            binary,
        } = if is_xlsb(&archive) {
            xlsb_plan(&mut archive, sheet, &budget)?
        } else {
            xlsx_plan(&mut archive, sheet, &budget)?
        };

        let stop = Arc::new(AtomicBool::new(false));
        let worker_stop = Arc::clone(&stop);
        let cancellation = options.cancellation.clone();
        let (max_row_bytes, max_columns) = (options.max_row_bytes, options.max_columns);
        let max_entry_bytes = read_options.limits.max_zip_entry_bytes;
        let shared_len = shared.len();
        let (tx, rx) = mpsc::sync_channel(2);
        std::thread::spawn(move || {
            // Where events go: the caller, or from the second batch on the
            // scanning threads, which pass them on. A sheet of one batch
            // is not worth another thread.
            let mut out = Output {
                senders: vec![tx],
                next: 0,
            };
            let mut batches = 0usize;
            let mut send = |out: &mut Output, rows: RawRows| {
                batches += 1;
                if batches == 2 && !binary {
                    let cores = std::thread::available_parallelism().map_or(1, |n| n.get());
                    if let Some(senders) =
                        spawn_scanners(&out.senders[0], shared_len, scanner_count(cores))
                    {
                        *out = Output { senders, next: 0 };
                    }
                }
                out.send(RowEvent::Rows(rows))
            };
            let result = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
                let stopped = || {
                    worker_stop.load(Ordering::Relaxed)
                        || cancellation
                            .as_ref()
                            .is_some_and(|flag| flag.load(Ordering::Relaxed))
                };
                let entry = archive.by_name(&zip_path).map_err(|e| e.to_string())?;
                let mut input = BufReader::with_capacity(STREAM_BUFFER_BYTES, entry);
                let mut scanner = if binary {
                    Cutter::Binary(xlsb::rows::Framer::new(input, max_row_bytes))
                } else {
                    // A UTF-16 or legacy-encoded worksheet (calamine #821) is
                    // decoded whole; UTF-8 ones, all but a handful, stream.
                    let head = input.fill_buf().map_err(|e| e.to_string())?;
                    let input = if super::xml_looks_utf16(head)
                        || super::xml_declared_encoding(head).is_some_and(|label| {
                            !label.eq_ignore_ascii_case("utf-8")
                                && !label.eq_ignore_ascii_case("utf8")
                        }) {
                        let mut bytes = Vec::new();
                        input
                            .take(max_entry_bytes)
                            .read_to_end(&mut bytes)
                            .map_err(|e| e.to_string())?;
                        RowInput::Decoded(Cursor::new(super::decode_xml_part(bytes)?.into_bytes()))
                    } else {
                        RowInput::Stream(input)
                    };
                    Cutter::Xml(RowScanner {
                        input,
                        max_row_bytes,
                    })
                };
                // Rows go to the caller in batches: one channel message per
                // row would wake both threads for every row.
                let empty = || RawRows {
                    binary,
                    ..RawRows::default()
                };
                let mut batch = empty();
                loop {
                    if stopped() {
                        return Err("READER_CANCELED: workbook stream was canceled".to_string());
                    }
                    let start = batch.xml.len();
                    let row = match scanner.next_row_into(&mut batch.xml) {
                        Ok(row) => row,
                        Err(error) => {
                            // Rows before the error still reach the caller.
                            if !batch.rows.is_empty() {
                                send(&mut out, batch);
                            }
                            return Err(error);
                        }
                    };
                    let Some(wrap) = row else {
                        if !batch.rows.is_empty() && !send(&mut out, batch) {
                            return Ok(false);
                        }
                        return Ok(true);
                    };
                    batch.rows.push((start, batch.xml.len(), wrap));
                    if batch.rows.len() >= BATCH_ROWS || batch.xml.len() >= BATCH_BYTES {
                        let full = std::mem::replace(&mut batch, empty());
                        if !send(&mut out, full) {
                            return Ok(false);
                        }
                    }
                }
            }));
            // Release the source file before reporting completion. On Windows
            // callers may replace the source immediately after observing EOF.
            drop(archive);
            let event = match result {
                Ok(Ok(true)) => RowEvent::Done,
                Ok(Ok(false)) => return,
                Ok(Err(error)) => RowEvent::Error(error),
                Err(payload) => internal_error(payload.as_ref()),
            };
            out.send(event);
        });
        Ok(Self {
            receiver: Some(rx),
            pending: RawRows::default(),
            shared,
            max_columns,
            meta: Vec::new(),
            collect_formula_metadata: false,
            date1904,
            sheet_names,
            styles,
            previous_row: 0,
            max_rows: options.max_rows,
            rows_read: 0,
            limit_reached: false,
            stop,
        })
    }

    /// [`CellMeta`] of each cell of the row last returned by the iterator,
    /// aligned with its `cells` (the default for an empty cell). When formula
    /// metadata is enabled it can include trailing cells with missing caches.
    /// Empty before the first row.
    pub fn row_meta(&self) -> &[CellMeta] {
        &self.meta
    }

    /// Collect formula and cached-value presence when reading subsequent rows.
    pub fn enable_formula_metadata(&mut self) {
        self.collect_formula_metadata = true;
    }

    /// Whether the workbook uses the 1904 date system (`date1904`): its date
    /// serials count days from 1904-01-01 instead of 1900-01-01.
    pub fn date1904(&self) -> bool {
        self.date1904
    }

    /// Names of all worksheets of the workbook, in workbook order.
    pub fn sheet_names(&self) -> &[String] {
        &self.sheet_names
    }

    /// The number format of cell style `style` ([`CellMeta::style`]), or
    /// `None` for an index past the workbook's cell formats.
    pub fn number_format(&self, style: u32) -> Option<NumberFormat<'_>> {
        let id = (*self.styles.cell_xfs.get(style as usize)?).unwrap_or(0);
        Some(NumberFormat {
            id,
            code: self.styles.number_formats.get(&id).map(String::as_str),
        })
    }

    /// Whether cell style `style` shows numbers as dates or times, by the
    /// rules `read_typed_values` uses (built-in date formats, and custom
    /// codes with date/time parts outside quotes and brackets).
    pub fn is_date_style(&self, style: u32) -> bool {
        self.number_format(style)
            .is_some_and(|format| format_id_is_date(format.id, &self.styles.number_formats))
    }

    /// Rows returned so far.
    pub fn rows_read(&self) -> usize {
        self.rows_read
    }

    /// Whether iteration ended at `max_rows` with more rows left.
    pub fn limit_reached(&self) -> bool {
        self.limit_reached
    }

    /// Stop reading; the iterator then ends.
    pub fn close(&mut self) {
        self.stop.store(true, Ordering::Relaxed);
        self.receiver = None;
        self.pending = RawRows::default();
    }

    /// The next event, waiting at most `timeout` (forever for `None`).
    /// Applies `max_rows`: a row past it ends the reader.
    pub(crate) fn next_event(
        &mut self,
        timeout: Option<Duration>,
    ) -> Result<Option<RowEvent>, RecvTimeoutError> {
        if self.pending.next == self.pending.rows.len() {
            let Some(receiver) = &self.receiver else {
                return Ok(None);
            };
            let event = match timeout {
                Some(timeout) => receiver.recv_timeout(timeout)?,
                None => receiver
                    .recv()
                    .map_err(|_| RecvTimeoutError::Disconnected)?,
            };
            match event {
                RowEvent::Rows(mut rows) => {
                    if rows.scanned.is_none() {
                        rows.scan(self.shared.len());
                    }
                    self.pending = rows;
                }
                other => {
                    self.close();
                    return Ok(Some(other));
                }
            }
        }
        // The worker never sends an empty batch.
        let index = self.pending.next;
        self.pending.next += 1;
        if self.max_rows.is_some_and(|max| self.rows_read >= max) {
            self.limit_reached = true;
            self.close();
            return Ok(None);
        }
        match self.pending.decode(
            index,
            &self.shared,
            self.max_columns,
            self.previous_row,
            self.collect_formula_metadata,
            &mut self.meta,
        ) {
            Ok(row) => {
                let (start, end, _) = self.pending.rows[index];
                if self.collect_formula_metadata
                    && !self.pending.binary
                    && let Err(error) = annotate_formulas(
                        &self.pending.bytes()[start..end],
                        &mut self.meta,
                        self.max_columns,
                    )
                {
                    self.close();
                    return Ok(Some(RowEvent::Error(error)));
                }
                self.previous_row = row.row;
                self.rows_read += 1;
                Ok(Some(RowEvent::Row(row)))
            }
            Err(error) => {
                self.close();
                Ok(Some(RowEvent::Error(error)))
            }
        }
    }
}

impl Iterator for RowReader {
    type Item = Result<SheetRow, String>;

    fn next(&mut self) -> Option<Self::Item> {
        match self.next_event(None) {
            Ok(Some(RowEvent::Row(row))) => Some(Ok(row)),
            Ok(Some(RowEvent::Error(error) | RowEvent::Internal(error))) => Some(Err(error)),
            Ok(Some(RowEvent::Done | RowEvent::Rows(_))) | Ok(None) => None,
            Err(_) => {
                self.close();
                Some(Err(
                    "elixcee internal error: stream worker stopped before the end of the worksheet; rows may be missing"
                        .to_string(),
                ))
            }
        }
    }
}

impl Drop for RowReader {
    fn drop(&mut self) {
        self.close();
    }
}

/// Splits a worksheet's XML into `<row>` elements.
/// A worksheet streamed from its ZIP entry, or held decoded in memory.
enum RowInput<S> {
    Stream(S),
    Decoded(Cursor<Vec<u8>>),
}

impl<S: BufRead> Read for RowInput<S> {
    fn read(&mut self, out: &mut [u8]) -> std::io::Result<usize> {
        match self {
            Self::Stream(input) => input.read(out),
            Self::Decoded(input) => input.read(out),
        }
    }
}

impl<S: BufRead> BufRead for RowInput<S> {
    fn fill_buf(&mut self) -> std::io::Result<&[u8]> {
        match self {
            Self::Stream(input) => input.fill_buf(),
            Self::Decoded(input) => input.fill_buf(),
        }
    }
    fn consume(&mut self, amount: usize) {
        match self {
            Self::Stream(input) => input.consume(amount),
            Self::Decoded(input) => input.consume(amount),
        }
    }
}

struct RowScanner<R: BufRead> {
    input: R,
    max_row_bytes: usize,
}

impl<R: BufRead> RowScanner<R> {
    /// Append the next `<row>` element to `buf`, reading tokens (text up to
    /// and including the next `>`) straight into it. Returns whether the row
    /// has content (it must be wrapped in `<sheetData>` to be parsed by the
    /// full reader), or `None` at the end of the worksheet.
    fn next_row_into(&mut self, buf: &mut Vec<u8>) -> Result<Option<bool>, String> {
        let row_start = buf.len();
        let result = self.read_row(buf, row_start);
        if !matches!(result, Ok(Some(_))) {
            buf.truncate(row_start);
        }
        result
    }

    /// Append the input up to and including the next `>` (or its end) to
    /// `buf`; `false` at the end of the input. `read_until`, with a faster
    /// search.
    fn read_token(&mut self, buf: &mut Vec<u8>) -> Result<bool, String> {
        let mut any = false;
        loop {
            let available = match self.input.fill_buf() {
                Ok(available) => available,
                Err(e) if e.kind() == std::io::ErrorKind::Interrupted => continue,
                Err(e) => return Err(e.to_string()),
            };
            if available.is_empty() {
                return Ok(any);
            }
            any = true;
            let end = memchr::memchr(b'>', available);
            let used = end.map_or(available.len(), |at| at + 1);
            buf.extend_from_slice(&available[..used]);
            self.input.consume(used);
            if end.is_some() {
                return Ok(true);
            }
        }
    }

    fn read_row(
        &mut self,
        row_buf: &mut Vec<u8>,
        row_start: usize,
    ) -> Result<Option<bool>, String> {
        let mut in_row = false;
        loop {
            let start = row_buf.len();
            if !self.read_token(row_buf)? {
                if in_row {
                    return Err("worksheet row is unterminated".to_string());
                }
                return Ok(None);
            }
            if !in_row {
                let token = &row_buf[start..];
                let skip = token.len() - token.trim_ascii_start().len();
                let trimmed = &token[skip..];
                if is_row_open(trimmed) {
                    in_row = true;
                    let self_close = trimmed.ends_with(b"/>");
                    row_buf.drain(row_start..start + skip);
                    check_row_bytes(row_buf.len() - row_start, self.max_row_bytes)?;
                    if self_close {
                        return Ok(Some(false));
                    }
                } else {
                    row_buf.truncate(row_start);
                }
            } else {
                check_row_bytes(row_buf.len() - row_start, self.max_row_bytes)?;
                if is_row_close(&row_buf[start..]) {
                    return Ok(Some(true));
                }
            }
        }
    }
}

fn check_row_bytes(len: usize, max_row_bytes: usize) -> Result<(), String> {
    if len > max_row_bytes {
        return Err(format!(
            "worksheet row exceeds the streaming limit of {max_row_bytes} bytes"
        ));
    }
    Ok(())
}

/// [`check_row_bytes`] for a row built token by token (tests of the limit).
#[cfg(test)]
pub(crate) fn append_row_token(
    row_buf: &mut Vec<u8>,
    token: &[u8],
    max_row_bytes: usize,
) -> Result<(), String> {
    check_row_bytes(row_buf.len().saturating_add(token.len()), max_row_bytes)?;
    row_buf.extend_from_slice(token);
    Ok(())
}

/// `name` without a namespace prefix (`x:row` is `row`): SpreadsheetML
/// written by the Open XML SDK often binds the main namespace to `x`.
fn local_name(name: &[u8]) -> &[u8] {
    match name.iter().position(|&b| b == b':') {
        Some(colon) => &name[colon + 1..],
        None => name,
    }
}

/// Whether `token` (trimmed, starting with `<`) opens a `<row>` element.
fn is_row_open(token: &[u8]) -> bool {
    let Some(rest) = token.strip_prefix(b"<") else {
        return false;
    };
    let end = rest
        .iter()
        .position(|b| b.is_ascii_whitespace() || *b == b'>' || *b == b'/')
        .unwrap_or(rest.len());
    end < rest.len() && local_name(&rest[..end]) == b"row"
}

fn is_row_close(token: &[u8]) -> bool {
    // `row` or whitespace precedes the `>` of a closing tag; most tokens end
    // otherwise.
    if let [.., last, b'>'] = token
        && *last != b'w'
        && !last.is_ascii_whitespace()
    {
        return false;
    }
    let token = token.trim_ascii_start();
    let Some(name) = token.strip_prefix(b"</") else {
        return false;
    };
    let end = name
        .iter()
        .position(|b| b.is_ascii_whitespace() || *b == b'>')
        .unwrap_or(name.len());
    if local_name(&name[..end]) != b"row" {
        return false;
    }
    let rest = &name[end..];
    rest.iter().all(|b| b.is_ascii_whitespace() || *b == b'>') && rest.contains(&b'>')
}

/// Decode one `<row>` element (`row_buf` starts at `<row`) as a batch of one.
#[cfg(test)]
pub(crate) fn parse_row(
    row_buf: &[u8],
    shared: &SharedStrings,
    max_columns: usize,
    wrap_in_sheet_data: bool,
    previous_row: u32,
    meta: &mut Vec<CellMeta>,
) -> Result<SheetRow, String> {
    let mut batch = RawRows {
        xml: row_buf.to_vec(),
        rows: vec![(0, row_buf.len(), wrap_in_sheet_data)],
        ..RawRows::default()
    };
    batch.scan(shared.len());
    batch.decode(0, shared, max_columns, previous_row, false, meta)
}

pub(crate) fn check_columns(max_col: u32, max_columns: usize) -> Result<(), String> {
    if max_col as usize > max_columns {
        return Err(format!(
            "worksheet row exceeds the streaming limit of {max_columns} columns"
        ));
    }
    Ok(())
}

/// Track formulas even when the cached value is absent and no cell was emitted.
fn annotate_formulas(
    xml: &[u8],
    meta: &mut Vec<CellMeta>,
    max_columns: usize,
) -> Result<(), String> {
    let xml = std::str::from_utf8(xml).map_err(|_| "worksheet row is not valid UTF-8")?;
    // Most worksheet rows contain values only. Avoid a second XML parse when
    // no unprefixed or namespace-prefixed formula element can be present.
    if !xml.contains("<f") && !xml.contains(":f") {
        return Ok(());
    }
    let mut iter = XmlIter::new(xml);
    let mut column = 0u32;
    let mut in_cell = false;
    let mut in_value = false;
    let mut is_formula = false;
    let mut is_text = false;
    let mut has_value = false;
    while let Some(event) = iter.next_ev() {
        match &event {
            Ev::Open(tag, attrs) if tag.split(':').next_back() == Some("c") => {
                column = attr_get(attrs, "r")
                    .and_then(parse_cell_ref)
                    .map_or_else(|| column.saturating_add(1), |(_, col)| col);
                check_columns(column, max_columns)?;
                in_cell = true;
                in_value = false;
                is_formula = false;
                has_value = false;
                is_text = attr_get(attrs, "t") == Some("str");
            }
            Ev::SelfClose(tag, attrs) if tag.split(':').next_back() == Some("c") => {
                column = attr_get(attrs, "r")
                    .and_then(parse_cell_ref)
                    .map_or_else(|| column.saturating_add(1), |(_, col)| col);
                check_columns(column, max_columns)?;
                in_cell = false;
            }
            Ev::Open(tag, _) | Ev::SelfClose(tag, _) if in_cell => {
                match tag.split(':').next_back() {
                    Some("f") => is_formula = true,
                    Some("v") => {
                        has_value = is_text;
                        in_value = matches!(event, Ev::Open(..));
                    }
                    _ => {}
                }
            }
            Ev::Text(text) if in_value && !text.trim().is_empty() => has_value = true,
            Ev::Close(tag) if tag.split(':').next_back() == Some("v") => in_value = false,
            Ev::Close(tag) if tag.split(':').next_back() == Some("c") => {
                if is_formula && column > 0 {
                    meta.resize(meta.len().max(column as usize), CellMeta::default());
                    meta[column as usize - 1].formula = true;
                    meta[column as usize - 1].formula_cached = has_value;
                }
                in_cell = false;
            }
            _ => {}
        }
        iter.recycle_attributes(event);
    }
    Ok(())
}

/// Decode a row with the full reader, for every row the byte scanner does
/// not take. `t="d"` cells are skipped here, as by the other readers, and
/// only classic error codes get [`CellMeta::error`].
fn parse_row_full(
    xml: &str,
    shared: &[Text],
    max_columns: usize,
    wrap_in_sheet_data: bool,
    previous_row: u32,
    meta: &mut Vec<CellMeta>,
) -> Result<SheetRow, String> {
    validate_shared_string_refs(xml, shared)?;
    let parse = |xml: &str| {
        if wrap_in_sheet_data {
            xlsx_sheet_cells(
                &format!("<worksheet><sheetData>{xml}</sheetData></worksheet>"),
                shared,
                &[],
            )
        } else {
            xlsx_sheet_cells(xml, shared, &[])
        }
    };
    let mut parsed = parse(xml);
    let number = match parsed.first_row {
        Some(number) => number,
        None => {
            // `r` is optional; give the row its position and parse again so
            // its cells land on it.
            let number = previous_row.saturating_add(1);
            let rest = xml.trim_start().strip_prefix("<row").unwrap_or(xml);
            parsed = parse(&format!("<row r=\"{number}\"{rest}"));
            number
        }
    };
    let max_col = parsed.cells.keys().map(|(_, col)| *col).max().unwrap_or(0);
    check_columns(max_col, max_columns)?;
    let mut cells = vec![None; max_col as usize];
    meta.clear();
    meta.resize(max_col as usize, CellMeta::default());
    for ((row, col), cell) in parsed.cells {
        if col > 0 {
            let slot = (col - 1) as usize;
            meta[slot].error = matches!(cell, SheetCell::Error(_));
            cells[slot] = Some(cell);
            if let Some(style) = parsed.raw_style_indices.get(&(row, col)) {
                meta[slot].style = *style;
            }
        }
    }
    Ok(SheetRow { row: number, cells })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn formula_metadata_keeps_missing_and_shared_caches() {
        let xml = br#"<row r="3"><c r="A3"><f>1+1</f><v>2</v></c><c r="B3"><f t="shared" si="1"/></c><c r="C3" t="str"><f>\"\"</f><v></v></c><c r="D3"/><c><f>1</f><v>4</v></c></row>"#;
        let mut meta = Vec::new();
        annotate_formulas(xml, &mut meta, 5).unwrap();
        assert!(meta[0].formula && meta[0].formula_cached);
        assert!(meta[1].formula && !meta[1].formula_cached);
        assert!(meta[2].formula && meta[2].formula_cached);
        assert!(!meta[3].formula);
        assert!(meta[4].formula && meta[4].formula_cached);
        assert!(annotate_formulas(xml, &mut Vec::new(), 4).is_err());
    }

    fn pr(
        buf: &[u8],
        shared: &[Text],
        max_columns: usize,
        wrap: bool,
        previous_row: u32,
    ) -> Result<SheetRow, String> {
        let shared = SharedStrings::from(shared.iter().map(String::from).collect::<Vec<_>>());
        parse_row(
            buf,
            &shared,
            max_columns,
            wrap,
            previous_row,
            &mut Vec::new(),
        )
    }

    fn full(
        xml: &str,
        shared: &[Text],
        max_columns: usize,
        wrap: bool,
        previous_row: u32,
    ) -> Result<SheetRow, String> {
        parse_row_full(
            xml,
            shared,
            max_columns,
            wrap,
            previous_row,
            &mut Vec::new(),
        )
    }

    /// Whether the byte scanner takes the row.
    fn scanned(xml: &str, shared_len: usize) -> bool {
        scan_rows(xml, [(0, xml.len())].into_iter(), shared_len).rows[0].is_some()
    }

    fn row(xml: &str, shared: &[Text]) -> SheetRow {
        pr(xml.as_bytes(), shared, usize::MAX, true, 0).unwrap()
    }

    #[test]
    fn rows_keep_positions_and_shared_strings() {
        let parsed = row(
            r#"<row r="7"><c r="B7" t="s"><v>0</v></c><c r="D7"><v>42</v></c></row>"#,
            &["shared".into()],
        );
        assert_eq!(parsed.row, 7);
        assert_eq!(
            parsed.cells,
            vec![
                None,
                Some(SheetCell::Str("shared".into())),
                None,
                Some(SheetCell::Integer(42)),
            ]
        );
    }

    #[test]
    fn rows_without_references_follow_the_previous_row() {
        let parsed = pr(
            br#"<row><c><v>1</v></c><c t="inlineStr"><is><t>x</t></is></c></row>"#,
            &[],
            usize::MAX,
            true,
            4,
        )
        .unwrap();
        assert_eq!(parsed.row, 5);
        assert_eq!(
            parsed.cells,
            vec![
                Some(SheetCell::Integer(1)),
                Some(SheetCell::Str("x".into()))
            ]
        );
        let empty = pr(b"<row/>", &[], usize::MAX, false, 9).unwrap();
        assert_eq!((empty.row, empty.cells.len()), (10, 0));
    }

    #[test]
    fn empty_and_spaced_rows() {
        assert_eq!(
            pr(br#"<row r="9"/>"#, &[], usize::MAX, false, 0).unwrap(),
            SheetRow {
                row: 9,
                cells: vec![]
            }
        );
        let parsed = row(r#"<row r="2"><c r="A2"><v>7</v></c></row >"#, &[]);
        assert_eq!(parsed.cells, vec![Some(SheetCell::Integer(7))]);
    }

    /// Rows the byte scanner takes decode exactly as the full reader
    /// decodes them; rows it doesn't take still decode (by the full reader).
    #[test]
    fn scanned_rows_match_the_full_reader() {
        let shared: Vec<Text> = vec!["one".into(), "two & three".into()];
        let plain = [
            r#"<row r="3"><c r="A3"><v>1</v></c><c r="C3" t="s"><v>1</v></c></row>"#,
            r#"<row r="3" spans="1:4" s="2" customFormat="1"><c r="B3" s="1"><v>1.5</v></c><c r="D3" t="b"><v>0</v></c></row>"#,
            r#"<row r="3"><c r="A3" t="inlineStr"><is><t>x &amp; y</t></is></c><c r="B3" t="str"><f>A1</f><v>text</v></c></row>"#,
            r#"<row r="3"><c r="A3" t="e"><v>#N/A</v></c><c r="B3"><v>-0</v></c><c r="C3"><v>1E+300</v></c></row>"#,
            r#"<row r="3"><c r="B3"><v>1</v></c><c r="A3"><v>2</v></c><c r="B3"><v>3</v></c></row>"#,
            r#"<row r="3"><c r="A3" t="s"><v> 0 </v></c><c r="B3"/><c r="C3"><f>1+1</f></c></row>"#,
            r#"<row r="3"><c r="A3" t="inlineStr"><is><t xml:space="preserve"> pad </t></is></c></row>"#,
            r#"<row r="3"/>"#,
            r#"  <row r="3" ></row>  "#,
            r#"<row r="3"><c r="A3" t="str"><f>1</f><v> padded </v></c><c r="B3"><v>abc</v></c><c r="C3" t="n"><v> x_x0041_ </v></c><c r="D3"><v> 7 </v></c></row>"#,
            r#"<row r="3"><c r="A3" t="e"><v>#SPILL!</v></c><c r="B3" t="e"><v>#DIV/0!</v></c></row>"#,
        ];
        for xml in plain {
            assert!(scanned(xml, shared.len()), "not scanned: {xml}");
            let wrap = !xml.trim_end().ends_with("/>");
            assert_eq!(
                pr(xml.trim_start().as_bytes(), &shared, 100, wrap, 2),
                full(xml.trim_start(), &shared, 100, wrap, 2),
                "{xml}"
            );
        }
        let unusual = [
            r#"<row><c r="A3"><v>1</v></c></row>"#,
            r#"<row r="3"><c><v>1</v></c></row>"#,
            r#"<row r="3"><c r="A4"><v>1</v></c></row>"#,
            r#"<row r="+3"><c r="A3"><v>1</v></c></row>"#,
            r#"<row r="3"><c r="A3" t="inlineStr"><is><r><t>a</t></r><r><t>b</t></r></is></c></row>"#,
            r#"<row r="3"><x:c r="A3"><x:v>1</x:v></x:c></row>"#,
            r#"<row r="3"><c r="A3"><v><![CDATA[1]]></v></c></row>"#,
        ];
        for xml in unusual {
            assert!(!scanned(xml, shared.len()), "scanned: {xml}");
            assert_eq!(
                pr(xml.as_bytes(), &shared, 100, true, 2),
                full(xml, &shared, 100, true, 2),
                "{xml}"
            );
        }
        // An out-of-range shared string is the full reader's error.
        let bad = r#"<row r="3"><c r="A3" t="s"><v>2</v></c></row>"#;
        assert!(!scanned(bad, shared.len()));
        assert!(pr(bad.as_bytes(), &shared, 100, true, 2).is_err());
        // The column limit applies to scanned rows too.
        let wide = r#"<row r="3"><c r="E3"><v>1</v></c></row>"#;
        assert!(scanned(wide, shared.len()));
        assert!(
            pr(wide.as_bytes(), &shared, 4, true, 2)
                .unwrap_err()
                .contains("4 columns")
        );
    }

    #[test]
    fn row_limits_are_enforced() {
        let mut buf = Vec::new();
        assert!(append_row_token(&mut buf, &[b'x'; 10], 16).is_ok());
        assert!(append_row_token(&mut buf, &[b'x'; 7], 16).is_err());
        let error = pr(
            br#"<row r="1"><c r="C1"><v>1</v></c></row>"#,
            &[],
            2,
            true,
            0,
        )
        .unwrap_err();
        assert!(error.contains("2 columns"), "{error}");
        assert!(pr(b"<row r=\"1\">\xff</row>", &[], 2, true, 0).is_err());
    }

    /// An `.xlsx` in memory with one sheet of the given rows.
    fn package(rows: &[u8]) -> Vec<u8> {
        use std::io::Write;
        let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
        let options = zip::write::SimpleFileOptions::default();
        let mut part = |name: &str, pieces: &[&[u8]]| {
            zip.start_file(name, options).unwrap();
            for piece in pieces {
                zip.write_all(piece).unwrap();
            }
        };
        part(
            "[Content_Types].xml",
            &[br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>"#],
        );
        part(
            "xl/workbook.xml",
            &[br#"<workbook xmlns:r="r"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#],
        );
        part(
            "xl/_rels/workbook.xml.rels",
            &[br#"<Relationships><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#],
        );
        part(
            "xl/worksheets/sheet1.xml",
            &[b"<worksheet><sheetData>", rows, b"</sheetData></worksheet>"],
        );
        zip.finish().unwrap().into_inner()
    }

    #[test]
    fn scanner_count_leaves_small_machines_alone() {
        assert_eq!([1, 2, 3, 4, 16].map(scanner_count), [0, 1, 1, 2, 2]);
    }

    /// Both scanners, whatever this machine's core count: uneven batches come
    /// out in the order sent, the final event last, and dropping the receiver
    /// ends the sending side.
    #[test]
    fn two_scanners_keep_the_order() {
        let batch = |n: usize| {
            let mut rows = RawRows::default();
            for _ in 0..1 + (n * 37) % 90 {
                let start = rows.xml.len();
                rows.xml
                    .extend_from_slice(format!("<row><c><v>{n}</v></c></row>").as_bytes());
                rows.rows.push((start, rows.xml.len(), true));
            }
            rows
        };
        let (tx, rx) = mpsc::sync_channel(2);
        let senders = spawn_scanners(&tx, 0, 2).unwrap();
        drop(tx);
        let sender = std::thread::spawn(move || {
            let mut out = Output { senders, next: 0 };
            for n in 0..201 {
                assert!(out.send(RowEvent::Rows(batch(n))));
            }
            out.send(RowEvent::Done);
        });
        for n in 0..201 {
            let Ok(RowEvent::Rows(rows)) = rx.recv() else {
                panic!("batch {n} is missing");
            };
            assert_eq!(rows.rows.len(), 1 + (n * 37) % 90);
            assert!(
                rows.bytes()
                    .starts_with(format!("<row><c><v>{n}<").as_bytes())
            );
        }
        assert!(matches!(rx.recv(), Ok(RowEvent::Done)));
        assert!(rx.recv().is_err());
        sender.join().unwrap();

        let (tx, rx) = mpsc::sync_channel(2);
        let mut out = Output {
            senders: spawn_scanners(&tx, 0, 2).unwrap(),
            next: 0,
        };
        drop((tx, rx));
        assert!((0..100).any(|n| !out.send(RowEvent::Rows(batch(n)))));
    }

    #[test]
    fn sheet_names_are_listed_beside_a_sheet_over_the_size_limit() {
        let rows = b"<row r=\"1\"><c><v>1</v></c></row>".repeat(100);
        let bytes = package(&rows);
        let limits = |max| ReadLimits {
            max_zip_entry_bytes: max,
            max_zip_total_bytes: max,
            ..ReadLimits::default()
        };
        let names = |max| sheet_names_within(Cursor::new(bytes.clone()), limits(max));
        assert_eq!(names(1024).unwrap(), ["S"]);
        // The part that is read is still held to the limit.
        assert!(names(16).unwrap_err().contains("xl/workbook.xml"));
    }

    /// Many batches: the first is scanned by the caller, the rest on the
    /// scanning thread, with rows for the full reader in between.
    #[test]
    fn batches_scanned_on_the_way_match_rows_decoded_one_by_one() {
        let mut xml = Vec::new();
        let mut expected = Vec::new();
        for n in 1..=3000u32 {
            let row = match n % 5 {
                0 => format!("<row><c><v>{n}</v></c></row>"),
                1 => format!(
                    r#"<row r="{n}"><c r="A{n}" s="0" t="inlineStr"><is><t>a &amp; {n}</t></is></c><c r="C{n}"><v>1.5</v></c></row>"#
                ),
                2 => format!(r#"<row r="{n}"/>"#),
                3 => format!(r#"<row r="{n}"><c t='str' r='B{n}'><f>A1</f><v>v{n}</v></c></row>"#),
                _ => format!(
                    r#"<row r="{n}"><c r="A{n}" t="e"><v>#N/A</v></c><c r="B{n}" t="d"><v>2026-12-26</v></c></row>"#
                ),
            };
            let mut meta = Vec::new();
            let decoded = parse_row(
                row.as_bytes(),
                &SharedStrings::from(Vec::new()),
                10,
                !row.ends_with("/>"),
                n - 1,
                &mut meta,
            )
            .unwrap();
            expected.push((decoded, meta));
            xml.extend_from_slice(row.as_bytes());
        }
        let open = |rows: &[u8]| {
            RowReader::open_bytes(package(rows), None, RowReaderOptions::default()).unwrap()
        };
        let mut reader = open(&xml);
        for (row, meta) in &expected {
            assert_eq!(&reader.next().unwrap().unwrap(), row);
            assert_eq!(reader.row_meta(), meta);
        }
        assert!(reader.next().is_none());

        // An error in a late row comes after every row before it.
        let good = xml.len();
        xml.extend_from_slice(b"<row r=\"3001\"><c r=\"A3001\" t=\"str\"><v>\xff</v></c></row>");
        let results: Vec<_> = open(&xml).collect();
        assert_eq!(results.len(), 3001);
        assert!(results[..3000].iter().all(Result::is_ok));
        assert!(results[3000].as_ref().unwrap_err().contains("UTF-8"));
        xml.truncate(good);
        xml.extend_from_slice(b"<row r=\"3001\"><c>");
        let results: Vec<_> = open(&xml).collect();
        assert_eq!(results.len(), 3001);
        assert!(results[3000].as_ref().unwrap_err().contains("unterminated"));

        // Dropping a reader part way through stops its threads.
        let mut reader = open(&xml);
        for _ in 0..500 {
            reader.next().unwrap().unwrap();
        }
        drop(reader);
    }

    #[test]
    fn scanner_splits_a_worksheet_into_rows() {
        let xml = br#"<worksheet><sheetData><row r="1"><c r="A1"><v>1</v></c></row>
<row><c><v>2</v></c></row><row r="5"/></sheetData></worksheet>"#;
        let mut scanner = RowScanner {
            input: &xml[..],
            max_row_bytes: 1024,
        };
        let mut buf = b"kept".to_vec();
        let mut numbers = Vec::new();
        let mut previous_row = 0;
        loop {
            let start = buf.len();
            let Some(wrap) = scanner.next_row_into(&mut buf).unwrap() else {
                break;
            };
            let row = pr(&buf[start..], &[], 10, wrap, previous_row).unwrap();
            previous_row = row.row;
            numbers.push((row.row, row.cells.len()));
        }
        assert_eq!(numbers, vec![(1, 1), (2, 1), (5, 0)]);
        assert!(buf.starts_with(b"kept<row r=\"1\">"));
        assert!(buf.ends_with(b"<row r=\"5\"/>"));
        let mut unterminated = RowScanner {
            input: &b"<sheetData><row r=\"1\"><c r=\"A1\">"[..],
            max_row_bytes: 1024,
        };
        let mut buf = b"kept".to_vec();
        assert!(unterminated.next_row_into(&mut buf).is_err());
        assert_eq!(buf, b"kept");
    }
}
