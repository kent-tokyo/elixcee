//! Forward-only row reader: one worksheet of an `.xlsx`/`.xlsm`, one row at a
//! time, in memory bounded by the longest row rather than by the sheet.
//!
//! A worker thread owns the ZIP entry, inflates it and cuts it into `<row>`
//! elements, which reach the caller in batches (at most two batches of up to
//! 128 rows in flight); each row is decoded on the caller's thread as the
//! iterator advances. A sheet of any length streams in constant memory (the shared
//! strings table is still read whole, as every row may refer to any entry).
//! Python's `elixcee.open_stream` is built on this reader.

use std::collections::VecDeque;
use std::fs::File;
use std::io::{BufRead, BufReader};
use std::sync::{
    Arc,
    atomic::{AtomicBool, Ordering},
    mpsc::{self, Receiver, RecvTimeoutError},
};
use std::time::Duration;

use super::fast_values::{FastCell, scan_row};
use super::{
    ReadBudget, ReadLimits, ReadOptions, SheetCell, resolve_xlsx_target,
    validate_shared_string_refs, validate_shared_strings_within, validate_workbook_sheet_elements,
    validate_workbook_sheets, validate_zip_archive_with_budget, xlsx_shared_strings,
    xlsx_sheet_cells, xlsx_workbook_sheets, xlsx_worksheet_rels, zip_part_name,
    zip_read_text_with_budget,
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
/// They are decoded on the caller's thread, so the cell strings are
/// allocated and freed on one thread (cross-thread frees contend on the
/// allocator's locks).
#[derive(Default)]
pub(crate) struct RawRows {
    xml: Vec<u8>,
    /// `(start, end, wrap_in_sheet_data)` of each row in `xml`.
    rows: VecDeque<(usize, usize, bool)>,
}

pub(crate) enum RowEvent {
    Row(SheetRow),
    /// Undecoded rows in order, as the worker sends them;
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
    shared: Arc<[String]>,
    max_columns: usize,
    /// Number of the previous row, for rows without an `r` attribute.
    previous_row: u32,
    max_rows: Option<usize>,
    rows_read: usize,
    limit_reached: bool,
    stop: Arc<AtomicBool>,
}

impl RowReader {
    /// Open `sheet` (matched case-insensitively; default the first sheet) of
    /// the `.xlsx`/`.xlsm` at `path`. The workbook, relationships and shared
    /// strings are read before this returns; rows are decoded as the
    /// iterator is advanced.
    pub fn open(
        path: &str,
        sheet: Option<&str>,
        options: RowReaderOptions,
    ) -> Result<Self, String> {
        options.validate()?;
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
        super::foreign::require_zip_package(path)?;
        let file = File::open(path).map_err(|e| e.to_string())?;
        let mut archive = zip::ZipArchive::new(file).map_err(|e| e.to_string())?;
        validate_zip_archive_with_budget(&mut archive, &mut budget)?;
        let workbook = zip_read_text_with_budget(&mut archive, "xl/workbook.xml", &budget)?;
        validate_workbook_sheet_elements(&workbook)?;
        let refs = xlsx_workbook_sheets(&workbook);
        validate_workbook_sheets(&refs)?;
        let rels_xml =
            zip_read_text_with_budget(&mut archive, "xl/_rels/workbook.xml.rels", &budget)?;
        let rels = xlsx_worksheet_rels(&rels_xml)?;
        let chosen = match sheet {
            Some(name) => refs
                .iter()
                .find(|r| r.0.eq_ignore_ascii_case(name))
                .ok_or_else(|| format!("unknown sheet: {name}"))?,
            None => refs
                .first()
                .ok_or_else(|| "Workbook has no sheets".to_string())?,
        };
        let target = rels
            .get(&chosen.1)
            .ok_or_else(|| format!("worksheet relationship is missing for {}", chosen.0))?;
        let wanted = resolve_xlsx_target(target)?;
        let zip_path = zip_part_name(&archive, &wanted)
            .ok_or_else(|| format!("worksheet part is missing: {wanted}"))?;
        let shared: Arc<[String]> = if zip_part_name(&archive, "xl/sharedStrings.xml").is_some() {
            let xml = zip_read_text_with_budget(&mut archive, "xl/sharedStrings.xml", &budget)?;
            let strings = xlsx_shared_strings(&xml);
            validate_shared_strings_within(&strings, &budget.limits)?;
            strings.into()
        } else {
            Arc::from(Vec::new())
        };

        let stop = Arc::new(AtomicBool::new(false));
        let worker_stop = Arc::clone(&stop);
        let cancellation = options.cancellation.clone();
        let (max_row_bytes, max_columns) = (options.max_row_bytes, options.max_columns);
        let (tx, rx) = mpsc::sync_channel(2);
        std::thread::spawn(move || {
            let worker_tx = tx.clone();
            let result = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
                let stopped = || {
                    worker_stop.load(Ordering::Relaxed)
                        || cancellation
                            .as_ref()
                            .is_some_and(|flag| flag.load(Ordering::Relaxed))
                };
                let entry = archive.by_name(&zip_path).map_err(|e| e.to_string())?;
                let mut scanner = RowScanner {
                    input: BufReader::with_capacity(STREAM_BUFFER_BYTES, entry),
                    max_row_bytes,
                };
                // Rows go to the caller in batches: one channel message per
                // row would wake both threads for every row.
                let mut batch = RawRows::default();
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
                                let _ = worker_tx.send(RowEvent::Rows(batch));
                            }
                            return Err(error);
                        }
                    };
                    let Some(wrap) = row else {
                        if !batch.rows.is_empty() && worker_tx.send(RowEvent::Rows(batch)).is_err()
                        {
                            return Ok(false);
                        }
                        return Ok(true);
                    };
                    batch.rows.push_back((start, batch.xml.len(), wrap));
                    if batch.rows.len() >= BATCH_ROWS || batch.xml.len() >= BATCH_BYTES {
                        let full = std::mem::take(&mut batch);
                        if worker_tx.send(RowEvent::Rows(full)).is_err() {
                            return Ok(false);
                        }
                    }
                }
            }));
            let event = match result {
                Ok(Ok(true)) => RowEvent::Done,
                Ok(Ok(false)) => return,
                Ok(Err(error)) => RowEvent::Error(error),
                Err(payload) => RowEvent::Internal(format!(
                    "elixcee internal error while streaming worksheet rows: {}",
                    crate::panic_payload_message(payload.as_ref())
                )),
            };
            let _ = tx.send(event);
        });
        Ok(Self {
            receiver: Some(rx),
            pending: RawRows::default(),
            shared,
            max_columns,
            previous_row: 0,
            max_rows: options.max_rows,
            rows_read: 0,
            limit_reached: false,
            stop,
        })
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
        if self.pending.rows.is_empty() {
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
                RowEvent::Rows(rows) => self.pending = rows,
                other => {
                    self.close();
                    return Ok(Some(other));
                }
            }
        }
        let Some((start, end, wrap)) = self.pending.rows.pop_front() else {
            // The worker never sends an empty batch.
            return self.next_event(timeout);
        };
        if self.max_rows.is_some_and(|max| self.rows_read >= max) {
            self.limit_reached = true;
            self.close();
            return Ok(None);
        }
        match parse_row(
            &self.pending.xml[start..end],
            &self.shared,
            self.max_columns,
            wrap,
            self.previous_row,
        ) {
            Ok(row) => {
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

    fn read_row(
        &mut self,
        row_buf: &mut Vec<u8>,
        row_start: usize,
    ) -> Result<Option<bool>, String> {
        let mut in_row = false;
        loop {
            let start = row_buf.len();
            if self
                .input
                .read_until(b'>', row_buf)
                .map_err(|e| e.to_string())?
                == 0
            {
                if in_row {
                    return Err("worksheet row is unterminated".to_string());
                }
                return Ok(None);
            }
            if !in_row {
                let token = &row_buf[start..];
                let skip = token.len() - token.trim_ascii_start().len();
                let trimmed = &token[skip..];
                if trimmed.starts_with(b"<row")
                    && trimmed
                        .get(4)
                        .is_some_and(|b| b.is_ascii_whitespace() || *b == b'>' || *b == b'/')
                {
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

fn is_row_close(token: &[u8]) -> bool {
    let token = token.trim_ascii_start();
    let Some(rest) = token.strip_prefix(b"</row") else {
        return false;
    };
    rest.iter().all(|b| b.is_ascii_whitespace() || *b == b'>') && rest.contains(&b'>')
}

/// Decode one `<row>` element (`row_buf` starts at `<row`). A row without an
/// `r` attribute is the one after `previous_row`.
pub(crate) fn parse_row(
    row_buf: &[u8],
    shared: &[String],
    max_columns: usize,
    wrap_in_sheet_data: bool,
    previous_row: u32,
) -> Result<SheetRow, String> {
    let xml =
        std::str::from_utf8(row_buf).map_err(|_| "worksheet row is not valid UTF-8".to_string())?;
    if let Some((number, scanned, mut owned)) = scan_row(xml, shared.len()) {
        let max_col = scanned.iter().map(|(col, _)| *col).max().unwrap_or(0);
        if max_col as usize > max_columns {
            return Err(format!(
                "worksheet row exceeds the streaming limit of {max_columns} columns"
            ));
        }
        let mut cells = vec![None; max_col as usize];
        for (col, cell) in scanned {
            let value = match cell {
                FastCell::Int(n) => SheetCell::Integer(n),
                FastCell::Float(f) | FastCell::Date(f) => SheetCell::Float(f),
                FastCell::Shared(index) => SheetCell::Str(shared[index as usize].clone()),
                FastCell::Slice { start, end } => {
                    SheetCell::Str(xml[start as usize..end as usize].to_string())
                }
                FastCell::Owned(index) => {
                    SheetCell::Str(std::mem::take(&mut owned[index as usize]))
                }
                FastCell::Bool(b) => SheetCell::Bool(b),
                FastCell::Error(e) => SheetCell::Error(e),
            };
            cells[(col - 1) as usize] = Some(value);
        }
        return Ok(SheetRow { row: number, cells });
    }
    parse_row_full(xml, shared, max_columns, wrap_in_sheet_data, previous_row)
}

/// [`parse_row`] with the full reader, for every row the byte scanner does
/// not take.
fn parse_row_full(
    xml: &str,
    shared: &[String],
    max_columns: usize,
    wrap_in_sheet_data: bool,
    previous_row: u32,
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
    if max_col as usize > max_columns {
        return Err(format!(
            "worksheet row exceeds the streaming limit of {max_columns} columns"
        ));
    }
    let mut cells = vec![None; max_col as usize];
    for ((_, col), cell) in parsed.cells {
        if col > 0 {
            cells[(col - 1) as usize] = Some(cell);
        }
    }
    Ok(SheetRow { row: number, cells })
}

#[cfg(test)]
mod tests {
    use super::*;

    fn row(xml: &str, shared: &[String]) -> SheetRow {
        parse_row(xml.as_bytes(), shared, usize::MAX, true, 0).unwrap()
    }

    #[test]
    fn rows_keep_positions_and_shared_strings() {
        let parsed = row(
            r#"<row r="7"><c r="B7" t="s"><v>0</v></c><c r="D7"><v>42</v></c></row>"#,
            &["shared".to_string()],
        );
        assert_eq!(parsed.row, 7);
        assert_eq!(
            parsed.cells,
            vec![
                None,
                Some(SheetCell::Str("shared".to_string())),
                None,
                Some(SheetCell::Integer(42)),
            ]
        );
    }

    #[test]
    fn rows_without_references_follow_the_previous_row() {
        let parsed = parse_row(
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
                Some(SheetCell::Str("x".to_string()))
            ]
        );
        let empty = parse_row(b"<row/>", &[], usize::MAX, false, 9).unwrap();
        assert_eq!((empty.row, empty.cells.len()), (10, 0));
    }

    #[test]
    fn empty_and_spaced_rows() {
        assert_eq!(
            parse_row(br#"<row r="9"/>"#, &[], usize::MAX, false, 0).unwrap(),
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
        let shared = vec!["one".to_string(), "two & three".to_string()];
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
        ];
        for xml in plain {
            assert!(scan_row(xml, shared.len()).is_some(), "not scanned: {xml}");
            let wrap = !xml.trim_end().ends_with("/>");
            assert_eq!(
                parse_row(xml.trim_start().as_bytes(), &shared, 100, wrap, 2),
                parse_row_full(xml.trim_start(), &shared, 100, wrap, 2),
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
            assert!(scan_row(xml, shared.len()).is_none(), "scanned: {xml}");
            assert_eq!(
                parse_row(xml.as_bytes(), &shared, 100, true, 2),
                parse_row_full(xml, &shared, 100, true, 2),
                "{xml}"
            );
        }
        // An out-of-range shared string is the full reader's error.
        let bad = r#"<row r="3"><c r="A3" t="s"><v>2</v></c></row>"#;
        assert!(scan_row(bad, shared.len()).is_none());
        assert!(parse_row(bad.as_bytes(), &shared, 100, true, 2).is_err());
        // The column limit applies to scanned rows too.
        let wide = r#"<row r="3"><c r="E3"><v>1</v></c></row>"#;
        assert!(scan_row(wide, shared.len()).is_some());
        assert!(
            parse_row(wide.as_bytes(), &shared, 4, true, 2)
                .unwrap_err()
                .contains("4 columns")
        );
    }

    #[test]
    fn row_limits_are_enforced() {
        let mut buf = Vec::new();
        assert!(append_row_token(&mut buf, &[b'x'; 10], 16).is_ok());
        assert!(append_row_token(&mut buf, &[b'x'; 7], 16).is_err());
        let error = parse_row(
            br#"<row r="1"><c r="C1"><v>1</v></c></row>"#,
            &[],
            2,
            true,
            0,
        )
        .unwrap_err();
        assert!(error.contains("2 columns"), "{error}");
        assert!(parse_row(b"<row r=\"1\">\xff</row>", &[], 2, true, 0).is_err());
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
            let row = parse_row(&buf[start..], &[], 10, wrap, previous_row).unwrap();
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
