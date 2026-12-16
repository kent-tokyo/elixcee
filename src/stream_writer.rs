//! Forward-only XLSX writer: rows go straight to the worksheet XML, which a
//! helper thread compresses while the caller produces the next rows.
//!
//! This is the engine behind Python's `elixcee.create_stream`, and the
//! fastest way to write a large single-sheet workbook from Rust. Nothing is
//! kept per cell, so memory stays flat however many rows are written. The
//! file is written beside its destination and only renamed into place by
//! [`XlsxStreamWriter::finish`]; dropping an unfinished writer discards it.
//!
//! ```no_run
//! use elixcee::stream_writer::XlsxStreamWriter;
//! use elixcee::types::Variant;
//!
//! let mut writer = XlsxStreamWriter::create("out.xlsx").unwrap();
//! writer.append_row(&[Variant::Str("id".into()), Variant::Str("score".into())]).unwrap();
//! for i in 0..1000 {
//!     writer.append_row(&[Variant::Integer(i), Variant::Float(i as f64 / 8.0)]).unwrap();
//! }
//! writer.finish().unwrap();
//! ```

use std::fs::File;
use std::io::{BufWriter, Write};
use std::path::PathBuf;
use std::sync::mpsc;
use std::thread::JoinHandle;

use crate::types::Variant;

/// Uncompressed bytes handed to the compression thread at a time.
const CHUNK_BYTES: usize = 256 * 1024;
/// Chunks that may wait for the compression thread before `append_row` blocks.
const QUEUED_CHUNKS: usize = 4;
/// Deflate level of the worksheet. Compression runs beside XML generation, so
/// level 3 (about half the bytes of level 1 with zlib-rs) costs no wall time
/// on a machine with a spare core.
const SHEET_LEVEL: i64 = 3;

type Zip = zip::write::ZipWriter<BufWriter<File>>;

/// Excel's row limit.
const MAX_ROWS: usize = 1_048_576;
/// Excel's column limit.
const MAX_COLUMNS: usize = 16_384;

const STATIC_PARTS: [(&str, &str); 4] = [
    (
        "[Content_Types].xml",
        "<?xml version=\"1.0\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/><Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/><Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/></Types>",
    ),
    (
        "_rels/.rels",
        "<?xml version=\"1.0\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>",
    ),
    (
        "xl/workbook.xml",
        "<?xml version=\"1.0\"?><workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><sheets><sheet name=\"Sheet1\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>",
    ),
    (
        "xl/_rels/workbook.xml.rels",
        "<?xml version=\"1.0\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/><Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/></Relationships>",
    ),
];

const SHEET_HEAD: &[u8] = b"<?xml version=\"1.0\"?><worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>";
const SHEET_TAIL: &[u8] = b"</sheetData></worksheet>";

/// Where the worksheet bytes go: a helper thread that owns the ZIP, or the
/// ZIP itself where threads are unavailable.
enum Sink {
    Threaded {
        full: mpsc::SyncSender<Vec<u8>>,
        // Mutex only to make the writer `Sync` (Python objects must be).
        empty: std::sync::Mutex<mpsc::Receiver<Vec<u8>>>,
        worker: JoinHandle<std::io::Result<Zip>>,
    },
    Inline(Box<Zip>),
}

/// A single-sheet XLSX writer that appends whole rows. See the module docs.
pub struct XlsxStreamWriter {
    path: String,
    temporary: PathBuf,
    sink: Option<Sink>,
    buf: Vec<u8>,
    rows: usize,
}

impl XlsxStreamWriter {
    /// Start writing `path` (an XLSX package). The destination is only replaced by
    /// [`finish`](Self::finish).
    pub fn create(path: &str) -> Result<Self, String> {
        let (temporary, file) = crate::create_atomic_output_temp(path)?;
        let zip = match open_zip(file) {
            Ok(zip) => zip,
            Err(error) => {
                let _ = std::fs::remove_file(&temporary);
                return Err(error);
            }
        };
        let mut writer = Self {
            path: path.to_string(),
            temporary,
            sink: Some(spawn_sink(zip)),
            buf: Vec::with_capacity(CHUNK_BYTES + 4096),
            rows: 0,
        };
        writer.buf.extend_from_slice(SHEET_HEAD);
        Ok(writer)
    }

    /// Number of rows appended so far.
    pub fn row_count(&self) -> usize {
        self.rows
    }

    /// Append the next row, starting at column A. `Empty` cells are skipped;
    /// strings are written inline (no shared-string table). Errors leave the
    /// writer unusable; drop it to discard the temporary file.
    pub fn append_row(&mut self, values: &[Variant]) -> Result<(), String> {
        if self.sink.is_none() {
            return Err("stream writer is closed".to_string());
        }
        if self.rows >= MAX_ROWS {
            return Err(format!("a worksheet holds at most {MAX_ROWS} rows"));
        }
        if values.len() > MAX_COLUMNS {
            return Err(format!(
                "a worksheet row holds at most {MAX_COLUMNS} columns"
            ));
        }
        self.rows += 1;
        let row = self.rows;
        let buf = &mut self.buf;
        buf.extend_from_slice(b"<row r=\"");
        push_u64(buf, row as u64);
        buf.extend_from_slice(b"\">");
        let mut cell_ref = [0u8; 20];
        for (index, value) in values.iter().enumerate() {
            if matches!(value, Variant::Empty | Variant::Null) {
                continue;
            }
            let reference = cell_reference(row as u32, index as u32 + 1, &mut cell_ref);
            push_cell(buf, reference, value);
        }
        buf.extend_from_slice(b"</row>");
        if self.buf.len() >= CHUNK_BYTES {
            self.send()?;
        }
        Ok(())
    }

    /// Finish the workbook, sync it to disk and move it into place.
    pub fn finish(self) -> Result<(), String> {
        self.finish_with(true)
    }

    /// [`finish`](Self::finish) without the final `fsync`, for disposable or
    /// cache output.
    pub fn finish_fast(self) -> Result<(), String> {
        self.finish_with(false)
    }

    fn finish_with(mut self, durable: bool) -> Result<(), String> {
        let result = self.close_zip(durable);
        let result =
            result.and_then(|()| crate::publish_atomic_output(&self.path, &self.temporary));
        if result.is_err() {
            let _ = std::fs::remove_file(&self.temporary);
        }
        // Published or removed: nothing for Drop to clean up.
        self.temporary = PathBuf::new();
        result
    }

    fn close_zip(&mut self, durable: bool) -> Result<(), String> {
        self.buf.extend_from_slice(SHEET_TAIL);
        self.send()?;
        let mut zip = match self.sink.take() {
            Some(Sink::Threaded { full, worker, .. }) => {
                drop(full);
                join(worker)?
            }
            Some(Sink::Inline(zip)) => *zip,
            None => return Err("stream writer is closed".to_string()),
        };
        let options = deflated(None);
        (|| -> std::io::Result<()> {
            zip.start_file("xl/styles.xml", options)?;
            zip.write_all(crate::XLSX_STYLES.as_bytes())?;
            let mut file = zip.finish()?;
            file.flush()?;
            if durable {
                file.get_ref().sync_all()?;
            }
            Ok(())
        })()
        .map_err(|error| error.to_string())
    }

    fn send(&mut self) -> Result<(), String> {
        if self.buf.is_empty() {
            return Ok(());
        }
        let failed = match self.sink.as_mut() {
            Some(Sink::Threaded { full, empty, .. }) => {
                let next = empty
                    .get_mut()
                    .ok()
                    .and_then(|empty| empty.try_recv().ok())
                    .unwrap_or_else(|| Vec::with_capacity(CHUNK_BYTES + 4096));
                let chunk = std::mem::replace(&mut self.buf, next);
                full.send(chunk).is_err()
            }
            Some(Sink::Inline(zip)) => {
                let result = zip.write_all(&self.buf);
                self.buf.clear();
                result.is_err()
            }
            None => return Err("stream writer is closed".to_string()),
        };
        if !failed {
            return Ok(());
        }
        // Report the compression thread's own error.
        let error = match self.sink.take() {
            Some(Sink::Threaded { full, worker, .. }) => {
                drop(full);
                join(worker).err()
            }
            _ => None,
        };
        Err(error.unwrap_or_else(|| "stream writer failed to write the worksheet".to_string()))
    }
}

impl Drop for XlsxStreamWriter {
    fn drop(&mut self) {
        if let Some(Sink::Threaded { full, worker, .. }) = self.sink.take() {
            drop(full);
            let _ = worker.join();
        }
        if !self.temporary.as_os_str().is_empty() {
            let _ = std::fs::remove_file(&self.temporary);
        }
    }
}

fn deflated(level: Option<i64>) -> zip::write::SimpleFileOptions {
    zip::write::SimpleFileOptions::default()
        .compression_method(zip::CompressionMethod::Deflated)
        .compression_level(level)
}

fn open_zip(file: File) -> Result<Zip, String> {
    let mut zip = zip::write::ZipWriter::new(BufWriter::with_capacity(64 * 1024, file));
    (|| -> std::io::Result<()> {
        for (part, content) in STATIC_PARTS {
            zip.start_file(part, deflated(None))?;
            zip.write_all(content.as_bytes())?;
        }
        zip.start_file("xl/worksheets/sheet1.xml", deflated(Some(SHEET_LEVEL)))?;
        Ok(())
    })()
    .map_err(|error| error.to_string())?;
    Ok(zip)
}

fn spawn_sink(zip: Zip) -> Sink {
    #[cfg(target_family = "wasm")]
    {
        Sink::Inline(Box::new(zip))
    }
    #[cfg(not(target_family = "wasm"))]
    {
        let (full_tx, full_rx) = mpsc::sync_channel::<Vec<u8>>(QUEUED_CHUNKS);
        let (empty_tx, empty_rx) = mpsc::channel::<Vec<u8>>();
        // The ZIP moves into the thread; if spawning fails it is lost with
        // the closure, so open the inline sink from a fresh handle instead.
        let zip = std::sync::Arc::new(std::sync::Mutex::new(Some(zip)));
        let shared = std::sync::Arc::clone(&zip);
        let spawned = std::thread::Builder::new()
            .name("elixcee-stream-deflate".into())
            .spawn(move || -> std::io::Result<Zip> {
                let mut zip = shared
                    .lock()
                    .map_err(|_| std::io::Error::other("stream writer state poisoned"))?
                    .take()
                    .ok_or_else(|| std::io::Error::other("stream writer ZIP missing"))?;
                for mut chunk in full_rx {
                    zip.write_all(&chunk)?;
                    chunk.clear();
                    let _ = empty_tx.send(chunk);
                }
                Ok(zip)
            });
        match spawned {
            Ok(worker) => Sink::Threaded {
                full: full_tx,
                empty: std::sync::Mutex::new(empty_rx),
                worker,
            },
            Err(_) => Sink::Inline(Box::new(
                zip.lock()
                    .ok()
                    .and_then(|mut slot| slot.take())
                    .expect("thread never started, so the ZIP is still here"),
            )),
        }
    }
}

fn join(worker: JoinHandle<std::io::Result<Zip>>) -> Result<Zip, String> {
    worker
        .join()
        .map_err(|_| "stream writer compression thread panicked".to_string())?
        .map_err(|error| error.to_string())
}

fn push_u64(out: &mut Vec<u8>, mut n: u64) {
    let mut digits = [0u8; 20];
    let mut start = digits.len();
    loop {
        start -= 1;
        digits[start] = b'0' + (n % 10) as u8;
        n /= 10;
        if n == 0 {
            break;
        }
    }
    out.extend_from_slice(&digits[start..]);
}

/// `A1`-style reference into `buffer`.
fn cell_reference(row: u32, mut col: u32, buffer: &mut [u8; 20]) -> &[u8] {
    let mut start = buffer.len();
    let mut n = row;
    loop {
        start -= 1;
        buffer[start] = b'0' + (n % 10) as u8;
        n /= 10;
        if n == 0 {
            break;
        }
    }
    while col > 0 {
        col -= 1;
        start -= 1;
        buffer[start] = b'A' + (col % 26) as u8;
        col /= 26;
    }
    &buffer[start..]
}

/// Append `text` with the five XML entities escaped (same output as
/// `crate::xml_escape`), copying unescaped runs in one go.
fn push_escaped(out: &mut Vec<u8>, text: &str) {
    let bytes = text.as_bytes();
    let mut run = 0;
    for (index, &byte) in bytes.iter().enumerate() {
        let entity: &[u8] = match byte {
            b'&' => b"&amp;",
            b'<' => b"&lt;",
            b'>' => b"&gt;",
            b'"' => b"&quot;",
            b'\'' => b"&apos;",
            _ => continue,
        };
        out.extend_from_slice(&bytes[run..index]);
        out.extend_from_slice(entity);
        run = index + 1;
    }
    out.extend_from_slice(&bytes[run..]);
}

fn push_inline_string(out: &mut Vec<u8>, reference: &[u8], text: &str) {
    out.extend_from_slice(b"<c r=\"");
    out.extend_from_slice(reference);
    out.extend_from_slice(b"\" t=\"inlineStr\"><is><t xml:space=\"preserve\">");
    push_escaped(out, text);
    out.extend_from_slice(b"</t></is></c>");
}

/// One cell, the same XML the Python stream writer has always produced.
fn push_cell(out: &mut Vec<u8>, reference: &[u8], value: &Variant) {
    let open = |out: &mut Vec<u8>, type_attr: &[u8]| {
        out.extend_from_slice(b"<c r=\"");
        out.extend_from_slice(reference);
        out.push(b'"');
        out.extend_from_slice(type_attr);
        out.extend_from_slice(b"><v>");
    };
    match value {
        Variant::Empty | Variant::Null => {}
        // A date is its serial number (it had been written as the text
        // `Date(45000)`); the cell carries no date style of its own.
        Variant::Integer(n) | Variant::Date(n) => {
            open(out, b"");
            if *n < 0 {
                out.push(b'-');
            }
            push_u64(out, n.unsigned_abs());
            out.extend_from_slice(b"</v></c>");
        }
        Variant::Float(f) => {
            open(out, b"");
            let _ = write!(out, "{f}");
            out.extend_from_slice(b"</v></c>");
        }
        Variant::Boolean(b) => {
            open(out, b" t=\"b\"");
            out.push(if *b { b'1' } else { b'0' });
            out.extend_from_slice(b"</v></c>");
        }
        Variant::Str(text) => push_inline_string(out, reference, text),
        Variant::Error(error) => {
            open(out, b" t=\"e\"");
            push_escaped(out, error.as_str());
            out.extend_from_slice(b"</v></c>");
        }
        other => {
            out.extend_from_slice(b"<c r=\"");
            out.extend_from_slice(reference);
            out.extend_from_slice(b"\" t=\"inlineStr\"><is><t>");
            push_escaped(out, &format!("{other:?}"));
            out.extend_from_slice(b"</t></is></c>");
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn cell_xml(value: &Variant) -> String {
        let mut out = Vec::new();
        push_cell(&mut out, b"B7", value);
        String::from_utf8(out).unwrap()
    }

    #[test]
    fn cells_match_the_original_stream_writer_xml() {
        assert_eq!(
            cell_xml(&Variant::Integer(-42)),
            "<c r=\"B7\"><v>-42</v></c>"
        );
        assert_eq!(
            cell_xml(&Variant::Float(0.125)),
            "<c r=\"B7\"><v>0.125</v></c>"
        );
        assert_eq!(
            cell_xml(&Variant::Boolean(true)),
            "<c r=\"B7\" t=\"b\"><v>1</v></c>"
        );
        assert_eq!(
            cell_xml(&Variant::Str("a<b & 'c'".into())),
            "<c r=\"B7\" t=\"inlineStr\"><is><t xml:space=\"preserve\">a&lt;b &amp; &apos;c&apos;</t></is></c>"
        );
        assert_eq!(cell_xml(&Variant::Empty), "");
    }

    #[test]
    fn references_cover_multi_letter_columns() {
        let mut buffer = [0u8; 20];
        assert_eq!(cell_reference(1, 1, &mut buffer), b"A1");
        assert_eq!(cell_reference(10, 27, &mut buffer), b"AA10");
        assert_eq!(
            cell_reference(1_048_576, 16_384, &mut buffer),
            b"XFD1048576"
        );
    }

    #[test]
    fn writes_a_workbook_the_reader_reads_back() {
        let dir =
            std::env::temp_dir().join(format!("elixcee-stream-writer-{}", std::process::id()));
        std::fs::create_dir_all(&dir).unwrap();
        let path = dir.join("out.xlsx");
        let path = path.to_str().unwrap();
        let mut writer = XlsxStreamWriter::create(path).unwrap();
        writer
            .append_row(&[Variant::Str("n".into()), Variant::Str("half".into())])
            .unwrap();
        // Enough rows to cross several chunks.
        for i in 0..50_000i64 {
            writer
                .append_row(&[Variant::Integer(i), Variant::Float(i as f64 / 2.0)])
                .unwrap();
        }
        assert_eq!(writer.row_count(), 50_001);
        writer.finish().unwrap();
        let values = crate::reader::read_values(path, None).unwrap();
        assert_eq!((values.rows(), values.cols()), (50_001, 2));
        let last: Vec<_> = values.iter().skip(values.len() - 2).collect();
        assert_eq!(last[0].2, crate::reader::CellValueRef::Int(49_999));
        assert_eq!(last[1].2, crate::reader::CellValueRef::Float(24_999.5));
        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn dropping_an_unfinished_writer_leaves_no_file() {
        let dir = std::env::temp_dir().join(format!("elixcee-stream-drop-{}", std::process::id()));
        std::fs::create_dir_all(&dir).unwrap();
        let path = dir.join("out.xlsx");
        let mut writer = XlsxStreamWriter::create(path.to_str().unwrap()).unwrap();
        writer.append_row(&[Variant::Integer(1)]).unwrap();
        drop(writer);
        assert_eq!(std::fs::read_dir(&dir).unwrap().count(), 0);
        std::fs::remove_dir_all(&dir).unwrap();
    }
}

#[cfg(test)]
mod more_tests {
    use super::*;
    use crate::vm::ExcelError;

    fn cell_xml(value: &Variant) -> String {
        let mut out = Vec::new();
        push_cell(&mut out, b"C3", value);
        String::from_utf8(out).unwrap()
    }

    #[test]
    fn dates_errors_and_other_values() {
        assert_eq!(
            cell_xml(&Variant::Date(45000)),
            "<c r=\"C3\"><v>45000</v></c>"
        );
        assert_eq!(cell_xml(&Variant::Null), "");
        assert_eq!(
            cell_xml(&Variant::Error(ExcelError::NA)),
            "<c r=\"C3\" t=\"e\"><v>#N/A</v></c>"
        );
        assert_eq!(
            cell_xml(&Variant::Str("\"q\" > x".into())),
            "<c r=\"C3\" t=\"inlineStr\"><is><t xml:space=\"preserve\">&quot;q&quot; &gt; x</t></is></c>"
        );
        assert!(cell_xml(&Variant::Array(vec![Variant::Integer(1)])).contains("inlineStr"));
    }

    #[test]
    fn writer_limits_and_both_finishes() {
        let dir = std::env::temp_dir().join(format!("elixcee-stream-{}", std::process::id()));
        std::fs::create_dir_all(&dir).unwrap();
        for fast in [false, true] {
            let path = dir.join(format!("s{fast}.xlsx"));
            let path = path.to_str().unwrap();
            let mut writer = XlsxStreamWriter::create(path).unwrap();
            let too_wide = vec![Variant::Integer(1); MAX_COLUMNS + 1];
            assert!(
                writer
                    .append_row(&too_wide)
                    .unwrap_err()
                    .contains("columns")
            );
            writer
                .append_row(&[
                    Variant::Date(45000),
                    Variant::Null,
                    Variant::Error(ExcelError::Value),
                ])
                .unwrap();
            assert_eq!(writer.row_count(), 1);
            if fast {
                writer.finish_fast().unwrap()
            } else {
                writer.finish().unwrap()
            }
            let sheets = crate::reader::read_workbook(path).unwrap();
            assert_eq!(sheets[0].cells.len(), 2, "{fast}");
        }
        let _ = std::fs::remove_dir_all(&dir);
    }
}
