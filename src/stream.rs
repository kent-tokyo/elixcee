//! Forward-only row streaming for large XLSX files (0.25.0).
//!
//! The normal `Vm` intentionally remains a random-access, fully mutable model. This
//! module provides a separate pipeline API whose worker owns the ZIP entry and sends
//! one decoded row at a time, so callers do not need to materialize a workbook.

use std::fs::File;
use std::io::{BufRead, BufReader};
use std::sync::{
    Arc, Mutex,
    atomic::{AtomicBool, Ordering},
    mpsc::{self, Receiver, RecvTimeoutError},
};
use std::time::Duration;

use pyo3::prelude::*;
use pyo3::types::{PyAny, PyList, PyString};

use crate::reader::{self, SheetCell};
use crate::{Variant, variant_to_py};

const STREAM_BUFFER_BYTES: usize = 64 * 1024;
/// Refuse an unterminated or hostile worksheet row before it can grow without bound.
/// This keeps the forward-only API bounded even when given malformed XML.
const MAX_STREAM_ROW_BYTES: usize = 16 * 1024 * 1024;
/// Cumulative accepted-value budget for the append-only writer. Rows are written
/// directly to ZIP; this is an admission limit, not a measurement of retained RSS.
const MAX_STREAM_WRITER_BYTES: usize = 64 * 1024 * 1024;
enum StreamMsg {
    Row(u32, Vec<Variant>),
    Error(String),
    Internal(String),
    Done,
}

fn estimated_variant_bytes(value: &Variant) -> usize {
    let payload: usize = match value {
        Variant::Str(text) => text.len(),
        Variant::Array(values) => values.iter().fold(0, |total, value| {
            total.saturating_add(estimated_variant_bytes(value))
        }),
        Variant::VbaArray(values) => values.elements.iter().fold(0, |total, value| {
            total.saturating_add(estimated_variant_bytes(value))
        }),
        Variant::Record(values) => values.iter().fold(0, |total, (key, value)| {
            total
                .saturating_add(key.len())
                .saturating_add(estimated_variant_bytes(value))
        }),
        _ => 0,
    };
    std::mem::size_of_val(value).saturating_add(payload)
}

fn append_row_token(
    row_buf: &mut Vec<u8>,
    token: &[u8],
    max_row_bytes: usize,
) -> Result<(), String> {
    if row_buf.len().saturating_add(token.len()) > max_row_bytes {
        return Err(format!(
            "worksheet row exceeds the streaming limit of {max_row_bytes} bytes"
        ));
    }
    row_buf.extend_from_slice(token);
    Ok(())
}

fn sheet_target(path: &str, requested: Option<&str>) -> Result<(String, Vec<String>), String> {
    let file = File::open(path).map_err(|e| e.to_string())?;
    let mut archive = zip::ZipArchive::new(file).map_err(|e| e.to_string())?;
    reader::validate_zip_archive_for_stream(&mut archive)?;
    let workbook = reader::zip_read_text_for_stream(&mut archive, "xl/workbook.xml")?;
    reader::validate_workbook_sheet_elements_for_stream(&workbook)?;
    let refs = reader::xlsx_workbook_sheets_for_stream(&workbook);
    reader::validate_workbook_sheets_for_stream(&refs)?;
    let rels_xml = reader::zip_read_text_for_stream(&mut archive, "xl/_rels/workbook.xml.rels")?;
    let rels = reader::xlsx_worksheet_rels_for_stream(&rels_xml)?;
    let names = refs.iter().map(|r| r.0.clone()).collect::<Vec<_>>();
    let chosen = requested
        .map(|name| {
            refs.iter()
                .find(|r| r.0.eq_ignore_ascii_case(name))
                .ok_or_else(|| format!("unknown sheet: {name}"))
        })
        .unwrap_or_else(|| {
            refs.first()
                .ok_or_else(|| "Workbook has no sheets".to_string())
        })?;
    let target = rels
        .get(&chosen.1)
        .ok_or_else(|| format!("worksheet relationship is missing for {}", chosen.0))?;
    let zip_path = reader::resolve_xlsx_target(target)?;
    Ok((zip_path, names))
}

fn cell_variant(cell: &SheetCell) -> Variant {
    match cell {
        SheetCell::Integer(v) => Variant::Integer(*v),
        SheetCell::Float(v) => Variant::Float(*v),
        SheetCell::Str(v) => Variant::Str(v.clone()),
        SheetCell::Bool(v) => Variant::Boolean(*v),
        SheetCell::Error(v) => Variant::Error(v.clone()),
    }
}

fn row_from_xml_with_limit(
    xml: &str,
    shared: &[String],
    max_columns: usize,
) -> Result<Option<(u32, Vec<Variant>)>, String> {
    let parsed = reader::xlsx_sheet_cells_for_stream(xml, shared);
    let Some(row) = parsed.first_row else {
        return Ok(None);
    };
    let max_col = parsed.cells.keys().map(|(_, col)| *col).max().unwrap_or(0);
    if max_col as usize > max_columns {
        return Err(format!(
            "worksheet row exceeds the streaming limit of {max_columns} columns"
        ));
    }
    let mut out = vec![Variant::Empty; max_col as usize];
    for ((_, col), cell) in parsed.cells {
        if col > 0 {
            out[(col - 1) as usize] = cell_variant(&cell);
        }
    }
    Ok(Some((row, out)))
}

#[cfg(test)]
fn row_from_xml(xml: &str, shared: &[String]) -> Option<(u32, Vec<Variant>)> {
    row_from_xml_with_limit(xml, shared, usize::MAX)
        .ok()
        .flatten()
}

fn is_row_close(token: &[u8]) -> bool {
    let token = token.trim_ascii_start();
    let Some(rest) = token.strip_prefix(b"</row") else {
        return false;
    };
    rest.iter().all(|b| b.is_ascii_whitespace() || *b == b'>') && rest.contains(&b'>')
}

fn parse_stream_row(
    row_buf: &[u8],
    shared: &[String],
    max_columns: usize,
    wrap_in_sheet_data: bool,
) -> Result<Option<(u32, Vec<Variant>)>, String> {
    let xml =
        std::str::from_utf8(row_buf).map_err(|_| "worksheet row is not valid UTF-8".to_string())?;
    reader::validate_shared_string_refs_for_stream(xml, shared)?;
    if wrap_in_sheet_data {
        let wrapped = format!("<worksheet><sheetData>{xml}</sheetData></worksheet>");
        row_from_xml_with_limit(&wrapped, shared, max_columns)
    } else {
        row_from_xml_with_limit(xml, shared, max_columns)
    }
}

fn stream_rows(
    path: String,
    sheet: Option<String>,
    max_row_bytes: usize,
    max_columns: usize,
    cancellation: Option<Arc<AtomicBool>>,
) -> Result<Receiver<StreamMsg>, String> {
    let (zip_path, _) = sheet_target(&path, sheet.as_deref())?;
    let (tx, rx) = mpsc::sync_channel(2);
    std::thread::spawn(move || {
        let worker_tx = tx.clone();
        let result =
            std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| -> Result<bool, String> {
                let tx = worker_tx;
                if cancellation
                    .as_ref()
                    .is_some_and(|flag| flag.load(Ordering::Relaxed))
                {
                    return Err("READER_CANCELED: workbook stream was canceled".to_string());
                }
                let file = File::open(&path).map_err(|e| e.to_string())?;
                let mut archive = zip::ZipArchive::new(file).map_err(|e| e.to_string())?;
                reader::validate_zip_archive_for_stream(&mut archive)?;
                let shared_xml = if archive.index_for_name("xl/sharedStrings.xml").is_some() {
                    reader::zip_read_text_for_stream(&mut archive, "xl/sharedStrings.xml")?
                } else {
                    String::new()
                };
                let shared = reader::xlsx_shared_strings_for_stream(&shared_xml);
                reader::validate_shared_strings_for_stream(&shared)?;
                let entry = archive.by_name(&zip_path).map_err(|e| e.to_string())?;
                let mut input = BufReader::with_capacity(STREAM_BUFFER_BYTES, entry);
                let mut row_buf = Vec::with_capacity(128 * 1024);
                let mut token = Vec::with_capacity(1024);
                let mut in_row = false;
                loop {
                    if cancellation
                        .as_ref()
                        .is_some_and(|flag| flag.load(Ordering::Relaxed))
                    {
                        return Err("READER_CANCELED: workbook stream was canceled".to_string());
                    }
                    token.clear();
                    if input
                        .read_until(b'>', &mut token)
                        .map_err(|e| e.to_string())?
                        == 0
                    {
                        break;
                    }
                    if !in_row {
                        let trimmed = token.trim_ascii_start();
                        if trimmed.starts_with(b"<row")
                            && trimmed
                                .get(4)
                                .is_some_and(|b| *b == b' ' || *b == b'>' || *b == b'/')
                        {
                            in_row = true;
                            row_buf.clear();
                            append_row_token(&mut row_buf, &token, max_row_bytes)?;
                            if trimmed.ends_with(b"/>") {
                                if let Some((row_number, row)) =
                                    parse_stream_row(&row_buf, &shared, max_columns, false)?
                                    && tx.send(StreamMsg::Row(row_number, row)).is_err()
                                {
                                    return Ok(false);
                                }
                                in_row = false;
                            }
                        }
                    } else {
                        append_row_token(&mut row_buf, &token, max_row_bytes)?;
                        if is_row_close(&token) {
                            if let Some((row_number, row)) =
                                parse_stream_row(&row_buf, &shared, max_columns, true)?
                                && tx.send(StreamMsg::Row(row_number, row)).is_err()
                            {
                                return Ok(false);
                            }
                            in_row = false;
                        }
                    }
                }
                if in_row {
                    return Err("worksheet row is unterminated".to_string());
                }
                Ok(true)
            }));
        let message = match result {
            Ok(Ok(true)) => StreamMsg::Done,
            Ok(Ok(false)) => return,
            Ok(Err(err)) => StreamMsg::Error(err),
            Err(payload) => StreamMsg::Internal(format!(
                "elixcee internal error while streaming worksheet rows: {}",
                crate::panic_payload_message(payload.as_ref())
            )),
        };
        let _ = tx.send(message);
    });
    Ok(rx)
}

fn validate_max_rows(max_rows: Option<usize>) -> Result<(), &'static str> {
    if max_rows == Some(0) {
        Err("max_rows must be greater than zero")
    } else {
        Ok(())
    }
}

fn validate_max_row_bytes(max_row_bytes: Option<usize>) -> Result<(), &'static str> {
    if max_row_bytes == Some(0) {
        Err("max_row_bytes must be greater than zero")
    } else {
        Ok(())
    }
}

fn validate_max_columns(max_columns: Option<usize>) -> Result<(), &'static str> {
    if max_columns == Some(0) {
        Err("max_columns must be greater than zero")
    } else {
        Ok(())
    }
}

fn validate_max_writer_rows(max_rows: Option<usize>) -> Result<(), &'static str> {
    if max_rows == Some(0) {
        Err("max_rows must be greater than zero")
    } else {
        Ok(())
    }
}

fn validate_writer_row_columns(row_len: usize, max_columns: Option<usize>) -> Result<(), String> {
    if max_columns.is_some_and(|max_columns| row_len > max_columns) {
        let max_columns = max_columns.expect("checked above");
        Err(format!(
            "stream writer row exceeds the limit of {max_columns} columns"
        ))
    } else {
        Ok(())
    }
}

fn validate_timeout_ms(timeout_ms: Option<u64>) -> Result<(), &'static str> {
    if timeout_ms == Some(0) {
        Err("timeout_ms must be greater than zero")
    } else {
        Ok(())
    }
}

#[pyclass(name = "StreamReader")]
pub struct PyStreamReader {
    receiver: Option<RowReceiver>,
    include_row_numbers: bool,
    max_rows: Option<usize>,
    timeout_ms: Option<u64>,
    rows_read: usize,
    termination_reason: Option<String>,
    cancellation: Option<Arc<AtomicBool>>,
}

type RowReceiver = Mutex<Receiver<StreamMsg>>;

#[allow(clippy::too_many_arguments)] // Mirrors the backward-compatible Python API options.
pub(crate) fn stream_reader_from_path(
    path: &str,
    sheet: Option<&str>,
    include_row_numbers: bool,
    max_rows: Option<usize>,
    max_row_bytes: Option<usize>,
    max_columns: Option<usize>,
    timeout_ms: Option<u64>,
    cancellation: Option<Arc<AtomicBool>>,
) -> PyResult<PyStreamReader> {
    validate_max_rows(max_rows).map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
    validate_max_row_bytes(max_row_bytes)
        .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
    validate_max_columns(max_columns).map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
    validate_timeout_ms(timeout_ms).map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
    let receiver = stream_rows(
        path.to_string(),
        sheet.map(str::to_string),
        max_row_bytes.unwrap_or(MAX_STREAM_ROW_BYTES),
        max_columns.unwrap_or(16_384),
        cancellation.clone(),
    )
    .map_err(PyErr::new::<pyo3::exceptions::PyIOError, _>)?;
    Ok(PyStreamReader {
        receiver: Some(Mutex::new(receiver)),
        include_row_numbers,
        max_rows,
        timeout_ms,
        rows_read: 0,
        termination_reason: None,
        cancellation,
    })
}

impl PyStreamReader {
    fn receive_next(&self) -> Result<StreamMsg, RecvTimeoutError> {
        let Some(receiver) = &self.receiver else {
            return Err(RecvTimeoutError::Disconnected);
        };
        let receiver = receiver.lock().expect("stream reader mutex poisoned");
        match self.timeout_ms {
            Some(timeout_ms) => receiver.recv_timeout(Duration::from_millis(timeout_ms)),
            None => receiver.recv().map_err(|_| RecvTimeoutError::Disconnected),
        }
    }

    fn terminate(&mut self, reason: &str) {
        self.receiver = None;
        self.termination_reason = Some(reason.to_string());
    }

    fn error_reason(error: &str) -> &'static str {
        if error.starts_with("READER_CANCELED:") {
            "canceled"
        } else if error.starts_with("TIMEOUT:") {
            "timeout"
        } else {
            "read_error"
        }
    }

    fn canceled(&self) -> bool {
        self.cancellation
            .as_ref()
            .is_some_and(|flag| flag.load(Ordering::Relaxed))
    }
}

#[pymethods]
impl PyStreamReader {
    #[new]
    #[pyo3(signature = (path, sheet = None, include_row_numbers = false, max_rows = None, max_row_bytes = None, max_columns = None, timeout_ms = None, cancellation = None))]
    #[allow(clippy::too_many_arguments)] // PyO3 constructor keeps existing positional options.
    fn new(
        path: &str,
        sheet: Option<&str>,
        include_row_numbers: bool,
        max_rows: Option<usize>,
        max_row_bytes: Option<usize>,
        max_columns: Option<usize>,
        timeout_ms: Option<u64>,
        cancellation: Option<PyRef<'_, crate::PyReadCancellation>>,
    ) -> PyResult<Self> {
        stream_reader_from_path(
            path,
            sheet,
            include_row_numbers,
            max_rows,
            max_row_bytes,
            max_columns,
            timeout_ms,
            cancellation.map(|value| Arc::clone(&value.flag)),
        )
    }
    fn __enter__(slf: PyRef<'_, Self>) -> PyRef<'_, Self> {
        slf
    }
    fn __exit__(
        &mut self,
        _ty: Option<&Bound<'_, PyAny>>,
        _value: Option<&Bound<'_, PyAny>>,
        _tb: Option<&Bound<'_, PyAny>>,
    ) -> bool {
        self.close();
        false
    }
    /// Stop reading and release the worker receiver.
    fn close(&mut self) {
        if self.receiver.is_some() {
            self.terminate("closed");
        }
    }
    /// Whether this reader has been explicitly closed or exhausted.
    #[getter]
    fn closed(&self) -> bool {
        self.receiver.is_none()
    }
    /// Terminal state after exhaustion, a limit, cancellation, timeout, error, or close.
    #[getter]
    fn termination_reason(&self) -> Option<String> {
        self.termination_reason.clone()
    }
    /// Whether iteration stopped because more rows existed beyond max_rows.
    #[getter]
    fn limit_reached(&self) -> bool {
        self.termination_reason.as_deref() == Some("max_rows")
    }
    /// Number of rows returned to the caller.
    #[getter]
    fn rows_read(&self) -> usize {
        self.rows_read
    }
    fn __iter__(slf: PyRef<'_, Self>) -> PyRef<'_, Self> {
        slf
    }
    fn __next__(&mut self, py: Python<'_>) -> PyResult<Option<Py<PyAny>>> {
        if self.receiver.is_none() {
            return Ok(None);
        }
        if self.canceled() {
            self.terminate("canceled");
            return Err(PyErr::new::<pyo3::exceptions::PyInterruptedError, _>(
                "workbook stream was canceled",
            ));
        }
        let checking_limit = self
            .max_rows
            .is_some_and(|max_rows| self.rows_read >= max_rows);
        let next = self.receive_next();
        match next {
            Ok(StreamMsg::Row(_, _)) if checking_limit => {
                self.terminate("max_rows");
                Ok(None)
            }
            Ok(StreamMsg::Row(row_number, row)) => {
                let values = PyList::new(py, row.iter().map(|v| variant_to_py(py, v)))?
                    .into_any()
                    .unbind();
                self.rows_read += 1;
                if self.include_row_numbers {
                    Ok(Some(
                        (row_number, values).into_pyobject(py)?.into_any().unbind(),
                    ))
                } else {
                    Ok(Some(values))
                }
            }
            Ok(StreamMsg::Error(err)) => {
                let reason = Self::error_reason(&err);
                self.terminate(reason);
                if reason == "canceled" {
                    Err(PyErr::new::<pyo3::exceptions::PyInterruptedError, _>(err))
                } else {
                    Err(PyErr::new::<pyo3::exceptions::PyIOError, _>(err))
                }
            }
            Ok(StreamMsg::Internal(err)) => {
                self.terminate("internal_error");
                Err(crate::InternalError::new_err(err))
            }
            Ok(StreamMsg::Done) => {
                self.terminate("eof");
                Ok(None)
            }
            Err(RecvTimeoutError::Timeout) => {
                self.terminate("timeout");
                Err(PyErr::new::<pyo3::exceptions::PyTimeoutError, _>(format!(
                    "stream reader timed out after {} ms",
                    self.timeout_ms.expect("timeout error requires a timeout")
                )))
            }
            Err(RecvTimeoutError::Disconnected) => {
                self.terminate("internal_error");
                Err(crate::InternalError::new_err(
                    "elixcee internal error: stream worker stopped before the end of the worksheet; rows may be missing",
                ))
            }
        }
    }
}

#[pyclass(name = "StreamWriter")]
pub struct PyStreamWriter {
    writer: Option<crate::stream_writer::XlsxStreamWriter>,
    row_count: usize,
    pending_bytes: usize,
    max_pending_bytes: usize,
    max_row_bytes: Option<usize>,
    max_rows: Option<usize>,
    max_columns: Option<usize>,
    active: bool,
}

impl Drop for PyStreamWriter {
    fn drop(&mut self) {
        self.abort();
    }
}

pub(crate) fn stream_writer_from_path(
    path: &str,
    max_pending_bytes: Option<usize>,
    max_rows: Option<usize>,
    max_columns: Option<usize>,
) -> PyResult<PyStreamWriter> {
    let max_pending_bytes = max_pending_bytes.unwrap_or(MAX_STREAM_WRITER_BYTES);
    if max_pending_bytes == 0 {
        return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
            "max_pending_bytes must be greater than zero",
        ));
    }
    validate_max_writer_rows(max_rows).map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
    validate_max_columns(max_columns).map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
    let writer = crate::stream_writer::XlsxStreamWriter::create(path)
        .map_err(PyErr::new::<pyo3::exceptions::PyIOError, _>)?;
    Ok(PyStreamWriter {
        writer: Some(writer),
        row_count: 0,
        pending_bytes: 0,
        max_pending_bytes,
        max_row_bytes: None,
        max_rows,
        max_columns,
        active: true,
    })
}

pub(crate) fn bounded_writer_from_path(
    path: &str,
    max_row_bytes: usize,
    max_work_bytes: usize,
    max_rows: usize,
    max_columns: usize,
) -> PyResult<PyStreamWriter> {
    if max_row_bytes == 0 || max_work_bytes == 0 {
        return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
            "max_row_bytes and max_work_bytes must be greater than zero",
        ));
    }
    if !(1..=1_048_576).contains(&max_rows) || !(1..=16_384).contains(&max_columns) {
        return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
            "bounded writer requires 1..1048576 rows and 1..16384 columns",
        ));
    }
    let mut writer = stream_writer_from_path(
        path,
        Some(max_work_bytes),
        Some(max_rows),
        Some(max_columns),
    )?;
    writer.max_row_bytes = Some(max_row_bytes);
    Ok(writer)
}

#[pymethods]
impl PyStreamWriter {
    #[new]
    #[pyo3(signature = (path, max_pending_bytes = None, max_rows = None, max_columns = None))]
    fn new(
        path: &str,
        max_pending_bytes: Option<usize>,
        max_rows: Option<usize>,
        max_columns: Option<usize>,
    ) -> PyResult<Self> {
        stream_writer_from_path(path, max_pending_bytes, max_rows, max_columns)
    }
    fn __enter__(slf: PyRef<'_, Self>) -> PyRef<'_, Self> {
        slf
    }
    fn __exit__(
        &mut self,
        ty: Option<&Bound<'_, PyAny>>,
        _value: Option<&Bound<'_, PyAny>>,
        _tb: Option<&Bound<'_, PyAny>>,
    ) -> PyResult<bool> {
        if ty.is_some() {
            self.abort();
        } else {
            self.close()?;
        }
        Ok(false)
    }

    /// Whether this writer has finalized its ZIP and closed.
    #[getter]
    fn closed(&self) -> bool {
        !self.active
    }

    /// Number of rows successfully appended to the temporary ZIP.
    #[getter]
    fn row_count(&self) -> usize {
        self.row_count
    }

    /// Cumulative accepted-value estimate, reset on close; not retained memory.
    #[getter]
    fn pending_bytes(&self) -> usize {
        self.pending_bytes
    }

    /// Maximum cumulative accepted-value estimate (including per-cell overhead).
    #[getter]
    fn max_pending_bytes(&self) -> usize {
        self.max_pending_bytes
    }

    /// Separate per-row estimate in bounded mode; None in legacy mode.
    #[getter]
    fn max_row_bytes(&self) -> Option<usize> {
        self.max_row_bytes
    }

    /// Total admitted work, including already-written rows.
    #[getter]
    fn max_work_bytes(&self) -> usize {
        self.max_pending_bytes
    }

    /// Maximum number of rows accepted by this writer.
    #[getter]
    fn max_rows(&self) -> Option<usize> {
        self.max_rows
    }

    /// Maximum number of columns accepted in each row.
    #[getter]
    fn max_columns(&self) -> Option<usize> {
        self.max_columns
    }

    fn append(&mut self, values: &Bound<'_, PyAny>) -> PyResult<()> {
        if !self.active {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "stream writer is closed",
            ));
        }
        if self
            .max_rows
            .is_some_and(|max_rows| self.row_count >= max_rows)
        {
            let max_rows = self.max_rows.expect("checked above");
            return Err(PyErr::new::<pyo3::exceptions::PyMemoryError, _>(format!(
                "stream writer pending rows exceed the limit of {max_rows} rows"
            )));
        }
        let budget_error = || {
            PyErr::new::<pyo3::exceptions::PyMemoryError, _>(format!(
                "stream writer pending rows exceed the limit of {} bytes",
                self.max_pending_bytes
            ))
        };
        let mut row = Vec::new();
        let mut accepted_bytes = self.pending_bytes;
        for item in values.try_iter()? {
            let item = item?;
            // At most one excess item is pulled to discover a too-wide row.
            // Check before conversion, which may itself allocate a string.
            validate_writer_row_columns(row.len() + 1, self.max_columns)
                .map_err(PyErr::new::<pyo3::exceptions::PyMemoryError, _>)?;
            let minimum_bytes = std::mem::size_of::<Variant>().saturating_add(
                if let Ok(text) = item.cast::<PyString>() {
                    text.to_str()?.len()
                } else {
                    0
                },
            );
            let row_bytes = accepted_bytes - self.pending_bytes;
            if self.max_row_bytes.is_some_and(|limit| {
                row_bytes
                    .checked_add(minimum_bytes)
                    .is_none_or(|bytes| bytes > limit)
            }) {
                return Err(PyErr::new::<pyo3::exceptions::PyMemoryError, _>(
                    "stream writer row exceeds max_row_bytes",
                ));
            }
            if accepted_bytes
                .checked_add(minimum_bytes)
                .is_none_or(|bytes| bytes > self.max_pending_bytes)
            {
                return Err(budget_error());
            }
            let value = crate::py_to_variant(&item)?;
            accepted_bytes = accepted_bytes
                .checked_add(estimated_variant_bytes(&value))
                .filter(|bytes| *bytes <= self.max_pending_bytes)
                .ok_or_else(budget_error)?;
            row.push(value);
        }
        if row.is_empty() {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "row must not be empty",
            ));
        }
        // The row was validated and collected above before any bytes are
        // committed; the writer serializes it and compresses on its own thread.
        let write_result = self
            .writer
            .as_mut()
            .expect("active stream writer has a writer")
            .append_row(&row);
        if let Err(error) = write_result {
            self.abort();
            return Err(PyErr::new::<pyo3::exceptions::PyIOError, _>(error));
        }
        self.pending_bytes = accepted_bytes;
        self.row_count += 1;
        Ok(())
    }
    fn close(&mut self) -> PyResult<()> {
        if !self.active {
            return Ok(());
        }
        self.active = false;
        // Finishes the ZIP, syncs it and publishes it; on failure the
        // temporary file is removed and the destination is left untouched.
        let result = self
            .writer
            .take()
            .expect("active stream writer has a writer")
            .finish();
        self.pending_bytes = 0;
        result.map_err(PyErr::new::<pyo3::exceptions::PyIOError, _>)
    }

    /// Discard temporary output without publishing; safe after close or failure.
    fn abort(&mut self) {
        self.active = false;
        // Dropping the writer closes the file, then removes it unpublished.
        self.writer = None;
        self.pending_bytes = 0;
    }
}

#[cfg(test)]
mod tests {
    use std::collections::HashMap;

    use super::{
        MAX_STREAM_ROW_BYTES, MAX_STREAM_WRITER_BYTES, append_row_token, estimated_variant_bytes,
        parse_stream_row, row_from_xml, row_from_xml_with_limit, stream_writer_from_path,
        validate_max_columns, validate_max_row_bytes, validate_max_rows, validate_max_writer_rows,
        validate_timeout_ms, validate_writer_row_columns,
    };
    use crate::Variant;

    #[test]
    fn row_parser_preserves_positions_and_shared_strings() {
        let xml = r#"<worksheet><sheetData>
            <row r="7"><c r="B7" t="s"><v>0</v></c><c r="D7"><v>42</v></c></row>
        </sheetData></worksheet>"#;
        let (_, row) = row_from_xml(xml, &["shared".to_string()]).expect("row");
        assert_eq!(row.len(), 4);
        assert!(matches!(row[0], Variant::Empty));
        assert!(matches!(&row[1], Variant::Str(value) if value == "shared"));
        assert!(matches!(row[2], Variant::Empty));
        assert!(matches!(row[3], Variant::Integer(42)));
    }

    #[test]
    fn row_parser_handles_a_row_with_inline_string() {
        let xml = r#"<worksheet><sheetData><row r="2"><c r="A2" t="inlineStr"><is><t>hello</t></is></c></row></sheetData></worksheet>"#;
        let (_, row) = row_from_xml(xml, &[]).expect("row");
        assert!(matches!(&row[0], Variant::Str(value) if value == "hello"));
    }

    #[test]
    fn row_parser_keeps_an_empty_row() {
        let xml = r#"<worksheet><sheetData><row r="9"/></sheetData></worksheet>"#;
        assert_eq!(row_from_xml(xml, &[]), Some((9, vec![])));
    }

    #[test]
    fn row_parser_accepts_whitespace_in_row_close_tag() {
        let xml = r#"<worksheet><sheetData><row r="2"><c r="A2"><v>7</v></c></row ></sheetData></worksheet>"#;
        let (_, row) = row_from_xml(xml, &[]).expect("row");
        assert!(matches!(row.first(), Some(Variant::Integer(7))));
    }

    #[test]
    fn worksheet_relationship_targets_are_normalized() {
        assert_eq!(
            crate::reader::resolve_xlsx_target("worksheets/sheet1.xml").unwrap(),
            "xl/worksheets/sheet1.xml"
        );
        assert_eq!(
            crate::reader::resolve_xlsx_target("../worksheets/sheet1.xml").unwrap(),
            "worksheets/sheet1.xml"
        );
        assert_eq!(
            crate::reader::resolve_xlsx_target("/xl/worksheets/sheet1.xml").unwrap(),
            "xl/worksheets/sheet1.xml"
        );
        assert!(crate::reader::resolve_xlsx_target("../../outside.xml").is_err());
    }

    #[test]
    fn streaming_row_buffer_rejects_unbounded_rows() {
        let mut row = Vec::new();
        assert!(append_row_token(&mut row, &[b'x'; 1024], MAX_STREAM_ROW_BYTES).is_ok());
        let remaining = MAX_STREAM_ROW_BYTES - row.len();
        assert!(append_row_token(&mut row, &vec![b'x'; remaining], MAX_STREAM_ROW_BYTES).is_ok());
        assert!(append_row_token(&mut row, b"x", MAX_STREAM_ROW_BYTES).is_err());
    }

    #[test]
    fn streaming_writer_estimate_accounts_for_nested_values() {
        let value = Variant::Array(vec![
            Variant::Str("hello".to_string()),
            Variant::Integer(42),
        ]);
        assert!(estimated_variant_bytes(&value) >= 5);
        assert!(MAX_STREAM_WRITER_BYTES > estimated_variant_bytes(&value));
    }

    #[test]
    fn streaming_writer_estimate_saturates_nested_totals() {
        let value = Variant::Array(vec![
            Variant::Record(HashMap::from([(
                "key".to_string(),
                Variant::Str("value".to_string()),
            )])),
            Variant::VbaArray(crate::types::VbaArray {
                bounds: vec![crate::types::ArrayBound { lower: 0, upper: 0 }],
                elements: vec![Variant::Str("value".to_string())],
            }),
        ]);
        assert_eq!(
            estimated_variant_bytes(&value),
            5 * std::mem::size_of::<Variant>() + 3 + 5 + 5
        );
    }

    #[test]
    fn streaming_writer_lifecycle_is_explicit_and_idempotent() {
        let path = std::env::temp_dir().join("elixcee_stream_writer_lifecycle.xlsx");
        let mut writer =
            stream_writer_from_path(path.to_str().unwrap(), Some(1024), Some(3), Some(4)).unwrap();
        assert!(!writer.closed());
        assert_eq!(writer.row_count(), 0);
        assert_eq!(writer.pending_bytes(), 0);
        assert_eq!(writer.max_pending_bytes(), 1024);
        assert_eq!(writer.max_rows(), Some(3));
        assert_eq!(writer.max_columns(), Some(4));

        writer.close().unwrap();
        assert!(writer.closed());
        writer.close().unwrap();
        let _ = std::fs::remove_file(path);
    }

    #[test]
    fn streaming_writer_rejects_missing_parent_at_open() {
        let path = std::env::temp_dir()
            .join(format!(
                "elixcee_stream_writer_missing_parent-{}",
                std::process::id()
            ))
            .join("output.xlsx");
        let error =
            match stream_writer_from_path(path.to_str().unwrap(), Some(1024), Some(3), Some(4)) {
                Ok(_) => panic!("missing parent must make opening fail"),
                Err(error) => error,
            };
        assert!(
            error.to_string().contains("No such file") || error.to_string().contains("not found")
        );
    }

    #[test]
    fn streaming_reader_rejects_a_zero_row_budget_before_opening_the_file() {
        let err = validate_max_rows(Some(0)).expect_err("zero row budget must be rejected");
        assert_eq!(err, "max_rows must be greater than zero");
    }

    #[test]
    fn streaming_writer_rejects_a_zero_row_budget_before_opening_the_file() {
        let err = validate_max_writer_rows(Some(0)).expect_err("zero row budget must be rejected");
        assert_eq!(err, "max_rows must be greater than zero");
    }

    #[test]
    fn streaming_writer_rejects_rows_wider_than_the_column_budget() {
        assert!(validate_writer_row_columns(4, Some(4)).is_ok());
        assert_eq!(
            validate_writer_row_columns(5, Some(4)).unwrap_err(),
            "stream writer row exceeds the limit of 4 columns"
        );
    }

    #[test]
    fn streaming_reader_rejects_a_zero_timeout_before_opening_the_file() {
        let err = validate_timeout_ms(Some(0)).expect_err("zero timeout must be rejected");
        assert_eq!(err, "timeout_ms must be greater than zero");
    }

    #[test]
    fn streaming_reader_classifies_terminal_worker_errors() {
        assert_eq!(
            super::PyStreamReader::error_reason("READER_CANCELED: host request"),
            "canceled"
        );
        assert_eq!(
            super::PyStreamReader::error_reason("TIMEOUT: deadline"),
            "timeout"
        );
        assert_eq!(
            super::PyStreamReader::error_reason("malformed worksheet XML"),
            "read_error"
        );
    }

    #[test]
    fn streaming_reader_rejects_a_zero_row_byte_budget_before_opening_the_file() {
        let err = validate_max_row_bytes(Some(0)).expect_err("zero byte budget must be rejected");
        assert_eq!(err, "max_row_bytes must be greater than zero");
    }

    #[test]
    fn streaming_row_buffer_honors_a_custom_byte_budget() {
        let mut row = Vec::new();
        assert!(append_row_token(&mut row, b"1234", 4).is_ok());
        assert!(append_row_token(&mut row, b"5", 4).is_err());
    }

    #[test]
    fn streaming_reader_rejects_a_zero_column_budget_before_opening_the_file() {
        let err = validate_max_columns(Some(0)).expect_err("zero column budget must be rejected");
        assert_eq!(err, "max_columns must be greater than zero");
    }

    #[test]
    fn streaming_row_parser_honors_a_custom_column_budget() {
        let xml = r#"<worksheet><sheetData><row r="1"><c r="C1"><v>7</v></c></row></sheetData></worksheet>"#;
        assert!(row_from_xml_with_limit(xml, &[], 3).is_ok());
        assert!(row_from_xml_with_limit(xml, &[], 2).is_err());
    }

    #[test]
    fn streaming_row_parser_rejects_invalid_utf8_instead_of_dropping_the_row() {
        let error = parse_stream_row(b"<row r=\"1\">\xff</row>", &[], 4, true)
            .expect_err("invalid UTF-8 must be reported");
        assert_eq!(error, "worksheet row is not valid UTF-8");
    }
}
