//! Forward-only row streaming for large XLSX files (0.25.0).
//!
//! The normal `Vm` intentionally remains a random-access, fully mutable model. This
//! module wraps the Rust row reader (`reader::rows::RowReader`), whose worker owns
//! the ZIP entry and sends one decoded row at a time, so callers do not need to
//! materialize a workbook.

use std::sync::{
    Arc, Mutex,
    atomic::{AtomicBool, Ordering},
    mpsc::RecvTimeoutError,
};
use std::time::Duration;

use pyo3::prelude::*;
use pyo3::types::{PyAny, PyList, PyString};

use crate::reader::SheetCell;
use crate::reader::rows::{RowEvent, RowReader, RowReaderOptions};
use crate::{Variant, variant_to_py};

/// Refuse an unterminated or hostile worksheet row before it can grow without bound.
/// This keeps the forward-only API bounded even when given malformed XML.
#[cfg(test)]
const MAX_STREAM_ROW_BYTES: usize = crate::reader::rows::DEFAULT_MAX_ROW_BYTES;
/// Cumulative accepted-value budget for the append-only writer. Rows are written
/// directly to ZIP; this is an admission limit, not a measurement of retained RSS.
const MAX_STREAM_WRITER_BYTES: usize = 64 * 1024 * 1024;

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

fn cell_variant(cell: Option<&SheetCell>) -> Variant {
    match cell {
        None => Variant::Empty,
        Some(SheetCell::Integer(v)) => Variant::Integer(*v),
        Some(SheetCell::Float(v)) => Variant::Float(*v),
        Some(SheetCell::Str(v)) => Variant::Str(v.clone()),
        Some(SheetCell::Bool(v)) => Variant::Boolean(*v),
        Some(SheetCell::Error(v)) => Variant::Error(v.clone()),
    }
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
    reader: Option<Mutex<RowReader>>,
    include_row_numbers: bool,
    timeout_ms: Option<u64>,
    rows_read: usize,
    termination_reason: Option<String>,
    cancellation: Option<Arc<AtomicBool>>,
}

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
    let defaults = RowReaderOptions::default();
    let options = RowReaderOptions {
        max_rows,
        max_row_bytes: max_row_bytes.unwrap_or(defaults.max_row_bytes),
        max_columns: max_columns.unwrap_or(defaults.max_columns),
        cancellation: cancellation.clone(),
        ..defaults
    };
    let reader = RowReader::open(path, sheet, options)
        .map_err(PyErr::new::<pyo3::exceptions::PyIOError, _>)?;
    Ok(PyStreamReader {
        reader: Some(Mutex::new(reader)),
        include_row_numbers,
        timeout_ms,
        rows_read: 0,
        termination_reason: None,
        cancellation,
    })
}

impl PyStreamReader {
    fn receive_next(&self) -> Result<Option<RowEvent>, RecvTimeoutError> {
        let Some(reader) = &self.reader else {
            return Ok(None);
        };
        let mut reader = reader.lock().expect("stream reader mutex poisoned");
        reader.next_event(self.timeout_ms.map(Duration::from_millis))
    }

    fn limit_was_reached(&self) -> bool {
        self.reader.as_ref().is_some_and(|reader| {
            reader
                .lock()
                .expect("stream reader mutex poisoned")
                .limit_reached()
        })
    }

    fn terminate(&mut self, reason: &str) {
        self.reader = None;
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
        if self.reader.is_some() {
            self.terminate("closed");
        }
    }
    /// Whether this reader has been explicitly closed or exhausted.
    #[getter]
    fn closed(&self) -> bool {
        self.reader.is_none()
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
    /// Cell-type flags for the last row, aligned with the returned values.
    #[getter]
    fn _row_metadata(&self) -> Vec<(bool, bool, bool, bool)> {
        self.reader.as_ref().map_or_else(Vec::new, |reader| {
            reader
                .lock()
                .expect("stream reader mutex poisoned")
                .row_meta()
                .iter()
                .map(|cell| (cell.iso_date, cell.error, cell.formula, cell.formula_cached))
                .collect()
        })
    }
    fn _enable_formula_metadata(&mut self) {
        if let Some(reader) = &self.reader {
            reader
                .lock()
                .expect("stream reader mutex poisoned")
                .enable_formula_metadata();
        }
    }
    /// Workbook date system from the same reader that returns the rows.
    #[getter]
    fn _date1904(&self) -> Option<bool> {
        self.reader.as_ref().map(|reader| {
            reader
                .lock()
                .expect("stream reader mutex poisoned")
                .date1904()
        })
    }
    fn __iter__(slf: PyRef<'_, Self>) -> PyRef<'_, Self> {
        slf
    }
    fn __next__(&mut self, py: Python<'_>) -> PyResult<Option<Py<PyAny>>> {
        if self.reader.is_none() {
            return Ok(None);
        }
        if self.canceled() {
            self.terminate("canceled");
            return Err(PyErr::new::<pyo3::exceptions::PyInterruptedError, _>(
                "workbook stream was canceled",
            ));
        }
        match self.receive_next() {
            Ok(None) => {
                let reason = if self.limit_was_reached() {
                    "max_rows"
                } else {
                    "eof"
                };
                self.terminate(reason);
                Ok(None)
            }
            Ok(Some(RowEvent::Row(row))) => {
                let values = PyList::new(
                    py,
                    row.cells
                        .iter()
                        .map(|cell| variant_to_py(py, &cell_variant(cell.as_ref()))),
                )?
                .into_any()
                .unbind();
                self.rows_read += 1;
                if self.include_row_numbers {
                    Ok(Some(
                        (row.row, values).into_pyobject(py)?.into_any().unbind(),
                    ))
                } else {
                    Ok(Some(values))
                }
            }
            Ok(Some(RowEvent::Error(err))) => {
                let reason = Self::error_reason(&err);
                self.terminate(reason);
                if reason == "canceled" {
                    Err(PyErr::new::<pyo3::exceptions::PyInterruptedError, _>(err))
                } else {
                    Err(PyErr::new::<pyo3::exceptions::PyIOError, _>(err))
                }
            }
            Ok(Some(RowEvent::Internal(err))) => {
                self.terminate("internal_error");
                Err(crate::InternalError::new_err(err))
            }
            Ok(Some(RowEvent::Done | RowEvent::Rows(_))) => {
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

/// Python's writer formatting options (`sheet_name`, `column_widths`,
/// `number_formats`, `header_bold`, `freeze_header`, `autofilter`), as
/// [`crate::stream_writer::StreamOptions`]. Invalid values are a
/// `ValueError`, raised before the output file is touched.
pub(crate) struct WriterFormat {
    pub sheet_name: Option<String>,
    pub column_widths: Option<Vec<Option<f64>>>,
    pub number_formats: Option<Vec<Option<String>>>,
    pub header_bold: bool,
    pub freeze_header: bool,
    pub autofilter: bool,
}

impl WriterFormat {
    pub(crate) fn none() -> Self {
        Self {
            sheet_name: None,
            column_widths: None,
            number_formats: None,
            header_bold: false,
            freeze_header: false,
            autofilter: false,
        }
    }

    fn options(self) -> PyResult<crate::stream_writer::StreamOptions> {
        use crate::stream_writer::{Column, HeaderStyle, StreamOptions};
        let value_error = PyErr::new::<pyo3::exceptions::PyValueError, _>;
        let widths = self.column_widths.unwrap_or_default();
        let formats = self.number_formats.unwrap_or_default();
        let count = widths.len().max(formats.len());
        let columns = (0..count)
            .map(|index| Column {
                width: widths.get(index).copied().flatten(),
                number_format: formats.get(index).cloned().flatten(),
            })
            .collect();
        let options = StreamOptions {
            sheet_name: self.sheet_name.unwrap_or_else(|| "Sheet1".to_string()),
            font: None,
            columns,
            header: HeaderStyle {
                bold: self.header_bold,
                freeze: self.freeze_header,
                autofilter: self.autofilter,
            },
        };
        options.validate().map_err(value_error)?;
        Ok(options)
    }
}

pub(crate) fn stream_writer_from_path(
    path: &str,
    max_pending_bytes: Option<usize>,
    max_rows: Option<usize>,
    max_columns: Option<usize>,
    format: WriterFormat,
) -> PyResult<PyStreamWriter> {
    let max_pending_bytes = max_pending_bytes.unwrap_or(MAX_STREAM_WRITER_BYTES);
    if max_pending_bytes == 0 {
        return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
            "max_pending_bytes must be greater than zero",
        ));
    }
    validate_max_writer_rows(max_rows).map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
    validate_max_columns(max_columns).map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
    let options = format.options()?;
    let writer = crate::stream_writer::XlsxStreamWriter::create_with(path, options)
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
    format: WriterFormat,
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
        format,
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
        stream_writer_from_path(
            path,
            max_pending_bytes,
            max_rows,
            max_columns,
            WriterFormat::none(),
        )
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
        // A date/time cell's number format (see `py_to_cell`).
        let mut formats: Vec<Option<&'static str>> = Vec::new();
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
            // A new workbook uses the 1900 date system.
            let (value, date_format) = crate::py_to_cell(&item, false)?;
            if date_format.is_some() {
                formats.resize(row.len(), None);
                formats.push(date_format);
            }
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
            .append_row_with_formats(&row, &formats);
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
        MAX_STREAM_ROW_BYTES, MAX_STREAM_WRITER_BYTES, cell_variant, estimated_variant_bytes,
        stream_writer_from_path, validate_max_columns, validate_max_row_bytes, validate_max_rows,
        validate_max_writer_rows, validate_timeout_ms, validate_writer_row_columns,
    };
    use crate::Variant;
    use crate::reader::rows::{SharedStrings, append_row_token, parse_row};

    /// The first `<row>` of `xml`, as the Python reader returns it.
    fn row_from_xml(xml: &str, shared: &[String]) -> Option<(u32, Vec<Variant>)> {
        row_from_xml_with_limit(xml, shared, usize::MAX).ok()
    }

    fn row_from_xml_with_limit(
        xml: &str,
        shared: &[String],
        max_columns: usize,
    ) -> Result<(u32, Vec<Variant>), String> {
        let start = xml.find("<row").expect("a row");
        let end = xml.find("</sheetData>").unwrap_or(xml.len());
        let shared = SharedStrings::from(shared.to_vec());
        let row = parse_row(
            &xml.as_bytes()[start..end],
            &shared,
            max_columns,
            true,
            0,
            &mut Vec::new(),
        )?;
        Ok((
            row.row,
            row.cells
                .iter()
                .map(|cell| cell_variant(cell.as_ref()))
                .collect(),
        ))
    }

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
        let value = Variant::Array(vec![Variant::Str("hello".into()), Variant::Integer(42)].into());
        assert!(estimated_variant_bytes(&value) >= 5);
        assert!(MAX_STREAM_WRITER_BYTES > estimated_variant_bytes(&value));
    }

    #[test]
    fn streaming_writer_estimate_saturates_nested_totals() {
        let value = Variant::Array(
            vec![
                Variant::Record(Box::new(HashMap::from([(
                    "key".to_string(),
                    Variant::Str("value".into()),
                )]))),
                Variant::VbaArray(Box::new(crate::types::VbaArray {
                    bounds: vec![crate::types::ArrayBound { lower: 0, upper: 0 }],
                    elements: vec![Variant::Str("value".into())],
                })),
            ]
            .into(),
        );
        assert_eq!(
            estimated_variant_bytes(&value),
            5 * std::mem::size_of::<Variant>() + 3 + 5 + 5
        );
    }

    #[test]
    fn streaming_writer_lifecycle_is_explicit_and_idempotent() {
        let path = std::env::temp_dir().join("elixcee_stream_writer_lifecycle.xlsx");
        let mut writer = stream_writer_from_path(
            path.to_str().unwrap(),
            Some(1024),
            Some(3),
            Some(4),
            super::WriterFormat::none(),
        )
        .unwrap();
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
        let error = match stream_writer_from_path(
            path.to_str().unwrap(),
            Some(1024),
            Some(3),
            Some(4),
            super::WriterFormat::none(),
        ) {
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
        let error = parse_row(
            b"<row r=\"1\">\xff</row>",
            &SharedStrings::from(Vec::new()),
            4,
            true,
            0,
            &mut Vec::new(),
        )
        .expect_err("invalid UTF-8 must be reported");
        assert_eq!(error, "worksheet row is not valid UTF-8");
    }
}
