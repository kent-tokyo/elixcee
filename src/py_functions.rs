//! Module-level Python functions.

use super::*;

/// Shared row-major `Vec<Vec<Variant>>` -> Python nested-list conversion for
/// `get_range`/`iter_rows`.
#[cfg(feature = "python")]
pub(super) fn grid_to_py(py: Python<'_>, grid: &[Vec<Variant>]) -> PyResult<Py<PyAny>> {
    let rows = pyo3::types::PyList::empty(py);
    for row in grid {
        let py_row = pyo3::types::PyList::empty(py);
        for v in row {
            py_row.append(variant_to_py(py, v))?;
        }
        rows.append(py_row)?;
    }
    Ok(rows.into_any().unbind())
}

// ── Module-level functions ────────────────────────────────────────────────────

/// Diagnose a VBA macro against a workbook and return the stable diagnosis JSON
/// contract used by the CLI's ``diagnose`` command.
///
/// Unlike ``run_macro``, this uses strict worksheet/workbook resolution so a
/// missing reference is reported with a structured root cause instead of being
/// auto-created or silently treated as empty.
#[cfg(feature = "python")]
#[pyfunction]
#[pyo3(signature = (vba_code, macro_name, workbook_path))]
pub(super) fn diagnose_macro(
    vba_code: &str,
    macro_name: &str,
    workbook_path: &str,
) -> PyResult<String> {
    contain_panic("diagnosing macro", || {
        let program = parser::parse(vba_code)
            .map_err(|e| PyErr::new::<pyo3::exceptions::PySyntaxError, _>(e.to_string()))?;
        let programs = vec![("python".to_string(), program)];
        let diagnosis = diagnose::run_diagnosis(&programs, workbook_path, macro_name)
            .map_err(PyErr::new::<pyo3::exceptions::PyIOError, _>)?;
        let location = diagnosis
            .span
            .map(|span| diagnostics::locate(vba_code, "<vba>", span));
        let copy_location = diagnosis
            .copy_span
            .map(|span| diagnostics::locate(vba_code, "<vba>", span));
        Ok(diagnose::to_json(
            &diagnosis,
            location.as_ref(),
            copy_location.as_ref(),
        ))
    })
}

/// Run a VBA macro string and return the resulting cells as ``{(row, col): value}``.
///
/// Parameters
/// ----------
/// vba_code : str
///     Full VBA source containing the target Sub.
/// macro_name : str
///     Name of the Sub to execute.
/// on_msgbox : str
///     ``"skip"`` (default) or ``"error"``.
/// timeout_ms : int, optional
///     Maximum execution time in milliseconds. Raises ``TimeoutError`` when
///     the VM's loop deadline is exceeded.
#[cfg(feature = "python")]
#[pyfunction]
#[pyo3(signature = (vba_code, macro_name, on_msgbox = "skip", timeout_ms = None))]
pub(super) fn run_macro(
    py: Python<'_>,
    vba_code: &str,
    macro_name: &str,
    on_msgbox: &str,
    timeout_ms: Option<u64>,
) -> PyResult<Py<PyAny>> {
    let mut vm = PyVm::new(on_msgbox, timeout_ms, "en-US")?;
    vm.run(vba_code, macro_name, None)?;
    vm.cells(py)
}

/// Read one worksheet's cell values into a list of row lists, without
/// building an editable workbook.
///
/// The result is exactly what ``load_workbook(path, sheet).get_range(...)``
/// returns for the sheet's used range starting at ``A1``: one list per row
/// from row 1 to the last used row, each as long as the last used column,
/// ``None`` for empty cells, ``int``/``float``/``str``/``bool``/``ExcelError``
/// otherwise (formula cells give their cached value). Styles, formulas,
/// merges and every other workbook feature are skipped, which makes this
/// several times faster than ``load_workbook`` for bulk data.
///
/// Parameters
/// ----------
/// path : str
///     Path to a workbook (``.xlsx``, ``.xlsm``, ``.xls``, ``.ods``, ``.csv``, ...).
/// sheet : str, optional
///     Sheet name (case-insensitive). Defaults to the first sheet.
/// max_work_units : int, optional
///     Maximum conservative read-work budget. Defaults to 2 GiB-equivalent units.
/// timeout_ms : int, optional
///     Maximum read time in milliseconds.
/// cancellation : ReadCancellation, optional
///     Cooperative cancellation handle shared with another thread.
#[cfg(feature = "python")]
#[pyfunction]
#[pyo3(signature = (path, sheet = None, max_work_units = None, timeout_ms = None, cancellation = None))]
pub(super) fn read_values(
    py: Python<'_>,
    path: &str,
    sheet: Option<&str>,
    max_work_units: Option<u64>,
    timeout_ms: Option<u64>,
    cancellation: Option<PyRef<'_, PyReadCancellation>>,
) -> PyResult<Py<PyAny>> {
    contain_panic("reading values", || {
        let options = reader::ReadOptions {
            max_work_units: max_work_units.or(Some(reader::DEFAULT_READ_MAX_WORK_UNITS)),
            timeout_ms,
            cancellation: cancellation.map(|value| value.flag.clone()),
            external_links: reader::ExternalLinksPolicy::Preserve,
            limits: reader::ReadLimits::default(),
        };
        options
            .validate()
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let values = py
            .detach(|| reader::fast_values::read_sheet_values(path, sheet, &options))
            .map_err(|error| {
                if error.starts_with("sheet not found:") || error == "Workbook has no sheets" {
                    PyErr::new::<pyo3::exceptions::PyValueError, _>(error)
                } else {
                    PyErr::new::<pyo3::exceptions::PyIOError, _>(error)
                }
            })?;
        // Building ~1M fresh lists would trigger the cyclic garbage collector
        // dozens of times, each pass walking every live container, including
        // the caller's earlier results. The rows built here hold only ints,
        // floats, strings and ExcelError values, so they cannot form cycles:
        // pause automatic collection while building them, as bulk loaders
        // commonly do, and restore the caller's setting afterwards.
        let _paused = GcPause::new(py)?;
        values_to_py(py, &values)
    })
}

/// Below this many positions `get_range` keeps the cached per-cell path.
#[cfg(feature = "python")]
pub(super) const BULK_RANGE_MIN_CELLS: usize = 4096;

/// Pauses Python's automatic cyclic GC until dropped (also on error or
/// panic), restoring it only if it was enabled before.
#[cfg(feature = "python")]
pub(super) struct GcPause<'py> {
    pub(super) gc: Option<Bound<'py, PyModule>>,
}

#[cfg(feature = "python")]
impl<'py> GcPause<'py> {
    pub(super) fn new(py: Python<'py>) -> PyResult<Self> {
        let gc = py.import("gc")?;
        if gc.call_method0("isenabled")?.is_truthy()? {
            gc.call_method0("disable")?;
            Ok(Self { gc: Some(gc) })
        } else {
            Ok(Self { gc: None })
        }
    }
}

#[cfg(feature = "python")]
impl Drop for GcPause<'_> {
    fn drop(&mut self) {
        if let Some(gc) = &self.gc {
            let _ = gc.call_method0("enable");
        }
    }
}

#[cfg(feature = "python")]
pub(super) fn values_to_py(
    py: Python<'_>,
    values: &reader::fast_values::SheetValues,
) -> PyResult<Py<PyAny>> {
    use reader::fast_values::FastCell;
    {
        let cols = values.cols as usize;
        // One Python string per distinct shared string, reused by every cell
        // that refers to it.
        let mut shared: Vec<Option<Py<PyAny>>> = Vec::new();
        shared.resize_with(values.shared.len(), || None);
        let mut cells = values.cells.iter().peekable();
        let mut rows: Vec<Py<PyAny>> = Vec::with_capacity(values.rows as usize);
        let mut row_values: Vec<Py<PyAny>> = Vec::with_capacity(cols);
        for row in 1..=values.rows {
            row_values.clear();
            row_values.resize_with(cols, || py.None());
            while let Some((_, col, cell)) = cells.next_if(|(r, _, _)| *r == row) {
                let object = match cell {
                    FastCell::Int(n) => n.into_pyobject(py)?.into_any().unbind(),
                    FastCell::Float(f) => f.into_pyobject(py)?.into_any().unbind(),
                    // `read_values` is untyped: a date is its serial number.
                    FastCell::Date(f) if f.fract() == 0.0 && f.abs() < 9e15 => {
                        (*f as i64).into_pyobject(py)?.into_any().unbind()
                    }
                    FastCell::Date(f) => f.into_pyobject(py)?.into_any().unbind(),
                    FastCell::Shared(index) => shared[*index as usize]
                        .get_or_insert_with(|| {
                            pyo3::types::PyString::new(py, &values.shared[*index as usize])
                                .into_any()
                                .unbind()
                        })
                        .clone_ref(py),
                    FastCell::Slice { .. } | FastCell::Owned(_) => {
                        pyo3::types::PyString::new(py, values.text(cell))
                            .into_any()
                            .unbind()
                    }
                    FastCell::Bool(b) => variant_to_py(py, &Variant::Boolean(*b)),
                    FastCell::Error(e) => variant_to_py(py, &Variant::Error(e.clone())),
                };
                row_values[*col as usize - 1] = object;
            }
            rows.push(
                pyo3::types::PyList::new(py, row_values.drain(..))?
                    .into_any()
                    .unbind(),
            );
        }
        Ok(pyo3::types::PyList::new(py, rows)?.into_any().unbind())
    }
}

/// Load cell data from a spreadsheet file (.xlsx / .xlsm / .ods) into a new ``Vm``.
///
/// The VBA source code is **not** extracted from the file — pass it separately
/// to ``vm.run()``.
///
/// Parameters
/// ----------
/// path : str
///     Path to the spreadsheet file (.xlsx, .xls, .ods, .csv, ...).
/// sheet : str, optional
///     Sheet name to read. Defaults to the first sheet.
/// on_msgbox : str, optional
///     ``"skip"`` (default) or ``"error"``.
/// max_work_units : int, optional
///     Maximum conservative read-work budget. Defaults to 2 GiB-equivalent units.
/// timeout_ms : int, optional
///     Maximum workbook-read time in milliseconds.
/// cancellation : ReadCancellation, optional
///     Cooperative cancellation handle shared with another thread.
/// external_links : str, optional
///     ``"preserve"`` (default) keeps external-link parts for round-trip only;
///     ``"reject"`` fails closed; ``"drop"`` removes external-link parts on save.
/// formula_locale : str, optional
///     ``"en-US"`` (default) or ``"ja-JP"``; used by recalculation and macros.
#[cfg(feature = "python")]
#[pyfunction]
#[pyo3(signature = (path, sheet = None, on_msgbox = "skip", max_work_units = None, timeout_ms = None, cancellation = None, external_links = "preserve", formula_locale = "en-US"))]
#[allow(clippy::too_many_arguments)]
pub(super) fn load_workbook(
    path: &str,
    sheet: Option<&str>,
    on_msgbox: &str,
    max_work_units: Option<u64>,
    timeout_ms: Option<u64>,
    cancellation: Option<PyRef<'_, PyReadCancellation>>,
    external_links: &str,
    formula_locale: &str,
) -> PyResult<PyVm> {
    contain_panic("loading workbook", || {
        let formula_locale = crate::py_vm::parse_formula_locale(formula_locale)?;
        let external_links = match external_links.to_ascii_lowercase().as_str() {
            "preserve" => reader::ExternalLinksPolicy::Preserve,
            "reject" => reader::ExternalLinksPolicy::Reject,
            "drop" => reader::ExternalLinksPolicy::Drop,
            _ => {
                return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                    "external_links must be 'preserve', 'reject', or 'drop'",
                ));
            }
        };
        let options = reader::ReadOptions {
            max_work_units: max_work_units.or(Some(reader::DEFAULT_READ_MAX_WORK_UNITS)),
            timeout_ms,
            cancellation: cancellation.map(|value| value.flag.clone()),
            external_links,
            limits: reader::ReadLimits::default(),
        };
        options
            .validate()
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let workbook = reader::read_workbook_for_vm(path, &options)
            .map_err(PyErr::new::<pyo3::exceptions::PyIOError, _>)?;
        let sheets = workbook.sheets;

        if sheets.is_empty() {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "Workbook has no sheets",
            ));
        }

        // The core reads text or HTML saved under an OOXML name; Python
        // callers keep getting an error for it (openpyxl raises
        // InvalidFileException).
        if reader::has_ooxml_extension(path) && reader::lacks_ooxml_parts(path) {
            return Err(PyErr::new::<pyo3::exceptions::PyIOError, _>(format!(
                "{path} is not an Office Open XML package"
            )));
        }

        let mut vm = Vm::new();
        vm.error_on_msgbox = on_msgbox == "error";
        vm.xl.external_links_policy = external_links;
        vm.set_formula_locale(formula_locale);
        vm.set_workbook_date1904(
            reader::xlsx_date1904_for_path(path)
                .map_err(PyErr::new::<pyo3::exceptions::PyIOError, _>)?,
        );
        vm.populate_from_loaded(sheets);
        vm.set_loaded_opaque_errors(workbook.opaque_errors);
        vm.set_loaded_array_formulas(workbook.array_formulas);
        if reader::lacks_ooxml_parts(path) {
            vm.queue_loaded_number_formats_for_save();
        }
        vm.xl.loaded_workbook_path = Some(path.to_string());
        vm.xl.loaded_sheet_shells = workbook.sheet_shells;
        vm.set_loaded_outlines(workbook.sheet_outlines);
        vm.set_loaded_rich_strings(workbook.sheet_rich_strings);
        vm.load_sheet_code_names(path)
            .map_err(PyErr::new::<pyo3::exceptions::PyIOError, _>)?;
        vm.load_simple_defined_names(path)
            .map_err(PyErr::new::<pyo3::exceptions::PyIOError, _>)?;

        if reader::lacks_cached_values(path) {
            // A formula this engine cannot evaluate just stays without a value.
            let _ = vm.recalculate_all();
        }

        if let Some(s) = sheet {
            vm.set_active_sheet(&s.to_lowercase())
                .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        }

        Ok(PyVm {
            inner: vm,
            timeout_ms: None,
            program_cache: None,
            last_termination_class: None,
            #[cfg(test)]
            program_parse_count: 0,
        })
    })
}

/// Decrypt a password-protected ``.xlsx``/``.xlsm`` held in ``data`` and
/// return the plain package. Write it to a file, or wrap it in ``io.BytesIO``,
/// to open it. Raises ``ValueError`` for a wrong password, or for data that is
/// not an AES-encrypted workbook. The integrity checksum is not verified.
#[cfg(feature = "python")]
#[pyfunction]
pub(super) fn decrypt_workbook<'py>(
    py: Python<'py>,
    data: &[u8],
    password: &str,
) -> PyResult<Bound<'py, pyo3::types::PyBytes>> {
    let plain = contain_panic("decrypting workbook", || {
        py.detach(|| reader::decrypt_workbook(data, password))
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    })?;
    Ok(pyo3::types::PyBytes::new(py, &plain))
}

#[cfg(feature = "python")]
#[pyfunction]
pub(super) fn hello() -> &'static str {
    "Hello from elixcee (Rust)!"
}

// ── save_workbook implementation ─────────────────────────────────────────────

/// Checks an ``.xlsx``/``.xlsm`` package for the structural problems that make
/// Excel offer to repair a file: missing parts or content types, dangling
/// relationships, malformed XML, invalid or duplicate sheet names, rows and
/// cells out of order, out-of-range shared-string and style indexes,
/// overlapping merges and tables, and worksheet elements out of schema order.
///
/// Returns a list of dicts with ``severity`` (``"error"`` or ``"warning"``),
/// ``part``, ``code`` and ``message``; an empty list means none of these
/// problems were found. Raises ``ValueError`` if the file is not a ZIP archive
/// and ``OSError`` if it cannot be read.
#[cfg(feature = "python")]
#[pyfunction]
#[pyo3(name = "validate")]
pub(super) fn validate_workbook<'py>(
    py: Python<'py>,
    path: &str,
) -> PyResult<Vec<Bound<'py, PyDict>>> {
    if let Err(e) = std::fs::metadata(path) {
        return Err(PyErr::new::<pyo3::exceptions::PyOSError, _>(format!(
            "{path}: {e}"
        )));
    }
    let findings = py
        .detach(|| validate::validate_path(path))
        .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
    findings
        .into_iter()
        .map(|f| {
            let d = PyDict::new(py);
            d.set_item("severity", f.severity.as_str())?;
            d.set_item("part", f.part)?;
            d.set_item("code", f.code)?;
            d.set_item("message", f.message)?;
            Ok(d)
        })
        .collect()
}

/// Repairs a damaged ``.xlsx``/``.xlsm`` package and writes the result to
/// ``output`` (default: ``<name>.repaired.<ext>`` next to the input). The
/// input is never changed; an existing ``output`` is replaced only with
/// ``overwrite=True``.
///
/// Returns a dict: ``output`` (the path written), ``ok`` (no ``validate``
/// errors remain), ``errors_before`` (``None`` when the input was not even a
/// readable ZIP), ``errors``, ``actions`` (dicts with ``part``, ``code`` and
/// ``message`` for every change made) and ``remaining`` (``validate``
/// findings on the result). Raises ``ValueError`` when nothing could be
/// recovered or the output is the input, and ``OSError`` when a file cannot
/// be read or written.
#[cfg(feature = "python")]
#[pyfunction]
#[pyo3(name = "repair", signature = (path, output = None, overwrite = false))]
pub(super) fn repair_workbook<'py>(
    py: Python<'py>,
    path: &str,
    output: Option<&str>,
    overwrite: bool,
) -> PyResult<Bound<'py, PyDict>> {
    if let Err(e) = std::fs::metadata(path) {
        return Err(PyErr::new::<pyo3::exceptions::PyOSError, _>(format!(
            "{path}: {e}"
        )));
    }
    let output = output
        .map(str::to_string)
        .unwrap_or_else(|| repair::default_output_path(path));
    let outcome = py
        .detach(|| repair::repair_path(path, &output, overwrite))
        .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
    let finding = |f: &validate::Finding| -> PyResult<Bound<'py, PyDict>> {
        let d = PyDict::new(py);
        d.set_item("severity", f.severity.as_str())?;
        d.set_item("part", &f.part)?;
        d.set_item("code", f.code)?;
        d.set_item("message", &f.message)?;
        Ok(d)
    };
    let actions = outcome
        .actions
        .iter()
        .map(|a| {
            let d = PyDict::new(py);
            d.set_item("part", &a.part)?;
            d.set_item("code", a.code)?;
            d.set_item("message", &a.message)?;
            Ok(d)
        })
        .collect::<PyResult<Vec<_>>>()?;
    let remaining = outcome
        .remaining
        .iter()
        .map(finding)
        .collect::<PyResult<Vec<_>>>()?;
    let errors = outcome.remaining_errors();
    let before = outcome.before.as_ref().map(|f| {
        f.iter()
            .filter(|f| f.severity == validate::Severity::Error)
            .count()
    });
    let result = PyDict::new(py);
    result.set_item("output", output)?;
    result.set_item("ok", errors == 0)?;
    result.set_item("errors_before", before)?;
    result.set_item("errors", errors)?;
    result.set_item("actions", actions)?;
    result.set_item("remaining", remaining)?;
    Ok(result)
}

#[cfg(feature = "python")]
#[pyfunction]
#[pyo3(signature = (path, sheet = None, include_row_numbers = false, max_rows = None, max_row_bytes = None, max_columns = None, timeout_ms = None, cancellation = None))]
#[allow(clippy::too_many_arguments)] // Public Python signature is append-only for compatibility.
pub(super) fn open_stream(
    path: &str,
    sheet: Option<&str>,
    include_row_numbers: bool,
    max_rows: Option<usize>,
    max_row_bytes: Option<usize>,
    max_columns: Option<usize>,
    timeout_ms: Option<u64>,
    cancellation: Option<PyRef<'_, PyReadCancellation>>,
) -> PyResult<stream::PyStreamReader> {
    stream::stream_reader_from_path(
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

#[cfg(feature = "python")]
#[pyfunction]
#[pyo3(signature = (path, max_pending_bytes = None, max_rows = None, max_columns = None, *, sheet_name = None, column_widths = None, number_formats = None, header_bold = false, freeze_header = false, autofilter = false))]
#[allow(clippy::too_many_arguments)]
pub(super) fn create_stream(
    path: &str,
    max_pending_bytes: Option<usize>,
    max_rows: Option<usize>,
    max_columns: Option<usize>,
    sheet_name: Option<String>,
    column_widths: Option<Vec<Option<f64>>>,
    number_formats: Option<Vec<Option<String>>>,
    header_bold: bool,
    freeze_header: bool,
    autofilter: bool,
) -> PyResult<stream::PyStreamWriter> {
    let format = stream::WriterFormat {
        sheet_name,
        column_widths,
        number_formats,
        header_bold,
        freeze_header,
        autofilter,
    };
    stream::stream_writer_from_path(path, max_pending_bytes, max_rows, max_columns, format)
}

/// Append-only output with separate per-row and cumulative work admission limits.
#[cfg(feature = "python")]
#[pyfunction]
#[pyo3(signature = (path, *, max_row_bytes = 16_777_216, max_work_bytes = 1_073_741_824, max_rows = 1_048_576, max_columns = 16_384, sheet_name = None, column_widths = None, number_formats = None, header_bold = false, freeze_header = false, autofilter = false))]
#[allow(clippy::too_many_arguments)]
pub(super) fn create_stream_bounded(
    path: &str,
    max_row_bytes: usize,
    max_work_bytes: usize,
    max_rows: usize,
    max_columns: usize,
    sheet_name: Option<String>,
    column_widths: Option<Vec<Option<f64>>>,
    number_formats: Option<Vec<Option<String>>>,
    header_bold: bool,
    freeze_header: bool,
    autofilter: bool,
) -> PyResult<stream::PyStreamWriter> {
    let format = stream::WriterFormat {
        sheet_name,
        column_widths,
        number_formats,
        header_bold,
        freeze_header,
        autofilter,
    };
    stream::bounded_writer_from_path(
        path,
        max_row_bytes,
        max_work_bytes,
        max_rows,
        max_columns,
        format,
    )
}
