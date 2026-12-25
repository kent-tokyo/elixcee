//! The Python `Vm` class.

use super::*;

/// VBA execution engine. Create one, pre-populate cells with ``set_cell``,
/// run a macro with ``run``, then read results via ``get_cell`` / ``cells``.
#[cfg(feature = "python")]
#[pyclass(name = "Vm")]
pub struct PyVm {
    pub(super) inner: Vm,
    pub(super) timeout_ms: Option<u64>,
    pub(super) program_cache: Option<(String, parser::Program)>,
    pub(super) last_termination_class: Option<String>,
    #[cfg(test)]
    pub(super) program_parse_count: u32,
}

#[cfg(feature = "python")]
pub(super) fn record_termination(vm: &mut PyVm, class: &'static str) {
    vm.last_termination_class = Some(class.to_owned());
}

#[cfg(feature = "python")]
pub(super) fn record_error_termination(vm: &mut PyVm, message: &str) {
    let failure = vm.inner.take_runtime_failure();
    let class = if message.starts_with("TIMEOUT:") {
        "timeout"
    } else if message.starts_with("CANCELED:") {
        "canceled"
    } else if matches!(
        failure,
        Some(RuntimeFailureKind::SecurityBlockedExternalEffect | RuntimeFailureKind::MsgBoxBlocked)
    ) {
        "policy_blocked"
    } else if message.starts_with("Parse error") || message.starts_with("parse error") {
        "parse_error"
    } else {
        "runtime_error"
    };
    record_termination(vm, class);
}

#[cfg(feature = "python")]
pub(super) fn exception_for_error(message: String) -> PyErr {
    if message.starts_with("TIMEOUT:") {
        PyErr::new::<pyo3::exceptions::PyTimeoutError, _>(message)
    } else {
        PyErr::new::<pyo3::exceptions::PyRuntimeError, _>(message)
    }
}

#[cfg(feature = "python")]
pub(super) fn validate_execution_timeout_ms(timeout_ms: Option<u64>) -> PyResult<()> {
    if timeout_ms == Some(0) {
        Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
            "timeout_ms must be greater than zero",
        ))
    } else {
        Ok(())
    }
}

#[cfg(feature = "python")]
impl PyVm {
    /// Gives each `(row, col, code)` cell Python just wrote a date or time
    /// into a date number format, unless it already shows dates (a cell
    /// formatted `dd/mm/yyyy` keeps that format, as in openpyxl).
    pub(super) fn apply_date_formats(&mut self, key: &str, cells: &[(u32, u32, &str)]) {
        for &(row, col, code) in cells {
            let shows_dates = self
                .inner
                .cell_number_format_on_sheet(key, row, col)
                .is_some_and(crate::delimited::is_date_format);
            if !shows_dates {
                self.inner
                    .set_number_format_on_sheet(key, row, col, row, col, code);
            }
        }
    }
}

#[cfg(feature = "python")]
#[pymethods]
impl PyVm {
    /// Return the stable category for the most recent Python execution.
    /// This is ``None`` before the first execution, and does not replace the
    /// existing Python exception raised for a failed execution.
    #[getter]
    pub(super) fn last_termination_class(&self) -> Option<String> {
        self.last_termination_class.clone()
    }

    /// Statements the most recent run reached but elixcee does not model, so
    /// they had no effect. Each is a dict with ``code`` (``"I1002"``),
    /// ``reason``, ``line``/``column`` (1-based, or ``None``) and ``count``.
    /// An empty list means no effect was dropped.
    #[getter]
    pub(super) fn skipped(&self, py: Python<'_>) -> PyResult<Py<PyAny>> {
        let list = PyList::empty(py);
        let source = self
            .program_cache
            .as_ref()
            .map(|(source, _)| source.as_str());
        let push = |reason: &str, span: Option<parser::SourceSpan>, count: u64| -> PyResult<()> {
            let item = PyDict::new(py);
            item.set_item("code", "I1002")?;
            item.set_item("reason", reason)?;
            let location = match (span, source) {
                (Some(span), Some(source)) => Some(diagnostics::locate(source, "", span)),
                _ => None,
            };
            item.set_item("line", location.as_ref().map(|l| l.line))?;
            item.set_item("column", location.as_ref().map(|l| l.column))?;
            item.set_item("count", count)?;
            list.append(item)
        };
        for s in self.inner.skipped_statements() {
            push(&s.reason, s.span, s.count)?;
        }
        if self.inner.skipped_overflow() > 0 {
            push(
                "more skipped statements not listed",
                None,
                self.inner.skipped_overflow(),
            )?;
        }
        Ok(list.into_any().unbind())
    }

    /// When true, a run fails with ``RuntimeError`` (code E1013) on the first
    /// statement elixcee does not model instead of skipping it. Default false.
    #[getter]
    pub(super) fn fail_on_unsupported(&self) -> bool {
        self.inner.fail_on_unsupported
    }

    #[setter]
    pub(super) fn set_fail_on_unsupported(&mut self, value: bool) {
        self.inner.fail_on_unsupported = value;
    }

    #[new]
    #[pyo3(signature = (on_msgbox = "skip", timeout_ms = None))]
    pub(super) fn new(on_msgbox: &str, timeout_ms: Option<u64>) -> PyResult<Self> {
        validate_execution_timeout_ms(timeout_ms)?;
        let mut vm = Vm::new();
        vm.error_on_msgbox = on_msgbox == "error";
        Ok(PyVm {
            inner: vm,
            timeout_ms,
            program_cache: None,
            last_termination_class: None,
            #[cfg(test)]
            program_parse_count: 0,
        })
    }

    /// Attach a host-owned cooperative cancellation handle to VBA execution and
    /// recalculation. Passing ``None`` clears the handle; the same handle may be
    /// canceled from another Python thread while a batch is running.
    pub(super) fn set_cancellation(&mut self, cancellation: Option<PyRef<'_, PyReadCancellation>>) {
        self.inner
            .set_cancellation(cancellation.map(|value| value.flag.clone()));
    }

    /// Configure deterministic VBA value/execution budgets for this VM.
    /// Explicit ``None`` disables that individual budget. Omitted values use
    /// the safe defaults, so changing one limit never disables the others.
    #[pyo3(signature = (max_instructions = 10000000, max_call_depth = 256, max_string_bytes = 16777216, max_array_elements = 10000000, max_cells = 5000000))]
    pub(super) fn set_budgets(
        &mut self,
        max_instructions: Option<u64>,
        max_call_depth: Option<usize>,
        max_string_bytes: Option<usize>,
        max_array_elements: Option<usize>,
        max_cells: Option<usize>,
    ) -> PyResult<()> {
        if max_instructions == Some(0) {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "max_instructions must be greater than zero",
            ));
        }
        if max_call_depth == Some(0) {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "max_call_depth must be greater than zero",
            ));
        }
        if max_string_bytes == Some(0) {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "max_string_bytes must be greater than zero",
            ));
        }
        if max_array_elements == Some(0) {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "max_array_elements must be greater than zero",
            ));
        }
        if max_cells == Some(0) {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "max_cells must be greater than zero",
            ));
        }
        self.inner.max_instructions = max_instructions;
        self.inner.max_call_depth = max_call_depth;
        self.inner.max_string_bytes = max_string_bytes;
        self.inner.max_array_elements = max_array_elements;
        self.inner.max_cells = max_cells;
        Ok(())
    }

    /// Enable a bounded, redaction-safe execution trace. Trace records never
    /// include cell values or formulas and are available through
    /// :meth:`take_trace` after :meth:`run` returns (including on failure).
    #[pyo3(signature = (execution_id, source_hash, max_events = 4096, max_bytes = 262144))]
    pub(super) fn enable_trace(
        &mut self,
        execution_id: &str,
        source_hash: &str,
        max_events: usize,
        max_bytes: usize,
    ) -> PyResult<()> {
        if max_events == 0 {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "max_events must be greater than zero",
            ));
        }
        if max_bytes == 0 {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "max_bytes must be greater than zero",
            ));
        }
        self.inner
            .enable_trace_with_limits(execution_id, source_hash, max_events, max_bytes);
        Ok(())
    }

    /// Select the headless policy for a failed ``Debug.Assert``. ``"ignore"``
    /// preserves VBA batch compatibility; ``"error"`` returns a runtime
    /// failure instead of attempting GUI/VBE break behavior.
    pub(super) fn set_debug_assert_policy(&mut self, policy: &str) -> PyResult<()> {
        self.inner.debug_assert_policy = match policy.to_ascii_lowercase().as_str() {
            "ignore" => crate::vm::DebugAssertPolicy::Ignore,
            "error" => crate::vm::DebugAssertPolicy::Error,
            _ => {
                return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                    "debug assert policy must be 'ignore' or 'error'",
                ));
            }
        };
        Ok(())
    }

    /// Queue answers for ``InputBox`` / ``Application.InputBox``, used in
    /// order. Without an answer, ``InputBox`` returns its ``Default`` (or
    /// ``""``) and ``Application.InputBox`` its ``Default`` (or ``False``).
    pub(super) fn set_input_box_responses(&mut self, responses: Vec<String>) {
        self.inner.input_box_responses = responses.into();
    }

    /// Let ``Dir`` list files under ``path`` only. ``Dir`` is disabled by
    /// default and raises a ``SECURITY: blocked external VBA effect`` error.
    pub(super) fn allow_dir(&mut self, path: &str) -> PyResult<()> {
        self.inner
            .allow_dir(path)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Disable ``Dir`` again (the default).
    pub(super) fn disallow_dir(&mut self) {
        self.inner.disallow_dir();
    }

    /// Make another workbook available to the macro as
    /// ``Workbooks("<file name>")`` and ``Workbooks.Open(".../<file name>")``.
    /// Only cell values are read. Opening any other file stays a
    /// ``SECURITY: blocked external VBA effect`` error, and nothing is ever
    /// written back to ``path``. Returns the workbook's name.
    pub(super) fn add_workbook(&mut self, py: Python<'_>, path: &str) -> PyResult<String> {
        let inner = &mut self.inner;
        py.detach(|| inner.add_host_workbook_file(path))
            .map_err(PyErr::new::<pyo3::exceptions::PyIOError, _>)
    }

    /// Cell values of a sheet in a workbook added with ``add_workbook``
    /// (including what a macro wrote there): ``{(row, col): value}``.
    pub(super) fn workbook_cells(
        &self,
        py: Python<'_>,
        workbook: &str,
        sheet: &str,
    ) -> PyResult<Py<PyAny>> {
        let cells = self
            .inner
            .host_workbook_cells(workbook, sheet)
            .ok_or_else(|| {
                PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                    "no sheet '{}' in workbook '{}'",
                    sheet, workbook
                ))
            })?;
        let dict = PyDict::new(py);
        for ((row, col), content) in cells {
            if !matches!(content.value, Variant::Empty) {
                dict.set_item((*row, *col), variant_to_py(py, &content.value))?;
            }
        }
        Ok(dict.into_any().unbind())
    }

    /// Drain the redaction-safe execution trace as a list of dictionaries.
    pub(super) fn take_trace(&mut self, py: Python<'_>) -> PyResult<Py<PyAny>> {
        let events = PyList::empty(py);
        for event in self.inner.take_trace() {
            let item = PyDict::new(py);
            item.set_item("sequence", event.sequence)?;
            item.set_item("execution_id", event.execution_id)?;
            item.set_item("source_hash", event.source_hash)?;
            item.set_item("kind", event.kind)?;
            item.set_item("procedure", event.procedure)?;
            let span = event.span.map(|span| {
                let value = PyDict::new(py);
                value.set_item("start", span.start)?;
                value.set_item("end", span.end)?;
                Ok::<_, PyErr>(value.unbind().into_any())
            });
            match span {
                Some(value) => item.set_item("span", value?)?,
                None => item.set_item("span", py.None())?,
            }
            item.set_item("detail", event.detail)?;
            events.append(item)?;
        }
        Ok(events.into_any().unbind())
    }

    /// Parse and execute *vba_code*, running the Sub named *macro_name*.
    #[pyo3(signature = (vba_code, macro_name, timeout_ms = None))]
    pub(super) fn run(
        &mut self,
        vba_code: &str,
        macro_name: &str,
        timeout_ms: Option<u64>,
    ) -> PyResult<()> {
        validate_execution_timeout_ms(timeout_ms)?;
        self.last_termination_class = None;
        if self
            .program_cache
            .as_ref()
            .is_none_or(|(cached_source, _)| cached_source != vba_code)
        {
            let prog = parser::parse(vba_code).map_err(|e| {
                record_termination(self, "parse_error");
                PyErr::new::<pyo3::exceptions::PySyntaxError, _>(e.to_string())
            })?;
            self.program_cache = Some((vba_code.to_owned(), prog));
            #[cfg(test)]
            {
                self.program_parse_count += 1;
            }
        }
        let prog = &self
            .program_cache
            .as_ref()
            .expect("program cache populated immediately above")
            .1;
        let timeout_ms = timeout_ms.or(self.timeout_ms);
        self.inner.deadline = timeout_ms.map(|ms| Instant::now() + Duration::from_millis(ms));
        let result = self.inner.run_sub(prog, macro_name);
        self.inner.deadline = None;
        match result {
            Ok(()) => {
                record_termination(self, "success");
                Ok(())
            }
            Err(err) => {
                record_error_termination(self, &err);
                Err(exception_for_error(err))
            }
        }
    }

    /// Execute a VBA macro, recalculate the workbook, and publish it through
    /// the durable atomic-save path. If execution or recalculation fails,
    /// the destination is not touched; if saving fails, an existing
    /// destination remains intact.
    #[pyo3(signature = (vba_code, macro_name, output_path, timeout_ms = None))]
    pub(super) fn run_and_save(
        &mut self,
        vba_code: &str,
        macro_name: &str,
        output_path: &str,
        timeout_ms: Option<u64>,
    ) -> PyResult<()> {
        // Execute on an isolated fork. A failed macro or recalculation may have
        // performed earlier writes; those must not contaminate the reusable host VM
        // even though the destination file is already protected by atomic publish.
        let mut candidate = PyVm {
            inner: self.inner.fork(),
            timeout_ms: self.timeout_ms,
            program_cache: self.program_cache.clone(),
            last_termination_class: None,
            #[cfg(test)]
            program_parse_count: 0,
        };
        if let Err(error) = candidate.run(vba_code, macro_name, timeout_ms) {
            self.last_termination_class = candidate.last_termination_class;
            return Err(error);
        }
        if let Err(error) = candidate.inner.recalculate_all_with_spills() {
            record_error_termination(&mut candidate, &error);
            self.last_termination_class = candidate.last_termination_class;
            return Err(PyErr::new::<pyo3::exceptions::PyRuntimeError, _>(error));
        }
        if let Err(error) = save_workbook_verified_impl(&candidate.inner, output_path) {
            record_termination(&mut candidate, "io_error");
            self.last_termination_class = candidate.last_termination_class;
            return Err(PyErr::new::<pyo3::exceptions::PyIOError, _>(error));
        }
        self.inner = candidate.inner;
        self.program_cache = candidate.program_cache;
        #[cfg(test)]
        {
            self.program_parse_count += candidate.program_parse_count;
        }
        record_termination(self, "success");
        Ok(())
    }

    /// Parse and execute *macro_name*, dispatching ``Workbook_Open`` first
    /// when that handler exists. The ordinary :meth:`run` method remains
    /// event-free; this opt-in method fails before the main macro if the open
    /// handler fails.
    #[pyo3(signature = (vba_code, macro_name, timeout_ms = None))]
    pub(super) fn run_with_events(
        &mut self,
        vba_code: &str,
        macro_name: &str,
        timeout_ms: Option<u64>,
    ) -> PyResult<()> {
        validate_execution_timeout_ms(timeout_ms)?;
        self.last_termination_class = None;
        if self
            .program_cache
            .as_ref()
            .is_none_or(|(cached_source, _)| cached_source != vba_code)
        {
            let prog = parser::parse(vba_code).map_err(|e| {
                record_termination(self, "parse_error");
                PyErr::new::<pyo3::exceptions::PySyntaxError, _>(e.to_string())
            })?;
            self.program_cache = Some((vba_code.to_owned(), prog));
            #[cfg(test)]
            {
                self.program_parse_count += 1;
            }
        }
        let prog = &self
            .program_cache
            .as_ref()
            .expect("program cache populated immediately above")
            .1;
        let timeout_ms = timeout_ms.or(self.timeout_ms);
        self.inner.deadline = timeout_ms.map(|ms| Instant::now() + Duration::from_millis(ms));
        let result = self.inner.run_sub_with_events(prog, macro_name);
        self.inner.deadline = None;
        match result {
            Ok(()) => {
                record_termination(self, "success");
                Ok(())
            }
            Err(err) => {
                record_error_termination(self, &err);
                Err(exception_for_error(err))
            }
        }
    }

    /// Dispatch an explicitly requested zero-argument VBA event procedure.
    /// Returns ``True`` when it ran, or ``False`` when ``EnableEvents`` is
    /// disabled or re-entry is suppressed. Automatic event discovery and
    /// ``Worksheet_Change`` Target binding remains explicit; cell writes can
    /// opt into it with ``set_cell(..., trigger_events=True)``.
    #[pyo3(signature = (vba_code, event_name, timeout_ms = None))]
    pub(super) fn run_event(
        &mut self,
        vba_code: &str,
        event_name: &str,
        timeout_ms: Option<u64>,
    ) -> PyResult<bool> {
        validate_execution_timeout_ms(timeout_ms)?;
        self.last_termination_class = None;
        let prog = parser::parse(vba_code).map_err(|e| {
            record_termination(self, "parse_error");
            PyErr::new::<pyo3::exceptions::PySyntaxError, _>(e.to_string())
        })?;
        let timeout_ms = timeout_ms.or(self.timeout_ms);
        self.inner.deadline = timeout_ms.map(|ms| Instant::now() + Duration::from_millis(ms));
        let result = self.inner.run_event(&prog, event_name);
        self.inner.deadline = None;
        match result {
            Ok(value) => {
                record_termination(self, "success");
                Ok(value)
            }
            Err(err) => {
                record_error_termination(self, &err);
                Err(PyErr::new::<pyo3::exceptions::PyRuntimeError, _>(err))
            }
        }
    }

    /// Dispatch ``Worksheet_Change(Target)`` with an explicit A1 target range
    /// on the active sheet. The handler must declare one ``As Range`` parameter.
    #[pyo3(signature = (vba_code, target_address, timeout_ms = None))]
    pub(super) fn run_worksheet_change(
        &mut self,
        vba_code: &str,
        target_address: &str,
        timeout_ms: Option<u64>,
    ) -> PyResult<bool> {
        validate_execution_timeout_ms(timeout_ms)?;
        self.last_termination_class = None;
        let prog = parser::parse(vba_code).map_err(|e| {
            record_termination(self, "parse_error");
            PyErr::new::<pyo3::exceptions::PySyntaxError, _>(e.to_string())
        })?;
        let timeout_ms = timeout_ms.or(self.timeout_ms);
        self.inner.deadline = timeout_ms.map(|ms| Instant::now() + Duration::from_millis(ms));
        let result = self.inner.run_worksheet_change(&prog, target_address);
        self.inner.deadline = None;
        match result {
            Ok(value) => {
                record_termination(self, "success");
                Ok(value)
            }
            Err(err) => {
                record_error_termination(self, &err);
                Err(PyErr::new::<pyo3::exceptions::PyRuntimeError, _>(err))
            }
        }
    }

    /// Set ``Application.EnableEvents`` for explicit headless event dispatch.
    pub(super) fn set_enable_events(&mut self, enabled: bool) {
        self.inner.set_enable_events(enabled);
    }

    /// Return the current ``Application.EnableEvents`` value.
    #[getter]
    pub(super) fn enable_events(&self) -> bool {
        self.inner.enable_events()
    }

    /// Write a value into a cell. ``row`` and ``col`` are 1-based (VBA convention).
    /// When ``trigger_events`` is true, dispatch the cached program's
    /// ``Worksheet_Change(Target)`` after the write.
    #[pyo3(signature = (row, col, value, trigger_events = false))]
    pub(super) fn set_cell(
        &mut self,
        row: u32,
        col: u32,
        value: &Bound<'_, PyAny>,
        trigger_events: bool,
    ) -> PyResult<()> {
        let (v, date_format) = py_to_cell(value, self.inner.workbook_date1904())?;
        self.inner
            .check_variant_budget(&v)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let program = if trigger_events {
            Some(
                self.program_cache
                    .as_ref()
                    .ok_or_else(|| {
                        PyErr::new::<pyo3::exceptions::PyRuntimeError, _>(
                            "trigger_events requires a previously parsed VBA program",
                        )
                    })?
                    .1
                    .clone(),
            )
        } else {
            None
        };
        self.inner
            .set_cell_value(row, col, v)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        if let Some(code) = date_format {
            let key = self
                .inner
                .resolve_sheet_key(None)
                .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
            self.apply_date_formats(&key, &[(row, col, code)]);
        }
        if let Some(program) = program {
            let target_address = format!("{}{}", xlsx_col_letters(col), row);
            self.inner.deadline = self
                .timeout_ms
                .map(|ms| Instant::now() + Duration::from_millis(ms));
            let result = self
                .inner
                .run_worksheet_change(&program, &target_address)
                .map_err(PyErr::new::<pyo3::exceptions::PyRuntimeError, _>);
            self.inner.deadline = None;
            result.map(|_| ())?;
        }
        Ok(())
    }

    /// Return the value of a cell (1-based row/col). Returns ``None`` for empty cells.
    pub(super) fn get_cell(&self, py: Python<'_>, row: u32, col: u32) -> Py<PyAny> {
        variant_to_py(py, &self.inner.get_cell(row, col))
    }

    /// Return an independent VM copy for isolated batch execution.
    ///
    /// Changes to the returned VM do not affect this VM, and vice versa.
    pub(super) fn fork(&self) -> Self {
        PyVm {
            inner: self.inner.fork(),
            timeout_ms: self.timeout_ms,
            program_cache: self.program_cache.clone(),
            last_termination_class: None,
            #[cfg(test)]
            program_parse_count: 0,
        }
    }

    /// Return the active sheet's resolved number-format code for a cell (1-based
    /// row/col), e.g. ``"m/d/yyyy"`` for a date-formatted cell, or ``None`` for a cell
    /// with no format, the General format, or a sheet with no source-file styles.
    pub(super) fn get_cell_number_format(&self, row: u32, col: u32) -> Option<&str> {
        self.inner.get_cell_number_format(row, col)
    }

    pub(super) fn _set_date1904(&mut self, value: bool) {
        self.inner.set_workbook_date1904(value);
    }

    /// Return whether the loaded workbook declares Excel's 1904 date system.
    /// New VMs and 1900-system workbooks return ``False``.
    #[getter]
    pub(super) fn workbook_date1904(&self) -> bool {
        self.inner.workbook_date1904()
    }

    /// Return all non-empty cells as a dict: ``{(row, col): value}``.
    pub(super) fn cells(&self, py: Python<'_>) -> PyResult<Py<PyAny>> {
        let dict = PyDict::new(py);
        for ((row, col), content) in self.inner.cells() {
            if !matches!(content.value, Variant::Empty) {
                let key = (*row, *col).into_pyobject(py)?.into_any().unbind();
                dict.set_item(key, variant_to_py(py, &content.value))?;
            }
        }
        Ok(dict.into_any().unbind())
    }

    /// Return a read-only Python snapshot of the workbook state.
    ///
    /// The returned nested dictionaries are copies and use 1-based
    /// ``(row, col)`` keys, so mutating the result cannot change this VM.
    #[pyo3(signature = (include_formulas = false, include_dependencies = false))]
    pub(super) fn snapshot(
        &self,
        py: Python<'_>,
        include_formulas: bool,
        include_dependencies: bool,
    ) -> PyResult<Py<PyAny>> {
        let snapshot = PyDict::new(py);
        snapshot.set_item("schema_version", 1u32)?;
        snapshot.set_item("active_sheet", self.inner.active_sheet.as_str())?;
        snapshot.set_item("sheet_order", self.inner.sheet_order.clone())?;
        snapshot.set_item("defined_names", self.inner.named_ranges.clone())?;
        let merged_ranges = PyDict::new(py);
        let cell_address = |row: u32, mut col: u32| {
            let mut letters = Vec::new();
            while col > 0 {
                col -= 1;
                letters.push((b'A' + (col % 26) as u8) as char);
                col /= 26;
            }
            letters.reverse();
            format!("{}{}", letters.into_iter().collect::<String>(), row)
        };
        for name in self.inner.sheet_names() {
            let ranges: Vec<String> = self
                .inner
                .merged_ranges
                .get(&name)
                .into_iter()
                .flat_map(|items| items.iter())
                .map(|&((row1, col1), (row2, col2))| {
                    format!("{}:{}", cell_address(row1, col1), cell_address(row2, col2))
                })
                .collect();
            merged_ranges.set_item(name, ranges)?;
        }
        snapshot.set_item("merged_ranges", merged_ranges)?;
        let hidden_rows = PyDict::new(py);
        let hidden_columns = PyDict::new(py);
        let column_address = |mut col: u32| {
            let mut letters = Vec::new();
            while col > 0 {
                col -= 1;
                letters.push((b'A' + (col % 26) as u8) as char);
                col /= 26;
            }
            letters.reverse();
            letters.into_iter().collect::<String>()
        };
        for name in self.inner.sheet_names() {
            let visibility = self.inner.sheet_visibility.get(&name);
            let rows: Vec<String> = visibility
                .map(|value| {
                    value
                        .hidden_rows
                        .iter()
                        .map(|interval| format!("{}:{}", interval.start, interval.end))
                        .collect()
                })
                .unwrap_or_default();
            let columns: Vec<String> = visibility
                .map(|value| {
                    value
                        .hidden_columns
                        .iter()
                        .map(|interval| {
                            format!(
                                "{}:{}",
                                column_address(interval.start),
                                column_address(interval.end)
                            )
                        })
                        .collect()
                })
                .unwrap_or_default();
            hidden_rows.set_item(&name, rows)?;
            hidden_columns.set_item(name, columns)?;
        }
        snapshot.set_item("hidden_rows", hidden_rows)?;
        snapshot.set_item("hidden_columns", hidden_columns)?;
        let sheet_states = PyDict::new(py);
        for name in self.inner.sheet_names() {
            let state = self
                .inner
                .sheet_state(&name)
                .expect("sheet_names only returns existing sheets");
            sheet_states.set_item(name, state.as_str())?;
        }
        snapshot.set_item("sheet_states", sheet_states)?;
        let calculation_mode = match &self.inner.calc_mode {
            vm::CalculationMode::Automatic => "automatic",
            vm::CalculationMode::Manual => "manual",
        };
        snapshot.set_item("calculation_mode", calculation_mode)?;
        snapshot.set_item("workbook_date1904", self.inner.workbook_date1904())?;

        let sheets = PyDict::new(py);
        let formulas = include_formulas.then(|| PyDict::new(py));
        for name in self.inner.sheet_names() {
            let cells = PyDict::new(py);
            let sheet_formulas = include_formulas.then(|| PyDict::new(py));
            if let Some(sheet) = self.inner.get_sheet_cells(&name) {
                for ((row, col), content) in sheet {
                    if !matches!(content.value, Variant::Empty) {
                        let key = (*row, *col).into_pyobject(py)?.into_any().unbind();
                        cells.set_item(key, variant_to_py(py, &content.value))?;
                    }
                    if let (Some(formula), Some(sheet_formulas)) =
                        (content.formula.as_ref(), sheet_formulas.as_ref())
                    {
                        let key = (*row, *col).into_pyobject(py)?.into_any().unbind();
                        sheet_formulas.set_item(key, formula)?;
                    }
                }
            }
            sheets.set_item(&name, cells)?;
            if let (Some(formulas), Some(sheet_formulas)) = (formulas.as_ref(), sheet_formulas) {
                formulas.set_item(name, sheet_formulas)?;
            }
        }
        snapshot.set_item("sheets", sheets)?;
        if let Some(formulas) = formulas {
            snapshot.set_item("formulas", formulas)?;
        }
        if include_dependencies {
            let dependencies = PyList::empty(py);
            for edge in crate::formula::formula_dependencies(
                self.inner.sheets(),
                Some(&self.inner.sheet_order),
            ) {
                let item = PyDict::new(py);
                item.set_item("sheet", &edge.source_sheet)?;
                item.set_item("address", cell_address(edge.source_row, edge.source_col))?;
                item.set_item("target_sheet", &edge.target_sheet)?;
                item.set_item("target_kind", edge.target_kind)?;
                item.set_item(
                    "target_address",
                    if edge.target_kind == "cell" {
                        cell_address(edge.target_row, edge.target_col)
                    } else {
                        format!(
                            "{}:{}",
                            cell_address(edge.target_row, edge.target_col),
                            cell_address(edge.target_end_row, edge.target_end_col)
                        )
                    },
                )?;
                dependencies.append(item)?;
            }
            snapshot.set_item("dependencies", dependencies)?;
            let diagnostics = PyList::empty(py);
            for diagnostic in crate::formula::formula_dependency_diagnostics(
                self.inner.sheets(),
                Some(&self.inner.sheet_order),
            ) {
                let item = PyDict::new(py);
                item.set_item("sheet", &diagnostic.source_sheet)?;
                item.set_item(
                    "address",
                    cell_address(diagnostic.source_row, diagnostic.source_col),
                )?;
                item.set_item("kind", diagnostic.kind)?;
                item.set_item("detail", diagnostic.detail)?;
                diagnostics.append(item)?;
            }
            snapshot.set_item("dependency_diagnostics", diagnostics)?;
            snapshot.set_item(
                "has_formula_cycle",
                crate::formula::workbook_has_formula_cycle_with_sheet_order(
                    self.inner.sheets(),
                    &self.inner.sheet_order,
                ),
            )?;
            let (inputs, outputs) = crate::formula::formula_io_candidates(
                self.inner.sheets(),
                Some(&self.inner.sheet_order),
            );
            for (key, candidates) in [("input_candidates", inputs), ("output_candidates", outputs)]
            {
                let values = PyList::empty(py);
                for candidate in candidates {
                    let item = PyDict::new(py);
                    item.set_item("sheet", &candidate.sheet)?;
                    item.set_item("address", cell_address(candidate.row, candidate.col))?;
                    item.set_item("kind", candidate.kind)?;
                    values.append(item)?;
                }
                snapshot.set_item(key, values)?;
            }
        }
        Ok(snapshot.into_any().unbind())
    }

    /// Return all VBA variables as a dict: ``{name: value}``.
    pub(super) fn variables(&self, py: Python<'_>) -> PyResult<Py<PyAny>> {
        let dict = PyDict::new(py);
        for (name, value) in &self.inner.variables {
            dict.set_item(name.as_str(), variant_to_py(py, value))?;
        }
        Ok(dict.into_any().unbind())
    }

    /// Store a formula string (e.g. ``"=SUM(A1:A3)"``) on a cell and evaluate it
    /// immediately against the current cell state.
    pub(super) fn set_cell_formula(&mut self, row: u32, col: u32, formula: &str) -> PyResult<()> {
        self.inner
            .set_cell_formula(row, col, formula)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Register a simple sheet-local A1 named range for formula evaluation.
    pub(super) fn set_sheet_named_range(
        &mut self,
        sheet: &str,
        name: &str,
        address: &str,
    ) -> PyResult<()> {
        self.inner
            .set_sheet_named_range(sheet, name, address)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Re-evaluate all cells that have a stored formula.
    pub(super) fn recalculate(&mut self) -> PyResult<()> {
        self.inner
            .recalculate_all()
            .map_err(PyErr::new::<pyo3::exceptions::PyRuntimeError, _>)
    }

    /// Undo the most recent explicit cell/range value or formula edit.
    /// Returns ``True`` when an edit was restored, otherwise ``False``
    /// (always ``False`` during a transaction).
    pub(super) fn undo(&mut self) -> bool {
        self.inner.undo_edit()
    }

    /// Redo the most recently undone explicit cell/range value or formula edit.
    /// Returns ``True`` when an edit was restored, otherwise ``False``.
    pub(super) fn redo(&mut self) -> bool {
        self.inner.redo_edit()
    }

    #[getter]
    pub(super) fn can_undo(&self) -> bool {
        self.inner.can_undo_edit()
    }

    #[getter]
    pub(super) fn can_redo(&self) -> bool {
        self.inner.can_redo_edit()
    }

    /// Start a transaction for cell/range value and formula edits.
    pub(super) fn begin_transaction(&mut self) -> PyResult<()> {
        self.inner
            .begin_edit_transaction()
            .map_err(PyErr::new::<pyo3::exceptions::PyRuntimeError, _>)
    }

    /// Commit the active edit transaction as one undoable edit. Returns
    /// ``False`` when none exists.
    pub(super) fn commit_transaction(&mut self) -> bool {
        self.inner.commit_edit_transaction()
    }

    /// Abort the active edit transaction and restore all edited cells/formulas.
    /// Returns ``False`` when none exists.
    pub(super) fn abort_transaction(&mut self) -> bool {
        self.inner.abort_edit_transaction()
    }

    /// Set multiple cell formulas at once.
    /// ``formulas`` should be a dict mapping ``(row, col)`` tuples (1-based) to formula strings.
    pub(super) fn set_cell_formula_batch(&mut self, formulas: &Bound<'_, PyDict>) -> PyResult<()> {
        for (key, val) in formulas.iter() {
            let (row, col): (u32, u32) = key.extract().map_err(|_| {
                PyErr::new::<pyo3::exceptions::PyTypeError, _>(
                    "keys must be (row, col) tuples of integers",
                )
            })?;
            let formula: String = val.extract().map_err(|_| {
                PyErr::new::<pyo3::exceptions::PyTypeError, _>("values must be formula strings")
            })?;
            self.inner
                .set_cell_formula(row, col, &formula)
                .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        }
        Ok(())
    }

    /// Switch the active sheet. Creates the sheet if it does not exist.
    /// ``index`` (0-based) places a newly-created sheet at that position among the
    /// existing sheets instead of appending it at the end; ignored if ``name`` already
    /// exists, and clamped rather than erroring if it's past the current sheet count.
    #[pyo3(signature = (name, index = None))]
    pub(super) fn set_sheet(&mut self, name: &str, index: Option<usize>) {
        self.inner.ensure_sheet_at(name, index);
        self.inner.active_sheet = name.to_lowercase();
    }

    /// Delete the sheet named ``name``. Raises ``ValueError`` if it doesn't exist.
    pub(super) fn delete_sheet(&mut self, name: &str) -> PyResult<()> {
        self.inner
            .delete_sheet(name)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Rename a sheet.
    ///
    /// Every formula reference qualified with *old_name* (``='Old Name'!A1``),
    /// on ANY sheet in the workbook, is rewritten to name *new_name* instead —
    /// requoted/escaped as *new_name* itself requires, regardless of how the old
    /// reference was written. An unqualified reference is never touched, even on
    /// the renamed sheet itself (``=A1`` still means "this same sheet", whatever
    /// it's now called). A formula this parser can't parse at all (an external
    /// workbook reference, a 3D reference) is left completely untouched rather
    /// than partially rewritten. Does **not** rewrite ``<definedName>`` text that
    /// refers to this sheet by its old name — that mechanism stays out of scope;
    /// see docs/openpyxl-gap-audit.md.
    ///
    /// Parameters
    /// ----------
    /// old_name:
    ///     The sheet's current name (case-insensitive).
    /// new_name:
    ///     The new name. Renaming the active sheet is supported (it stays active
    ///     under the new name). Renaming a sheet to itself, or to a different
    ///     casing of its own name, succeeds — and still updates any formula
    ///     reference's qualifier to match the new casing.
    ///
    /// Raises ``ValueError`` if *old_name* doesn't exist, *new_name* is empty or
    /// whitespace-only, *new_name* (case-insensitively) already names a *different*
    /// existing sheet, or the sheet is protected.
    pub(super) fn rename_sheet(&mut self, old_name: &str, new_name: &str) -> PyResult<()> {
        self.inner
            .rename_sheet(old_name, new_name)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue an edit to an existing chart series. ``chart_part`` is an
    /// ``xl/charts/chartN.xml`` path and ``series_index`` is zero-based.
    /// Pass either formula or both; formulas use chart XML spelling such as
    /// ``Sheet1!$A$1:$A$3`` and do not require a leading ``=``.
    pub(super) fn set_chart_series_formulas(
        &mut self,
        chart_part: &str,
        series_index: usize,
        categories: Option<&str>,
        values: Option<&str>,
    ) -> PyResult<()> {
        self.inner
            .set_chart_series_formulas(chart_part, series_index, categories, values)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a new chart in an existing worksheet Drawing part. Returns the
    /// generated chart part path. Coordinates are 1-based worksheet cells.
    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (drawing_part, chart_type, categories, values, title = None, from_row = 1, from_col = 1, to_row = 15, to_col = 8))]
    pub(super) fn add_chart(
        &mut self,
        drawing_part: &str,
        chart_type: &str,
        categories: &str,
        values: &str,
        title: Option<&str>,
        from_row: u32,
        from_col: u32,
        to_row: u32,
        to_col: u32,
    ) -> PyResult<String> {
        self.inner
            .add_chart(
                drawing_part,
                chart_type,
                categories,
                values,
                title,
                from_row,
                from_col,
                to_row,
                to_col,
            )
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Add a chart to a sheet, with its top-left corner on *cell*. *series* is
    /// a list of dicts with ``values``, ``categories`` and ``title``.
    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (chart_type, series, cell = "E2", title = None, x_title = None, y_title = None, legend = Some("r"), grouping = None, horizontal = false, width = 15.0, height = 7.5, sheet = None, options = None))]
    #[pyo3(
        text_signature = "($self, chart_type, series, cell=\"E2\", title=None, x_title=None, y_title=None, legend=\"r\", grouping=None, horizontal=False, width=15.0, height=7.5, sheet=None, options=None)"
    )]
    pub(super) fn add_sheet_chart(
        &mut self,
        chart_type: &str,
        series: Vec<Bound<'_, PyDict>>,
        cell: &str,
        title: Option<String>,
        x_title: Option<String>,
        y_title: Option<String>,
        legend: Option<&str>,
        grouping: Option<&str>,
        horizontal: bool,
        width: f64,
        height: f64,
        sheet: Option<&str>,
        options: Option<Bound<'_, PyDict>>,
    ) -> PyResult<()> {
        let value_error = PyErr::new::<pyo3::exceptions::PyValueError, _>;
        let (anchor, _) = validate_range_addr(cell).map_err(value_error)?;
        if !(width > 0.0 && width <= 100.0 && height > 0.0 && height <= 100.0) {
            return Err(value_error(
                "chart width and height must be 0..=100 cm".into(),
            ));
        }
        let key = self.inner.resolve_sheet_key(sheet).map_err(value_error)?;
        let series = series
            .iter()
            .map(|item| {
                Ok(vm::SheetChartSeries {
                    values: dict_str(item, "values")?
                        .ok_or_else(|| value_error("a series needs values".into()))?,
                    categories: dict_str(item, "categories")?.unwrap_or_default(),
                    title: dict_str(item, "title")?,
                    sizes: dict_str(item, "sizes")?.unwrap_or_default(),
                    style: series_style(item)?,
                })
            })
            .collect::<PyResult<Vec<_>>>()?;
        const EMU_PER_CM: f64 = 360_000.0;
        let extra = options;
        let mut options = vm::ChartOptions {
            horizontal,
            grouping: grouping.map(str::to_owned),
            x_title,
            y_title,
            legend: legend.map(str::to_owned),
            size_emu: ((width * EMU_PER_CM) as u64, (height * EMU_PER_CM) as u64),
            ..Default::default()
        };
        if let Some(extra) = extra {
            apply_chart_options(&extra, &mut options)?;
        }
        self.inner
            .add_chart_on_sheet(&key, chart_type, series, anchor, title, options)
            .map_err(value_error)
    }

    /// Queue another category/value series for a chart created by `add_chart`.
    pub(super) fn add_chart_series(
        &mut self,
        chart_part: &str,
        categories: &str,
        values: &str,
        title: Option<&str>,
    ) -> PyResult<()> {
        self.inner
            .add_chart_series(chart_part, categories, values, title)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded edit to an existing chart series name formula.
    pub(super) fn set_chart_series_name_formula(
        &mut self,
        chart_part: &str,
        series_index: usize,
        name_formula: &str,
    ) -> PyResult<()> {
        self.inner
            .set_chart_series_name_formula(chart_part, series_index, name_formula)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded edit to an existing chart series marker symbol.
    pub(super) fn set_chart_series_marker_symbol(
        &mut self,
        chart_part: &str,
        series_index: usize,
        symbol: &str,
    ) -> PyResult<()> {
        self.inner
            .set_chart_series_marker_symbol(chart_part, series_index, symbol)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded edit to an existing chart series marker size (2..=72).
    pub(super) fn set_chart_series_marker_size(
        &mut self,
        chart_part: &str,
        series_index: usize,
        size: u32,
    ) -> PyResult<()> {
        self.inner
            .set_chart_series_marker_size(chart_part, series_index, size)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded edit to an existing chart series smooth flag.
    pub(super) fn set_chart_series_smooth(
        &mut self,
        chart_part: &str,
        series_index: usize,
        smooth: bool,
    ) -> PyResult<()> {
        self.inner
            .set_chart_series_smooth(chart_part, series_index, smooth)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded edit to an existing chart series invert-if-negative flag.
    pub(super) fn set_chart_series_invert_if_negative(
        &mut self,
        chart_part: &str,
        series_index: usize,
        enabled: bool,
    ) -> PyResult<()> {
        self.inner
            .set_chart_series_invert_if_negative(chart_part, series_index, enabled)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded edit to an existing chart series deletion flag.
    pub(super) fn set_chart_series_deleted(
        &mut self,
        chart_part: &str,
        series_index: usize,
        deleted: bool,
    ) -> PyResult<()> {
        self.inner
            .set_chart_series_deleted(chart_part, series_index, deleted)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded update to cached category/value points of an existing
    /// chart series. Existing cache kind is preserved and formulas are not
    /// changed.
    pub(super) fn set_chart_series_cache(
        &mut self,
        chart_part: &str,
        series_index: usize,
        categories: Option<Vec<String>>,
        values: Option<Vec<String>>,
    ) -> PyResult<()> {
        self.inner
            .set_chart_series_cache(chart_part, series_index, categories, values)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded edit to the existing solid RGB line color of one chart
    /// series. Theme colors and missing line properties are rejected.
    pub(super) fn set_chart_series_line_color(
        &mut self,
        chart_part: &str,
        series_index: usize,
        color: &str,
    ) -> PyResult<()> {
        self.inner
            .set_chart_series_line_color(chart_part, series_index, color)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded edit to the existing solid RGB fill color of one chart
    /// series. Theme colors and missing fill properties are rejected.
    pub(super) fn set_chart_series_fill_color(
        &mut self,
        chart_part: &str,
        series_index: usize,
        color: &str,
    ) -> PyResult<()> {
        self.inner
            .set_chart_series_fill_color(chart_part, series_index, color)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded edit to the first text run in an existing chart title.
    pub(super) fn set_chart_title(&mut self, chart_part: &str, text: &str) -> PyResult<()> {
        self.inner
            .set_chart_title(chart_part, text)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded edit to an existing chart legend position.
    pub(super) fn set_chart_legend_position(
        &mut self,
        chart_part: &str,
        position: &str,
    ) -> PyResult<()> {
        self.inner
            .set_chart_legend_position(chart_part, position)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded edit to an existing chart style (1 through 48).
    pub(super) fn set_chart_style(&mut self, chart_part: &str, style: u32) -> PyResult<()> {
        self.inner
            .set_chart_style(chart_part, style)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded edit to an existing chart-axis title.
    pub(super) fn set_chart_axis_title(
        &mut self,
        chart_part: &str,
        axis_index: usize,
        text: &str,
    ) -> PyResult<()> {
        self.inner
            .set_chart_axis_title(chart_part, axis_index, text)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded edit to the chart legend overlay flag.
    pub(super) fn set_chart_legend_overlay(
        &mut self,
        chart_part: &str,
        overlay: bool,
    ) -> PyResult<()> {
        self.inner
            .set_chart_legend_overlay(chart_part, overlay)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded update to the first chart data-labels show-value flag.
    pub(super) fn set_chart_data_labels_show_value(
        &mut self,
        chart_part: &str,
        show_value: bool,
    ) -> PyResult<()> {
        self.inner
            .set_chart_data_labels_show_value(chart_part, show_value)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded update to the first chart data-labels show-category flag.
    pub(super) fn set_chart_data_labels_show_category(
        &mut self,
        chart_part: &str,
        show_category: bool,
    ) -> PyResult<()> {
        self.inner
            .set_chart_data_labels_show_category(chart_part, show_category)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded update to the first chart data-labels show-series-name flag.
    pub(super) fn set_chart_data_labels_show_series_name(
        &mut self,
        chart_part: &str,
        show_series_name: bool,
    ) -> PyResult<()> {
        self.inner
            .set_chart_data_labels_show_series_name(chart_part, show_series_name)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded update to the first chart data-labels show-percent flag.
    pub(super) fn set_chart_data_labels_show_percent(
        &mut self,
        chart_part: &str,
        show_percent: bool,
    ) -> PyResult<()> {
        self.inner
            .set_chart_data_labels_show_percent(chart_part, show_percent)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded update to the first chart data-labels leader-lines flag.
    pub(super) fn set_chart_data_labels_show_leader_lines(
        &mut self,
        chart_part: &str,
        show_leader_lines: bool,
    ) -> PyResult<()> {
        self.inner
            .set_chart_data_labels_show_leader_lines(chart_part, show_leader_lines)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded update to the first chart data-labels bubble-size flag.
    pub(super) fn set_chart_data_labels_show_bubble_size(
        &mut self,
        chart_part: &str,
        show_bubble_size: bool,
    ) -> PyResult<()> {
        self.inner
            .set_chart_data_labels_show_bubble_size(chart_part, show_bubble_size)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded update to the first chart data-labels legend-key flag.
    pub(super) fn set_chart_data_labels_show_legend_key(
        &mut self,
        chart_part: &str,
        show_legend_key: bool,
    ) -> PyResult<()> {
        self.inner
            .set_chart_data_labels_show_legend_key(chart_part, show_legend_key)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded update to the first chart data-label position.
    pub(super) fn set_chart_data_labels_position(
        &mut self,
        chart_part: &str,
        position: &str,
    ) -> PyResult<()> {
        self.inner
            .set_chart_data_labels_position(chart_part, position)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded update to the first chart data-label number format.
    pub(super) fn set_chart_data_labels_number_format(
        &mut self,
        chart_part: &str,
        number_format: &str,
    ) -> PyResult<()> {
        self.inner
            .set_chart_data_labels_number_format(chart_part, number_format)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded update to the first chart data-label separator.
    pub(super) fn set_chart_data_labels_separator(
        &mut self,
        chart_part: &str,
        separator: &str,
    ) -> PyResult<()> {
        self.inner
            .set_chart_data_labels_separator(chart_part, separator)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue an edit to an existing worksheet-backed Pivot cache source.
    /// Only the source sheet and/or A1 range is changed; cache records and
    /// PivotTable layout remain opaque and are not recalculated.
    pub(super) fn set_pivot_worksheet_source(
        &mut self,
        cache_part: &str,
        sheet: Option<&str>,
        reference: Option<&str>,
    ) -> PyResult<()> {
        self.inner
            .set_pivot_worksheet_source(cache_part, sheet, reference)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a Pivot cache `refreshOnLoad` flag update without fetching or
    /// recalculating the cache.
    pub(super) fn set_pivot_cache_refresh_on_load(
        &mut self,
        cache_part: &str,
        enabled: bool,
    ) -> PyResult<()> {
        self.inner
            .set_pivot_cache_refresh_on_load(cache_part, enabled)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded update to one existing Pivot cache field caption.
    pub(super) fn set_pivot_cache_field_caption(
        &mut self,
        cache_part: &str,
        field_index: usize,
        caption: &str,
    ) -> PyResult<()> {
        self.inner
            .set_pivot_cache_field_caption(cache_part, field_index, caption)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded edit to an existing two-cell drawing anchor. All cell
    /// coordinates are 1-based; only two-cell anchors are supported.
    pub(super) fn set_drawing_anchor(
        &mut self,
        drawing_part: &str,
        anchor_index: usize,
        from_row: u32,
        from_col: u32,
        to_row: u32,
        to_col: u32,
    ) -> PyResult<()> {
        self.inner
            .set_drawing_anchor(
                drawing_part,
                anchor_index,
                from_row,
                from_col,
                to_row,
                to_col,
            )
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded edit to an existing drawing anchor's non-visual shape name.
    pub(super) fn set_drawing_shape_name(
        &mut self,
        drawing_part: &str,
        anchor_index: usize,
        name: &str,
    ) -> PyResult<()> {
        self.inner
            .set_drawing_shape_name(drawing_part, anchor_index, name)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded edit to a drawing anchor's alternative-text description.
    pub(super) fn set_drawing_shape_description(
        &mut self,
        drawing_part: &str,
        anchor_index: usize,
        description: &str,
    ) -> PyResult<()> {
        self.inner
            .set_drawing_shape_description(drawing_part, anchor_index, description)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded edit to a drawing anchor's title metadata.
    pub(super) fn set_drawing_shape_title(
        &mut self,
        drawing_part: &str,
        anchor_index: usize,
        title: &str,
    ) -> PyResult<()> {
        self.inner
            .set_drawing_shape_title(drawing_part, anchor_index, title)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded edit to an existing drawing shape's first text run.
    pub(super) fn set_drawing_shape_text(
        &mut self,
        drawing_part: &str,
        anchor_index: usize,
        text: &str,
    ) -> PyResult<()> {
        self.inner
            .set_drawing_shape_text(drawing_part, anchor_index, text)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded edit to an existing DrawingML text run in a shape.
    pub(super) fn set_drawing_shape_text_run(
        &mut self,
        drawing_part: &str,
        anchor_index: usize,
        run_index: usize,
        text: &str,
    ) -> PyResult<()> {
        self.inner
            .set_drawing_shape_text_run(drawing_part, anchor_index, run_index, text)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded update to an existing drawing anchor's hidden state.
    pub(super) fn set_drawing_shape_hidden(
        &mut self,
        drawing_part: &str,
        anchor_index: usize,
        hidden: bool,
    ) -> PyResult<()> {
        self.inner
            .set_drawing_shape_hidden(drawing_part, anchor_index, hidden)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded update to an existing drawing shape's rotation in
    /// integer degrees from 0 through 359.
    pub(super) fn set_drawing_shape_rotation(
        &mut self,
        drawing_part: &str,
        anchor_index: usize,
        degrees: i32,
    ) -> PyResult<()> {
        self.inner
            .set_drawing_shape_rotation(drawing_part, anchor_index, degrees)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded update to an existing drawing shape's horizontal or
    /// vertical flip state. At least one component must be supplied.
    pub(super) fn set_drawing_shape_flip(
        &mut self,
        drawing_part: &str,
        anchor_index: usize,
        flip_horizontal: Option<bool>,
        flip_vertical: Option<bool>,
    ) -> PyResult<()> {
        self.inner
            .set_drawing_shape_flip(drawing_part, anchor_index, flip_horizontal, flip_vertical)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded update to an existing drawing shape's solid RGB fill.
    pub(super) fn set_drawing_shape_fill(
        &mut self,
        drawing_part: &str,
        anchor_index: usize,
        color: &str,
    ) -> PyResult<()> {
        self.inner
            .set_drawing_shape_fill(drawing_part, anchor_index, color)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded update to an existing drawing shape's line color.
    pub(super) fn set_drawing_shape_line_color(
        &mut self,
        drawing_part: &str,
        anchor_index: usize,
        color: &str,
    ) -> PyResult<()> {
        self.inner
            .set_drawing_shape_line_color(drawing_part, anchor_index, color)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded update to an existing drawing shape's line width in points.
    pub(super) fn set_drawing_shape_line_width(
        &mut self,
        drawing_part: &str,
        anchor_index: usize,
        width_points: f64,
    ) -> PyResult<()> {
        self.inner
            .set_drawing_shape_line_width(drawing_part, anchor_index, width_points)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded update to an existing drawing shape's preset line dash.
    pub(super) fn set_drawing_shape_line_dash(
        &mut self,
        drawing_part: &str,
        anchor_index: usize,
        dash: &str,
    ) -> PyResult<()> {
        self.inner
            .set_drawing_shape_line_dash(drawing_part, anchor_index, dash)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded update to an existing DrawingML preset geometry.
    pub(super) fn set_drawing_shape_geometry(
        &mut self,
        drawing_part: &str,
        anchor_index: usize,
        preset: &str,
    ) -> PyResult<()> {
        self.inner
            .set_drawing_shape_geometry(drawing_part, anchor_index, preset)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Move a sheet to an absolute 0-based position among the workbook's sheets.
    ///
    /// Unlike openpyxl's ``Worksheet.move_sheet(offset)`` (a relative offset),
    /// *new_index* here is an absolute target position (0 = first), matching
    /// ``set_sheet``'s own ``index`` convention. Out-of-range values are clamped to
    /// the nearest end rather than raising. Does not check sheet protection --
    /// real Excel's per-sheet protection does not gate tab reordering.
    ///
    /// Raises ``ValueError`` if *name* doesn't exist.
    pub(super) fn move_sheet(&mut self, name: &str, new_index: usize) -> PyResult<()> {
        self.inner
            .move_sheet(name, new_index)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Duplicate a sheet's cells, merges, hidden-row/col state, cell
    /// styles, cell number formats, whole-tab visibility state, and row
    /// heights/column widths into a brand-new sheet.
    ///
    /// Appended at the end of the workbook's sheets -- unlike openpyxl's own
    /// ``copy_worksheet`` (which places the copy immediately after the
    /// source), use :meth:`move_sheet` afterward if exact placement matters.
    /// Does not copy sheet protection status (the copy is always
    /// unprotected) and does not change the active sheet.
    ///
    /// Parameters
    /// ----------
    /// source_name:
    ///     The sheet to copy (case-insensitive).
    /// new_name:
    ///     The new sheet's name.
    ///
    /// Raises ``ValueError`` if *source_name* doesn't exist, or *new_name* is
    /// empty/whitespace-only or (case-insensitively) already names an
    /// existing sheet.
    pub(super) fn copy_sheet(&mut self, source_name: &str, new_name: &str) -> PyResult<()> {
        self.inner
            .copy_sheet(source_name, new_name)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// A sheet's whole-tab visibility: ``"visible"``, ``"hidden"``, or
    /// ``"veryHidden"`` -- matching openpyxl's own ``ws.sheet_state`` string
    /// vocabulary exactly, no translation needed.
    ///
    /// Read-only for now: there's no ``set_sheet_state`` yet, and a loaded
    /// file's hidden/veryHidden sheet currently reverts to visible on save
    /// regardless of what this reports (no writer support -- no real fixture
    /// in this project has a hidden sheet to validate the writer shape
    /// against; see docs/openpyxl-gap-audit.md).
    ///
    /// Parameters
    /// ----------
    /// name:
    ///     The sheet to query (case-insensitive).
    ///
    /// Raises ``ValueError`` if *name* doesn't exist. Unlike openpyxl's own
    /// property (which can't fail -- it just reads an attribute off an
    /// already-resolved ``Worksheet`` object), an unknown name is a real
    /// error here rather than silently returning ``"visible"``.
    pub(super) fn sheet_state(&self, name: &str) -> PyResult<String> {
        self.inner
            .sheet_state(name)
            .map(|s| s.as_str().to_string())
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Return the source XLSX ``sheetId`` for a sheet, or ``None`` for a newly
    /// created/ODS sheet. This is a stable document identity, not tab position.
    pub(super) fn sheet_id(&self, name: &str) -> PyResult<Option<String>> {
        self.inner
            .sheet_id(name)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Resolve a source XLSX ``sheetId`` to its current lowercase sheet key.
    /// The result remains valid after a sheet rename or tab reorder.
    pub(super) fn sheet_name_for_id(&self, sheet_id: &str) -> PyResult<String> {
        self.inner
            .sheet_name_for_id(sheet_id)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Every workbook-level defined name as ``{name: raw_text}`` (e.g.
    /// ``{"MyRange": "Sheet1!$A$1:$A$3"}``).
    ///
    /// *raw_text* is the exact formula-text content, **not** resolved into a
    /// sheet+address. Sheet-scoped and
    /// workbook-scoped names are not distinguished; on a name collision
    /// across scopes, whichever the reader encounters last wins.
    ///
    /// Independent of VBA's own ``Range(addr).Name = "x"`` runtime names —
    /// this reads what the *originally-loaded source file on disk*
    /// declares, not the VM's in-memory named-range table. Re-read on every
    /// call rather than cached, but always from the path passed to
    /// ``load_workbook``/``Vm.load_workbook_file`` — a later
    /// ``save_workbook(new_path)`` does not change what this reports, so it
    /// will not reflect a save that dropped ``<definedNames>`` (e.g. after
    /// ``rename_sheet``/``move_sheet``) or was written to a different path.
    ///
    /// Returns ``{}`` if no workbook is loaded. Raises ``ValueError`` if a
    /// workbook WAS loaded but its source file is no longer readable (this
    /// method re-reads the file on every call rather than caching).
    pub(super) fn defined_names(&self) -> PyResult<std::collections::HashMap<String, String>> {
        self.inner
            .defined_names()
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Return the name of the currently active sheet.
    pub(super) fn active_sheet(&self) -> &str {
        &self.inner.active_sheet
    }

    /// Return sheet names as the workbook shows them (original casing), in tab
    /// order. :meth:`sheet_names` returns lowercased lookup keys sorted
    /// alphabetically instead.
    pub(super) fn sheet_titles(&self) -> Vec<String> {
        self.inner.sheet_titles()
    }

    /// Return all sheet names as lowercased lookup keys, sorted alphabetically.
    /// Use :meth:`sheet_titles` for display names in tab order.
    pub(super) fn sheet_names(&self, py: Python<'_>) -> Py<PyAny> {
        let names = self.inner.sheet_names();
        names.into_pyobject(py).unwrap().into_any().unbind()
    }

    /// Return all non-empty cells in a specific sheet as ``{(row, col): value}``.
    pub(super) fn get_sheet(&self, py: Python<'_>, name: &str) -> PyResult<Py<PyAny>> {
        let dict = PyDict::new(py);
        if let Some(sheet) = self.inner.get_sheet_cells(name) {
            for ((row, col), content) in sheet {
                if !matches!(content.value, Variant::Empty) {
                    let key = (*row, *col).into_pyobject(py)?.into_any().unbind();
                    dict.set_item(key, variant_to_py(py, &content.value))?;
                }
            }
        }
        Ok(dict.into_any().unbind())
    }

    /// Save all sheets to an .xlsx file. ``path`` should end with ``.xlsx``.
    pub(super) fn save_workbook(&self, path: &str) -> PyResult<()> {
        save_workbook_impl(&self.inner, path).map_err(PyErr::new::<pyo3::exceptions::PyIOError, _>)
    }

    /// Save an XLSX without the final filesystem durability barrier. This can be
    /// faster for disposable/cache outputs, but a crash or power loss may leave
    /// the published file unwritten. Use ``save_workbook`` for durable output.
    pub(super) fn save_workbook_fast(&self, path: &str) -> PyResult<()> {
        save_workbook_impl_with_sync(&self.inner, path, false)
            .map_err(PyErr::new::<pyo3::exceptions::PyIOError, _>)
    }

    /// Return the active sheet's non-empty cells as a **pandas DataFrame**.
    ///
    /// Row indices and column indices are 1-based integers (matching VBA / Excel
    /// convention).  The DataFrame index is the row number; columns are column
    /// numbers.  Empty cells are represented as ``None`` (``pd.NA``).
    ///
    /// Raises ``ImportError`` if pandas is not installed.
    pub(super) fn cells_df(&self, py: Python<'_>) -> PyResult<Py<PyAny>> {
        let pd = py.import("pandas").map_err(|_| {
            PyErr::new::<pyo3::exceptions::PyImportError, _>(
                "pandas is required for cells_df(); install it with: pip install pandas",
            )
        })?;

        let cells = self.inner.cells();
        if cells.is_empty() {
            return pd
                .getattr("DataFrame")?
                .call0()
                .map(|df| df.into_any().unbind());
        }

        let max_row = cells.keys().map(|(r, _)| *r).max().unwrap_or(1);
        let max_col = cells.keys().map(|(_, c)| *c).max().unwrap_or(1);

        // Build a list-of-lists (row-major), None for missing cells.
        let none = py.None();
        let rows_list = pyo3::types::PyList::empty(py);
        for r in 1..=max_row {
            let row_list = pyo3::types::PyList::empty(py);
            for c in 1..=max_col {
                match cells.get(&(r, c)) {
                    Some(cell) if !matches!(cell.value, Variant::Empty) => {
                        row_list.append(variant_to_py(py, &cell.value))?;
                    }
                    _ => row_list.append(&none)?,
                }
            }
            rows_list.append(row_list)?;
        }

        let col_index: Vec<u32> = (1..=max_col).collect();
        let row_index: Vec<u32> = (1..=max_row).collect();

        let kwargs = PyDict::new(py);
        kwargs.set_item("columns", col_index)?;
        kwargs.set_item("index", row_index)?;
        pd.getattr("DataFrame")?
            .call((rows_list,), Some(&kwargs))
            .map(|df| df.into_any().unbind())
    }

    /// Read a rectangular range (e.g. ``"A1:C5"``), 1-based A1 notation.
    ///
    /// Returns a row-major nested list, ``None`` for empty cells — same
    /// per-cell typing as ``get_cell``. Multi-area addresses (``"A1:B2,D1:E2"``)
    /// and malformed/reversed addresses raise ``ValueError``.
    ///
    /// Parameters
    /// ----------
    /// addr:
    ///     A single-area A1 range, e.g. ``"A1:C5"`` or a bare cell like ``"B2"``.
    /// sheet:
    ///     Sheet to read from. Defaults to the active sheet; does **not**
    ///     change the active sheet when given.
    #[pyo3(signature = (addr, sheet = None))]
    pub(super) fn get_range(
        &self,
        py: Python<'_>,
        addr: &str,
        sheet: Option<&str>,
    ) -> PyResult<Py<PyAny>> {
        let (start, end) =
            validate_range_addr(addr).map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let height = (end.0 - start.0 + 1) as usize;
        let width = (end.1 - start.1 + 1) as usize;
        if let Some(cells) = self.inner.get_sheet_cells(&key)
            && let Some(area) = height.checked_mul(width)
            && area >= cells.len()
            && area >= BULK_RANGE_MIN_CELLS
        {
            // A range covering at least as many positions as the sheet has
            // cells: one pass over the sheet's cells is cheaper than a hash
            // lookup per position, and borrowing the values avoids cloning
            // every string before it becomes a Python object. Same values as
            // `read_rect`, which reads the same `CellContent::value`s.
            let mut grid: Vec<Option<&Variant>> = vec![None; area];
            for (&(row, col), content) in cells {
                if (start.0..=end.0).contains(&row) && (start.1..=end.1).contains(&col) {
                    grid[(row - start.0) as usize * width + (col - start.1) as usize] =
                        Some(&content.value);
                }
            }
            let _paused = GcPause::new(py)?;
            let mut rows = Vec::with_capacity(height);
            for row in grid.chunks(width) {
                let items = row.iter().map(|value| match value {
                    Some(value) => variant_to_py(py, value),
                    None => py.None(),
                });
                rows.push(pyo3::types::PyList::new(py, items)?);
            }
            return Ok(pyo3::types::PyList::new(py, rows)?.into_any().unbind());
        }
        let grid = self.inner.read_rect(&key, start.0, start.1, end.0, end.1);
        grid_to_py(py, &grid)
    }

    /// Read the stored formula text for a rectangular range. The returned
    /// row-major grid contains ``None`` for value-only/empty cells and the
    /// original formula string for formula cells; calculated values are read
    /// separately with :meth:`get_range`.
    #[pyo3(signature = (addr, sheet = None))]
    pub(super) fn get_range_formulas(
        &self,
        py: Python<'_>,
        addr: &str,
        sheet: Option<&str>,
    ) -> PyResult<Py<PyAny>> {
        let (start, end) =
            validate_range_addr(addr).map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let formulas = self
            .inner
            .read_formula_rect(&key, start.0, start.1, end.0, end.1);
        let rows = PyList::empty(py);
        for row in formulas {
            let cells = PyList::empty(py);
            for formula in row {
                match formula {
                    Some(formula) => cells.append(formula)?,
                    None => cells.append(py.None())?,
                }
            }
            rows.append(cells)?;
        }
        Ok(rows.into_any().unbind())
    }

    /// One cell as ``(formula, value, number_format)``, for the openpyxl layer:
    /// one lookup instead of three calls, and no active-sheet switch.
    #[pyo3(signature = (row, col, sheet = None))]
    pub(super) fn _cell_data(
        &self,
        py: Python<'_>,
        row: u32,
        col: u32,
        sheet: Option<&str>,
    ) -> PyResult<(Option<String>, Py<PyAny>, Option<String>)> {
        if !(1..=1_048_576).contains(&row) || !(1..=16_384).contains(&col) {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                "cell ({row}, {col}) is outside the worksheet"
            )));
        }
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let content = self
            .inner
            .get_sheet_cells(&key)
            .and_then(|cells| cells.get(&(row, col)));
        Ok((
            content
                .and_then(|c| c.formula.as_deref())
                .map(str::to_string),
            content.map_or_else(|| py.None(), |c| variant_to_py(py, &c.value)),
            self.inner
                .sheet_cell_number_format(&key, row, col)
                .map(str::to_string),
        ))
    }

    /// Every explicit number format of a sheet, as ``{(row, col): code}``.
    #[pyo3(signature = (sheet = None))]
    pub(super) fn _number_formats(
        &self,
        sheet: Option<&str>,
    ) -> PyResult<std::collections::HashMap<(u32, u32), String>> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        Ok(self
            .inner
            .sheet_number_formats(&key)
            .map(|(&pos, code)| (pos, code.clone()))
            .collect())
    }

    #[pyo3(signature = (row, col, sheet = None))]
    pub(super) fn _mark_error_cell(
        &mut self,
        row: u32,
        col: u32,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner.mark_error_cell(&key, (row, col));
        Ok(())
    }

    /// Positions of Excel error cells whose codes are not modeled by the VM.
    #[pyo3(signature = (sheet = None))]
    pub(super) fn _opaque_error_cells(&self, sheet: Option<&str>) -> PyResult<Vec<(u32, u32)>> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        Ok(self.inner.opaque_error_cells(&key))
    }

    /// Write a rectangular range (e.g. ``"A1:C2"``), 1-based A1 notation.
    ///
    /// *values* must be a strictly rectangular (non-ragged) nested sequence
    /// whose shape exactly matches *addr*'s row×col shape, or ``ValueError``
    /// is raised naming both the expected and actual shape. ``None`` in the
    /// input means an empty cell. A string value starting with ``"="`` is
    /// stored literally, never promoted to a formula — use
    /// ``set_cell_formula``/``set_cell_formula_batch`` for that. Every value
    /// is converted and the shape is checked **before** any cell is
    /// touched — a validation failure leaves every existing cell unchanged.
    ///
    /// Writing into a non-anchor cell of a merged range, or into a protected
    /// sheet, is **not** blocked — this matches ``set_cell``'s existing
    /// behavior (see docs/openpyxl-gap-audit.md for why).
    ///
    /// Parameters
    /// ----------
    /// addr:
    ///     A single-area A1 range, e.g. ``"A1:C2"``.
    /// values:
    ///     A rectangular nested sequence matching *addr*'s shape.
    /// sheet:
    ///     Sheet to write to. Defaults to the active sheet; does **not**
    ///     change the active sheet when given.
    #[pyo3(signature = (addr, values, sheet = None))]
    pub(super) fn set_range(
        &mut self,
        addr: &str,
        values: &Bound<'_, PyAny>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let (start, end) =
            validate_range_addr(addr).map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;

        // The whole grid is converted into a scratch buffer first -- nothing
        // in `self.inner` is touched until every value has converted
        // successfully AND the shape has been confirmed exact. This is what
        // makes "no partial write on validation failure" structurally true,
        // not just tested.
        let date1904 = self.inner.workbook_date1904();
        let mut grid: Vec<Vec<Variant>> = Vec::new();
        let mut row_lens: Vec<usize> = Vec::new();
        let mut date_cells: Vec<(u32, u32, &'static str)> = Vec::new();
        for (r, row_obj) in values.try_iter()?.enumerate() {
            let mut row: Vec<Variant> = Vec::new();
            for (c, cell_obj) in row_obj?.try_iter()?.enumerate() {
                let (value, date_format) = py_to_cell(&cell_obj?, date1904)?;
                if let Some(code) = date_format {
                    date_cells.push((start.0 + r as u32, start.1 + c as u32, code));
                }
                row.push(value);
            }
            row_lens.push(row.len());
            grid.push(row);
        }
        let expected = (end.0 - start.0 + 1, end.1 - start.1 + 1);
        check_grid_shape(expected, &row_lens)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;

        self.inner.write_rect(&key, start, &grid);
        self.apply_date_formats(&key, &date_cells);
        Ok(())
    }

    /// Write one row just past the sheet's used range (row 1 if the sheet is
    /// empty/all-empty; uses the true max used row, so it's correct on a
    /// sparse sheet). Returns the 1-based row number written.
    ///
    /// Same validate-then-commit and active-sheet-preservation guarantees as
    /// ``set_range``. Raises ``ValueError`` if *values* is empty.
    ///
    /// Parameters
    /// ----------
    /// values:
    ///     The row's values, written starting at column 1.
    /// sheet:
    ///     Sheet to append to. Defaults to the active sheet; does **not**
    ///     change the active sheet when given.
    #[pyo3(signature = (values, sheet = None))]
    pub(super) fn append_row(
        &mut self,
        values: &Bound<'_, PyAny>,
        sheet: Option<&str>,
    ) -> PyResult<u32> {
        let date1904 = self.inner.workbook_date1904();
        let mut row: Vec<Variant> = Vec::new();
        let mut date_columns: Vec<(u32, &'static str)> = Vec::new();
        for (c, item) in values.try_iter()?.enumerate() {
            let (value, date_format) = py_to_cell(&item?, date1904)?;
            if let Some(code) = date_format {
                date_columns.push((c as u32 + 1, code));
            }
            row.push(value);
        }
        if row.is_empty() {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "append_row: values must not be empty",
            ));
        }
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let written = self.inner.append_row_values(&key, row);
        let date_cells: Vec<(u32, u32, &'static str)> = date_columns
            .into_iter()
            .map(|(col, code)| (written, col, code))
            .collect();
        self.apply_date_formats(&key, &date_cells);
        Ok(written)
    }

    /// Values-only iteration over a rectangular region, 1-based bounds.
    ///
    /// ``max_row``/``max_col`` default to the sheet's used range; on a sheet
    /// with no non-empty cells at all **and** no explicit ``max_row``,
    /// returns ``[]`` rather than one row of ``None``\ s. Returns plain
    /// nested lists — this does **not** claim openpyxl ``Cell``-object
    /// compatibility (no ``.value``/``.style``/etc attached, just the values).
    ///
    /// Parameters
    /// ----------
    /// min_row, min_col:
    ///     1-based lower bounds (default 1).
    /// max_row, max_col:
    ///     1-based upper bounds. Default to the sheet's used range.
    /// sheet:
    ///     Sheet to read from. Defaults to the active sheet; does **not**
    ///     change the active sheet when given.
    #[pyo3(signature = (min_row = 1, max_row = None, min_col = 1, max_col = None, sheet = None))]
    #[allow(clippy::too_many_arguments)]
    pub(super) fn iter_rows(
        &self,
        py: Python<'_>,
        min_row: u32,
        max_row: Option<u32>,
        min_col: u32,
        max_col: Option<u32>,
        sheet: Option<&str>,
    ) -> PyResult<Py<PyAny>> {
        if min_row == 0 || min_col == 0 || max_row == Some(0) || max_col == Some(0) {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "row/column numbers must be >= 1",
            ));
        }
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let grid = self
            .inner
            .iter_rows_values(&key, min_row, max_row, min_col, max_col);
        grid_to_py(py, &grid)
    }

    /// Values-only, column-major iteration over a rectangular region —
    /// the transposed sibling of ``iter_rows``. Each returned inner list is
    /// one column's values, top to bottom.
    ///
    /// ``max_row``/``max_col`` default to the sheet's used range; on a sheet
    /// with no non-empty cells at all **and** no explicit ``max_col``,
    /// returns ``[]`` rather than one column of ``None``\ s. Returns plain
    /// nested lists — this does **not** claim openpyxl ``Cell``-object
    /// compatibility (no ``.value``/``.style``/etc attached, just the values).
    ///
    /// Parameters
    /// ----------
    /// min_row, min_col:
    ///     1-based lower bounds (default 1).
    /// max_row, max_col:
    ///     1-based upper bounds. Default to the sheet's used range.
    /// sheet:
    ///     Sheet to read from. Defaults to the active sheet; does **not**
    ///     change the active sheet when given.
    #[pyo3(signature = (min_row = 1, max_row = None, min_col = 1, max_col = None, sheet = None))]
    #[allow(clippy::too_many_arguments)]
    pub(super) fn iter_cols(
        &self,
        py: Python<'_>,
        min_row: u32,
        max_row: Option<u32>,
        min_col: u32,
        max_col: Option<u32>,
        sheet: Option<&str>,
    ) -> PyResult<Py<PyAny>> {
        if min_row == 0 || min_col == 0 || max_row == Some(0) || max_col == Some(0) {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "row/column numbers must be >= 1",
            ));
        }
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let grid = self
            .inner
            .iter_cols_values(&key, min_row, max_row, min_col, max_col);
        grid_to_py(py, &grid)
    }

    /// Highest used row number, or ``None`` for a sheet with zero non-empty
    /// cells (never ``0``).
    #[pyo3(signature = (sheet = None))]
    pub(super) fn max_row(&self, sheet: Option<&str>) -> PyResult<Option<u32>> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        Ok(self.inner.sheet_max_row(&key))
    }

    /// Highest used column number, or ``None`` for a sheet with zero
    /// non-empty cells (never ``0``).
    #[pyo3(signature = (sheet = None))]
    pub(super) fn max_column(&self, sheet: Option<&str>) -> PyResult<Option<u32>> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        Ok(self.inner.sheet_used_range(&key).map(|(_, (_, c2))| c2))
    }

    /// The used range as an A1-style string (e.g. ``"B2:D10"``), or ``None``
    /// for a sheet with zero non-empty cells (never ``"A1:A1"``).
    ///
    /// Min-anchored, not A1-anchored: if the only populated cell is C3, this
    /// returns ``"C3:C3"``, not ``"A1:C3"``. Always includes the ``:`` even
    /// for a single-cell range.
    #[pyo3(signature = (sheet = None))]
    pub(super) fn calculate_dimension(&self, sheet: Option<&str>) -> PyResult<Option<String>> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        Ok(self
            .inner
            .sheet_used_range(&key)
            .map(|((r1, c1), (r2, c2))| {
                format!(
                    "{}{}:{}{}",
                    xlsx_col_letters(c1),
                    r1,
                    xlsx_col_letters(c2),
                    r2
                )
            }))
    }

    /// Insert *amount* blank rows before 1-based row *idx*, shifting *idx* and
    /// everything below it down. Mirrors openpyxl's
    /// ``Worksheet.insert_rows(idx, amount=1)`` naming/value semantics.
    ///
    /// Formula cell-references naming *sheet*, workbook-wide, are updated to
    /// follow the shift — precisely:
    ///
    /// - an unqualified reference (``=A10``) shifts when its own cell lives ON
    ///   *sheet* (e.g. ``=A10`` becomes ``=A12`` when 2 rows are inserted
    ///   before row 5 on the sheet that formula is IN)
    /// - a sheet-qualified reference (``=Sheet2!A10``, ``='Sales 2026'!A10``)
    ///   shifts whenever it NAMES *sheet*, no matter which sheet hosts the
    ///   formula itself — a reference on Sheet3 to ``Sheet2!A10`` shifts when
    ///   *sheet* is Sheet2, even though it isn't Sheet3
    /// - a reference that lands inside a *deleted* band becomes ``#REF!`` on
    ///   :meth:`delete_rows` (the sheet qualifier, if any, is preserved —
    ///   only the coordinate becomes ``#REF!``)
    /// - cross-sheet formula evaluation is handled by workbook-wide
    ///   :meth:`recalculate`; :meth:`set_cell_formula` stores a qualified
    ///   formula with an Empty cached value until that recalculation runs
    /// - a formula that couldn't be parsed at all (external workbook
    ///   references like ``[Book2.xlsx]Sheet1!A1`` and anything else outside
    ///   same-workbook `A1` syntax) is left exactly as-is rather than
    ///   partially rewritten; 3D references (``Sheet1:Sheet3!A1``) are not
    ///   moved by an edit on one sheet
    ///
    /// Also shifts merged ranges, hidden-row markers, per-cell
    /// styles/number formats, and row heights on *sheet* the same way real
    /// Excel does; range-move (:meth:`move_range`) deliberately does not
    /// carry hidden-row markers or row heights along, since those belong to
    /// the row itself, not to the moved cell content. Does not recompute any
    /// cached formula value — call :meth:`recalculate` afterwards if you need
    /// fresh values
    /// (the workbook-wide qualified-reference path recalculates all sheets;
    /// the fast path for unqualified formulas remains active-sheet scoped).
    /// See docs/openpyxl-gap-audit.md and ROADMAP.md's known gaps.
    ///
    /// Parameters
    /// ----------
    /// idx:
    ///     1-based row number to insert before.
    /// amount:
    ///     Number of rows to insert (default 1).
    /// sheet:
    ///     Sheet to modify. Defaults to the active sheet; never changes which
    ///     sheet is active.
    ///
    /// Raises ``ValueError`` if *idx*/*amount* is 0, the edited band runs past
    /// Excel's own grid limit (1,048,576 rows), an insert would push
    /// non-empty cells (values, formulas, cell formats, comments, hyperlinks,
    /// merges or tables) off the end of the sheet, the sheet is protected, or
    /// *sheet* is unknown. Nothing is changed when it raises.
    #[pyo3(signature = (idx, amount = 1, sheet = None))]
    pub(super) fn insert_rows(
        &mut self,
        idx: u32,
        amount: u32,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        const MAX_ROW: u32 = 1_048_576;
        if idx == 0 || amount == 0 || idx > MAX_ROW || amount > MAX_ROW {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "idx and amount must be between 1 and 1_048_576",
            ));
        }
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .insert_rows_on_sheet(&key, idx, amount)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Delete *amount* rows starting at 1-based row *idx*, shifting everything
    /// below the deleted band up. Mirrors openpyxl's
    /// ``Worksheet.delete_rows(idx, amount=1)`` naming/value semantics.
    ///
    /// Formula references are updated workbook-wide the same way
    /// :meth:`insert_rows` documents in full — unqualified references on
    /// *sheet* itself, and any sheet-qualified reference naming *sheet* from
    /// anywhere in the workbook, both shift; a reference into the deleted
    /// band becomes ``#REF!``; cross-sheet formula evaluation remains
    /// unsupported. Also shifts merged ranges, hidden-row markers, per-cell
    /// styles/number formats, and row heights the same way :meth:`insert_rows`
    /// documents in full.
    ///
    /// Parameters
    /// ----------
    /// idx:
    ///     1-based row number to start deleting from.
    /// amount:
    ///     Number of rows to delete (default 1).
    /// sheet:
    ///     Sheet to modify. Defaults to the active sheet; never changes which
    ///     sheet is active.
    ///
    /// Raises ``ValueError`` if *idx*/*amount* is 0, the edited band runs past
    /// Excel's own grid limit (1,048,576 rows), an insert would push
    /// non-empty cells (values, formulas, cell formats, comments, hyperlinks,
    /// merges or tables) off the end of the sheet, the sheet is protected, or
    /// *sheet* is unknown. Nothing is changed when it raises.
    #[pyo3(signature = (idx, amount = 1, sheet = None))]
    pub(super) fn delete_rows(
        &mut self,
        idx: u32,
        amount: u32,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        const MAX_ROW: u32 = 1_048_576;
        if idx == 0 || amount == 0 || idx > MAX_ROW || amount > MAX_ROW {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "idx and amount must be between 1 and 1_048_576",
            ));
        }
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .delete_rows_on_sheet(&key, idx, amount)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Insert *amount* blank columns before 1-based column *idx*, shifting *idx*
    /// and everything to its right, right. Mirrors openpyxl's
    /// ``Worksheet.insert_cols(idx, amount=1)`` naming/value semantics.
    ///
    /// Formula references are updated workbook-wide the same way
    /// :meth:`insert_rows` documents in full, on the column axis. Also shifts
    /// merged ranges, hidden-column markers, per-cell styles/number formats,
    /// and column widths on *sheet* the same way real Excel does; range-move
    /// (:meth:`move_range`) deliberately does not carry hidden-column markers
    /// or column widths along, since those belong to the column itself, not
    /// to the moved cell content.
    ///
    /// Parameters
    /// ----------
    /// idx:
    ///     1-based column number to insert before.
    /// amount:
    ///     Number of columns to insert (default 1).
    /// sheet:
    ///     Sheet to modify. Defaults to the active sheet; never changes which
    ///     sheet is active.
    ///
    /// Raises ``ValueError`` if *idx*/*amount* is 0, the edited band runs past
    /// Excel's own grid limit (16,384 columns, i.e. ``XFD``), an insert would push
    /// non-empty cells (values, formulas, cell formats, comments, hyperlinks,
    /// merges or tables) off the end of the sheet, the sheet is protected, or
    /// *sheet* is unknown. Nothing is changed when it raises.
    #[pyo3(signature = (idx, amount = 1, sheet = None))]
    pub(super) fn insert_cols(
        &mut self,
        idx: u32,
        amount: u32,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        const MAX_COL: u32 = 16_384;
        if idx == 0 || amount == 0 || idx > MAX_COL || amount > MAX_COL {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "idx and amount must be between 1 and 16_384",
            ));
        }
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .insert_cols_on_sheet(&key, idx, amount)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Delete *amount* columns starting at 1-based column *idx*, shifting
    /// everything to the right of the deleted band left. Mirrors openpyxl's
    /// ``Worksheet.delete_cols(idx, amount=1)`` naming/value semantics.
    ///
    /// Formula references are updated workbook-wide the same way
    /// :meth:`insert_rows` documents in full, on the column axis (a reference
    /// into the deleted band becomes ``#REF!``). Also shifts merged ranges,
    /// hidden-column markers, per-cell styles/number formats, and column
    /// widths the same way :meth:`insert_cols` documents in full.
    ///
    /// Parameters
    /// ----------
    /// idx:
    ///     1-based column number to start deleting from.
    /// amount:
    ///     Number of columns to delete (default 1).
    /// sheet:
    ///     Sheet to modify. Defaults to the active sheet; never changes which
    ///     sheet is active.
    ///
    /// Raises ``ValueError`` if *idx*/*amount* is 0, the edited band runs past
    /// Excel's own grid limit (16,384 columns, i.e. ``XFD``), an insert would push
    /// non-empty cells (values, formulas, cell formats, comments, hyperlinks,
    /// merges or tables) off the end of the sheet, the sheet is protected, or
    /// *sheet* is unknown. Nothing is changed when it raises.
    #[pyo3(signature = (idx, amount = 1, sheet = None))]
    pub(super) fn delete_cols(
        &mut self,
        idx: u32,
        amount: u32,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        const MAX_COL: u32 = 16_384;
        if idx == 0 || amount == 0 || idx > MAX_COL || amount > MAX_COL {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "idx and amount must be between 1 and 16_384",
            ));
        }
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .delete_cols_on_sheet(&key, idx, amount)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Return every merged range on a sheet as A1-style strings (e.g.
    /// ``["B1:C1"]``).
    ///
    /// Order matches source-file/insertion order (a stable list, never
    /// re-sorted) — do not assume alphabetical or row-major order.
    ///
    /// Raises ``ValueError`` if *sheet* is unknown.
    #[pyo3(signature = (sheet = None))]
    pub(super) fn merged_cells(&self, sheet: Option<&str>) -> PyResult<Vec<String>> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        Ok(self
            .inner
            .merged_ranges
            .get(&key)
            .map(|ranges| ranges.iter().map(merge_rect_to_a1).collect())
            .unwrap_or_default())
    }

    /// Every table defined on *sheet* (defaults to the active sheet), read-only.
    /// Each table is a dict:
    ///
    /// ``{"name": ..., "display_name": ..., "ref": "A1:C4", "header_row_count": 1,
    /// "totals_row_count": 0, "totals_row_shown": False, "style_name": ...,
    /// "auto_filter_ref": "A1:C4" or None, "autofilter_columns": [...], "columns": [...]}``
    ///
    /// Each column is ``{"id": ..., "name": ..., "totals_row_function": ...,
    /// "totals_row_label": ..., "calculated_column_formula": ...}`` — string fields
    /// are ``None`` when the attribute is absent in the source file.
    /// ``autofilter_columns`` is the table's own nested autofilter's active filter
    /// criteria (0.16.0-B2), same dict shape as :meth:`autofilter`'s own ``"columns"``
    /// key — set via :meth:`set_table_equality_filter` and friends, empty if
    /// ``auto_filter_ref`` is ``None`` or no criteria has been set yet.
    ///
    /// Structural editing (:meth:`create_table`/:meth:`edit_table`) is real, but
    /// structured references (``Table1[@Qty]``) are entirely out of scope —
    /// ``calculated_column_formula`` is the raw, unparsed formula text, never
    /// evaluated. An unmodified table survives every save unchanged regardless of
    /// whether this method is ever called.
    ///
    /// Raises ``ValueError`` if *sheet* is unknown.
    #[pyo3(signature = (sheet = None))]
    pub(super) fn tables(&self, py: Python<'_>, sheet: Option<&str>) -> PyResult<Py<PyAny>> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let list = PyList::empty(py);
        for t in self.inner.tables.get(&key).into_iter().flatten() {
            let dict = PyDict::new(py);
            dict.set_item("name", &t.name)?;
            dict.set_item("display_name", &t.display_name)?;
            dict.set_item("ref", merge_rect_to_a1(&t.ref_range))?;
            dict.set_item("header_row_count", t.header_row_count)?;
            dict.set_item("totals_row_count", t.totals_row_count)?;
            dict.set_item("totals_row_shown", t.totals_row_shown)?;
            dict.set_item("style_name", t.style_name.as_deref())?;
            dict.set_item(
                "auto_filter_ref",
                t.auto_filter_ref.as_ref().map(merge_rect_to_a1),
            )?;
            let filter_cols = PyList::empty(py);
            for c in &t.autofilter_columns {
                filter_cols.append(filter_column_to_pydict(py, c)?)?;
            }
            dict.set_item("autofilter_columns", filter_cols)?;
            let cols = PyList::empty(py);
            for c in &t.columns {
                let cd = PyDict::new(py);
                cd.set_item("id", c.id.as_deref())?;
                cd.set_item("name", &c.name)?;
                cd.set_item("totals_row_function", c.totals_row_function.as_deref())?;
                cd.set_item("totals_row_label", c.totals_row_label.as_deref())?;
                cd.set_item(
                    "calculated_column_formula",
                    c.calculated_column_formula.as_deref(),
                )?;
                cols.append(cd)?;
            }
            dict.set_item("columns", cols)?;
            list.append(dict)?;
        }
        Ok(list.into_any().unbind())
    }

    /// Creates a merge over *addr*. Rejects a single-cell address (nothing
    /// would actually be merged) and rejects a merge that would overlap an
    /// existing one on the same sheet — two overlapping merges is invalid
    /// OOXML, not just a fidelity gap.
    ///
    /// Does **not** touch cell values — whatever is in the covered cells (if
    /// anything) stays exactly as it was.
    ///
    /// Raises ``ValueError`` on a bad, oversized, or single-cell address, an
    /// overlapping merge, or an unknown *sheet* name.
    #[pyo3(signature = (addr, sheet = None))]
    pub(super) fn merge_cells(&mut self, addr: &str, sheet: Option<&str>) -> PyResult<()> {
        const MAX_ROW: u32 = 1_048_576;
        const MAX_COL: u32 = 16_384;
        let ((r1, c1), (r2, c2)) =
            validate_range_addr(addr).map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        // Same ceiling as sort_range -- an unbounded merge address writes a
        // real <mergeCell> spanning the whole sheet into the saved file.
        if r2 > MAX_ROW || c2 > MAX_COL {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                "range exceeds sheet bounds (max row {MAX_ROW}, max col {MAX_COL}), got row {r2}, col {c2}"
            )));
        }
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .merge_cells(&key, r1, c1, r2, c2)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Removes a merge whose range exactly matches *addr*. An inexact/
    /// partial match is rejected rather than silently no-opping.
    ///
    /// Raises ``ValueError`` on a bad or oversized address, no exact match,
    /// or an unknown *sheet* name.
    #[pyo3(signature = (addr, sheet = None))]
    pub(super) fn unmerge_cells(&mut self, addr: &str, sheet: Option<&str>) -> PyResult<()> {
        const MAX_ROW: u32 = 1_048_576;
        const MAX_COL: u32 = 16_384;
        let ((r1, c1), (r2, c2)) =
            validate_range_addr(addr).map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        if r2 > MAX_ROW || c2 > MAX_COL {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                "range exceeds sheet bounds (max row {MAX_ROW}, max col {MAX_COL}), got row {r2}, col {c2}"
            )));
        }
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .unmerge_cells(&key, r1, c1, r2, c2)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Moves the range at *addr* by *rows* rows and *cols* columns (either
    /// may be negative, moving up/left) — 0.14.0-A4, same-sheet only.
    ///
    /// A reference (unqualified, or qualified naming this sheet) whose
    /// target cell falls inside *addr* follows the move to its new
    /// location, regardless of whether the referencing formula's own cell
    /// is inside or outside the moved range — matches real Excel's own
    /// "reference tracks cell identity" behavior, not a relative-offset
    /// rule. A range reference (e.g. inside a ``SUM``) with exactly one
    /// corner inside the moved area has unconfirmed behavior in real Excel
    /// (see ``internal_docs/range-move-0.14.0-a4-design.md``); rather than
    /// guess, the **whole** move is rejected and nothing changes.
    ///
    /// Source and destination may overlap — handled atomically, not with a
    /// naive cell-by-cell copy. A pre-existing cell at the destination that
    /// isn't itself part of the move is overwritten, matching real Excel's
    /// own paste behavior.
    ///
    /// Merged ranges, per-cell styles, and per-cell number formats inside
    /// *addr* move with it, using the same inside/outside/ambiguous-corner
    /// rules as formula references above (a merge with exactly one corner
    /// inside the moved area is rejected the same way an ambiguous range
    /// reference is). Does **not** move hidden-row/column markers, row
    /// heights, or column widths — those belong to the row/column itself,
    /// not to the moved cell content, matching real Excel's own paste
    /// behavior; see ROADMAP.md's 0.14.0-B. Cached values are left stale,
    /// same as every other structural edit — call recalculation yourself if
    /// you need fresh values.
    ///
    /// Cross-sheet moves are not supported this round (a qualified
    /// reference naming a *different* sheet is always left untouched, even
    /// if the mechanics above sound like they'd otherwise apply).
    ///
    /// Raises ``ValueError`` on a bad/oversized address, a destination that
    /// would fall outside the sheet, an unknown *sheet*, or the ambiguous
    /// range-reference case above.
    #[pyo3(signature = (addr, rows = 0, cols = 0, sheet = None))]
    pub(super) fn move_range(
        &mut self,
        addr: &str,
        rows: i64,
        cols: i64,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        const MAX_ROW: u32 = 1_048_576;
        const MAX_COL: u32 = 16_384;
        let ((r1, c1), (r2, c2)) =
            validate_range_addr(addr).map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        if r2 > MAX_ROW || c2 > MAX_COL {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                "range exceeds sheet bounds (max row {MAX_ROW}, max col {MAX_COL}), got row {r2}, col {c2}"
            )));
        }
        let dest_r1 = r1 as i64 + rows;
        let dest_c1 = c1 as i64 + cols;
        let dest_r2 = r2 as i64 + rows;
        let dest_c2 = c2 as i64 + cols;
        if dest_r1 < 1 || dest_c1 < 1 {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "move destination is out of bounds (row/col must stay >= 1)".to_string(),
            ));
        }
        if dest_r2 > MAX_ROW as i64 || dest_c2 > MAX_COL as i64 {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                "move destination exceeds sheet bounds (max row {MAX_ROW}, max col {MAX_COL})"
            )));
        }
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .move_range_on_sheet(
                &key,
                formula::MoveRect { r1, c1, r2, c2 },
                dest_r1 as u32,
                dest_c1 as u32,
            )
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Sets every cell in *addr* to *format_code* (e.g. ``"#,##0.00"``, ``"m/d/yyyy"``,
    /// or a genuinely custom code like ``"0.00\"kg\""``) -- 0.15.0-A.
    ///
    /// An existing built-in (ids 0-49) or this file's own existing custom format is
    /// reused if *format_code* already matches one exactly; otherwise a new custom
    /// ``<numFmt>`` is minted on save. Every other style attribute on each cell (font,
    /// fill, border, alignment, protection) is preserved unchanged -- setting those is
    /// 0.15.0-B, not this method. Cells that already share a style index with cells
    /// OUTSIDE *addr* never have that shared index mutated in place: each touched cell
    /// gets a fresh or reused index of its own, so untouched cells elsewhere are
    /// unaffected, even if they happened to look identical before this call.
    ///
    /// Takes effect immediately for reads (:meth:`get_cell_number_format` reflects the
    /// new value right away), but the underlying ``xl/styles.xml`` write is deferred to
    /// :meth:`save_workbook` -- calling this without ever saving has no on-disk effect.
    ///
    /// A cell that never receives a value (via :meth:`set_cell` or otherwise) by the
    /// time you save has no persisted effect on disk, even though a read right after
    /// this call still reports the new format -- the writer only emits a ``<c>``
    /// element for a cell with actual content, a pre-existing limitation that predates
    /// this method (a loaded file's own genuinely empty, pre-formatted cell is dropped
    /// the same way on any save). See ROADMAP.md's known gaps.
    ///
    /// Parameters
    /// ----------
    /// addr:
    ///     A single-area A1 range, e.g. ``"B2:B100"``, or a single cell.
    /// format_code:
    ///     The number-format code to apply.
    /// sheet:
    ///     Sheet to modify. Defaults to the active sheet; does **not** change the
    ///     active sheet when given.
    ///
    /// Raises ``ValueError`` on a bad/oversized address or an unknown *sheet*.
    #[pyo3(signature = (addr, format_code, sheet = None))]
    pub(super) fn set_number_format(
        &mut self,
        addr: &str,
        format_code: &str,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let ((r1, c1), (r2, c2)) =
            validate_range_addr(addr).map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .set_number_format_on_sheet(&key, r1, c1, r2, c2, format_code);
        Ok(())
    }

    /// Sets font/fill/border/alignment/protection properties, and/or an existing named
    /// style, on every cell in *addr* -- 0.15.0-B/C1. At least one of *font*/*fill*/
    /// *border*/*alignment*/*protection*/*named_style* must be given. Each of the five
    /// dict arguments carries only the properties you want to change; anything a dict
    /// doesn't mention is left exactly as that cell's current style already has it --
    /// e.g. ``font={"bold": True}`` on a cell with an existing colored, sized font
    /// changes only boldness, the color/size survive untouched. Calling this more than
    /// once on the same cell before a save accumulates: a ``fill=...`` call after an
    /// earlier ``font=...`` call keeps both.
    ///
    /// ``font`` keys: ``bold``, ``italic``, ``underline``, ``strike`` (all ``bool``),
    /// ``size`` (number), ``color`` (hex string), ``name`` (string).
    ///
    /// ``fill`` keys: ``type`` (only ``"solid"`` is implemented — gradient/pattern fills
    /// are a future milestone), ``color`` (hex string, required). Unlike the other four,
    /// a fill request REPLACES the cell's whole fill record rather than merging onto it
    /// (matches real Excel's own single-color fill picker).
    ///
    /// ``border`` keys: any of ``left``/``right``/``top``/``bottom``/``diagonal``, each
    /// itself a dict with ``style`` (string, e.g. ``"thin"``/``"thick"``) and/or
    /// ``color`` (hex string). Only the sides you name are touched.
    ///
    /// ``alignment`` keys: ``horizontal``, ``vertical`` (strings, e.g. ``"center"``),
    /// ``wrap_text`` (``bool``), ``indent`` (non-negative integer).
    ///
    /// ``protection`` keys: ``locked``, ``hidden`` (both ``bool``).
    ///
    /// ``named_style`` (0.15.0-C1): a style name already defined in the LOADED file's own
    /// ``<cellStyles>`` (e.g. ``"Hyperlink"``, in whatever language the file itself uses
    /// for it — real Japanese-locale files spell it ``"ハイパーリンク"``). Bakes that
    /// style's font/fill/border/number-format/alignment/protection directly onto the
    /// cell, matching real Excel's own behavior — resolved FIRST, before any of the other
    /// five arguments on the same call, which then apply on top of it if also given.
    /// Raises ``OSError`` from :meth:`save_workbook` (not immediately — resolution is
    /// deferred like every other style edit, and :meth:`save_workbook` maps every save
    /// failure to ``OSError`` regardless of cause) if the name doesn't exist in this
    /// file. Defining a brand-new named style that doesn't already exist is not
    /// supported — only applying one the file already has.
    ///
    /// Color strings are a 6-digit RGB hex (``"4472C4"``, alpha assumed fully opaque) or
    /// an 8-digit ARGB hex (``"FF4472C4"``), with or without a leading ``#``. Only
    /// literal colors are supported — a theme-relative color (Excel's own theme palette)
    /// can't be set this way; cloning a font/fill/border that already uses one and not
    /// touching that specific property preserves it unchanged.
    ///
    /// Same safety/deferred-write model as :meth:`set_number_format`: never mutates a
    /// style record shared with cells outside *addr*, and the underlying
    /// ``xl/styles.xml`` write is deferred to :meth:`save_workbook`.
    ///
    /// Parameters
    /// ----------
    /// addr:
    ///     A single-area A1 range, e.g. ``"A1:D1"``, or a single cell.
    /// font, fill, border, alignment, protection:
    ///     Optional dicts, see above.
    /// named_style:
    ///     Optional existing style name, see above. At least one of the six arguments
    ///     must be given.
    /// sheet:
    ///     Sheet to modify. Defaults to the active sheet; does **not** change the
    ///     active sheet when given.
    ///
    /// Raises ``ValueError`` on a bad/oversized address, an unknown *sheet*, no
    /// arguments given, an unsupported ``fill['type']``, a missing required key
    /// (``fill`` needs ``color``), or a malformed color string. Raises ``TypeError`` on
    /// a wrong-typed value within a dict. An unknown *named_style* is NOT caught here —
    /// see above, it surfaces as ``OSError`` from :meth:`save_workbook` instead.
    #[pyo3(signature = (addr, font=None, fill=None, border=None, alignment=None, protection=None, named_style=None, sheet=None))]
    #[allow(clippy::too_many_arguments)]
    pub(super) fn set_style(
        &mut self,
        addr: &str,
        font: Option<&Bound<'_, PyDict>>,
        fill: Option<&Bound<'_, PyDict>>,
        border: Option<&Bound<'_, PyDict>>,
        alignment: Option<&Bound<'_, PyDict>>,
        protection: Option<&Bound<'_, PyDict>>,
        named_style: Option<&str>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        if font.is_none()
            && fill.is_none()
            && border.is_none()
            && alignment.is_none()
            && protection.is_none()
            && named_style.is_none()
        {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "set_style requires at least one of font/fill/border/alignment/protection/named_style",
            ));
        }
        let ((r1, c1), (r2, c2)) =
            validate_range_addr(addr).map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;

        let edit = StyleAttrEdit {
            font: font.map(extract_font_edit).transpose()?,
            fill: fill.map(extract_fill_edit).transpose()?,
            border: border.map(extract_border_edit).transpose()?,
            alignment: alignment.map(extract_alignment_edit).transpose()?,
            protection: protection.map(extract_protection_edit).transpose()?,
            named_style: named_style.map(str::to_string),
        };
        self.inner.set_style_on_sheet(&key, r1, c1, r2, c2, &edit);
        Ok(())
    }

    /// Return one cell's effective style as nested dicts with the same keys
    /// :meth:`set_style` accepts: ``font``, ``fill``, ``border``, ``alignment``
    /// and ``protection``. Theme colors read back as ``None``.
    ///
    /// Raises ``ValueError`` if *addr* is not one cell or *sheet* is unknown.
    #[pyo3(signature = (addr, sheet = None))]
    pub(super) fn get_style(
        &mut self,
        py: Python<'_>,
        addr: &str,
        sheet: Option<&str>,
    ) -> PyResult<Py<PyAny>> {
        let ((row, col), end) =
            validate_range_addr(addr).map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        if end != (row, col) {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "get_style takes a single cell",
            ));
        }
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let format = self.inner.cell_format(&key, row, col);
        let argb = |rgb: Option<u32>| rgb.map(|rgb| format!("FF{rgb:06X}"));

        let font = PyDict::new(py);
        font.set_item("bold", format.bold)?;
        font.set_item("italic", format.italic)?;
        font.set_item("underline", format.underline)?;
        font.set_item("strike", format.strike)?;
        font.set_item("size", format.size)?;
        font.set_item("name", &format.name)?;
        font.set_item("color", argb(format.font_rgb))?;
        let fill = PyDict::new(py);
        fill.set_item(
            "type",
            if format.fill_rgb.is_some() {
                "solid"
            } else {
                "none"
            },
        )?;
        fill.set_item("color", argb(format.fill_rgb))?;
        let border = PyDict::new(py);
        for (name, side) in vm::formatting::BORDER_SIDES.iter().zip(&format.border) {
            let dict = PyDict::new(py);
            dict.set_item("style", &side.style)?;
            dict.set_item("color", argb(side.rgb))?;
            border.set_item(name, dict)?;
        }
        let alignment = PyDict::new(py);
        alignment.set_item("horizontal", &format.horizontal)?;
        alignment.set_item("vertical", &format.vertical)?;
        alignment.set_item("wrap_text", format.wrap)?;
        alignment.set_item("indent", format.indent)?;
        let protection = PyDict::new(py);
        protection.set_item("locked", format.locked)?;
        protection.set_item("hidden", format.hidden)?;

        let style = PyDict::new(py);
        style.set_item("font", font)?;
        style.set_item("fill", fill)?;
        style.set_item("border", border)?;
        style.set_item("alignment", alignment)?;
        style.set_item("protection", protection)?;
        Ok(style.into_any().unbind())
    }

    /// Sets 1-based *row*'s DEFAULT style (0.15.0-C2) — applies to any cell in *row*
    /// that carries no explicit style of its own; a cell's own :meth:`set_style` always
    /// wins over its row's default. Same argument shapes, safety model, and deferred-
    /// write behavior as :meth:`set_style` (font/fill/border/alignment/protection/
    /// named_style, literal-RGB-only colors, resolved at :meth:`save_workbook` time) —
    /// see that method's own docstring for the full per-argument reference. Out of
    /// scope: theme-relative color minting, copy-style, named-style creation — same
    /// exclusions as :meth:`set_style`.
    ///
    /// Parameters
    /// ----------
    /// row:
    ///     1-based row number.
    /// font, fill, border, alignment, protection:
    ///     Optional dicts, see :meth:`set_style`.
    /// named_style:
    ///     Optional existing style name, see :meth:`set_style`.
    /// sheet:
    ///     Sheet to modify. Defaults to the active sheet; does **not** change the
    ///     active sheet when given.
    ///
    /// Raises ``ValueError`` if *row* is 0 or exceeds Excel's own grid limit
    /// (1,048,576 rows), an unknown *sheet*, no arguments given, or a malformed
    /// font/fill/border/alignment/protection value — same validation as
    /// :meth:`set_style`.
    #[pyo3(signature = (row, font=None, fill=None, border=None, alignment=None, protection=None, named_style=None, sheet=None))]
    #[allow(clippy::too_many_arguments)]
    pub(super) fn set_row_style(
        &mut self,
        row: u32,
        font: Option<&Bound<'_, PyDict>>,
        fill: Option<&Bound<'_, PyDict>>,
        border: Option<&Bound<'_, PyDict>>,
        alignment: Option<&Bound<'_, PyDict>>,
        protection: Option<&Bound<'_, PyDict>>,
        named_style: Option<&str>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        const MAX_ROW: u32 = 1_048_576;
        if font.is_none()
            && fill.is_none()
            && border.is_none()
            && alignment.is_none()
            && protection.is_none()
            && named_style.is_none()
        {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "set_row_style requires at least one of font/fill/border/alignment/protection/named_style",
            ));
        }
        if row == 0 || row > MAX_ROW {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "row must be between 1 and 1_048_576",
            ));
        }
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let edit = StyleAttrEdit {
            font: font.map(extract_font_edit).transpose()?,
            fill: fill.map(extract_fill_edit).transpose()?,
            border: border.map(extract_border_edit).transpose()?,
            alignment: alignment.map(extract_alignment_edit).transpose()?,
            protection: protection.map(extract_protection_edit).transpose()?,
            named_style: named_style.map(str::to_string),
        };
        self.inner.set_row_style_on_sheet(&key, row, &edit);
        Ok(())
    }

    /// Column-axis mirror of :meth:`set_row_style` — sets 1-based *col*'s DEFAULT style
    /// (0.15.0-C2). See that method's own docstring for the full argument reference.
    ///
    /// Raises ``ValueError`` if *col* is 0 or exceeds Excel's own grid limit
    /// (16,384 columns), an unknown *sheet*, no arguments given, or a malformed
    /// font/fill/border/alignment/protection value.
    #[pyo3(signature = (col, font=None, fill=None, border=None, alignment=None, protection=None, named_style=None, sheet=None))]
    #[allow(clippy::too_many_arguments)]
    pub(super) fn set_column_style(
        &mut self,
        col: u32,
        font: Option<&Bound<'_, PyDict>>,
        fill: Option<&Bound<'_, PyDict>>,
        border: Option<&Bound<'_, PyDict>>,
        alignment: Option<&Bound<'_, PyDict>>,
        protection: Option<&Bound<'_, PyDict>>,
        named_style: Option<&str>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        const MAX_COL: u32 = 16_384;
        if font.is_none()
            && fill.is_none()
            && border.is_none()
            && alignment.is_none()
            && protection.is_none()
            && named_style.is_none()
        {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "set_column_style requires at least one of font/fill/border/alignment/protection/named_style",
            ));
        }
        if col == 0 || col > MAX_COL {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "col must be between 1 and 16_384",
            ));
        }
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let edit = StyleAttrEdit {
            font: font.map(extract_font_edit).transpose()?,
            fill: fill.map(extract_fill_edit).transpose()?,
            border: border.map(extract_border_edit).transpose()?,
            alignment: alignment.map(extract_alignment_edit).transpose()?,
            protection: protection.map(extract_protection_edit).transpose()?,
            named_style: named_style.map(str::to_string),
        };
        self.inner.set_column_style_on_sheet(&key, col, &edit);
        Ok(())
    }

    /// Copies *source*'s complete style (font, fill, border, number format, alignment,
    /// and protection — everything, matching Excel's own "Format Painter") onto every
    /// cell in *dest* -- 0.15.0-C1. Picks up whatever *source*'s style resolves to at
    /// save time, including a `set_style`/`set_number_format` edit made on *source*
    /// itself earlier in the same session, even if not yet saved — no need to save
    /// between editing *source* and copying it. No new style record is ever created:
    /// *dest* cells simply point at the same underlying style as *source*, exactly what
    /// multiple cells sharing one style already means in the file format.
    ///
    /// A later `copy_style`/`set_style`/`set_number_format` call targeting the same
    /// destination cell before the next save always wins over an earlier one on that
    /// cell — but between two DIFFERENT features touching the same cell before one save,
    /// `copy_style` always takes effect last regardless of call order (it's resolved
    /// after every other pending style edit at save time).
    ///
    /// Parameters
    /// ----------
    /// source:
    ///     A single cell address, e.g. ``"A1"``.
    /// dest:
    ///     A single-area A1 range, e.g. ``"A2:A20"``, or a single cell.
    /// sheet:
    ///     Sheet both *source* and *dest* are on. Defaults to the active sheet; does
    ///     **not** change the active sheet when given.
    ///
    /// Raises ``ValueError`` if *source* isn't exactly one cell, on a bad/oversized
    /// *dest* address, or an unknown *sheet*.
    #[pyo3(signature = (source, dest, sheet = None))]
    pub(super) fn copy_style(
        &mut self,
        source: &str,
        dest: &str,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let (src_start, src_end) =
            validate_range_addr(source).map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        if src_start != src_end {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "copy_style's source must be exactly one cell",
            ));
        }
        let ((r1, c1), (r2, c2)) =
            validate_range_addr(dest).map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .copy_style_on_sheet(&key, src_start, r1, c1, r2, c2);
        Ok(())
    }

    /// Edits an existing table (0.16.0-A2) — rename, resize, restyle, totals-row
    /// show/hide, and column add/remove. Every parameter but *name* defaults to "don't
    /// change" — pass only what you want to edit.
    ///
    /// *name* matches the table's current ``display_name`` first, falling back to its
    /// legacy ``name`` — the two are normally identical; only ``display_name`` is ever
    /// changed by *display_name* here.
    ///
    /// *add_columns* only ever appends new, empty columns at the table's right edge
    /// (no mid-table insertion). *remove_columns* accepts any existing column by name,
    /// in any position — matching real Excel's own UI behavior, this **deletes every
    /// cell value in that column's full range within the table** (header row through
    /// totals row, not just the data rows) and shifts every column to its right left by
    /// one to close the gap. The whole call is validated before anything is touched: an
    /// unknown column name in *remove_columns* rejects the entire call, not just that
    /// one column.
    ///
    /// Not supported: structured references or calculated-column authoring (out of
    /// scope for all of 0.16.0-A — an existing calculated column's formula text is left
    /// untouched), mid-table column insertion, or removing/renaming the table's own
    /// ``name`` (only ``display_name`` is editable). See :meth:`create_table` for
    /// creating a new table.
    ///
    /// Parameters
    /// ----------
    /// name:
    ///     The table to edit, by its current ``display_name`` or ``name``.
    /// sheet:
    ///     Sheet the table is on. Defaults to the active sheet.
    /// display_name:
    ///     New display name, or ``None`` to leave unchanged.
    /// ref:
    ///     New bounding range, e.g. ``"A1:D10"``, or ``None`` to leave unchanged.
    /// style_name:
    ///     New table style name, or ``None`` to leave unchanged. There is no way to
    ///     clear an existing style back to "none" in this version.
    /// totals_row_shown:
    ///     Show/hide the totals row, or ``None`` to leave unchanged.
    /// add_columns:
    ///     Names of new columns to append at the right edge, in order.
    /// remove_columns:
    ///     Names of existing columns to remove, in any order — see the data-loss note
    ///     above.
    ///
    /// Raises ``ValueError`` if *sheet* is unknown, *name* doesn't match any table on
    /// it, *ref* is a bad address, or *remove_columns* names a column the table doesn't
    /// have.
    #[pyo3(signature = (name, sheet = None, display_name = None, r#ref = None, style_name = None, totals_row_shown = None, add_columns = None, remove_columns = None))]
    #[allow(clippy::too_many_arguments)]
    pub(super) fn edit_table(
        &mut self,
        name: &str,
        sheet: Option<&str>,
        display_name: Option<&str>,
        r#ref: Option<&str>,
        style_name: Option<&str>,
        totals_row_shown: Option<bool>,
        add_columns: Option<Vec<String>>,
        remove_columns: Option<Vec<String>>,
    ) -> PyResult<()> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let ref_range = r#ref
            .map(validate_range_addr)
            .transpose()
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .edit_table_on_sheet(
                &key,
                name,
                display_name,
                ref_range,
                style_name,
                totals_row_shown,
                &add_columns.unwrap_or_default(),
                &remove_columns.unwrap_or_default(),
            )
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Creates a new table from scratch (0.16.0-A3). *ref*'s first (header) row must
    /// already hold the column names the new table will use — this call never writes
    /// any cell value itself, matching real Excel/``openpyxl``'s own "Insert Table"
    /// behavior over pre-existing headers. No ``columns=`` parameter: header text is
    /// read from the sheet, not supplied separately.
    ///
    /// At least one of *name*/*display_name* is required; the one you omit defaults to
    /// the other (real Excel allows them to differ — *display_name* is what structured
    /// references and the UI key on, *name* is a legacy identifier usually identical to
    /// it). *style_name* is left unset (no table style) if omitted.
    ///
    /// Not supported: structured references or calculated-column authoring (out of
    /// scope for all of 0.16.0-A), AutoFilter criteria (a bare, criteria-free
    /// ``<autoFilter>`` matching *ref* is always included structurally, matching real
    /// Excel/``openpyxl``'s own table shape — actual filtering is 0.16.0-B), or
    /// workbook-wide ``display_name`` uniqueness validation (not checked, matching
    /// :meth:`rename_sheet`'s own pre-existing lack of name-rule validation).
    ///
    /// Parameters
    /// ----------
    /// ref:
    ///     The table's full bounding range, header row included, e.g. ``"A1:C4"``.
    /// sheet:
    ///     Sheet to create the table on. Defaults to the active sheet.
    /// name:
    ///     Legacy table identifier. Defaults to *display_name* if omitted.
    /// display_name:
    ///     The name structured references and the UI use. Defaults to *name* if
    ///     omitted.
    /// style_name:
    ///     Table style name, or ``None`` for no style.
    ///
    /// Raises ``ValueError`` if *sheet* is unknown, *ref* is a bad address, neither
    /// *name* nor *display_name* is given, *ref* overlaps an existing table on the same
    /// sheet, or any cell in *ref*'s header row is blank.
    #[pyo3(signature = (r#ref, sheet = None, name = None, display_name = None, style_name = None))]
    pub(super) fn create_table(
        &mut self,
        r#ref: &str,
        sheet: Option<&str>,
        name: Option<&str>,
        display_name: Option<&str>,
        style_name: Option<&str>,
    ) -> PyResult<()> {
        let ref_range =
            validate_range_addr(r#ref).map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .create_table_on_sheet(&key, ref_range, name, display_name, style_name)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Adds a data-validation rule to *sqref* (0.16.0-C), returning its index in that
    /// sheet's rule list (stable until removed via :meth:`remove_data_validation`).
    ///
    /// This creates/persists a valid rule DEFINITION for Excel itself to enforce on
    /// open — it does **not** evaluate the rule against any cell's current value,
    /// matching openpyxl's own non-evaluating behavior (this project's own
    /// ``VBA``-side ``Range.Validation`` statements are separately, immediately
    /// evaluated at runtime; this method has nothing to do with that).
    ///
    /// Parameters
    /// ----------
    /// sqref:
    ///     One or more single-area A1 ranges, space-separated (e.g. ``"A1:A10"`` or
    ///     ``"A1:A10 C1:C10"``), matching real Excel's own multi-area validation
    ///     target convention. Each area may be a single cell or a range.
    /// validation_type:
    ///     One of ``"list"``, ``"whole"``, ``"decimal"``, ``"date"``, ``"time"``,
    ///     ``"textLength"``, ``"custom"``.
    /// operator:
    ///     One of ``"between"``, ``"notBetween"``, ``"equal"``, ``"notEqual"``,
    ///     ``"greaterThan"``, ``"lessThan"``, ``"greaterThanOrEqual"``,
    ///     ``"lessThanOrEqual"`` — meaningful for every *validation_type* except
    ///     ``"list"``/``"custom"``, which ignore it. Not validated against
    ///     *validation_type* — persisted as given.
    /// formula1, formula2:
    ///     Raw, unevaluated formula/literal text (e.g. ``formula1='"Yes,No,Maybe"'``
    ///     for a literal ``list``, or ``formula1="10"`` for a ``whole``/``between``
    ///     lower bound). *formula2* is only meaningful for the ``between``/
    ///     ``notBetween`` operators.
    /// allow_blank:
    ///     Whether a blank cell passes validation regardless of the rule. Defaults
    ///     to ``True``, matching real Excel's own "New Validation" dialog default.
    /// prompt_title, prompt:
    ///     Optional input-message text shown when the cell is selected. The input
    ///     message is shown at all only when either is given.
    /// error_style:
    ///     One of ``"stop"``, ``"warning"``, ``"information"``. Error-blocking is
    ///     always enabled on an added rule (matching real Excel's own default) —
    ///     there is no way to add a rule with error-checking disabled.
    /// error_title, error:
    ///     Optional custom error-dialog text; the default (empty) title/message is
    ///     used when omitted.
    /// sheet:
    ///     Sheet to add the rule to. Defaults to the active sheet; does **not**
    ///     change the active sheet when given.
    ///
    /// Raises ``ValueError`` if *sqref* is empty or contains a bad/oversized address,
    /// or *sheet* is unknown.
    #[pyo3(signature = (
        sqref, validation_type, operator = None, formula1 = None, formula2 = None,
        allow_blank = true, prompt_title = None, prompt = None, error_style = None,
        error_title = None, error = None, sheet = None,
    ))]
    #[allow(clippy::too_many_arguments)]
    pub(super) fn add_data_validation(
        &mut self,
        sqref: &str,
        validation_type: &str,
        operator: Option<&str>,
        formula1: Option<&str>,
        formula2: Option<&str>,
        allow_blank: bool,
        prompt_title: Option<&str>,
        prompt: Option<&str>,
        error_style: Option<&str>,
        error_title: Option<&str>,
        error: Option<&str>,
        sheet: Option<&str>,
    ) -> PyResult<usize> {
        let areas =
            parse_sqref_areas(sqref).map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let spec = reader::DataValidationSpec {
            validation_type: validation_type.to_string(),
            operator: operator.map(str::to_string),
            formula1: formula1.map(str::to_string),
            formula2: formula2.map(str::to_string),
            allow_blank,
            show_input_message: prompt_title.is_some() || prompt.is_some(),
            prompt_title: prompt_title.map(str::to_string),
            prompt: prompt.map(str::to_string),
            // Real Excel's own "New Validation" dialog defaults error-blocking ON even
            // before any custom title/message is set -- an added rule is presumed
            // meant to actually be enforced.
            show_error_message: true,
            error_style: error_style.map(str::to_string),
            error_title: error_title.map(str::to_string),
            error: error.map(str::to_string),
        };
        Ok(self.inner.add_data_validation_on_sheet(&key, areas, spec))
    }

    /// Removes the data-validation rule at *index* (from :meth:`add_data_validation`'s
    /// return value, or a position in :meth:`data_validations`' own listing) on *sheet*.
    ///
    /// Raises ``ValueError`` if *index* is out of range or *sheet* is unknown.
    #[pyo3(signature = (index, sheet = None))]
    pub(super) fn remove_data_validation(
        &mut self,
        index: usize,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .remove_data_validation_on_sheet(&key, index)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Every data-validation rule on *sheet* (defaults to the active sheet),
    /// read-only, in list order (index in this list matches
    /// :meth:`remove_data_validation`'s own *index*). Each rule is a dict:
    ///
    /// ``{"validation_type": ..., "operator": ..., "formula1": ..., "formula2": ...,
    /// "allow_blank": ..., "prompt_title": ..., "prompt": ..., "error_style": ...,
    /// "error_title": ..., "error": ..., "sqref": ["A1:A10", ...]}``
    ///
    /// String/bool fields are ``None``/``False`` when the underlying attribute is
    /// absent. This method never evaluates a rule against any cell's value — see
    /// :meth:`add_data_validation`'s own docstring for that scope boundary.
    ///
    /// Raises ``ValueError`` if *sheet* is unknown.
    #[pyo3(signature = (sheet = None))]
    pub(super) fn data_validations(
        &self,
        py: Python<'_>,
        sheet: Option<&str>,
    ) -> PyResult<Py<PyAny>> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let list = PyList::empty(py);
        for r in self.inner.data_validations.get(&key).into_iter().flatten() {
            let dict = PyDict::new(py);
            dict.set_item("validation_type", &r.validation_type)?;
            dict.set_item("operator", r.operator.as_deref())?;
            dict.set_item("formula1", r.formula1.as_deref())?;
            dict.set_item("formula2", r.formula2.as_deref())?;
            dict.set_item("allow_blank", r.allow_blank)?;
            dict.set_item("prompt_title", r.prompt_title.as_deref())?;
            dict.set_item("prompt", r.prompt.as_deref())?;
            dict.set_item("error_style", r.error_style.as_deref())?;
            dict.set_item("error_title", r.error_title.as_deref())?;
            dict.set_item("error", r.error.as_deref())?;
            dict.set_item(
                "sqref",
                r.sqref
                    .iter()
                    .map(|rect| format_sqref(std::slice::from_ref(rect)))
                    .collect::<Vec<_>>(),
            )?;
            list.append(dict)?;
        }
        Ok(list.into_any().unbind())
    }

    /// Turns on a standalone autofilter over *ref* (0.16.0-B) -- a bare
    /// ``<autoFilter>`` with dropdown arrows shown and no column filtered yet,
    /// matching real Excel's own state right after toggling "Filter" on. Replaces any
    /// existing autofilter on the same sheet outright (real Excel allows only one).
    ///
    /// This is the SAME file element a table's own nested ``<autoFilter>``
    /// (:meth:`create_table`) uses structurally, but a wholly independent one, keyed by
    /// sheet, not by table -- setting a table-embedded filter's actual criteria is
    /// separate future work, not this method.
    ///
    /// Parameters
    /// ----------
    /// ref:
    ///     The filtered range, header row included, e.g. ``"A1:C20"``.
    /// sheet:
    ///     Sheet to add the autofilter to. Defaults to the active sheet.
    ///
    /// Raises ``ValueError`` if *ref* is a bad address or *sheet* is unknown.
    #[pyo3(signature = (r#ref, sheet = None))]
    pub(super) fn add_autofilter(&mut self, r#ref: &str, sheet: Option<&str>) -> PyResult<()> {
        let ref_range =
            validate_range_addr(r#ref).map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner.add_autofilter_on_sheet(&key, ref_range);
        Ok(())
    }

    /// Turns off *sheet*'s autofilter entirely (0.16.0-B) -- a no-op if none exists.
    /// Reveals every data row currently hidden inside the (former) filtered range,
    /// matching real Excel's own "Clear Filter" behavior. This can theoretically also
    /// reveal a row hidden for an unrelated reason if it happens to fall inside that
    /// range -- this project's hidden-row state carries no "hidden by filter" vs.
    /// "hidden by an explicit hide call" provenance, an accepted limitation, not fixed
    /// here.
    ///
    /// Raises ``ValueError`` if *sheet* is unknown.
    #[pyo3(signature = (sheet = None))]
    pub(super) fn remove_autofilter(&mut self, sheet: Option<&str>) -> PyResult<()> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner.remove_autofilter_on_sheet(&key);
        Ok(())
    }

    /// Filters *col_offset* to only the rows whose value is one of *values* (0.16.0-B)
    /// -- real Excel's checkbox-list filter, exact text match against any value in the
    /// list. Replaces any existing criteria already set on the same column.
    ///
    /// Immediately re-evaluates and hides/shows every data row in the autofilter's
    /// range based on ALL currently-active columns together (not just this one) -- see
    /// the module-level note on :meth:`set_custom_filter` for why this can never be
    /// incremental, and why it is a one-shot action, not live re-evaluation as cell
    /// values later change.
    ///
    /// Parameters
    /// ----------
    /// col_offset:
    ///     0-based column offset relative to the autofilter's own range left edge (its
    ///     leftmost column is ``0``) -- NOT the same convention as VBA's
    ///     ``AutoFilter``/``Field``, which is 1-based.
    /// values:
    ///     The exact text values to keep. Compared against each cell's display text.
    /// sheet:
    ///     Sheet whose autofilter to modify. Defaults to the active sheet.
    ///
    /// Raises ``ValueError`` if *sheet* has no autofilter yet, *col_offset* is outside
    /// its range, or *sheet* is unknown.
    #[pyo3(signature = (col_offset, values, sheet = None))]
    pub(super) fn set_equality_filter(
        &mut self,
        col_offset: u32,
        values: Vec<String>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .set_filter_column_on_sheet(&key, col_offset, reader::FilterCriteria::Values(values))
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Filters *col_offset* by one or two numeric/text comparisons (0.16.0-B) -- real
    /// Excel's "Number Filters"/"Text Filters" custom-comparison dialog. There is no
    /// single "between" operator in the real file format (that's a data-validation-only
    /// concept) -- a range like "between 10 and 20" is two conditions,
    /// ``operator="greaterThanOrEqual", value="10"`` AND
    /// ``operator2="lessThanOrEqual", value2="20"``.
    ///
    /// Comparisons try numeric first, falling back to text comparison when either side
    /// isn't a number.
    ///
    /// Immediately re-evaluates row visibility the same way :meth:`set_equality_filter`
    /// does — see that method's own docstring for the one-shot, all-columns-together
    /// semantics.
    ///
    /// Parameters
    /// ----------
    /// col_offset:
    ///     0-based column offset relative to the autofilter's own range left edge.
    /// operator:
    ///     One of ``"equal"``, ``"notEqual"``, ``"greaterThan"``, ``"greaterThanOrEqual"``,
    ///     ``"lessThan"``, ``"lessThanOrEqual"``.
    /// value:
    ///     The comparison value, as text (parsed as a number first if possible).
    /// and_:
    ///     When *operator2*/*value2* are also given, whether the two conditions combine
    ///     via AND (default) or OR.
    /// operator2, value2:
    ///     An optional second condition, same shape as *operator*/*value*.
    /// sheet:
    ///     Sheet whose autofilter to modify. Defaults to the active sheet.
    ///
    /// Raises ``ValueError`` if *sheet* has no autofilter yet, *col_offset* is outside
    /// its range, or *sheet* is unknown.
    #[pyo3(signature = (
        col_offset, operator, value, and_ = true, operator2 = None, value2 = None,
        sheet = None,
    ))]
    #[allow(clippy::too_many_arguments)]
    pub(super) fn set_custom_filter(
        &mut self,
        col_offset: u32,
        operator: &str,
        value: &str,
        and_: bool,
        operator2: Option<&str>,
        value2: Option<&str>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .set_filter_column_on_sheet(
                &key,
                col_offset,
                reader::FilterCriteria::Custom {
                    op1: operator.to_string(),
                    val1: value.to_string(),
                    and: and_,
                    op2: operator2.map(str::to_string),
                    val2: value2.map(str::to_string),
                },
            )
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Filters *col_offset* to only blank cells (0.16.0-B) -- real Excel's "Blanks"
    /// checkbox in the filter dropdown. A cell with no value, or an empty-string
    /// result, both count as blank.
    ///
    /// Immediately re-evaluates row visibility the same way :meth:`set_equality_filter`
    /// does.
    ///
    /// Raises ``ValueError`` if *sheet* has no autofilter yet, *col_offset* is outside
    /// its range, or *sheet* is unknown.
    #[pyo3(signature = (col_offset, sheet = None))]
    pub(super) fn set_blank_filter(
        &mut self,
        col_offset: u32,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .set_filter_column_on_sheet(&key, col_offset, reader::FilterCriteria::Blank)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Filters *col_offset* to its top (or bottom) *val* items, or top/bottom *val*
    /// percent (0.16.0-B) -- real Excel's "Top 10" filter. Computed once, immediately,
    /// from the column's current numeric values across the autofilter's data rows —
    /// not re-derived later if those values change.
    ///
    /// Immediately re-evaluates row visibility the same way :meth:`set_equality_filter`
    /// does.
    ///
    /// Parameters
    /// ----------
    /// col_offset:
    ///     0-based column offset relative to the autofilter's own range left edge.
    /// val:
    ///     The count (or percentage, when *percent* is ``True``) of items to keep.
    /// top:
    ///     ``True`` (default) for the top *val*, ``False`` for the bottom *val*.
    /// percent:
    ///     Whether *val* is a percentage of the column's row count rather than a raw
    ///     count. Defaults to ``False``.
    /// sheet:
    ///     Sheet whose autofilter to modify. Defaults to the active sheet.
    ///
    /// Raises ``ValueError`` if *sheet* has no autofilter yet, *col_offset* is outside
    /// its range, or *sheet* is unknown.
    #[pyo3(signature = (col_offset, val, top = true, percent = false, sheet = None))]
    pub(super) fn set_top10_filter(
        &mut self,
        col_offset: u32,
        val: f64,
        top: bool,
        percent: bool,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .set_filter_column_on_sheet(
                &key,
                col_offset,
                reader::FilterCriteria::Top10 { top, percent, val },
            )
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Filters *col_offset* to dates matching one calendar bucket (0.16.0-B) -- real
    /// Excel's date-grouping filter (e.g. "all of January 2024"). Every field you
    /// give must match; an omitted field is a wildcard, so ``month=1`` alone matches
    /// every January regardless of year. At least one field must be given.
    ///
    /// Only one bucket per call — real multi-bucket date-group filters (e.g. "January
    /// OR February") are out of scope; call this once per bucket if that's ever
    /// needed, which replaces rather than adds (same "one filter per column" model as
    /// every other ``set_*_filter``).
    ///
    /// Immediately re-evaluates row visibility the same way :meth:`set_equality_filter`
    /// does.
    ///
    /// Parameters
    /// ----------
    /// col_offset:
    ///     0-based column offset relative to the autofilter's own range left edge.
    /// year, month, day, hour, minute, second:
    ///     The calendar fields to match. Omitted fields are wildcards.
    /// grouping:
    ///     The real file format's own ``dateTimeGrouping`` granularity label (e.g.
    ///     ``"month"``, ``"day"``, ``"year"``) -- persisted for round-trip fidelity,
    ///     not itself used to decide which fields matter (that's implied by which
    ///     fields you actually give).
    /// sheet:
    ///     Sheet whose autofilter to modify. Defaults to the active sheet.
    ///
    /// Raises ``ValueError`` if no field is given, *sheet* has no autofilter yet,
    /// *col_offset* is outside its range, or *sheet* is unknown.
    #[pyo3(signature = (
        col_offset, year = None, month = None, day = None, hour = None, minute = None,
        second = None, grouping = "day", sheet = None,
    ))]
    #[allow(clippy::too_many_arguments)]
    pub(super) fn set_date_group_filter(
        &mut self,
        col_offset: u32,
        year: Option<i32>,
        month: Option<u32>,
        day: Option<u32>,
        hour: Option<u32>,
        minute: Option<u32>,
        second: Option<u32>,
        grouping: &str,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        if year.is_none()
            && month.is_none()
            && day.is_none()
            && hour.is_none()
            && minute.is_none()
            && second.is_none()
        {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "set_date_group_filter requires at least one of year/month/day/hour/minute/second",
            ));
        }
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let item = reader::DateGroupItem {
            year,
            month,
            day,
            hour,
            minute,
            second,
            date_time_grouping: grouping.to_string(),
        };
        self.inner
            .set_filter_column_on_sheet(
                &key,
                col_offset,
                reader::FilterCriteria::DateGroup(vec![item]),
            )
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Removes *col_offset*'s filter criteria (0.16.0-B), leaving the autofilter itself
    /// and every other column's criteria in place. A no-op if that column has no
    /// active criteria. Immediately re-evaluates row visibility from the remaining
    /// active columns, same one-shot semantics as :meth:`set_equality_filter`.
    ///
    /// Raises ``ValueError`` if *sheet* has no autofilter, or *sheet* is unknown.
    #[pyo3(signature = (col_offset, sheet = None))]
    pub(super) fn clear_filter_column(
        &mut self,
        col_offset: u32,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .clear_filter_column_on_sheet(&key, col_offset)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Table-embedded mirror of :meth:`set_equality_filter` (0.16.0-B2) -- filters
    /// *table_name*'s own nested autofilter instead of a standalone worksheet-level
    /// one. Same one-shot, all-columns-together re-evaluation semantics.
    ///
    /// Raises ``ValueError`` if *table_name* doesn't exist, has no autofilter (e.g. a
    /// table created without one), *col_offset* is outside its range, or *sheet* is
    /// unknown.
    #[pyo3(signature = (table_name, col_offset, values, sheet = None))]
    pub(super) fn set_table_equality_filter(
        &mut self,
        table_name: &str,
        col_offset: u32,
        values: Vec<String>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .set_table_filter_column_on_sheet(
                &key,
                table_name,
                col_offset,
                reader::FilterCriteria::Values(values),
            )
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Table-embedded mirror of :meth:`set_custom_filter` (0.16.0-B2). Same one-shot,
    /// all-columns-together re-evaluation semantics.
    ///
    /// Raises ``ValueError`` if *table_name* doesn't exist, has no autofilter,
    /// *col_offset* is outside its range, or *sheet* is unknown.
    #[pyo3(signature = (
        table_name, col_offset, operator, value, and_ = true, operator2 = None,
        value2 = None, sheet = None,
    ))]
    #[allow(clippy::too_many_arguments)]
    pub(super) fn set_table_custom_filter(
        &mut self,
        table_name: &str,
        col_offset: u32,
        operator: &str,
        value: &str,
        and_: bool,
        operator2: Option<&str>,
        value2: Option<&str>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .set_table_filter_column_on_sheet(
                &key,
                table_name,
                col_offset,
                reader::FilterCriteria::Custom {
                    op1: operator.to_string(),
                    val1: value.to_string(),
                    and: and_,
                    op2: operator2.map(str::to_string),
                    val2: value2.map(str::to_string),
                },
            )
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Table-embedded mirror of :meth:`set_blank_filter` (0.16.0-B2).
    ///
    /// Raises ``ValueError`` if *table_name* doesn't exist, has no autofilter,
    /// *col_offset* is outside its range, or *sheet* is unknown.
    #[pyo3(signature = (table_name, col_offset, sheet = None))]
    pub(super) fn set_table_blank_filter(
        &mut self,
        table_name: &str,
        col_offset: u32,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .set_table_filter_column_on_sheet(
                &key,
                table_name,
                col_offset,
                reader::FilterCriteria::Blank,
            )
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Table-embedded mirror of :meth:`set_top10_filter` (0.16.0-B2).
    ///
    /// Raises ``ValueError`` if *table_name* doesn't exist, has no autofilter,
    /// *col_offset* is outside its range, or *sheet* is unknown.
    #[pyo3(signature = (table_name, col_offset, val, top = true, percent = false, sheet = None))]
    #[allow(clippy::too_many_arguments)]
    pub(super) fn set_table_top10_filter(
        &mut self,
        table_name: &str,
        col_offset: u32,
        val: f64,
        top: bool,
        percent: bool,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .set_table_filter_column_on_sheet(
                &key,
                table_name,
                col_offset,
                reader::FilterCriteria::Top10 { top, percent, val },
            )
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Table-embedded mirror of :meth:`set_date_group_filter` (0.16.0-B2). Only one
    /// bucket per call, same as the standalone method.
    ///
    /// Raises ``ValueError`` if no field is given, *table_name* doesn't exist, has no
    /// autofilter, *col_offset* is outside its range, or *sheet* is unknown.
    #[pyo3(signature = (
        table_name, col_offset, year = None, month = None, day = None, hour = None,
        minute = None, second = None, grouping = "day", sheet = None,
    ))]
    #[allow(clippy::too_many_arguments)]
    pub(super) fn set_table_date_group_filter(
        &mut self,
        table_name: &str,
        col_offset: u32,
        year: Option<i32>,
        month: Option<u32>,
        day: Option<u32>,
        hour: Option<u32>,
        minute: Option<u32>,
        second: Option<u32>,
        grouping: &str,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        if year.is_none()
            && month.is_none()
            && day.is_none()
            && hour.is_none()
            && minute.is_none()
            && second.is_none()
        {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "set_table_date_group_filter requires at least one of year/month/day/hour/minute/second",
            ));
        }
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let item = reader::DateGroupItem {
            year,
            month,
            day,
            hour,
            minute,
            second,
            date_time_grouping: grouping.to_string(),
        };
        self.inner
            .set_table_filter_column_on_sheet(
                &key,
                table_name,
                col_offset,
                reader::FilterCriteria::DateGroup(vec![item]),
            )
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Table-embedded mirror of :meth:`clear_filter_column` (0.16.0-B2).
    ///
    /// Raises ``ValueError`` if *table_name* doesn't exist or has no autofilter, or
    /// *sheet* is unknown.
    #[pyo3(signature = (table_name, col_offset, sheet = None))]
    pub(super) fn clear_table_filter_column(
        &mut self,
        table_name: &str,
        col_offset: u32,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .clear_table_filter_column_on_sheet(&key, table_name, col_offset)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// *sheet*'s standalone autofilter, read-only (0.16.0-B), or ``None`` if it has
    /// none. ``{"ref": "A1:C20", "columns": [...]}`` -- each column dict's exact keys
    /// depend on its filter type (``"type"`` is always present: one of ``"values"``,
    /// ``"custom"``, ``"blank"``, ``"top10"``, ``"date_group"``).
    ///
    /// This never evaluates a rule against any cell's value directly — the hidden-row
    /// STATE each ``set_*_filter``/``clear_filter_column`` call already computed is
    /// what actually governs visibility (see :meth:`hidden_rows`); this method only
    /// reports the stored filter criteria themselves.
    ///
    /// Raises ``ValueError`` if *sheet* is unknown.
    #[pyo3(signature = (sheet = None))]
    pub(super) fn autofilter(&self, py: Python<'_>, sheet: Option<&str>) -> PyResult<Py<PyAny>> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let Some(af) = self.inner.autofilters.get(&key) else {
            return Ok(py.None());
        };
        let dict = PyDict::new(py);
        dict.set_item("ref", merge_rect_to_a1(&af.ref_range))?;
        let cols = PyList::empty(py);
        for c in &af.columns {
            cols.append(filter_column_to_pydict(py, c)?)?;
        }
        dict.set_item("columns", cols)?;
        Ok(dict.into_any().unbind())
    }

    /// Every hidden row number on a sheet, as a sorted list of 1-based row
    /// numbers (e.g. ``[5, 6, 9]``). Expanded, not interval-form.
    ///
    /// Raises ``ValueError`` if *sheet* is unknown.
    #[pyo3(signature = (sheet = None))]
    pub(super) fn hidden_rows(&self, sheet: Option<&str>) -> PyResult<Vec<u32>> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        Ok(self.inner.hidden_rows_on_sheet(&key))
    }

    /// Column-axis mirror of :meth:`hidden_rows`.
    #[pyo3(signature = (sheet = None))]
    pub(super) fn hidden_columns(&self, sheet: Option<&str>) -> PyResult<Vec<u32>> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        Ok(self.inner.hidden_columns_on_sheet(&key))
    }

    /// Hides or unhides a single row (1-based). Hiding an already-hidden row
    /// is a no-op; unhiding an already-visible row is a no-op.
    ///
    /// Raises ``ValueError`` if *row* is 0 or exceeds Excel's own grid limit
    /// (1,048,576 rows), or *sheet* is unknown.
    #[pyo3(signature = (row, hidden = true, sheet = None))]
    pub(super) fn set_row_hidden(
        &mut self,
        row: u32,
        hidden: bool,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        const MAX_ROW: u32 = 1_048_576;
        if row == 0 || row > MAX_ROW {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "row must be between 1 and 1_048_576",
            ));
        }
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner.set_row_hidden_on_sheet(&key, row, hidden);
        Ok(())
    }

    /// Column-axis mirror of :meth:`set_row_hidden`.
    ///
    /// Raises ``ValueError`` if *col* is 0 or exceeds Excel's own grid limit
    /// (16,384 columns), or *sheet* is unknown.
    #[pyo3(signature = (col, hidden = true, sheet = None))]
    pub(super) fn set_column_hidden(
        &mut self,
        col: u32,
        hidden: bool,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        const MAX_COL: u32 = 16_384;
        if col == 0 || col > MAX_COL {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "col must be between 1 and 16_384",
            ));
        }
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner.set_column_hidden_on_sheet(&key, col, hidden);
        Ok(())
    }

    /// A row's explicit height in points (P2), or ``None`` if it was never
    /// explicitly set (it uses the sheet's default row height, which this VM
    /// doesn't track as a queryable value). Set it with :meth:`set_row_height`.
    ///
    /// Raises ``ValueError`` if *sheet* is unknown.
    #[pyo3(signature = (row, sheet = None))]
    pub(super) fn row_height(&self, row: u32, sheet: Option<&str>) -> PyResult<Option<f64>> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        Ok(self.inner.row_height_on_sheet(&key, row))
    }

    /// Column-axis mirror of :meth:`row_height` -- a column's explicit width
    /// in "characters" (the XLSX unit, font-relative), or ``None`` if never
    /// explicitly set. Set it with :meth:`set_column_width`.
    ///
    /// Raises ``ValueError`` if *sheet* is unknown.
    #[pyo3(signature = (col, sheet = None))]
    pub(super) fn column_width(&self, col: u32, sheet: Option<&str>) -> PyResult<Option<f64>> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        Ok(self.inner.column_width_on_sheet(&key, col))
    }

    /// Sets 1-based *row*'s height in points (openpyxl's
    /// ``row_dimensions[row].height``), or restores the default height with
    /// ``None``. Saved as ``<row customHeight="1" ht="...">``.
    ///
    /// Raises ``ValueError`` if *row* is outside 1..=1,048,576, *height* is
    /// outside 0..=409 (Excel's limit), or *sheet* is unknown.
    #[pyo3(signature = (row, height, sheet = None))]
    pub(super) fn set_row_height(
        &mut self,
        row: u32,
        height: Option<f64>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        if row == 0 || row > 1_048_576 {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "row must be between 1 and 1_048_576",
            ));
        }
        if let Some(h) = height
            && !(h.is_finite() && (0.0..=409.0).contains(&h))
        {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "height must be between 0 and 409 points",
            ));
        }
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner.set_row_height_on_sheet(&key, row, height);
        Ok(())
    }

    /// Sets the width, in characters, of a column (openpyxl's
    /// ``column_dimensions["B"].width``), or restores the default with ``None``.
    /// *col* is a 1-based number, a column letter (``"B"``), or a letter range
    /// (``"B:D"``). Saved as ``<col customWidth="1" width="...">``.
    ///
    /// Raises ``ValueError`` on a bad column, a *width* outside 0..=255
    /// (Excel's limit), or an unknown *sheet*.
    #[pyo3(signature = (col, width, sheet = None))]
    pub(super) fn set_column_width(
        &mut self,
        col: &Bound<'_, PyAny>,
        width: Option<f64>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let (first, last) = parse_column_span(col)?;
        if let Some(w) = width
            && !(w.is_finite() && (0.0..=255.0).contains(&w))
        {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "width must be between 0 and 255 characters",
            ));
        }
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .set_column_width_on_sheet(&key, first, last, width);
        Ok(())
    }

    /// Freezes the rows above and the columns left of *cell* (openpyxl's
    /// ``ws.freeze_panes = "B2"``): ``"B2"`` freezes row 1 and column A,
    /// ``"A2"`` only row 1, ``"B1"`` only column A. ``None`` or ``"A1"``
    /// removes the freeze. Other view settings of the loaded sheet (zoom,
    /// selected tab) are kept.
    ///
    /// Raises ``ValueError`` if *cell* is not a single cell address or *sheet*
    /// is unknown.
    #[pyo3(signature = (cell, sheet = None))]
    pub(super) fn set_freeze_panes(
        &mut self,
        cell: Option<&str>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let top_left = match cell {
            None => None,
            Some(addr) => Some(single_cell_addr(addr)?),
        };
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner.set_freeze_panes_on_sheet(&key, top_left);
        Ok(())
    }

    /// The first scrollable cell of the sheet's frozen panes (e.g. ``"B2"``),
    /// or ``None`` when nothing is frozen. Reflects :meth:`set_freeze_panes`,
    /// otherwise the loaded file's own frozen view.
    ///
    /// Raises ``ValueError`` if *sheet* is unknown, ``OSError`` if the loaded
    /// file can no longer be read.
    #[pyo3(signature = (sheet = None))]
    pub(super) fn freeze_panes(&self, sheet: Option<&str>) -> PyResult<Option<String>> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let top_left = self
            .inner
            .freeze_panes_on_sheet(&key)
            .map_err(PyErr::new::<pyo3::exceptions::PyOSError, _>)?;
        Ok(top_left.map(|(row, col)| {
            let mut buffer = [0u8; 17];
            xlsx_cell_ref(row, col, &mut buffer).to_string()
        }))
    }

    /// Sets page-setup options of *sheet* (openpyxl's ``ws.page_setup`` and
    /// ``ws.sheet_properties.pageSetUpPr.fitToPage``). Every argument left as
    /// ``None`` keeps its current value.
    ///
    /// - *orientation*: ``"portrait"`` or ``"landscape"``.
    /// - *paper_size*: Excel's paper-size number (1 = Letter, 9 = A4, 8 = A3).
    /// - *scale*: print scale in percent (10-400); turns fit-to-page off.
    /// - *fit_to_width* / *fit_to_height*: fit the print onto this many pages
    ///   wide / tall (0 = automatic); turns fit-to-page on.
    /// - *first_page_number*: number printed on the first page.
    /// - *page_order*: ``"downThenOver"`` or ``"overThenDown"``.
    /// - *black_and_white*, *draft*: print options of the same names.
    ///
    /// Raises ``ValueError`` on an invalid value or an unknown *sheet*.
    #[pyo3(signature = (*, orientation = None, paper_size = None, scale = None, fit_to_width = None, fit_to_height = None, first_page_number = None, page_order = None, black_and_white = None, draft = None, sheet = None))]
    #[allow(clippy::too_many_arguments)]
    pub(super) fn set_page_setup(
        &mut self,
        orientation: Option<&str>,
        paper_size: Option<i64>,
        scale: Option<i64>,
        fit_to_width: Option<i64>,
        fit_to_height: Option<i64>,
        first_page_number: Option<i64>,
        page_order: Option<&str>,
        black_and_white: Option<bool>,
        draft: Option<bool>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let value_err = PyErr::new::<pyo3::exceptions::PyValueError, _>;
        let key = self.inner.resolve_sheet_key(sheet).map_err(value_err)?;
        if scale.is_some() && (fit_to_width.is_some() || fit_to_height.is_some()) {
            return Err(value_err(
                "give either scale or fit_to_width/fit_to_height, not both".to_string(),
            ));
        }
        let mut edits: Vec<(&str, Variant)> = Vec::new();
        if let Some(text) = orientation {
            let n = match text.to_ascii_lowercase().as_str() {
                "portrait" => 1,
                "landscape" => 2,
                _ => {
                    return Err(value_err(format!(
                        "orientation must be 'portrait' or 'landscape', got {text:?}"
                    )));
                }
            };
            edits.push(("orientation", Variant::Integer(n)));
        }
        if let Some(n) = paper_size {
            if !(1..=118).contains(&n) {
                return Err(value_err(format!("paper_size must be 1 to 118, got {n}")));
            }
            edits.push(("papersize", Variant::Integer(n)));
        }
        if let Some(n) = scale {
            edits.push(("zoom", Variant::Integer(n)));
        }
        for (prop, value) in [
            ("fittopageswide", fit_to_width),
            ("fittopagestall", fit_to_height),
        ] {
            if let Some(n) = value {
                if !(0..=32767).contains(&n) {
                    return Err(value_err(format!("fit_to_* must be 0 to 32767, got {n}")));
                }
                edits.push(("zoom", Variant::Boolean(false)));
                edits.push((prop, Variant::Integer(n)));
            }
        }
        if let Some(n) = first_page_number {
            edits.push(("firstpagenumber", Variant::Integer(n)));
        }
        if let Some(text) = page_order {
            let n = match text {
                "downThenOver" => 1,
                "overThenDown" => 2,
                _ => {
                    return Err(value_err(format!(
                        "page_order must be 'downThenOver' or 'overThenDown', got {text:?}"
                    )));
                }
            };
            edits.push(("order", Variant::Integer(n)));
        }
        if let Some(b) = black_and_white {
            edits.push(("blackandwhite", Variant::Boolean(b)));
        }
        if let Some(b) = draft {
            edits.push(("draft", Variant::Boolean(b)));
        }
        self.apply_page_setup_edits(&key, edits)
    }

    /// Sets the page margins of *sheet* in inches (openpyxl's
    /// ``ws.page_margins``). ``None`` keeps a margin as it is.
    ///
    /// Raises ``ValueError`` on a negative margin or an unknown *sheet*.
    #[pyo3(signature = (*, left = None, right = None, top = None, bottom = None, header = None, footer = None, sheet = None))]
    #[allow(clippy::too_many_arguments)]
    pub(super) fn set_page_margins(
        &mut self,
        left: Option<f64>,
        right: Option<f64>,
        top: Option<f64>,
        bottom: Option<f64>,
        header: Option<f64>,
        footer: Option<f64>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let value_err = PyErr::new::<pyo3::exceptions::PyValueError, _>;
        let key = self.inner.resolve_sheet_key(sheet).map_err(value_err)?;
        let mut edits: Vec<(&str, Variant)> = Vec::new();
        for (prop, value) in [
            ("leftmargin", left),
            ("rightmargin", right),
            ("topmargin", top),
            ("bottommargin", bottom),
            ("headermargin", header),
            ("footermargin", footer),
        ] {
            if let Some(inches) = value {
                if !inches.is_finite() || !(0.0..=49.0).contains(&inches) {
                    return Err(value_err(format!(
                        "margins must be 0 to 49 inches, got {inches}"
                    )));
                }
                edits.push((prop, Variant::Float(inches * 72.0)));
            }
        }
        self.apply_page_setup_edits(&key, edits)
    }

    /// Sets the print options of *sheet* (openpyxl's ``ws.print_options``):
    /// print gridlines, print row/column headings, centre on the page.
    /// ``None`` keeps an option as it is.
    #[pyo3(signature = (*, grid_lines = None, headings = None, horizontal_centered = None, vertical_centered = None, sheet = None))]
    pub(super) fn set_print_options(
        &mut self,
        grid_lines: Option<bool>,
        headings: Option<bool>,
        horizontal_centered: Option<bool>,
        vertical_centered: Option<bool>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let edits: Vec<(&str, Variant)> = [
            ("printgridlines", grid_lines),
            ("printheadings", headings),
            ("centerhorizontally", horizontal_centered),
            ("centervertically", vertical_centered),
        ]
        .into_iter()
        .filter_map(|(p, v)| v.map(|b| (p, Variant::Boolean(b))))
        .collect();
        self.apply_page_setup_edits(&key, edits)
    }

    /// Sets the page header and footer of *sheet* (openpyxl's
    /// ``ws.oddHeader.left.text`` and so on). Each section takes Excel's
    /// header text, codes included (``"&P / &N"`` for page numbers,
    /// ``"&D"`` for the date, ``"&A"`` for the sheet name). ``""`` clears a
    /// section, ``None`` keeps it.
    #[pyo3(signature = (*, left_header = None, center_header = None, right_header = None, left_footer = None, center_footer = None, right_footer = None, sheet = None))]
    #[allow(clippy::too_many_arguments)]
    pub(super) fn set_header_footer(
        &mut self,
        left_header: Option<&str>,
        center_header: Option<&str>,
        right_header: Option<&str>,
        left_footer: Option<&str>,
        center_footer: Option<&str>,
        right_footer: Option<&str>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let edits: Vec<(&str, Variant)> = [
            ("leftheader", left_header),
            ("centerheader", center_header),
            ("rightheader", right_header),
            ("leftfooter", left_footer),
            ("centerfooter", center_footer),
            ("rightfooter", right_footer),
        ]
        .into_iter()
        .filter_map(|(p, v)| v.map(|t| (p, Variant::Str(t.into()))))
        .collect();
        self.apply_page_setup_edits(&key, edits)
    }

    /// Sets the print area of *sheet* (openpyxl's ``ws.print_area``), e.g.
    /// ``"A1:F40"`` or ``"A1:B5,D1:E5"``. ``None`` removes it. Saved as the
    /// sheet's ``_xlnm.Print_Area`` defined name.
    ///
    /// Raises ``ValueError`` on an invalid range or an unknown *sheet*.
    #[pyo3(signature = (area, sheet = None))]
    pub(super) fn set_print_area(
        &mut self,
        area: Option<&str>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.apply_page_setup_edits(
            &key,
            vec![("printarea", Variant::Str(area.unwrap_or("").into()))],
        )
    }

    /// Sets the rows and/or columns repeated on every printed page (openpyxl's
    /// ``ws.print_title_rows = "1:2"`` / ``ws.print_title_cols = "A:B"``).
    /// ``""`` removes them, ``None`` keeps them.
    ///
    /// Raises ``ValueError`` on an invalid range or an unknown *sheet*.
    #[pyo3(signature = (rows = None, cols = None, sheet = None))]
    pub(super) fn set_print_titles(
        &mut self,
        rows: Option<&str>,
        cols: Option<&str>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let mut edits: Vec<(&str, Variant)> = Vec::new();
        if let Some(text) = rows {
            let text = text.trim();
            if !text.is_empty() && !is_whole_axis_span(text, true) {
                return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                    "rows must be a row span such as '1:2', got {text:?}"
                )));
            }
            edits.push(("printtitlerows", Variant::Str(text.into())));
        }
        if let Some(text) = cols {
            let text = text.trim();
            if !text.is_empty() && !is_whole_axis_span(text, false) {
                return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                    "cols must be a column span such as 'A:B', got {text:?}"
                )));
            }
            edits.push(("printtitlecolumns", Variant::Str(text.into())));
        }
        self.apply_page_setup_edits(&key, edits)
    }

    /// The page setup of *sheet* as set with :meth:`set_page_setup`,
    /// :meth:`set_page_margins`, :meth:`set_print_options`,
    /// :meth:`set_header_footer`, :meth:`set_print_area` and
    /// :meth:`set_print_titles` (or a macro's ``PageSetup``), else Excel's
    /// defaults. Margins are in inches; ``print_area`` / ``print_title_rows`` /
    /// ``print_title_cols`` are ``None`` when unset. A loaded file's own page
    /// setup is kept on save but not read back here.
    #[pyo3(signature = (sheet = None))]
    pub(super) fn page_setup(&self, py: Python<'_>, sheet: Option<&str>) -> PyResult<Py<PyAny>> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let get = |p: &str| {
            self.inner
                .page_setup_property(&key, p)
                .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
        };
        let int = |v: Variant| match v {
            Variant::Integer(n) => Some(n),
            Variant::Float(f) => Some(f as i64),
            _ => None,
        };
        let float = |v: Variant| match v {
            Variant::Float(f) => f,
            Variant::Integer(n) => n as f64,
            _ => 0.0,
        };
        let text = |v: Variant| match v {
            Variant::Str(s) if !s.is_empty() => Some(s.to_string()),
            _ => None,
        };
        let truthy = |v: Variant| matches!(v, Variant::Boolean(true));
        let out = PyDict::new(py);
        let zoom = get("zoom")?;
        let fit = matches!(zoom, Variant::Boolean(false));
        out.set_item(
            "orientation",
            if int(get("orientation")?) == Some(2) {
                "landscape"
            } else {
                "portrait"
            },
        )?;
        out.set_item("paper_size", int(get("papersize")?))?;
        out.set_item("fit_to_page", fit)?;
        out.set_item("scale", if fit { None } else { int(zoom) })?;
        out.set_item("fit_to_width", int(get("fittopageswide")?).unwrap_or(0))?;
        out.set_item("fit_to_height", int(get("fittopagestall")?).unwrap_or(0))?;
        let first = int(get("firstpagenumber")?).filter(|&n| n != -4105);
        out.set_item("first_page_number", first)?;
        out.set_item(
            "page_order",
            if int(get("order")?) == Some(2) {
                "overThenDown"
            } else {
                "downThenOver"
            },
        )?;
        out.set_item("black_and_white", truthy(get("blackandwhite")?))?;
        out.set_item("draft", truthy(get("draft")?))?;
        for (name, prop) in [
            ("left", "leftmargin"),
            ("right", "rightmargin"),
            ("top", "topmargin"),
            ("bottom", "bottommargin"),
            ("header", "headermargin"),
            ("footer", "footermargin"),
        ] {
            out.set_item(format!("margin_{name}"), float(get(prop)?) / 72.0)?;
        }
        out.set_item("grid_lines", truthy(get("printgridlines")?))?;
        out.set_item("headings", truthy(get("printheadings")?))?;
        out.set_item("horizontal_centered", truthy(get("centerhorizontally")?))?;
        out.set_item("vertical_centered", truthy(get("centervertically")?))?;
        for prop in [
            "leftheader",
            "centerheader",
            "rightheader",
            "leftfooter",
            "centerfooter",
            "rightfooter",
        ] {
            let name = prop
                .replacen("header", "_header", 1)
                .replacen("footer", "_footer", 1);
            out.set_item(name, text(get(prop)?).unwrap_or_default())?;
        }
        out.set_item("print_area", text(get("printarea")?))?;
        out.set_item("print_title_rows", text(get("printtitlerows")?))?;
        out.set_item("print_title_cols", text(get("printtitlecolumns")?))?;
        Ok(out.into_any().unbind())
    }

    /// Sets the colour of *sheet*'s tab (openpyxl's
    /// ``ws.sheet_properties.tabColor``) as ``"RRGGBB"`` or ``"AARRGGBB"``
    /// hex. ``None`` removes it.
    ///
    /// Raises ``ValueError`` on an invalid colour or an unknown *sheet*.
    #[pyo3(signature = (color, sheet = None))]
    pub(super) fn set_tab_color(
        &mut self,
        color: Option<&str>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let value_err = PyErr::new::<pyo3::exceptions::PyValueError, _>;
        let key = self.inner.resolve_sheet_key(sheet).map_err(value_err)?;
        self.inner
            .set_tab_color_on_sheet(&key, color)
            .map_err(value_err)?;
        Ok(())
    }

    /// The tab colour of *sheet* as ``"AARRGGBB"``, or ``None``. Reflects
    /// :meth:`set_tab_color`, otherwise the loaded file's own colour (an
    /// ``rgb`` colour only; theme and indexed tab colours read as ``None``).
    #[pyo3(signature = (sheet = None))]
    pub(super) fn tab_color(&self, sheet: Option<&str>) -> PyResult<Option<String>> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .tab_color_on_sheet(&key)
            .map_err(PyErr::new::<pyo3::exceptions::PyOSError, _>)
    }

    /// Shows or hides sheet *name* (openpyxl's ``ws.sheet_state = ...``):
    /// *state* is ``"visible"``, ``"hidden"`` or ``"veryHidden"``.
    ///
    /// Raises ``ValueError`` on an unknown state or sheet, when hiding the
    /// last visible sheet, or when hiding the active sheet (activate another
    /// one with :meth:`set_sheet` first, as in Excel).
    pub(super) fn set_sheet_state(&mut self, name: &str, state: &str) -> PyResult<()> {
        let state = match state {
            "visible" => vm::SheetState::Visible,
            "hidden" => vm::SheetState::Hidden,
            "veryHidden" => vm::SheetState::VeryHidden,
            other => {
                return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                    "state must be 'visible', 'hidden' or 'veryHidden', got {other:?}"
                )));
            }
        };
        self.inner
            .set_sheet_state(name, state)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Adds or replaces the defined name *name* (openpyxl's
    /// ``wb.defined_names[name] = DefinedName(name, attr_text=...)``).
    /// *refers_to* is a formula with or without ``=``: ``"Sheet1!$A$1:$B$5"``,
    /// ``"0.08"``, ``"Sheet1!$A$1*2"``. With *sheet* the name is local to that
    /// sheet (openpyxl's ``ws.defined_names``).
    ///
    /// Raises ``ValueError`` on an invalid name, an empty formula, a built-in
    /// ``_xlnm.`` name or an unknown *sheet*.
    #[pyo3(signature = (name, refers_to, sheet = None))]
    pub(super) fn set_defined_name(
        &mut self,
        name: &str,
        refers_to: &str,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        self.inner
            .set_defined_name(name, sheet, refers_to)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    #[pyo3(signature = (sheet))]
    pub(super) fn _local_defined_names(
        &self,
        sheet: &str,
    ) -> PyResult<std::collections::HashMap<String, String>> {
        let key = self
            .inner
            .resolve_sheet_key(Some(sheet))
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        Ok(self.inner.local_defined_names(&key))
    }

    /// Removes the defined name *name* (workbook scope, or local to *sheet*).
    /// Returns ``False`` when there was no such name.
    ///
    /// Raises ``ValueError`` if *sheet* is unknown, ``OSError`` if the loaded
    /// file can no longer be read.
    #[pyo3(signature = (name, sheet = None))]
    pub(super) fn remove_defined_name(
        &mut self,
        name: &str,
        sheet: Option<&str>,
    ) -> PyResult<bool> {
        if let Some(sheet) = sheet {
            self.inner
                .resolve_sheet_key(Some(sheet))
                .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        }
        self.inner
            .remove_defined_name(name, sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyOSError, _>)
    }

    /// Protects *sheet* in the saved file (openpyxl's
    /// ``ws.protection.sheet = True``), as Excel's "Protect Sheet" does: locked
    /// cells can't be edited in Excel until it is unprotected. *password*
    /// (optional) is stored as Excel's legacy hash; *password_hash* passes an
    /// existing hash instead (as :meth:`sheet_protection` returns it).
    /// *allow* lists what users may still do, from ``"select_locked_cells"``,
    /// ``"select_unlocked_cells"``, ``"format_cells"``, ``"format_columns"``,
    /// ``"format_rows"``, ``"insert_columns"``, ``"insert_rows"``,
    /// ``"insert_hyperlinks"``, ``"delete_columns"``, ``"delete_rows"``,
    /// ``"sort"``, ``"auto_filter"``, ``"pivot_tables"``, ``"edit_objects"``,
    /// ``"edit_scenarios"``; the default is Excel's (selecting cells only).
    /// Which cells are locked is the cell style's ``protection`` (see
    /// :meth:`set_style`); every cell is locked by default.
    ///
    /// The legacy hash is what openpyxl writes; it hides the password but is
    /// not strong security. Macros run by this ``Vm`` are not blocked.
    ///
    /// Raises ``ValueError`` on an unknown action or sheet, or both
    /// *password* and *password_hash*.
    #[pyo3(signature = (password = None, *, allow = None, password_hash = None, sheet = None))]
    pub(super) fn protect_sheet(
        &mut self,
        password: Option<&str>,
        allow: Option<Vec<String>>,
        password_hash: Option<&str>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let value_err = PyErr::new::<pyo3::exceptions::PyValueError, _>;
        let key = self.inner.resolve_sheet_key(sheet).map_err(value_err)?;
        let allow: Vec<String> = allow.unwrap_or_else(|| {
            vm::protection::DEFAULT_SHEET_ALLOW
                .iter()
                .map(|s| s.to_string())
                .collect()
        });
        let allow: Vec<&str> = allow.iter().map(String::as_str).collect();
        let spec = vm::protection::SheetProtectionSpec::new(password, password_hash, &allow)
            .map_err(value_err)?;
        self.inner
            .set_sheet_protection(&key, Some(spec))
            .map_err(value_err)
    }

    /// Removes *sheet*'s protection in the saved file (also one the loaded
    /// file had; no password is needed).
    #[pyo3(signature = (sheet = None))]
    pub(super) fn unprotect_sheet(&mut self, sheet: Option<&str>) -> PyResult<()> {
        let value_err = PyErr::new::<pyo3::exceptions::PyValueError, _>;
        let key = self.inner.resolve_sheet_key(sheet).map_err(value_err)?;
        self.inner
            .set_sheet_protection(&key, None)
            .map_err(value_err)
    }

    /// *sheet*'s protection as it will be saved, or ``None`` when it is not
    /// protected: ``{"password_hash": "CC1A" | None, "allow": [...]}``.
    /// Reflects :meth:`protect_sheet`, otherwise the loaded file.
    #[pyo3(signature = (sheet = None))]
    pub(super) fn sheet_protection(
        &self,
        py: Python<'_>,
        sheet: Option<&str>,
    ) -> PyResult<Option<Py<PyAny>>> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let Some(spec) = self
            .inner
            .sheet_protection(&key)
            .map_err(PyErr::new::<pyo3::exceptions::PyOSError, _>)?
        else {
            return Ok(None);
        };
        let out = PyDict::new(py);
        out.set_item("password_hash", spec.password_hash)?;
        out.set_item("allow", spec.allow)?;
        Ok(Some(out.into_any().unbind()))
    }

    /// Protects the workbook structure in the saved file (openpyxl's
    /// ``wb.security = WorkbookProtection(lockStructure=True, ...)``): with
    /// *structure*, sheets can't be added, deleted, moved, renamed, hidden or
    /// unhidden in Excel; with *windows*, the window layout is locked.
    /// *password* / *password_hash* as in :meth:`protect_sheet`.
    #[pyo3(signature = (password = None, *, structure = true, windows = false, password_hash = None))]
    pub(super) fn protect_workbook(
        &mut self,
        password: Option<&str>,
        structure: bool,
        windows: bool,
        password_hash: Option<&str>,
    ) -> PyResult<()> {
        let spec = vm::protection::WorkbookProtectionSpec::new(
            password,
            password_hash,
            structure,
            windows,
        )
        .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner.set_workbook_protection(Some(spec));
        Ok(())
    }

    /// Removes the workbook protection in the saved file.
    pub(super) fn unprotect_workbook(&mut self) {
        self.inner.set_workbook_protection(None);
    }

    /// The workbook protection as it will be saved, or ``None``:
    /// ``{"password_hash": ..., "structure": bool, "windows": bool}``.
    pub(super) fn workbook_protection(&self, py: Python<'_>) -> PyResult<Option<Py<PyAny>>> {
        let Some(spec) = self
            .inner
            .workbook_protection()
            .map_err(PyErr::new::<pyo3::exceptions::PyOSError, _>)?
        else {
            return Ok(None);
        };
        let out = PyDict::new(py);
        out.set_item("password_hash", spec.password_hash)?;
        out.set_item("structure", spec.lock_structure)?;
        out.set_item("windows", spec.lock_windows)?;
        Ok(Some(out.into_any().unbind()))
    }

    /// Groups rows *start* to *end* (openpyxl's
    /// ``ws.row_dimensions.group(start, end, outline_level, hidden)``):
    /// they get outline level *outline_level* (1-7; 0 removes them from the
    /// outline). With *hidden*, the rows are hidden and the group shows as
    /// collapsed. *end* defaults to *start*.
    ///
    /// Raises ``ValueError`` on an invalid row, level or sheet.
    #[pyo3(signature = (start, end = None, outline_level = 1, hidden = false, sheet = None))]
    pub(super) fn group_rows(
        &mut self,
        start: u32,
        end: Option<u32>,
        outline_level: u8,
        hidden: bool,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let value_err = PyErr::new::<pyo3::exceptions::PyValueError, _>;
        let key = self.inner.resolve_sheet_key(sheet).map_err(value_err)?;
        self.inner
            .set_outline_level(
                &key,
                false,
                start,
                end.unwrap_or(start),
                outline_level,
                hidden.then_some(true),
            )
            .map_err(value_err)
    }

    /// Groups columns *start* to *end* (openpyxl's
    /// ``ws.column_dimensions.group("B", "D", ...)``). Columns are 1-based
    /// ints or letters; *start* may also be a span such as ``"B:D"``.
    #[pyo3(signature = (start, end = None, outline_level = 1, hidden = false, sheet = None))]
    pub(super) fn group_columns(
        &mut self,
        start: &Bound<'_, PyAny>,
        end: Option<&Bound<'_, PyAny>>,
        outline_level: u8,
        hidden: bool,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let value_err = PyErr::new::<pyo3::exceptions::PyValueError, _>;
        let (first, mut last) = parse_column_span(start)?;
        if let Some(end) = end {
            last = parse_column_span(end)?.1;
        }
        let key = self.inner.resolve_sheet_key(sheet).map_err(value_err)?;
        self.inner
            .set_outline_level(
                &key,
                true,
                first,
                last,
                outline_level,
                hidden.then_some(true),
            )
            .map_err(value_err)
    }

    /// Removes rows *start* to *end* from the outline and shows them.
    #[pyo3(signature = (start, end = None, sheet = None))]
    pub(super) fn ungroup_rows(
        &mut self,
        start: u32,
        end: Option<u32>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let value_err = PyErr::new::<pyo3::exceptions::PyValueError, _>;
        let key = self.inner.resolve_sheet_key(sheet).map_err(value_err)?;
        self.inner
            .set_outline_level(&key, false, start, end.unwrap_or(start), 0, Some(false))
            .map_err(value_err)
    }

    /// Removes columns *start* to *end* from the outline and shows them.
    #[pyo3(signature = (start, end = None, sheet = None))]
    pub(super) fn ungroup_columns(
        &mut self,
        start: &Bound<'_, PyAny>,
        end: Option<&Bound<'_, PyAny>>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let value_err = PyErr::new::<pyo3::exceptions::PyValueError, _>;
        let (first, mut last) = parse_column_span(start)?;
        if let Some(end) = end {
            last = parse_column_span(end)?.1;
        }
        let key = self.inner.resolve_sheet_key(sheet).map_err(value_err)?;
        self.inner
            .set_outline_level(&key, true, first, last, 0, Some(false))
            .map_err(value_err)
    }

    /// The outline level (0-7) of *row* (openpyxl's
    /// ``ws.row_dimensions[row].outline_level``), including a loaded file's.
    #[pyo3(signature = (row, sheet = None))]
    pub(super) fn row_outline_level(&mut self, row: u32, sheet: Option<&str>) -> PyResult<u8> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .outline_level(&key, false, row)
            .map_err(PyErr::new::<pyo3::exceptions::PyOSError, _>)
    }

    /// The outline level (0-7) of column *col* (int or letter).
    #[pyo3(signature = (col, sheet = None))]
    pub(super) fn column_outline_level(
        &mut self,
        col: &Bound<'_, PyAny>,
        sheet: Option<&str>,
    ) -> PyResult<u8> {
        let (first, _) = parse_column_span(col)?;
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .outline_level(&key, true, first)
            .map_err(PyErr::new::<pyo3::exceptions::PyOSError, _>)
    }

    /// Sets document properties (openpyxl's ``wb.properties``), saved in
    /// ``docProps/core.xml``. ``None`` keeps a property, ``""`` removes it.
    /// *created*, *modified* and *last_printed* take a ``datetime`` (naive
    /// means UTC), a ``date`` or W3CDTF text (``"2024-03-15T09:30:00Z"``).
    /// Unlike openpyxl, *modified* is not stamped automatically on save.
    ///
    /// Raises ``ValueError`` on an invalid date.
    #[pyo3(signature = (*, title = None, subject = None, creator = None, keywords = None, description = None, last_modified_by = None, revision = None, category = None, content_status = None, identifier = None, language = None, version = None, created = None, modified = None, last_printed = None))]
    #[allow(clippy::too_many_arguments)]
    pub(super) fn set_properties(
        &mut self,
        title: Option<&str>,
        subject: Option<&str>,
        creator: Option<&str>,
        keywords: Option<&str>,
        description: Option<&str>,
        last_modified_by: Option<&str>,
        revision: Option<&str>,
        category: Option<&str>,
        content_status: Option<&str>,
        identifier: Option<&str>,
        language: Option<&str>,
        version: Option<&str>,
        created: Option<&Bound<'_, PyAny>>,
        modified: Option<&Bound<'_, PyAny>>,
        last_printed: Option<&Bound<'_, PyAny>>,
    ) -> PyResult<()> {
        let value_err = PyErr::new::<pyo3::exceptions::PyValueError, _>;
        let mut edits: Vec<(&str, String)> = [
            ("title", title),
            ("subject", subject),
            ("creator", creator),
            ("keywords", keywords),
            ("description", description),
            ("last_modified_by", last_modified_by),
            ("revision", revision),
            ("category", category),
            ("content_status", content_status),
            ("identifier", identifier),
            ("language", language),
            ("version", version),
        ]
        .into_iter()
        .filter_map(|(name, value)| value.map(|v| (name, v.to_string())))
        .collect();
        for (name, value) in [
            ("created", created),
            ("modified", modified),
            ("last_printed", last_printed),
        ] {
            if let Some(value) = value {
                edits.push((name, w3cdtf_from_py(value)?));
            }
        }
        // Validate everything before storing anything.
        let mut trial = vm::Vm::new();
        for (name, value) in &edits {
            let value = (!value.is_empty()).then_some(value.as_str());
            trial
                .set_document_property(name, value)
                .map_err(value_err)?;
        }
        for (name, value) in &edits {
            let value = (!value.is_empty()).then_some(value.as_str());
            self.inner
                .set_document_property(name, value)
                .map_err(value_err)?;
        }
        Ok(())
    }

    /// The document properties the saved file will have (the loaded file's
    /// plus :meth:`set_properties` edits), by the same names; dates as
    /// W3CDTF text. Absent properties are left out.
    pub(super) fn properties(&self) -> PyResult<std::collections::BTreeMap<String, String>> {
        self.inner
            .document_properties()
            .map_err(PyErr::new::<pyo3::exceptions::PyOSError, _>)
    }

    /// Sets view options of *sheet* (openpyxl's ``ws.sheet_view``): *zoom*
    /// (10-400 %), *show_grid_lines*, *show_headers* (row and column
    /// headings), *show_zeros*, *right_to_left*. ``None`` keeps an option.
    ///
    /// Raises ``ValueError`` on an invalid zoom or an unknown *sheet*.
    #[pyo3(signature = (*, zoom = None, show_grid_lines = None, show_headers = None, show_zeros = None, right_to_left = None, sheet = None))]
    pub(super) fn set_sheet_view(
        &mut self,
        zoom: Option<i64>,
        show_grid_lines: Option<bool>,
        show_headers: Option<bool>,
        show_zeros: Option<bool>,
        right_to_left: Option<bool>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let value_err = PyErr::new::<pyo3::exceptions::PyValueError, _>;
        let key = self.inner.resolve_sheet_key(sheet).map_err(value_err)?;
        if let Some(n) = zoom
            && !(10..=400).contains(&n)
        {
            return Err(value_err(format!("zoom must be 10 to 400, got {n}")));
        }
        let mut edits: Vec<(&str, Variant)> = Vec::new();
        if let Some(n) = zoom {
            edits.push(("zoom", Variant::Integer(n)));
        }
        for (name, value) in [
            ("show_grid_lines", show_grid_lines),
            ("show_headers", show_headers),
            ("show_zeros", show_zeros),
            ("right_to_left", right_to_left),
        ] {
            if let Some(b) = value {
                edits.push((name, Variant::Boolean(b)));
            }
        }
        for (name, value) in edits {
            self.inner
                .set_sheet_view_option(&key, name, &value)
                .map_err(value_err)?;
        }
        Ok(())
    }

    /// The view options of *sheet*: ``zoom`` (int), ``show_grid_lines``,
    /// ``show_headers``, ``show_zeros``, ``right_to_left`` (bool). Reflects
    /// :meth:`set_sheet_view`, else the loaded file, else Excel's defaults.
    #[pyo3(signature = (sheet = None))]
    pub(super) fn sheet_view(&self, py: Python<'_>, sheet: Option<&str>) -> PyResult<Py<PyAny>> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let options = self
            .inner
            .sheet_view_options(&key)
            .map_err(PyErr::new::<pyo3::exceptions::PyOSError, _>)?;
        let out = PyDict::new(py);
        for (name, value) in options {
            if name == "zoom" {
                out.set_item(name, value.parse::<i64>().unwrap_or(100))?;
            } else {
                out.set_item(name, value == "1")?;
            }
        }
        Ok(out.into_any().unbind())
    }

    /// Adds a manual page break after *row* and/or after column *col* (int
    /// or letter) — openpyxl's ``ws.row_breaks.append(Break(id=row))``.
    ///
    /// Raises ``ValueError`` when neither is given, on an out-of-range
    /// index, or an unknown *sheet*.
    #[pyo3(signature = (row = None, col = None, sheet = None))]
    pub(super) fn add_page_break(
        &mut self,
        row: Option<u32>,
        col: Option<&Bound<'_, PyAny>>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        self.edit_page_break(row, col, sheet, true)
    }

    /// Removes a manual page break after *row* and/or column *col*.
    #[pyo3(signature = (row = None, col = None, sheet = None))]
    pub(super) fn remove_page_break(
        &mut self,
        row: Option<u32>,
        col: Option<&Bound<'_, PyAny>>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        self.edit_page_break(row, col, sheet, false)
    }

    /// The manual page breaks of *sheet*: ``{"rows": [...], "cols": [...]}``
    /// (a break follows each listed row / column), including a loaded file's.
    #[pyo3(signature = (sheet = None))]
    pub(super) fn page_breaks(
        &mut self,
        py: Python<'_>,
        sheet: Option<&str>,
    ) -> PyResult<Py<PyAny>> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let breaks = self
            .inner
            .page_breaks_on_sheet(&key)
            .map_err(PyErr::new::<pyo3::exceptions::PyOSError, _>)?;
        let out = PyDict::new(py);
        out.set_item("rows", breaks.rows.into_iter().collect::<Vec<_>>())?;
        out.set_item("cols", breaks.cols.into_iter().collect::<Vec<_>>())?;
        Ok(out.into_any().unbind())
    }

    /// Adds a hyperlink to *cell* (openpyxl's ``cell.hyperlink``), replacing any
    /// link already covering it. Give exactly one of *url* (an external address
    /// such as ``"https://example.com"`` or ``"mailto:a@example.com"``, saved as
    /// an external relationship) or *location* (a place in this workbook such
    /// as ``"Sheet2!A1"`` or a defined name). *tooltip* is the hover text. The
    /// cell's value is not changed: set it with :meth:`set_cell`, and style it
    /// with :meth:`set_style` if you want Excel's blue underline.
    ///
    /// Raises ``ValueError`` if *cell* is not a single cell, both or neither of
    /// *url*/*location* are given, or *sheet* is unknown.
    #[pyo3(signature = (cell, url = None, location = None, tooltip = None, display = None, sheet = None))]
    pub(super) fn set_hyperlink(
        &mut self,
        cell: &str,
        url: Option<String>,
        location: Option<String>,
        tooltip: Option<String>,
        display: Option<String>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let target = match (url, location) {
            (Some(url), None) if !url.is_empty() => vm::HyperlinkTarget::Url(url),
            (None, Some(location)) if !location.is_empty() => {
                vm::HyperlinkTarget::Location(location.trim_start_matches('#').to_string())
            }
            _ => {
                return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                    "set_hyperlink needs exactly one non-empty url or location",
                ));
            }
        };
        let (row, col) = single_cell_addr(cell)?;
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner.set_hyperlink_on_sheet(
            &key,
            row,
            col,
            Some(vm::HyperlinkSpec {
                target,
                tooltip,
                display,
            }),
        );
        Ok(())
    }

    /// Removes any hyperlink covering *cell* on the next save. The cell's value
    /// and style are kept.
    ///
    /// Raises ``ValueError`` if *cell* is not a single cell or *sheet* is unknown.
    #[pyo3(signature = (cell, sheet = None))]
    pub(super) fn remove_hyperlink(&mut self, cell: &str, sheet: Option<&str>) -> PyResult<()> {
        let (row, col) = single_cell_addr(cell)?;
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner.set_hyperlink_on_sheet(&key, row, col, None);
        Ok(())
    }

    /// Adds or replaces the note (openpyxl's ``cell.comment``, Excel's
    /// "New Note") on *cell*. *author* is shown in the note's status line.
    /// Existing notes elsewhere on the sheet are kept unchanged on save.
    ///
    /// Raises ``ValueError`` if *cell* is not a single cell or *sheet* is unknown.
    #[pyo3(signature = (cell, text, author = None, sheet = None))]
    pub(super) fn set_comment(
        &mut self,
        cell: &str,
        text: String,
        author: Option<String>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let (row, col) = single_cell_addr(cell)?;
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner.set_comment_on_sheet(
            &key,
            row,
            col,
            Some(vm::CommentSpec {
                text,
                author: author.unwrap_or_default(),
            }),
        );
        Ok(())
    }

    /// Removes the note on *cell* on the next save. Does nothing if there is none.
    ///
    /// Raises ``ValueError`` if *cell* is not a single cell or *sheet* is unknown.
    #[pyo3(signature = (cell, sheet = None))]
    pub(super) fn remove_comment(&mut self, cell: &str, sheet: Option<&str>) -> PyResult<()> {
        let (row, col) = single_cell_addr(cell)?;
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        if self.inner.comment_on_sheet(&key, row, col).is_some() {
            self.inner.set_comment_on_sheet(&key, row, col, None);
        }
        Ok(())
    }

    /// The note on *cell* as ``{"text": ..., "author": ...}``, or ``None``.
    /// Reflects unsaved :meth:`set_comment`/:meth:`remove_comment` calls.
    /// Rich-text runs are joined into plain text.
    #[pyo3(signature = (cell, sheet = None))]
    pub(super) fn get_comment<'py>(
        &self,
        py: Python<'py>,
        cell: &str,
        sheet: Option<&str>,
    ) -> PyResult<Option<Bound<'py, PyDict>>> {
        let (row, col) = single_cell_addr(cell)?;
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .comment_on_sheet(&key, row, col)
            .map(|note| comment_dict(py, None, &note))
            .transpose()
    }

    /// Writes rich text into *cell*: text whose runs have their own fonts,
    /// like openpyxl's ``CellRichText``. The cell's value becomes the runs'
    /// joined text.
    ///
    /// *runs* is a string or a list whose items are strings (in the cell's
    /// own font) or dicts with ``"text"`` and any of ``"bold"``, ``"italic"``,
    /// ``"strike"``, ``"underline"`` (``True``/``"single"``, ``"double"``,
    /// ``"singleAccounting"``, ``"doubleAccounting"``), ``"color"``
    /// (``"FF0000"``/``"#FF0000"``/ARGB), ``"theme_color"``, ``"size"``,
    /// ``"font"`` (name), ``"vert_align"`` (``"superscript"``, ``"subscript"``,
    /// ``"baseline"``), ``"family"``, ``"charset"``, ``"scheme"``.
    ///
    /// Writing a plain value into the cell later drops the runs.
    ///
    /// Raises ``ValueError`` for an unknown key or bad value, an address that
    /// is not a single cell, or an unknown *sheet*.
    #[pyo3(signature = (cell, runs, sheet = None))]
    pub(super) fn set_rich_text(
        &mut self,
        cell: &str,
        runs: &Bound<'_, PyAny>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let (row, col) = single_cell_addr(cell)?;
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let runs = py_text_runs(runs)?;
        self.inner
            .set_rich_text_on_sheet(&key, row, col, runs)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// The rich-text runs of *cell* as a list of dicts (``"text"`` plus the
    /// font keys :meth:`set_rich_text` takes that are set), or ``None`` when
    /// the cell holds no rich text. Reads runs set in this session, and with
    /// *loaded* (the default) those of the loaded file.
    #[pyo3(signature = (cell, sheet = None, loaded = true))]
    pub(super) fn get_rich_text<'py>(
        &self,
        py: Python<'py>,
        cell: &str,
        sheet: Option<&str>,
        loaded: bool,
    ) -> PyResult<Option<Bound<'py, PyList>>> {
        let (row, col) = single_cell_addr(cell)?;
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let Some(runs) = self
            .inner
            .rich_text_on_sheet(&key, row, col, loaded)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?
        else {
            return Ok(None);
        };
        let list = PyList::empty(py);
        for run in runs {
            list.append(text_run_dict(py, &run)?)?;
        }
        Ok(Some(list))
    }

    /// Adds a conditional-format rule to *sqref* (``"A1:A10"`` or several
    /// space-separated areas), like openpyxl's ``ws.conditional_formatting.add``.
    /// The loaded file's own rules are kept byte for byte.
    ///
    /// *kind* is the Excel rule type:
    ///
    /// * ``"cellIs"`` with *operator* (``"greaterThan"``/``">"``, ``"lessThan"``/``"<"``,
    ///   ``"greaterThanOrEqual"``/``">="``, ``"lessThanOrEqual"``/``"<="``,
    ///   ``"equal"``/``"=="``, ``"notEqual"``/``"!="``, ``"between"``, ``"notBetween"``)
    ///   and *formula* (plus *formula2* for the two range operators);
    /// * ``"expression"`` with *formula* written for the range's top-left cell,
    ///   e.g. ``"$B2>100"``;
    /// * ``"containsText"``, ``"notContainsText"``, ``"beginsWith"``, ``"endsWith"``
    ///   with *text*;
    /// * ``"duplicateValues"``, ``"uniqueValues"``;
    /// * ``"top10"`` with *rank* (default 10), *percent*, *bottom*;
    /// * ``"aboveAverage"`` (``above=False`` for below average);
    /// * ``"colorScale"`` with two or three *colors* (min, optional midpoint, max);
    /// * ``"dataBar"`` with *color*.
    ///
    /// All but the last two take a style: *font_color*, *fill_color*
    /// (``"FF0000"``/``"#FF0000"``/ARGB), *bold*, *italic*, *underline*.
    /// Formulas may start with ``=``.
    ///
    /// Raises ``ValueError`` for an unknown *kind*/*operator*, a missing argument,
    /// a bad color or address, or an unknown *sheet*.
    #[pyo3(signature = (
        sqref, kind, operator = None, formula = None, formula2 = None, text = None,
        rank = 10, percent = false, bottom = false, above = true, colors = None,
        color = None, font_color = None, fill_color = None, bold = false,
        italic = false, underline = false, stop_if_true = false, sheet = None
    ))]
    #[allow(clippy::too_many_arguments)]
    pub(super) fn add_conditional_format(
        &mut self,
        sqref: &str,
        kind: &str,
        operator: Option<&str>,
        formula: Option<&str>,
        formula2: Option<&str>,
        text: Option<String>,
        rank: u32,
        percent: bool,
        bottom: bool,
        above: bool,
        colors: Option<Vec<String>>,
        color: Option<&str>,
        font_color: Option<&str>,
        fill_color: Option<&str>,
        bold: bool,
        italic: bool,
        underline: bool,
        stop_if_true: bool,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let value_error = |msg: String| PyErr::new::<pyo3::exceptions::PyValueError, _>(msg);
        let areas = parse_sqref_areas(sqref).map_err(value_error)?;
        let strip = |f: &str| f.strip_prefix('=').unwrap_or(f).to_string();
        let need_formula = || {
            formula
                .filter(|f| !f.trim().is_empty())
                .map(strip)
                .ok_or_else(|| value_error(format!("kind={kind:?} needs formula")))
        };
        let mut styled = true;
        let parsed = match kind {
            "cellIs" => {
                let op = match operator.unwrap_or("") {
                    ">" | "greaterThan" => "greaterThan",
                    "<" | "lessThan" => "lessThan",
                    ">=" | "greaterThanOrEqual" => "greaterThanOrEqual",
                    "<=" | "lessThanOrEqual" => "lessThanOrEqual",
                    "==" | "=" | "equal" => "equal",
                    "!=" | "<>" | "notEqual" => "notEqual",
                    "between" => "between",
                    "notBetween" => "notBetween",
                    other => {
                        return Err(value_error(format!("unknown cellIs operator {other:?}")));
                    }
                };
                let formula2 = if matches!(op, "between" | "notBetween") {
                    Some(
                        formula2
                            .filter(|f| !f.trim().is_empty())
                            .map(strip)
                            .ok_or_else(|| {
                                value_error(format!("operator {op:?} needs formula2"))
                            })?,
                    )
                } else {
                    None
                };
                vm::ConditionalFormatKind::CellIs {
                    operator: op.to_string(),
                    formula1: need_formula()?,
                    formula2,
                }
            }
            "expression" => vm::ConditionalFormatKind::Expression {
                formula: need_formula()?,
            },
            "containsText" | "notContainsText" | "beginsWith" | "endsWith" => {
                vm::ConditionalFormatKind::Text {
                    rule_type: kind.to_string(),
                    text: text.ok_or_else(|| value_error(format!("kind={kind:?} needs text")))?,
                }
            }
            "duplicateValues" => vm::ConditionalFormatKind::DuplicateValues,
            "uniqueValues" => vm::ConditionalFormatKind::UniqueValues,
            "top10" => {
                if rank == 0 {
                    return Err(value_error("rank must be at least 1".into()));
                }
                vm::ConditionalFormatKind::Top10 {
                    rank,
                    percent,
                    bottom,
                }
            }
            "aboveAverage" => vm::ConditionalFormatKind::AboveAverage {
                above,
                equal: false,
            },
            "colorScale" => {
                styled = false;
                let colors = colors.unwrap_or_default();
                if !(2..=3).contains(&colors.len()) {
                    return Err(value_error("colorScale needs 2 or 3 colors".into()));
                }
                vm::ConditionalFormatKind::ColorScale {
                    colors: colors
                        .iter()
                        .map(|c| normalize_color_hex(c))
                        .collect::<PyResult<_>>()?,
                }
            }
            "dataBar" => {
                styled = false;
                vm::ConditionalFormatKind::DataBar {
                    color: normalize_color_hex(color.unwrap_or("638EC6"))?,
                }
            }
            other => {
                return Err(value_error(format!(
                    "unknown conditional format kind {other:?}"
                )));
            }
        };
        let style = reader::ConditionalFormatStyle {
            bold,
            italic,
            underline,
            font_color: font_color.map(normalize_color_hex).transpose()?,
            fill_color: fill_color.map(normalize_color_hex).transpose()?,
        };
        let has_style =
            bold || italic || underline || style.font_color.is_some() || style.fill_color.is_some();
        if !styled && has_style {
            return Err(value_error(format!(
                "kind={kind:?} takes colors, not font/fill styles"
            )));
        }
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner.add_conditional_format_on_sheet(
            &key,
            vm::ConditionalFormatRule {
                sqref: areas,
                kind: parsed,
                // Excel needs a dxf on every styled rule, even an empty one.
                style: styled.then_some(style),
                stop_if_true,
            },
        );
        Ok(())
    }

    /// Inserts a picture with its top-left corner on *cell*, like openpyxl's
    /// ``ws.add_image``. *image* is a file path or the file's bytes (PNG, JPEG
    /// or GIF). *width*/*height* are in pixels and default to the image's own
    /// size; giving only one keeps the aspect ratio. *description* is the
    /// alt text. The sheet's existing charts and pictures are kept.
    ///
    /// Raises ``ValueError`` for an unsupported image, a bad *cell* or an
    /// unknown *sheet*, and ``OSError`` if the file cannot be read.
    #[pyo3(signature = (image, cell = "A1", width = None, height = None, description = None, sheet = None))]
    pub(super) fn add_image(
        &mut self,
        image: &Bound<'_, PyAny>,
        cell: &str,
        width: Option<u32>,
        height: Option<u32>,
        description: Option<String>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let data: Vec<u8> = if image.is_instance_of::<pyo3::types::PyBytes>()
            || image.is_instance_of::<pyo3::types::PyByteArray>()
        {
            image.extract()?
        } else {
            let path: std::path::PathBuf = image.extract()?;
            std::fs::read(&path).map_err(|e| {
                PyErr::new::<pyo3::exceptions::PyOSError, _>(format!("{}: {e}", path.display()))
            })?
        };
        let (format, natural_w, natural_h) = vm::image_format_and_size(&data)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let (width_px, height_px) = match (width, height) {
            (Some(w), Some(h)) => (w, h),
            (Some(w), None) => (w, scale_dimension(natural_h, w, natural_w)),
            (None, Some(h)) => (scale_dimension(natural_w, h, natural_h), h),
            (None, None) => (natural_w, natural_h),
        };
        if width_px == 0 || height_px == 0 {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "image width and height must be positive",
            ));
        }
        let (row, col) = single_cell_addr(cell)?;
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner.add_image_on_sheet(
            &key,
            vm::ImageSpec {
                data: std::sync::Arc::new(data),
                format,
                row,
                col,
                width_px,
                height_px,
                description,
            },
        );
        Ok(())
    }

    /// Removes every conditional-format rule on the sheet (the loaded file's
    /// and any added with :meth:`add_conditional_format`) on the next save.
    #[pyo3(signature = (sheet = None))]
    pub(super) fn clear_conditional_formats(&mut self, sheet: Option<&str>) -> PyResult<()> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner.clear_conditional_formats_on_sheet(&key);
        Ok(())
    }

    /// Every note on the sheet, sorted by position, as dicts with ``cell``,
    /// ``text`` and ``author``.
    #[pyo3(signature = (sheet = None))]
    pub(super) fn comments<'py>(
        &self,
        py: Python<'py>,
        sheet: Option<&str>,
    ) -> PyResult<Vec<Bound<'py, PyDict>>> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .comments_on_sheet(&key)
            .iter()
            .map(|(pos, note)| comment_dict(py, Some(*pos), note))
            .collect()
    }

    /// Sort a rectangular range in place, like Excel's Sort dialog. Not
    /// from openpyxl (which has no sort primitive of its own).
    ///
    /// One key: ``sort_range("A1:C10", 2, descending=True, header=True)``
    /// (``key_col`` is the sheet's absolute column number). Several keys,
    /// most significant first: ``keys=[2, (3, True)]`` — each an absolute
    /// column number, or a ``(column, descending)`` pair. With
    /// ``left_to_right=True`` the columns are reordered instead and each key
    /// is an absolute *row* number; ``header=True`` then keeps the first
    /// column in place. ``match_case=True`` sorts lower case before upper
    /// case; otherwise text compares without case.
    ///
    /// Order follows Excel: numbers and dates, then text, then logicals,
    /// then errors; blank cells always last; equal keys keep their order.
    /// Formulas move with their rows, relative references adjusted as in
    /// Excel; cell formatting stays in place.
    ///
    /// Does **not** check sheet protection — matches ``set_range``'s bulk
    /// cell-value-write precedent.
    ///
    /// Raises ``ValueError`` on a bad address, a key outside *addr*, both or
    /// neither of *key_col* and *keys*, or an unknown *sheet* name.
    #[pyo3(signature = (
        addr,
        key_col = None,
        descending = false,
        header = false,
        sheet = None,
        *,
        keys = None,
        match_case = false,
        left_to_right = false
    ))]
    #[allow(clippy::too_many_arguments)]
    pub(super) fn sort_range(
        &mut self,
        addr: &str,
        key_col: Option<u32>,
        descending: bool,
        header: bool,
        sheet: Option<&str>,
        keys: Option<Vec<Bound<'_, PyAny>>>,
        match_case: bool,
        left_to_right: bool,
    ) -> PyResult<()> {
        const MAX_ROW: u32 = 1_048_576;
        const MAX_COL: u32 = 16_384;
        let value_error = PyErr::new::<pyo3::exceptions::PyValueError, _>;
        let ((r1, c1), (r2, c2)) = validate_range_addr(addr).map_err(value_error)?;
        // Same ceiling as insert_rows/delete_rows -- validate_range_addr only
        // rejects 0 and reversed spans, not an absurdly large upper bound.
        // Unlike get_range/iter_rows (a large-but-harmless allocation), an
        // unbounded address here feeds a real write into the saved file.
        if r2 > MAX_ROW || c2 > MAX_COL {
            return Err(value_error(format!(
                "range exceeds sheet bounds (max row {MAX_ROW}, max col {MAX_COL}), got row {r2}, col {c2}"
            )));
        }
        let mut sort_keys: Vec<vm::SortKey> = Vec::new();
        match (key_col, keys) {
            (Some(index), None) => sort_keys.push(vm::SortKey {
                index,
                descending,
                ..vm::SortKey::default()
            }),
            (None, Some(keys)) if !keys.is_empty() => {
                for key in keys {
                    let (index, key_descending) = if let Ok(index) = key.extract::<u32>() {
                        (index, descending)
                    } else if let Ok(pair) = key.extract::<(u32, bool)>() {
                        pair
                    } else {
                        return Err(value_error(
                            "each key must be a column number or a (column, descending) pair"
                                .to_string(),
                        ));
                    };
                    sort_keys.push(vm::SortKey {
                        index,
                        descending: key_descending,
                        ..vm::SortKey::default()
                    });
                }
            }
            (Some(_), Some(_)) => {
                return Err(value_error(
                    "give either key_col or keys, not both".to_string(),
                ));
            }
            (None, _) => return Err(value_error("key_col or keys is required".to_string())),
        }
        let (low, high, what) = if left_to_right {
            (r1, r2, "row")
        } else {
            (c1, c2, "column")
        };
        for key in &sort_keys {
            if key.index < low || key.index > high {
                return Err(value_error(format!(
                    "sort key {what} {} is outside the range's {what} span {low}..={high}",
                    key.index
                )));
            }
        }
        let key = self.inner.resolve_sheet_key(sheet).map_err(value_error)?;
        let rect = vm::Rect {
            start_row: r1,
            start_col: c1,
            end_row: r2,
            end_col: c2,
        };
        self.inner.sort_block_on_sheet(
            &key,
            rect,
            &sort_keys,
            Some(header),
            left_to_right,
            match_case,
        );
        Ok(())
    }
}
