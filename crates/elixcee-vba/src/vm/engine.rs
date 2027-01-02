use super::*;

/// Values below this are not counted: they are bounded by the element and
/// instruction budgets.
#[doc(hidden)]
pub const RETAINED_VALUE_MIN_BYTES: u64 = 64 * 1024;

#[doc(hidden)]
pub const MAX_DEBUG_OUTPUT_RECORDS: usize = 4_096;

#[doc(hidden)]
pub const MAX_DEBUG_OUTPUT_BYTES: usize = 1 << 20;

#[doc(hidden)]
pub const DEFAULT_MAX_TRACE_EVENTS: usize = 4_096;

/// Every cell of `range` as a one-cell Range, rows first, for `For Each`.
#[doc(hidden)]
/// The items of `For Each r In rng.Rows` / `.Columns`: one single-line Range
/// per row or column of the first area, as Excel visits them.
pub fn range_line_objects(range: &RangeRef, by_rows: bool) -> Vec<CollectionValue> {
    let Some(&area) = range.areas.first() else {
        return Vec::new();
    };
    let (start, end) = if by_rows {
        (area.start_row, area.end_row)
    } else {
        (area.start_col, area.end_col)
    };
    (start..=end)
        .map(|line| {
            let rect = if by_rows {
                Rect {
                    start_row: line,
                    end_row: line,
                    ..area
                }
            } else {
                Rect {
                    start_col: line,
                    end_col: line,
                    ..area
                }
            };
            CollectionValue::Object(ObjectRef::Range(RangeRef::single(
                range.sheet.clone(),
                rect,
            )))
        })
        .collect()
}

pub fn range_cell_objects(range: &RangeRef) -> Result<Vec<CollectionValue>, String> {
    if range.cell_count() > 1_000_000 {
        return Err("For Each over more than 1,000,000 cells".to_string());
    }
    Ok(range
        .areas
        .iter()
        .flat_map(|area| {
            let sheet = range.sheet.clone();
            (area.start_row..=area.end_row).flat_map(move |row| {
                let sheet = sheet.clone();
                (area.start_col..=area.end_col).map(move |col| {
                    CollectionValue::Object(ObjectRef::Range(RangeRef::single(
                        sheet.clone(),
                        Rect {
                            start_row: row,
                            start_col: col,
                            end_row: row,
                            end_col: col,
                        },
                    )))
                })
            })
        })
        .collect())
}

/// The button a headless `MsgBox(prompt, buttons)` returns: the dialog's
/// default button (`vbDefaultButton2`/`3` pick the second/third).
#[doc(hidden)]
pub fn msgbox_default_answer(buttons: i64) -> i64 {
    // vbOK 1, vbCancel 2, vbAbort 3, vbRetry 4, vbIgnore 5, vbYes 6, vbNo 7
    let choices: &[i64] = match buttons & 7 {
        1 => &[1, 2],
        2 => &[3, 4, 5],
        3 => &[6, 7, 2],
        4 => &[6, 7],
        5 => &[4, 2],
        _ => &[1],
    };
    let default = ((buttons >> 8) & 3) as usize;
    choices.get(default).copied().unwrap_or(choices[0])
}

/// Message prefix of the error raised for an unmodeled statement when
/// `Vm::fail_on_unsupported` is set.
pub const UNSUPPORTED_PREFIX: &str = "Unsupported: ";

#[doc(hidden)]
pub fn is_blocked_external_effect(reason: &str) -> bool {
    let lower = reason.to_ascii_lowercase();
    [
        "shell",
        "createobject",
        "getobject",
        "wscript",
        "filesystemobject",
        "save",
        "close",
        "open ",
        "'open'",
        "kill ",
        "'kill'",
    ]
    .iter()
    .any(|needle| lower.contains(needle))
}

/// The map behind `Vm::variables`. Its hasher is randomly seeded and much
/// cheaper than the standard one, as every variable access hashes its name.
pub type VariableMap = HashMap<String, Variant, foldhash::fast::RandomState>;

/// The VBA runtime and its public settings. `X` is the workbook behind it;
/// use it through `Vm`.
#[derive(Clone)]
pub struct Engine<X> {
    /// Currently active sheet name (lowercase).
    pub active_sheet: String,
    pub variables: VariableMap,
    pub calc_mode: CalculationMode,
    /// Whether explicit event dispatch is enabled. This mirrors
    /// `Application.EnableEvents`; events are never inferred from ordinary
    /// cell writes, so callers must opt into `run_event` explicitly.
    pub enable_events: bool,
    pub error_on_msgbox: bool,
    pub print_msgbox: bool,
    pub debug_assert_policy: DebugAssertPolicy,
    pub exit_flag: Option<ExitKind>,
    /// Workbook-level named ranges: lowercase name → address string (e.g. "A1:B5").
    pub named_ranges: HashMap<String, String>,
    /// Wall-clock deadline for loop execution (Milestone B5a's `test-workbook`
    /// timeout guard). `None` (the default) means no limit — every existing
    /// caller (run-mode, `check`, `snapshot`, Python bindings) is unaffected.
    pub deadline: Option<std::time::Instant>,
    /// Deterministic execution budget counted across statements and loop
    /// iterations. `None` means unlimited; `Vm::new` uses
    /// `DEFAULT_MAX_VBA_INSTRUCTIONS`, while trusted callers may opt out.
    pub max_instructions: Option<u64>,
    /// Maximum nested Sub/Function frames. `Vm::new` sets the safe default;
    /// trusted Rust callers may set `None` explicitly.
    pub max_call_depth: Option<usize>,
    /// Maximum UTF-8 bytes in one retained VBA string. `None` disables the
    /// guard for trusted Rust callers.
    pub max_string_bytes: Option<usize>,
    /// Maximum elements in one retained VBA/runtime array. `None` disables
    /// the guard for trusted Rust callers.
    pub max_array_elements: Option<usize>,
    /// Maximum bytes of large values one run may store (see
    /// `DEFAULT_MAX_VBA_RETAINED_BYTES`). `None` disables the guard.
    pub max_retained_bytes: Option<u64>,
    /// Maximum materialized cells across all sheets. `None` disables the
    /// guard for trusted Rust callers.
    pub max_cells: Option<usize>,
    /// Reject unsupported statements that are known to represent external
    /// effects. Ordinary unsupported statements remain no-ops.
    pub reject_blocked_external_effects: bool,
    /// Fail the run (E1013 `unsupported_construct`) on the first statement
    /// the runtime does not model, instead of skipping it. Off by default:
    /// skipped statements are then listed by `skipped_statements()`.
    pub fail_on_unsupported: bool,
    /// Answers for `InputBox` / `Application.InputBox`, used in order when
    /// `input_box_handler` is unset or returns `InputBoxResponse::Default`.
    /// With neither, `InputBox` returns its `Default` argument (or `""`) and
    /// `Application.InputBox` returns its `Default` (or `False`, as Cancel).
    pub input_box_responses: VecDeque<String>,
    /// Host callback asked for each `InputBox` before `input_box_responses`.
    pub input_box_handler: Option<InputBoxHandler>,
    /// Milestone B6a's `diagnose` opt-in mode. `false` (the default) is
    /// today's existing behavior for every caller (`run`, `check`,
    /// `snapshot`, `test-workbook`, Python bindings): a missing
    /// `Sheets("X")`/`Worksheets("X")` name auto-creates the sheet on write
    /// and silently reads as `Empty`. `true` (set only by `diagnose`) is
    /// the more Excel-faithful behavior a diagnostic tool needs: a missing
    /// name is a resolution failure (see `ResolutionFailureKind`), and `On
    /// Error Resume Next`/`GoTo` no longer swallow/redirect the first error
    /// — it propagates so `diagnose` can report it.
    pub strict_resolution: bool,
    /// State of the VBA language runtime (see `state.rs`).
    #[doc(hidden)]
    pub vba: VbaState,
    /// State of the spreadsheet model (see `state.rs`).
    pub xl: X,
}

impl<X: Backend> Engine<X> {
    /// Resolve a UDT using the active procedure's module scope first. A
    /// qualified name is already unambiguous; a bare name falls back to the
    /// legacy flat namespace for hand-built/single-module programs.
    #[doc(hidden)]
    pub fn resolve_type_fields(&self, type_name: &str) -> Option<Vec<(String, String)>> {
        if type_name.contains('.') {
            return self.vba.type_defs.get(type_name).cloned();
        }
        if let Some(module) = self.vba.current_module_scope.as_deref()
            && let Some(fields) =
                self.vba
                    .type_defs
                    .get(&format!("{}.{}", module.to_lowercase(), type_name))
        {
            return Some(fields.clone());
        }
        self.vba.type_defs.get(type_name).cloned()
    }

    /// Records a caught runtime error into every `Err` property — called at
    /// every point an `On Error Resume Next`/`On Error GoTo <label>`
    /// actually catches an error (see `exec_stmt`/`exec_body`). Uses
    /// `pending_raised_error` if `Err.Raise` set it (the values the user
    /// actually specified); otherwise classifies the plain error message
    /// via `classify_vba_error_number` and leaves Source/HelpFile/
    /// HelpContext at their zero values — this project doesn't model a VBA
    /// project/class name to default Source to for an internally-raised
    /// error.
    #[doc(hidden)]
    pub fn record_error(&mut self, msg: &str) {
        match self.vba.pending_raised_error.take() {
            Some(r) => {
                self.vba.err_number = r.number;
                self.vba.err_description = r.description;
                self.vba.err_source = r.source;
                self.vba.err_help_file = r.help_file;
                self.vba.err_help_context = r.help_context;
            }
            None => {
                let (number, description) = classify_vba_error_number(msg);
                self.vba.err_number = number;
                self.vba.err_description = description;
                self.vba.err_source.clear();
                self.vba.err_help_file.clear();
                self.vba.err_help_context = 0;
            }
        }
    }

    /// Drains the resolution-failure evidence set by the most recent failed
    /// `run_sub`/`run_sub_multi` call, if the failure was a classified
    /// resolution failure (missing worksheet/workbook, array out of
    /// bounds) rather than some other runtime error. `None` either if the
    /// run succeeded or if it failed for an unrelated reason.
    pub fn take_resolution_failure(&mut self) -> Option<ResolutionFailureKind> {
        self.vba.last_resolution_failure.take()
    }

    /// Checked once per outer-loop iteration by `For`/`ForEach`/`DoLoop` —
    /// not a per-statement check, so it doesn't touch the interpreter's hot
    /// path outside loop constructs. Only actually calls `Instant::now()`
    /// every 256th iteration (cheap counter increment otherwise), so a
    /// single slow iteration can overshoot the deadline by at most ~256
    /// iterations' worth of time, not indefinitely.
    #[doc(hidden)]
    pub fn check_deadline(&mut self) -> Result<(), String> {
        self.charge_instruction()?;
        self.vba.loop_iters = self.vba.loop_iters.wrapping_add(1);
        if self.vba.loop_iters.is_multiple_of(256) {
            if self
                .vba
                .cancellation
                .as_ref()
                .is_some_and(|flag| flag.load(Ordering::Relaxed))
            {
                return Err("CANCELED: VBA execution was canceled".to_string());
            }
            if let Some(deadline) = self.deadline
                && std::time::Instant::now() >= deadline
            {
                return Err("TIMEOUT: loop execution exceeded the configured deadline".to_string());
            }
        }
        Ok(())
    }

    /// Install or clear a cooperative cancellation flag for VBA execution
    /// and formula recalculation. The flag is intentionally host-owned so a
    /// signal watcher can cancel work without exposing arbitrary thread
    /// control inside the VM.
    pub fn set_cancellation(&mut self, cancellation: Option<Arc<std::sync::atomic::AtomicBool>>) {
        self.vba.cancellation = cancellation;
    }

    /// Return whether the host has requested cooperative cancellation.
    /// Writers use this immediately before publishing an output artifact.
    #[doc(hidden)]
    pub fn cancellation_requested(&self) -> bool {
        self.cancellation_flag()
            .is_some_and(|flag| flag.load(Ordering::Relaxed))
    }

    /// Borrow the host-owned cancellation flag for hot writer paths. Keeping
    /// the optional flag itself avoids re-reading the VM field at every XML
    /// write while preserving the no-cancellation default.
    #[doc(hidden)]
    pub fn cancellation_flag(&self) -> Option<&std::sync::atomic::AtomicBool> {
        self.vba.cancellation.as_deref()
    }

    #[doc(hidden)]
    pub fn charge_instruction(&mut self) -> Result<(), String> {
        self.vba.instruction_count = self.vba.instruction_count.saturating_add(1);
        if let Some(limit) = self.max_instructions
            && self.vba.instruction_count > limit
        {
            return Err(format!(
                "BUDGET: VBA instruction limit exceeded ({}; maximum is {})",
                self.vba.instruction_count, limit
            ));
        }
        Ok(())
    }

    #[doc(hidden)]
    pub fn check_call_depth(&self) -> Result<(), String> {
        if let Some(limit) = self.max_call_depth
            && self.vba.call_stack.len() >= limit
        {
            return Err(format!(
                "BUDGET: VBA call depth limit exceeded ({}; maximum is {})",
                self.vba.call_stack.len() + 1,
                limit
            ));
        }
        Ok(())
    }

    /// Counts a large value being stored against `max_retained_bytes`.
    #[doc(hidden)]
    pub fn charge_retained(&mut self, value: &Variant) -> Result<(), String> {
        let bytes = retained_size(value);
        if bytes < RETAINED_VALUE_MIN_BYTES {
            return Ok(());
        }
        self.vba.retained_bytes = self.vba.retained_bytes.saturating_add(bytes);
        match self.max_retained_bytes {
            Some(limit) if self.vba.retained_bytes > limit => Err(format!(
                "BUDGET: VBA stored data limit exceeded ({} bytes; maximum is {limit})",
                self.vba.retained_bytes
            )),
            _ => Ok(()),
        }
    }

    /// Refuses a string of `bytes` bytes before it is built.
    #[doc(hidden)]
    pub fn check_string_len(&self, bytes: usize) -> Result<(), String> {
        match self.max_string_bytes {
            Some(limit) if bytes > limit => Err(format!(
                "BUDGET: VBA string size limit exceeded ({bytes} bytes; maximum is {limit})"
            )),
            _ => Ok(()),
        }
    }

    /// Refuses to read a range into an array past the element limit.
    #[doc(hidden)]
    pub fn check_array_area(&self, rows: u32, cols: u32) -> Result<(), String> {
        let cells = u64::from(rows) * u64::from(cols);
        match self.max_array_elements {
            Some(limit) if cells > limit as u64 => Err(format!(
                "BUDGET: VBA array element limit exceeded ({cells}; maximum is {limit})"
            )),
            _ => Ok(()),
        }
    }

    #[doc(hidden)]
    pub fn check_variant_budget(&self, value: &Variant) -> Result<(), String> {
        // Without a limit there is nothing to find: do not walk the array.
        if self.max_string_bytes.is_none() && self.max_array_elements.is_none() {
            return Ok(());
        }
        match value {
            Variant::Str(s) => {
                if let Some(limit) = self.max_string_bytes
                    && s.len() > limit
                {
                    return Err(format!(
                        "BUDGET: VBA string size limit exceeded ({} bytes; maximum is {})",
                        s.len(),
                        limit
                    ));
                }
            }
            Variant::Array(values) => {
                if let Some(limit) = self.max_array_elements
                    && values.len() > limit
                {
                    return Err(format!(
                        "BUDGET: VBA array element limit exceeded ({}; maximum is {})",
                        values.len(),
                        limit
                    ));
                }
                for value in values {
                    self.check_element_budget(value)?;
                }
            }
            Variant::VbaArray(array) => {
                if let Some(limit) = self.max_array_elements
                    && array.elements.len() > limit
                {
                    return Err(format!(
                        "BUDGET: VBA array element limit exceeded ({}; maximum is {})",
                        array.elements.len(),
                        limit
                    ));
                }
                for value in &array.elements {
                    self.check_element_budget(value)?;
                }
            }
            Variant::Record(fields) => {
                for value in fields.values() {
                    self.check_variant_budget(value)?;
                }
            }
            _ => {}
        }
        Ok(())
    }

    /// `check_variant_budget` for one of many elements: most hold nothing
    /// that has a size, and are passed over without a call.
    #[inline]
    fn check_element_budget(&self, value: &Variant) -> Result<(), String> {
        match value {
            Variant::Str(_) | Variant::Array(_) | Variant::VbaArray(_) | Variant::Record(_) => {
                self.check_variant_budget(value)
            }
            _ => Ok(()),
        }
    }

    #[doc(hidden)]
    pub fn check_variable_budget(&self) -> Result<(), String> {
        for value in self.variables.values() {
            self.check_variant_budget(value)?;
        }
        Ok(())
    }
}

/// Approximate heap bytes of a value.
#[doc(hidden)]
pub fn retained_size(value: &Variant) -> u64 {
    let slot = std::mem::size_of::<Variant>() as u64;
    match value {
        Variant::Str(s) => s.len() as u64,
        Variant::Array(values) => values.iter().map(|v| slot + retained_size(v)).sum(),
        Variant::VbaArray(array) => array.elements.iter().map(|v| slot + retained_size(v)).sum(),
        Variant::Record(fields) => fields.values().map(|v| slot + retained_size(v)).sum(),
        _ => 0,
    }
}
