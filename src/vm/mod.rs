use crate::CellMap;
use crate::a1::column_letters;
use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet, VecDeque};
use std::sync::atomic::{AtomicU64, Ordering};
use std::sync::{Arc, Mutex};

use crate::check;
use crate::formula;
use crate::parser::ast::{
    AccessModifier, ArrayDim, Axis, CalcModeValue, CaseMatch, ClassFieldDef, CollectionTarget,
    Expr, ForEachSource, FuncDef, NAV_MEMBERS, ObjectExpr, ObjectTarget, OptionCompare, ParamMode,
    Program, PropertyDef, PropertyKind, RANGE_ADDR_SLOT, SourceSpan, SpannedStmt, Stmt, SubDef,
    VbaBinOp, WithMember, WithTarget, XlDir, XlEndProp,
};
use crate::parser::{self, EntrypointResolution};

mod arrays;
mod backend;
use backend::Backend;
mod binding;
mod borders;
pub mod doc_props;
mod filters;
pub(crate) mod formatting;
mod host_io;
mod merge;
pub mod outline;
pub(crate) mod page_setup;
pub mod protection;
mod range_ops;
#[cfg(test)]
mod report_macro_tests;
pub mod rich_text;
mod sheet_ops;
mod sheet_settings;
pub mod sheet_view;
pub(crate) use formatting::FORMAT_PROPERTIES;
use state::VbaState;
#[cfg(test)]
mod area_sweep_tests;
#[cfg(test)]
mod builtin_sweep_tests;
#[cfg(test)]
mod bulk_write_tests;
#[cfg(test)]
mod edit_history_tests;
#[cfg(test)]
mod edit_queue_tests;
#[cfg(test)]
mod member_sweep_tests;
mod object_chain;
mod range_rules;
mod range_sort;
#[cfg(test)]
mod sheet_state_tests;
#[cfg(test)]
mod sort_tests;
#[cfg(test)]
mod spill_shape_tests;
mod state;
#[cfg(test)]
mod stmt_error_tests;
#[cfg(test)]
mod stmt_sweep_tests;
mod tables;
mod workbooks;
pub use range_rules::RuleRef;
pub use range_sort::{SortKey, SortKind, SortRef};
pub use tables::TableRef;
mod worksheet_function;
use crate::reader::{
    self, AutoFilterDef, DataValidationRule, DataValidationSpec, DateGroupItem,
    ExternalLinksPolicy, FilterColumn, FilterCriteria, SheetCell, TableColumn, TableDef,
    TableEditOp, WorkbookSheet,
};
pub use host_io::{InputBoxHandler, InputBoxRequest, InputBoxResponse};
pub use workbooks::HostSheet;
pub(crate) use workbooks::{HostWorkbook, WorkbookScope};

mod builtins;
mod calls;
mod cell_edit;
use cell_edit::R1C1_MARK;
mod chart_api;
mod class_members;
mod class_objects;
mod eval_expr;
mod events;
mod excel_eval;
mod excel_hooks;
mod excel_objects;
mod exec;
mod exec_control;
mod exec_declare;
mod exec_object;
mod exec_range;
mod exec_sheet;
mod helpers;
mod history;
mod host_object;
/// Experimental: drive a host application's objects from VBA.
#[cfg(feature = "host")]
pub mod host {
    pub use super::host_object::{HostError, HostValue, VbaHost};
}
mod model;
mod object_eval;
mod recalc;
mod run;
mod sheet_api;
mod sheet_data;
mod sheet_management;
mod spill;
mod structural_edit;
mod trace;
mod vba_collections;
mod vba_values;
mod with_blocks;
mod workbook_load;

pub(crate) use helpers::reads_only_its_references;
pub use helpers::*;

pub use model::*;

use spill::*;

use arrays::*;
use binding::*;
use excel_eval::*;
use vba_values::*;
use worksheet_function::*;

/// Default deterministic budget for one VBA entrypoint run. Rust callers can
/// opt out with `Vm::max_instructions = None` when the source is trusted.
pub const DEFAULT_MAX_VBA_INSTRUCTIONS: u64 = 10_000_000;
/// Default maximum number of nested VBA Sub/Function frames.
pub const DEFAULT_MAX_VBA_CALL_DEPTH: usize = 256;
/// Default maximum UTF-8 bytes retained in one VBA string value.
pub const DEFAULT_MAX_VBA_STRING_BYTES: usize = 16 * 1024 * 1024;
/// Default maximum number of elements in a VBA/runtime array value.
pub const DEFAULT_MAX_VBA_ARRAY_ELEMENTS: usize = MAX_ARRAY_ELEMENTS;
/// Default maximum number of materialized cells retained across VBA sheets.
pub const DEFAULT_MAX_VBA_CELLS: usize = 5_000_000;
/// Most bytes one run may put into containers (arrays, Collections,
/// Dictionaries, the MsgBox log, cells) counting large values only, so a
/// loop cannot hold gigabytes while staying under the per-value limits.
pub const DEFAULT_MAX_VBA_RETAINED_BYTES: u64 = 1 << 30;
/// Values below this are not counted: they are bounded by the element and
/// instruction budgets.
const RETAINED_VALUE_MIN_BYTES: u64 = 64 * 1024;
const MAX_AUTOMATIC_WORKSHEET_CHANGES: usize = 64;
const MAX_DEBUG_OUTPUT_RECORDS: usize = 4_096;
const MAX_DEBUG_OUTPUT_BYTES: usize = 1 << 20;
const DEFAULT_MAX_TRACE_EVENTS: usize = 4_096;
const MAX_WORKSHEET_ROW: u32 = 1_048_576;
const MAX_WORKSHEET_COLUMN: u32 = 16_384;

/// The cells `Range.Value = arr` writes for a VBA array, row by row over
/// `area`. A 2-D array maps element `(lb1 + r, lb2 + c)` to cell `(r, c)`; a
/// 1-D array is one row, repeated on every row of the range, and a 2-D array
/// with one row or one column is repeated the same way. Cells past the
/// array's edge get `#N/A`, as in Excel.
fn vba_array_cells(array: &VbaArray, area: Rect) -> Result<Vec<Variant>, String> {
    let rows = area.rows() as usize;
    let cols = area.cols() as usize;
    let cell = |value: &Variant| -> Result<Variant, String> {
        match value {
            Variant::Array(_) | Variant::VbaArray(_) => {
                Err("Range.Value: an array element cannot be an array".to_string())
            }
            Variant::Null => Ok(Variant::Empty),
            other => Ok(other.clone()),
        }
    };
    let mut out = Vec::with_capacity(rows * cols);
    match array.bounds.as_slice() {
        [only] => {
            let len = only.len().max(0) as usize;
            for _ in 0..rows {
                for c in 0..cols {
                    out.push(match array.elements.get(c).filter(|_| c < len) {
                        Some(value) => cell(value)?,
                        None => Variant::Error(ExcelError::NA),
                    });
                }
            }
        }
        [first, second] => {
            let height = first.len().max(0) as usize;
            let width = second.len().max(0) as usize;
            for r in 0..rows {
                for c in 0..cols {
                    // A single column (or row) is repeated across the
                    // range, as Excel does.
                    let r = if height == 1 { 0 } else { r };
                    let c = if width == 1 { 0 } else { c };
                    out.push(if r < height && c < width {
                        cell(&array.elements[r * width + c])?
                    } else {
                        Variant::Error(ExcelError::NA)
                    });
                }
            }
        }
        [] => return Err("Range.Value: the array has no elements".to_string()),
        _ => return Err("Range.Value: only 1-D and 2-D arrays fit a range".to_string()),
    }
    Ok(out)
}

/// A scalar value as a literal expression, for setters that take an `Expr`.
fn variant_literal_expr(value: &Variant) -> Result<Expr, String> {
    Ok(match value {
        Variant::Integer(value) => Expr::Integer(*value),
        Variant::Float(value) => Expr::Float(*value),
        Variant::Str(value) => Expr::Str(value.clone().into()),
        Variant::Boolean(value) => Expr::Bool(*value),
        other => {
            return Err(format!(
                "expected a scalar value, got {}",
                vba_to_str(other)
            ));
        }
    })
}

/// Every cell of `range` as a one-cell Range, rows first, for `For Each`.
fn range_cell_objects(range: &RangeRef) -> Result<Vec<CollectionValue>, String> {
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

fn validate_cell_coordinates(row: u32, col: u32) -> Result<(), String> {
    if !(1..=MAX_WORKSHEET_ROW).contains(&row) || !(1..=MAX_WORKSHEET_COLUMN).contains(&col) {
        return Err(format!(
            "cell coordinates must be within row 1..={MAX_WORKSHEET_ROW} and column 1..={MAX_WORKSHEET_COLUMN}; got row {row}, column {col}"
        ));
    }
    Ok(())
}

/// The button a headless `MsgBox(prompt, buttons)` returns: the dialog's
/// default button (`vbDefaultButton2`/`3` pick the second/third).
fn msgbox_default_answer(buttons: i64) -> i64 {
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

/// A multi-cell `Range.Value` as VBA sees it: a 2-D array indexed
/// `(1 To rows, 1 To columns)`, even for a single row or column.
pub(crate) fn range_value_array(rows: u32, cols: u32, values: Vec<Variant>) -> Variant {
    Variant::VbaArray(Box::new(VbaArray {
        bounds: vec![
            ArrayBound {
                lower: 1,
                upper: rows as i64,
            },
            ArrayBound {
                lower: 1,
                upper: cols as i64,
            },
        ],
        elements: values,
    }))
}

/// Message prefix of the error raised for an unmodeled statement when
/// `Vm::fail_on_unsupported` is set.
pub const UNSUPPORTED_PREFIX: &str = "Unsupported: ";

fn is_blocked_external_effect(reason: &str) -> bool {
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

/// `ExcelError`/`Variant`/`CellContent`/`serial_to_display` and the range
/// address helpers below are physically defined in `elixcee-types` (Phase
/// 2A) — re-exported here so every existing `vm::X` / `crate::vm::X`
/// reference across the codebase keeps resolving unchanged.
pub use crate::types::{
    ArrayBound, ArrayShape, CellContent, ExcelError, MAX_ARRAY_ELEMENTS, SpillRect, Text, ThinVec,
    Variant, VbaArray, parse_cell_addr, parse_range_addr, serial_to_display,
};

/// A whole-row / whole-column address: `"2:4"`/`"$2:$4"` -> `(Row, 2, 3)`,
/// `"B:D"`/`"$B:$D"` -> `(Column, 2, 3)`, and a bare column `"C"` -> `(Column, 3, 1)`
/// (the form `Columns("C")` takes). A bare number is NOT accepted here (`Range("2")`
/// isn't a valid address); `None` for anything else, including a reversed span.
/// Excel's grid limit on `axis`: 1,048,576 rows or 16,384 columns (`XFD`).
fn axis_limit(axis: Axis) -> u32 {
    match axis {
        Axis::Row => formula::StructuralEdit::MAX_ROW,
        Axis::Column => formula::StructuralEdit::MAX_COL,
    }
}

fn parse_whole_line_spec(addr: &str) -> Option<(Axis, u32, u32)> {
    fn line(part: &str) -> Option<(Axis, u32)> {
        let p = part.trim().trim_start_matches('$');
        if p.is_empty() {
            return None;
        }
        if p.bytes().all(|b| b.is_ascii_digit()) {
            let n: u32 = p.parse().ok()?;
            return (1..=1_048_576).contains(&n).then_some((Axis::Row, n));
        }
        if p.len() <= 3 && p.bytes().all(|b| b.is_ascii_alphabetic()) {
            let n = p.bytes().fold(0u32, |acc, b| {
                acc * 26 + (b.to_ascii_uppercase() - b'A' + 1) as u32
            });
            return (n <= 16_384).then_some((Axis::Column, n));
        }
        None
    }
    let (a, b) = match addr.split_once(':') {
        Some((a, b)) => (line(a)?, line(b)?),
        None => {
            let one = line(addr)?;
            if one.0 != Axis::Column {
                return None;
            }
            (one, one)
        }
    };
    if a.0 != b.0 || b.1 < a.1 {
        return None;
    }
    Some((a.0, a.1, b.1 - a.1 + 1))
}

/// The map behind [`Vm::variables`]. Its hasher is randomly seeded and much
/// cheaper than the standard one, as every variable access hashes its name.
pub type VariableMap = HashMap<String, Variant, foldhash::fast::RandomState>;

/// A workbook and the VBA runtime that works on it.
/// Its fields and the runtime's methods are reached through `Deref`.
#[derive(Clone)]
#[repr(transparent)]
pub struct Vm(Engine<ExcelState>);

impl std::ops::Deref for Vm {
    type Target = Engine<ExcelState>;

    fn deref(&self) -> &Self::Target {
        &self.0
    }
}

impl std::ops::DerefMut for Vm {
    fn deref_mut(&mut self) -> &mut Self::Target {
        &mut self.0
    }
}

impl Vm {
    /// The `Vm` around an engine, for the calls the runtime makes back into it.
    fn wrap(engine: &mut Engine<ExcelState>) -> &mut Vm {
        // SAFETY: `Vm` is `repr(transparent)` over `Engine<ExcelState>`, and
        // the result borrows `engine` for the same lifetime.
        #[allow(unsafe_code)]
        unsafe {
            &mut *(engine as *mut Engine<ExcelState> as *mut Vm)
        }
    }

    fn wrap_ref(engine: &Engine<ExcelState>) -> &Vm {
        // SAFETY: as in `wrap`.
        #[allow(unsafe_code)]
        unsafe {
            &*(engine as *const Engine<ExcelState> as *const Vm)
        }
    }
}

#[doc(hidden)]
pub use state::ExcelState;

/// The VBA runtime and its public settings. `X` is the workbook behind it;
/// use it through [`Vm`].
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
    vba: VbaState,
    /// State of the spreadsheet model (see `state.rs`).
    pub(crate) xl: X,
}

/// `true` iff `name` is a recognized built-in VBA function or
/// `WorksheetFunction.*` method (via the `wsf_` prefix). Used by the
/// `check` subcommand to consult the *real* dispatch table instead of a
/// hand-maintained mirror that would drift as functions are added — a
/// throwaway `Vm` + zero-arg probe call is cheap and has no second source
/// of truth to go stale.
pub fn is_known_builtin_function(name: &str) -> bool {
    let mut vm = Vm::new();
    match vm.eval_vba_func(name, &[]) {
        Ok(_) => true,
        Err(msg) => {
            !msg.starts_with("Unknown VBA function: '") && !msg.ends_with("is not implemented")
        }
    }
}

/// The exact error `eval_vba_func` produces for a zero-arg call to `name`,
/// or `None` if it's actually a known, working builtin. Same zero-arg-probe
/// technique as `is_known_builtin_function` (safe here for the same reason:
/// every "not known" arm — the generic fallback and `eval_wsf`'s own
/// catch-all — matches purely on `name`, never on the argument list, so the
/// probed message is identical to what a real call with any other argument
/// count would produce).
///
/// Used by `check::compile_check_errors` so its pre-flight rejection of an
/// unresolvable `Expr::FuncCall` reports the same wording running it would
/// have produced, instead of inventing separate text that could drift from
/// a dispatch arm's own message.
pub fn builtin_call_error(name: &str) -> Option<String> {
    let mut vm = Vm::new();
    vm.eval_vba_func(name, &[]).err()
}

impl Vm {
    pub fn new() -> Self {
        Vm(Engine {
            active_sheet: "sheet1".into(),
            variables: HashMap::default(),
            calc_mode: CalculationMode::Automatic,
            enable_events: true,
            error_on_msgbox: false,
            print_msgbox: false,
            debug_assert_policy: DebugAssertPolicy::Ignore,
            exit_flag: None,
            named_ranges: HashMap::new(),
            deadline: None,
            max_instructions: Some(DEFAULT_MAX_VBA_INSTRUCTIONS),
            max_call_depth: Some(DEFAULT_MAX_VBA_CALL_DEPTH),
            max_string_bytes: Some(DEFAULT_MAX_VBA_STRING_BYTES),
            max_array_elements: Some(DEFAULT_MAX_VBA_ARRAY_ELEMENTS),
            max_retained_bytes: Some(DEFAULT_MAX_VBA_RETAINED_BYTES),
            max_cells: Some(DEFAULT_MAX_VBA_CELLS),
            reject_blocked_external_effects: true,
            fail_on_unsupported: false,
            input_box_responses: VecDeque::new(),
            input_box_handler: None,
            strict_resolution: false,
            vba: VbaState::new(),
            xl: ExcelState::new(),
        })
    }

    /// Return an independent copy of this VM for isolated batch execution.
    ///
    /// The copy includes workbook data and VBA runtime state, but subsequent
    /// mutations of either VM do not affect the other. External execution
    /// deadlines are copied as-is so callers should set a fresh deadline when
    /// scheduling the fork for later execution.
    pub fn fork(&self) -> Self {
        self.clone()
    }
}

impl<X: Backend> Engine<X> {
    /// Resolve a UDT using the active procedure's module scope first. A
    /// qualified name is already unambiguous; a bare name falls back to the
    /// legacy flat namespace for hand-built/single-module programs.
    fn resolve_type_fields(&self, type_name: &str) -> Option<Vec<(String, String)>> {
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
    fn record_error(&mut self, msg: &str) {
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
    fn check_deadline(&mut self) -> Result<(), String> {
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
    pub(crate) fn cancellation_requested(&self) -> bool {
        self.cancellation_flag()
            .is_some_and(|flag| flag.load(Ordering::Relaxed))
    }

    /// Borrow the host-owned cancellation flag for hot writer paths. Keeping
    /// the optional flag itself avoids re-reading the VM field at every XML
    /// write while preserving the no-cancellation default.
    pub(crate) fn cancellation_flag(&self) -> Option<&std::sync::atomic::AtomicBool> {
        self.vba.cancellation.as_deref()
    }

    fn charge_instruction(&mut self) -> Result<(), String> {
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

    fn check_call_depth(&self) -> Result<(), String> {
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
    pub(crate) fn charge_retained(&mut self, value: &Variant) -> Result<(), String> {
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
    fn check_string_len(&self, bytes: usize) -> Result<(), String> {
        match self.max_string_bytes {
            Some(limit) if bytes > limit => Err(format!(
                "BUDGET: VBA string size limit exceeded ({bytes} bytes; maximum is {limit})"
            )),
            _ => Ok(()),
        }
    }

    /// Refuses to read a range into an array past the element limit.
    fn check_array_area(&self, rows: u32, cols: u32) -> Result<(), String> {
        let cells = u64::from(rows) * u64::from(cols);
        match self.max_array_elements {
            Some(limit) if cells > limit as u64 => Err(format!(
                "BUDGET: VBA array element limit exceeded ({cells}; maximum is {limit})"
            )),
            _ => Ok(()),
        }
    }

    pub(crate) fn check_variant_budget(&self, value: &Variant) -> Result<(), String> {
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

    fn check_variable_budget(&self) -> Result<(), String> {
        for value in self.variables.values() {
            self.check_variant_budget(value)?;
        }
        Ok(())
    }
}
impl Default for Vm {
    fn default() -> Self {
        Self::new()
    }
}

// ── Helpers ───────────────────────────────────────────────────────────────────

// ── Range address helpers ─────────────────────────────────────────────────────
// col_letters_to_num_vm/parse_cell_addr/parse_range_addr moved to
// elixcee-types (Phase 2A); re-exported near the top of this file.

#[cfg(test)]
mod limit_tests;
#[cfg(test)]
mod tests;

/// Approximate heap bytes of a value.
pub(crate) fn retained_size(value: &Variant) -> u64 {
    let slot = std::mem::size_of::<Variant>() as u64;
    match value {
        Variant::Str(s) => s.len() as u64,
        Variant::Array(values) => values.iter().map(|v| slot + retained_size(v)).sum(),
        Variant::VbaArray(array) => array.elements.iter().map(|v| slot + retained_size(v)).sum(),
        Variant::Record(fields) => fields.values().map(|v| slot + retained_size(v)).sum(),
        _ => 0,
    }
}
