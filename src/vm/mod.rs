use crate::CellMap;

use crate::a1::column_letters;

use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet, VecDeque};

use std::sync::atomic::{AtomicU64, Ordering};

use std::sync::{Arc, Mutex};

use crate::check;

use crate::formula;

use crate::parser::ast::{
    Axis, CollectionTarget, Expr, NAV_MEMBERS, ObjectExpr, ObjectTarget, OptionCompare, ParamMode,
    Program, PropertyKind, SourceSpan, Stmt, WithMember, XlDir, XlEndProp,
};

use crate::parser::{self};

mod backend;
// The runtime from `elixcee-vba`: its public types keep their paths here.
pub use elixcee_vba::vm::*;

mod borders;

pub mod doc_props;

mod filters;

pub(crate) mod formatting;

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

pub use range_sort::SortKey;

mod worksheet_function;

use crate::reader::{
    self, AutoFilterDef, DataValidationRule, DataValidationSpec, DateGroupItem,
    ExternalLinksPolicy, FilterColumn, FilterCriteria, SheetCell, TableColumn, TableDef,
    TableEditOp, WorkbookSheet,
};

pub use workbooks::HostSheet;

pub(crate) use workbooks::{HostWorkbook, WorkbookScope};

mod cell_edit;

mod chart_api;

mod events;

mod excel_eval;

mod excel_hooks;

mod excel_objects;

mod exec_range;

mod exec_sheet;

mod helpers;

mod history;

/// Experimental: drive a host application's objects from VBA.
#[cfg(feature = "host")]
pub mod host {
    pub use elixcee_vba::vm::{HostError, HostEvent, HostEventOutcome, HostValue, VbaHost};
}

mod model;

mod object_eval;

mod recalc;

mod sheet_api;

mod sheet_data;

mod sheet_management;

mod spill;

mod structural_edit;

mod workbook_load;

pub(crate) use helpers::reads_only_its_references;

pub use helpers::*;

pub use model::*;

use spill::*;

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

const MAX_AUTOMATIC_WORKSHEET_CHANGES: usize = 64;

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

fn validate_cell_coordinates(row: u32, col: u32) -> Result<(), String> {
    if !(1..=MAX_WORKSHEET_ROW).contains(&row) || !(1..=MAX_WORKSHEET_COLUMN).contains(&col) {
        return Err(format!(
            "cell coordinates must be within row 1..={MAX_WORKSHEET_ROW} and column 1..={MAX_WORKSHEET_COLUMN}; got row {row}, column {col}"
        ));
    }
    Ok(())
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

/// `true` iff `name` is a recognized built-in VBA function or
/// `WorksheetFunction.*` method (via the `wsf_` prefix). Used by the
/// `check` subcommand to consult the *real* dispatch table instead of a
/// hand-maintained mirror that would drift as functions are added — a
/// throwaway `Vm` + zero-arg probe call is cheap and has no second source
/// of truth to go stale.
pub fn is_known_builtin_function(name: &str) -> bool {
    // Evaluated by the runtime itself, not by the function table.
    if matches!(name, "__typeof" | "callbyname") {
        return true;
    }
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

#[cfg(test)]
mod host_io_tests;
