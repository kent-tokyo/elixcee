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
mod chart_api;
mod class_members;
mod class_objects;
mod eval_expr;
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

use binding::*;
pub use vba_values::*;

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

#[derive(Clone)]
pub struct Vm {
    /// Per-sheet cell storage. Key is sheet name (lowercase for lookup).
    sheets: HashMap<String, CellMap>,
    /// Lowercased sheet names in the order they entered this `Vm` — source
    /// file order for a loaded workbook (`populate_from_sheets`), append
    /// order for anything created afterward (`ensure_sheet`, the single
    /// choke point behind every sheet-introducing call site: `Sheets.Add`,
    /// `Sheets("New").Cells(...) = ...` auto-vivification, `With
    /// Sheets("New")`). Kept in sync with `sheets`' key set by
    /// `ensure_sheet` (push on first insert) and `Stmt::SheetsDelete`
    /// (remove on delete); `populate_from_sheets` clears both together.
    /// `rename_sheet` swaps a slot's value in place (position preserved);
    /// `move_sheet` removes and re-inserts a slot at a new position (the
    /// only primitive that actually reorders an existing sheet).
    ///
    /// This is deliberately a *second* source of sheet order, kept apart
    /// from `sheet_names()` (which still sorts alphabetically) — real order
    /// exists so `save_xlsx_impl` can write sheets back in their original
    /// tab order (0.10.0 "Lossless Worksheet Preservation": found via a
    /// synthetic "Zebra"/"Alpha" fixture that round-tripped as "Alpha"/
    /// "Zebra"). `Sheets(i)`/`Worksheets(i)` and `For Each ws In
    /// Worksheets` use this order too, as Excel does; `sheet_names()` stays
    /// alphabetical.
    pub(crate) sheet_order: Vec<String>,
    /// The settings of the last `Range.Find`, reused by `FindNext` /
    /// `FindPrevious` as in Excel.
    last_find: Option<FindSettings>,
    /// Currently active sheet name (lowercase).
    pub active_sheet: String,
    /// Excel worksheet `sheetPr@codeName` values, keyed by the lowercase
    /// display name. These names are VBA module identities and may differ
    /// from the visible tab name; they are used only for deterministic
    /// Worksheet_Change owner selection.
    sheet_code_names: HashMap<String, String>,
    /// Whether `sheet_code_names` reflects the loaded workbook yet.
    sheet_code_names_loaded: bool,
    pub variables: HashMap<String, Variant>,
    currency_locals: HashSet<String>,
    /// Immutable module-level constants, keyed by `(module scope, name)`.
    /// They stay separate from `variables` so VBA cannot accidentally assign
    /// through the ordinary mutable-variable path.
    module_constants: HashMap<(Option<String>, String), Variant>,
    /// Mutable standard-module variables, keyed by module scope and name.
    /// Unlike procedure locals, these values survive calls and are not exposed
    /// through the public local-variable map.
    module_variables: HashMap<(Option<String>, String), Variant>,
    /// Object references declared at standard-module scope, kept separately
    /// from procedure-local object bindings so `Set` state survives calls.
    module_object_variables: HashMap<(Option<String>, String), ObjectRef>,
    module_object_types: HashMap<(Option<String>, String), String>,
    /// Module scope of the currently executing standard/class procedure.
    /// Bare UDT names resolve against this module before the compatibility
    /// fallback to the flat type namespace.
    current_module_scope: Option<String>,
    pub calc_mode: CalculationMode,
    formula_locale: formula::FormulaLocale,
    /// Whether explicit event dispatch is enabled. This mirrors
    /// `Application.EnableEvents`; events are never inferred from ordinary
    /// cell writes, so callers must opt into `run_event` explicitly.
    pub enable_events: bool,
    pub error_on_msgbox: bool,
    pub print_msgbox: bool,
    pub debug_assert_policy: DebugAssertPolicy,
    /// Every MsgBox message shown during the current `run_sub` call, in
    /// order — populated regardless of `print_msgbox`, so callers (e.g. the
    /// `--json` CLI path) can surface them without relying on stdout
    /// printing. Cleared at the start of each `run_sub`; use
    /// `take_messages()` to read (and drain) it. Private so external callers
    /// can't mutate it directly.
    msgbox_log: Vec<String>,
    /// `Debug.Print` records, kept separate from MsgBox and stdout.
    debug_output: Vec<String>,
    /// Unmodeled statements reached during the current run, one entry per
    /// (span, reason). Cleared at the start of each run.
    skipped: Vec<SkippedStatement>,
    /// Skipped statements past `MAX_SKIPPED_STATEMENTS` distinct entries.
    skipped_overflow: u64,
    /// Workbooks the host made available to `Workbooks.Open` (see
    /// `vm/workbooks.rs`).
    pub(crate) host_workbooks: Vec<HostWorkbook>,
    /// ThisWorkbook's active sheet while a host workbook is active.
    this_active_sheet: Option<String>,
    debug_output_bytes: usize,
    debug_output_truncated: bool,
    /// Opt-in, bounded, redaction-safe execution trace.
    trace_events: Vec<TraceEvent>,
    trace_execution_id: Option<String>,
    trace_source_hash: Option<String>,
    trace_max_events: usize,
    trace_max_bytes: usize,
    trace_bytes: usize,
    trace_truncated: bool,
    /// Span of the statement currently executing (set on every `exec_stmt`
    /// call, at every nesting level) — so a caller can locate where a
    /// runtime error happened via `current_span()` after `run_sub` fails.
    /// `None` until the first statement actually starts executing (e.g. a
    /// "Sub not found" failure happens before this is ever set).
    current_span: Option<SourceSpan>,
    /// Structured category for the most recent uncaught execution failure.
    /// The string returned by `run_sub` remains the human-facing contract;
    /// machine-readable consumers can use this side channel instead.
    last_runtime_failure: Option<RuntimeFailureKind>,
    last_argument_failure: Option<ArgumentFailure>,
    last_error_evidence: Option<ErrorEvidence>,
    /// Non-zero while an explicit event is being dispatched. A nested event
    /// is suppressed rather than recursively re-entering VBA.
    event_dispatch_depth: usize,
    /// Program used for opt-in automatic Worksheet_Change dispatch while
    /// `run_sub_with_events` executes. Kept separate from the ordinary
    /// cached program so `run_sub` remains event-free for compatibility.
    auto_event_program: Option<Program>,
    auto_event_suppression_depth: usize,
    pending_worksheet_changes: VecDeque<Rect>,
    automatic_event_chain_active: bool,
    automatic_event_chain_count: usize,
    pub exit_flag: Option<ExitKind>,
    /// Pending unconditional jump target (`GoTo <label>`).
    pending_goto: Option<String>,
    /// One frame per currently-executing Sub/Function call, innermost last —
    /// pushed/popped around every `call_sub_def`/`call_func_def` invocation
    /// (including the entrypoint's own call, so this is never empty while a
    /// statement is executing). Each frame's own `error_mode` is what makes
    /// `On Error GoTo`/`Resume Next` a per-procedure scope instead of a
    /// single VM-wide flag a callee could see and mistakenly resolve its
    /// label against — see `exec_body`'s doc comment for the bug this
    /// replaced.
    call_stack: Vec<CallFrame>,
    /// Immutable standard-module procedures are shared across calls and VM forks.
    /// The AST remains owned by the VM, but a call only clones an `Arc` handle.
    user_funcs: HashMap<String, Arc<FuncDef>>,
    user_subs: HashMap<String, Arc<SubDef>>,
    /// Exported VBA class modules, kept outside the flat standard-module
    /// procedure namespace.
    class_defs: HashMap<String, ClassDefinition>,
    /// Active receiver stack for nested class method/function calls.
    current_class_instances: Vec<u64>,
    /// Workbook-level named ranges: lowercase name → address string (e.g. "A1:B5").
    pub named_ranges: HashMap<String, String>,
    /// Simple workbook-defined names loaded from `xl/workbook.xml`. Kept
    /// separate from `named_ranges`, which is the VBA runtime table.
    loaded_named_ranges: HashMap<String, String>,
    /// Defined names read from a source with no `xl/workbook.xml` (`.xls`),
    /// which the `.xlsx` writer emits in its place.
    pub(crate) binary_source_defined_names: Vec<reader::XlsxDefinedName>,
    /// Lowercased sheet keys of an `.xls`/`.xlsb` source in load order: the
    /// positions its defined names' `localSheetId` count.
    pub(crate) binary_source_sheet_order: Vec<String>,
    /// Sheet-local named ranges: lowercase sheet key -> lowercase name -> A1 range.
    pub(crate) scoped_named_ranges: HashMap<String, HashMap<String, String>>,
    /// Every sheet-local name of the loaded file, as written:
    /// `(sheet key, name, formula text)`.
    pub(crate) loaded_local_names: Vec<(String, String, String)>,
    /// User-defined types: lowercase type name → vec of (field_name, vba_type).
    type_defs: HashMap<String, Vec<(String, String)>>,
    /// Lazily materialized 32x32 value tiles for repeated large rectangle reads.
    /// Thread-safe interior mutability keeps the established `read_rect(&self, ...)` API
    /// and preserves the `Send + Sync` contract of the Python wrapper.
    cell_tile_cache: Arc<Mutex<CellTileCache>>,
    cell_tile_cache_clock: Arc<AtomicU64>,
    /// Cached 1-based destination row for the Python `append_row` API.
    /// Any general cell mutation invalidates the affected sheet entry; a
    /// successful append immediately advances it, making repeated appends
    /// O(1) after the first used-range scan instead of rescanning every cell.
    next_append_rows: HashMap<String, u32>,
    /// Parsed formula text cached by sheet and coordinate. The source string
    /// is retained beside the AST so direct/native cell-map edits remain
    /// correct: a changed string is reparsed on the next recalculation.
    formula_ast_cache: FormulaAstCache,
    /// Persistent evaluation plan for the active-sheet formula graph. The plan is
    /// rebuilt only when formula structure changes; ordinary value writes use its
    /// reverse dependencies to recalculate the affected closure.
    formula_plan: HashMap<String, FormulaPlan>,
    /// Formula cells whose cached values are invalidated by ordinary cell writes.
    formula_dirty_cells: HashMap<String, HashSet<(u32, u32)>>,
    /// Cross-sheet formula inputs changed since the last workbook recalculation.
    workbook_formula_dirty: HashMap<String, HashSet<(u32, u32)>>,
    /// Direct `cells_mut()` callers can bypass change tracking; force a safe
    /// workbook rebuild after that escape hatch is used.
    workbook_formula_tracking_valid: bool,
    workbook_formula_structure_dirty: bool,
    /// The last workbook recalculation's dependency order, reused while the
    /// formulas, names and sheets stay the same.
    workbook_plan: formula::WorkbookPlanCache,
    /// True after a sheet/name/row/column structural edit whose chart/pivot
    /// references are not yet rewritten by the OOXML writer.
    pub(crate) ooxml_structural_edit_dirty: bool,
    /// True only while structural edits are limited to sheet renames.
    pub(crate) sheet_rename_only: bool,
    /// Explicit chart series edits keyed by chart part and zero-based series index.
    pub(crate) chart_series_edits: HashMap<String, HashMap<usize, ChartSeriesEdit>>,
    /// New charts queued for insertion into existing worksheet drawings.
    pub(crate) chart_creations: Vec<ChartCreation>,
    /// Explicit chart series solid-line color edits keyed by chart part and
    /// zero-based series index. Values are normalized six-digit RGB strings.
    pub(crate) chart_series_line_color_edits: HashMap<String, HashMap<usize, String>>,
    /// Explicit chart series solid-fill color edits keyed by chart part and
    /// zero-based series index. Values are normalized six-digit RGB strings.
    pub(crate) chart_series_fill_color_edits: HashMap<String, HashMap<usize, String>>,
    /// Explicit chart title edits keyed by chart part.
    pub(crate) chart_title_edits: HashMap<String, ChartTitleEdit>,
    /// Explicit chart legend-position edits keyed by chart part.
    pub(crate) chart_legend_position_edits: HashMap<String, ChartLegendPositionEdit>,
    /// Explicit chart-style edits keyed by chart part.
    pub(crate) chart_style_edits: HashMap<String, ChartStyleEdit>,
    /// Explicit chart legend-overlay edits keyed by chart part.
    pub(crate) chart_legend_overlay_edits: HashMap<String, ChartLegendOverlayEdit>,
    /// Explicit chart data-label edits keyed by chart part.
    pub(crate) chart_data_labels_edits: HashMap<String, ChartDataLabelsEdit>,
    /// Explicit chart-axis title edits keyed by chart part and axis index.
    pub(crate) chart_axis_title_edits: HashMap<String, HashMap<usize, String>>,
    /// Explicit Pivot worksheet source edits keyed by cache definition part.
    pub(crate) pivot_source_edits: HashMap<String, PivotWorksheetSourceEdit>,
    /// Explicit drawing anchor edits keyed by drawing part and zero-based
    /// twoCellAnchor index.
    pub(crate) drawing_anchor_edits: HashMap<String, HashMap<usize, DrawingAnchorEdit>>,
    /// Explicit drawing shape-name edits keyed by drawing part and zero-based
    /// twoCellAnchor index.
    pub(crate) drawing_shape_name_edits: HashMap<String, HashMap<usize, String>>,
    /// Explicit drawing shape-description edits keyed by drawing part and
    /// document-order anchor index.
    pub(crate) drawing_shape_description_edits: HashMap<String, HashMap<usize, String>>,
    /// Explicit drawing shape-title edits keyed by drawing part and
    /// document-order anchor index.
    pub(crate) drawing_shape_title_edits: HashMap<String, HashMap<usize, String>>,
    /// Explicit drawing shape text edits keyed by drawing part and
    /// document-order anchor index.
    pub(crate) drawing_shape_text_edits: HashMap<String, HashMap<usize, String>>,
    pub(crate) drawing_shape_text_run_edits: HashMap<String, HashMap<(usize, usize), String>>,
    /// Explicit drawing shape hidden-state edits keyed by drawing part and
    /// document-order anchor index.
    pub(crate) drawing_shape_hidden_edits: HashMap<String, HashMap<usize, bool>>,
    /// Explicit drawing shape rotation edits keyed by drawing part and
    /// document-order anchor index. Values are integer degrees.
    pub(crate) drawing_shape_rotation_edits: HashMap<String, HashMap<usize, i32>>,
    /// Explicit DrawingML horizontal/vertical flip edits keyed by drawing
    /// part and document-order anchor index.
    pub(crate) drawing_shape_flip_edits: HashMap<String, HashMap<usize, DrawingShapeFlipEdit>>,
    /// Explicit DrawingML solid-fill edits keyed by drawing part and
    /// document-order anchor index. Values are normalized ARGB hex strings.
    pub(crate) drawing_shape_fill_edits: HashMap<String, HashMap<usize, String>>,
    /// Explicit DrawingML line-color edits keyed by drawing part and
    /// document-order anchor index. Values are normalized ARGB hex strings.
    pub(crate) drawing_shape_line_edits: HashMap<String, HashMap<usize, String>>,
    /// Explicit DrawingML line-width edits keyed by drawing part and
    /// document-order anchor index. Values are EMU units.
    pub(crate) drawing_shape_line_width_edits: HashMap<String, HashMap<usize, u32>>,
    /// Explicit DrawingML preset-dash edits keyed by drawing part and
    /// document-order anchor index.
    pub(crate) drawing_shape_line_dash_edits: HashMap<String, HashMap<usize, String>>,
    /// Explicit DrawingML preset-geometry edits keyed by drawing part and
    /// document-order anchor index.
    pub(crate) drawing_shape_geometry_edits: HashMap<String, HashMap<usize, String>>,
    /// Dynamic-array spill rectangles keyed by sheet and anchor coordinate.
    /// Included in edit history so undo cannot leave stale spill ownership.
    spill_rects: HashMap<String, HashMap<(u32, u32), SpillRect>>,
    /// Bounded snapshots for explicit cell/formula edits. Other VM state is
    /// deliberately not included: these commands only mutate worksheet data
    /// and formula caches, while VBA execution state is never rewound.
    edit_undo: Vec<EditHistoryEntry>,
    edit_redo: Vec<EditHistoryEntry>,
    edit_transaction: Option<EditTransaction>,
    /// Row/column inserts and deletes since load, in order, as
    /// `(sheet key, axis, edit)`. `save_xlsx_impl` replays them over the
    /// source file's `<definedNames>` text (print areas, print titles, named
    /// ranges), which is re-read raw at every save rather than mirrored into
    /// `Vm` state. Re-keyed by `rename_sheet`.
    pub(crate) defined_name_structural_edits:
        Vec<(String, formula::RefAxis, formula::StructuralEdit)>,
    /// Sheet renames since load, keyed by each renamed sheet's ORIGINAL
    /// lowercased name (as it appears in `<definedName>` text inside the
    /// source file's raw, unmutated `xl/workbook.xml`, re-read fresh at every
    /// save -- `<definedNames>` is never mirrored into `Vm` state, see
    /// `save_xlsx_impl`), valued by that sheet's CURRENT display name. Lets
    /// `save_xlsx_impl` rewrite a `<definedName>`'s stale sheet-qualifier text
    /// in place instead of dropping the whole `<definedNames>` passthrough on
    /// any rename (unlike the old wholesale drop, which still
    /// covers `move_sheet`'s different, position-based staleness). A sheet
    /// renamed more than once in one session collapses to a single entry
    /// mapping its original name straight to its final name -- see
    /// `rename_sheet`'s insertion logic, which detects and updates an
    /// existing entry rather than chaining a second hop.
    pub(crate) sheet_renames_since_load: HashMap<String, String>,
    /// Wall-clock deadline for loop execution (Milestone B5a's `test-workbook`
    /// timeout guard). `None` (the default) means no limit — every existing
    /// caller (run-mode, `check`, `snapshot`, Python bindings) is unaffected.
    pub deadline: Option<std::time::Instant>,
    /// Cooperative cancellation flag shared with a host or CLI watcher.
    /// `None` preserves the zero-overhead default for direct Rust callers.
    cancellation: Option<Arc<std::sync::atomic::AtomicBool>>,
    /// Deterministic execution budget counted across statements and loop
    /// iterations. `None` means unlimited; `Vm::new` uses
    /// `DEFAULT_MAX_VBA_INSTRUCTIONS`, while trusted callers may opt out.
    pub max_instructions: Option<u64>,
    instruction_count: u64,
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
    retained_bytes: u64,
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
    /// Canonical directory `Dir` may list (see `Vm::allow_dir`). `None`, the
    /// default, makes `Dir` a blocked external effect.
    dir_base: Option<std::path::PathBuf>,
    dir_listing: Option<host_io::DirListing>,
    /// The loaded workbook's cell formats, parsed on the first formatting
    /// read (see `formatting.rs`).
    loaded_formats: Option<Arc<formatting::LoadedFormats>>,
    /// Prototype host application (see `host_object.rs`).
    host: Option<host_object::SharedHost>,
    /// Each sheet's selection (`Range.Select`), keyed like `sheets`. A
    /// sheet without one has A1 selected. `ActiveCell` is the top-left cell
    /// of the active sheet's selection.
    selections: HashMap<String, RangeRef>,
    /// Procedures scheduled by `Application.OnTime`: (EarliestTime, order,
    /// name). They run after the entrypoint returns, earliest first, without
    /// waiting for the clock.
    on_time_queue: Vec<(f64, u64, String)>,
    /// Class module names as written (`TypeName` of an instance), keyed by
    /// the lowercase name `class_defs` uses.
    class_display_names: HashMap<String, String>,
    on_time_seq: u64,
    /// Counts outer-loop iterations across `For`/`ForEach`/`DoLoop` so the
    /// deadline is only actually checked (a real `Instant::now()` call)
    /// every 256th iteration, not every one.
    loop_iters: u64,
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
    /// Set immediately before returning an `Err` for a resolution failure
    /// (missing worksheet/workbook, array out of bounds) — a side channel
    /// read by `diagnose` after `run_sub`/`run_sub_multi` fails, same
    /// pattern as `current_span`. Cleared at the start of each `run_sub`.
    last_resolution_failure: Option<ResolutionFailureKind>,
    /// The file name (not full path) of the workbook loaded via
    /// `load_workbook_file`, if any — elixcee only ever has one workbook
    /// loaded at a time, so this is only enough to detect a `Workbooks("x")`
    /// reference that doesn't match it (Milestone B6a), not to model real
    /// multi-workbook switching.
    loaded_workbook_name: Option<String>,
    /// Full path of the file loaded via `load_workbook_file` (or, for the
    /// Python bindings, the module-level `load_workbook()` free function), if
    /// any. Used only by `save_xlsx_impl` (`src/lib.rs`) to re-open the
    /// original ZIP for unknown-part passthrough at save time — internal
    /// plumbing between `vm` and `lib.rs`, not a public API.
    pub(crate) loaded_workbook_path: Option<String>,
    /// Large worksheets of the loaded file without their cells, so saving
    /// does not decompress them again (see `reader::SheetShell`).
    pub(crate) loaded_sheet_shells: reader::SheetShells,
    /// Workbook-level Excel date system detected at load time. This is
    /// exposed for callers and diagnostics; serial conversion remains an
    /// explicit follow-up because it affects formula caches and save output.
    workbook_date1904: bool,
    /// External-link handling selected at workbook load. No policy fetches a URL.
    pub(crate) external_links_policy: ExternalLinksPolicy,
    /// The clipboard populated by `.Copy` and consumed by
    /// `.Paste`/`.PasteSpecial` (Milestone B6b). `None` initially, and
    /// whenever `Application.CutCopyMode` is set to `False`.
    clipboard: Option<ClipboardState>,
    /// Lowercase sheet keys currently `.Protect`ed (Milestone B6c) — same
    /// key space as `sheets`/`active_sheet`/`ensure_sheet`. Empty by
    /// default; blocks any cell-mutating statement on that sheet.
    protected_sheets: HashSet<String>,
    /// Merged cell ranges per sheet (Milestone B6c2), keyed the same way as
    /// `protected_sheets` — lowercase sheet name → its merged ranges as
    /// `((row1,col1),(row2,col2))`, 1-based inclusive. Populated by
    /// `populate_from_sheets` from the reader's `WorkbookSheet::
    /// merged_ranges`; empty for any sheet built purely in-VBA (`Sheets.Add`
    /// has no merge concept). `pub(crate)`: read directly by
    /// `save_xlsx_impl` (`src/lib.rs`, safe round-trip milestone) to
    /// re-emit `<mergeCells>` on save.
    pub(crate) merged_ranges: HashMap<String, Vec<MergeRect>>,
    /// `Worksheet.Sort` / `ListObject.Sort` settings, keyed by sheet key and
    /// table name (empty for the sheet's own Sort object).
    sort_states: HashMap<(String, String), range_sort::SortState>,
    /// Hidden row/column metadata per sheet (Milestone B7b), keyed the same
    /// way as `merged_ranges`/`protected_sheets`. Populated by
    /// `populate_from_sheets` from the reader's `WorkbookSheet::
    /// hidden_rows`/`hidden_columns` (XLSX only — ODS is deferred); empty
    /// for any sheet built purely in-VBA. `pub(crate)`: read directly by
    /// `save_xlsx_impl` (`src/lib.rs`, safe round-trip milestone) to
    /// re-emit `<row hidden="1">`/`<col hidden="1">` on save.
    pub(crate) sheet_visibility: HashMap<String, SheetVisibility>,
    /// Per-sheet, per-cell raw `s="N"` style index (Milestone: safe
    /// round-trip), keyed the same way as `merged_ranges`. Populated by
    /// `populate_from_sheets` from the reader's `WorkbookSheet::
    /// raw_style_indices`; used only by `save_xlsx_impl` (`src/lib.rs`) to
    /// re-emit each surviving cell's original style index unchanged. Never
    /// mutated by `set_number_format` directly -- see `pending_number_formats`
    /// below for why the effective index a cell saves with can differ from
    /// what's stored here without this map itself ever changing.
    pub(crate) cell_style_indices: HashMap<String, HashMap<(u32, u32), u32>>,
    /// Per-sheet, per-cell resolved number-format code string (GitHub #4), keyed the
    /// same way as `merged_ranges`/`cell_style_indices`. Populated by
    /// `populate_from_sheets` from the reader's `WorkbookSheet::cell_number_formats`;
    /// read by `get_cell_number_format` (below) so a Python caller can tell a date-
    /// formatted cell's serial number apart from a plain number without a second,
    /// format-aware Excel library. Empty for any sheet built purely in-VBA or loaded
    /// from `.ods`. `set_number_format` (0.15.0-A) updates this immediately (so a
    /// read right after a write sees the new value without needing a save/reload
    /// round trip) -- but does NOT resolve or touch a `numFmtId`/`cellXf` at call
    /// time, see `pending_number_formats` below for where that actually happens.
    pub(crate) cell_number_formats: HashMap<String, HashMap<(u32, u32), String>>,
    /// Cells with a `set_number_format` edit since load, not yet resolved into a real
    /// `cellXf`/`numFmt` record -- keyed exactly like `cell_number_formats` (same
    /// per-cell shape), but sparse: only cells actually touched by `set_number_format`,
    /// not every cell with a known format. Resolution is deliberately deferred to save
    /// time (`resolve_pending_number_formats`, `src/lib.rs`), the first point the
    /// starting `xl/styles.xml` document (a loaded file's raw bytes, or `XLSX_STYLES`
    /// for a from-scratch `Vm()`) is actually available -- `Vm` itself never holds
    /// those bytes, so there is nothing to resolve against any earlier. Resolving at
    /// save time from this log plus the untouched `cell_style_indices`/starting
    /// document, rather than mutating a growing style table on every `set_number_format`
    /// call, also makes repeated saves naturally idempotent: nothing here is consumed
    /// or cleared by a save, so calling `save_workbook()` twice in a row reproduces the
    /// exact same resolution both times.
    pub(crate) pending_number_formats: HashMap<String, HashMap<(u32, u32), String>>,
    /// Cells with a `set_style` edit since load (0.15.0-B), not yet resolved into real
    /// `font`/`fill`/`border`/`cellXf` records -- same deferred-to-save-time shape and
    /// reasoning as `pending_number_formats` (see that field's own doc comment; the
    /// starting `xl/styles.xml` document only exists at save time, so there's nothing to
    /// resolve against any earlier). Unlike `pending_number_formats`, a `StyleAttrEdit`
    /// is itself a partial request (each of its six fields independently `Option`) --
    /// `set_style_on_sheet` MERGES a new call's fields onto whatever's already pending
    /// for that cell rather than overwriting the whole entry, so `set_style(font=...)`
    /// followed later by `set_style(fill=...)` on the same cell before one save both
    /// take effect. Resolved by `resolve_pending_style_attrs` (`src/lib.rs`), chained
    /// AFTER `resolve_pending_number_formats` at save time -- see that function's own
    /// doc comment for why an independent second pass would silently drop whichever of
    /// the two features ran first on a cell touched by both.
    pub(crate) pending_style_attrs: HashMap<String, HashMap<(u32, u32), StyleAttrEdit>>,
    /// Cells with a `copy_style` request since load (0.15.0-C1): destination cell
    /// coordinate -> source cell coordinate, both on `key`. Deferred and chained LAST at
    /// save time (`resolve_pending_style_copies`, `src/lib.rs`) -- AFTER both
    /// `pending_number_formats` and `pending_style_attrs` resolve -- so a `copy_style`
    /// call automatically picks up whatever the source cell resolves to from either of
    /// those two features, without needing to understand which one (if any) produced it.
    /// Pure index aliasing: the destination is pointed at exactly the same style index
    /// the source resolves to, no new `<xf>`/font/fill/border record is ever minted for
    /// this. Because it resolves last, it takes precedence over a `set_style`/
    /// `set_number_format` edit on the SAME destination cell issued before the matching
    /// `copy_style` call -- a deliberate, documented fixed-pass-order rule (like the
    /// number-format/style-attrs chain itself), not true call-order tracking.
    pub(crate) pending_style_copies: StyleCopyMap,
    /// Rows with a `set_row_style` edit since load (0.15.0-C2), not yet resolved --
    /// keyed by sheet then 1-based row index, same deferred-to-save-time shape as
    /// `pending_style_attrs` (reuses the exact same `StyleAttrEdit`/merge machinery,
    /// just stored against a row instead of a cell). Chained into the SAME styles.xml
    /// resolve pass as `pending_style_attrs` (`resolve_pending_row_column_styles`,
    /// `src/lib.rs`) rather than an independent one, for the same silent-drop-risk
    /// reason `pending_style_attrs`'s own doc comment explains.
    pub(crate) pending_row_styles: HashMap<String, HashMap<u32, StyleAttrEdit>>,
    /// Column-axis mirror of `pending_row_styles` -- see that field's own doc comment.
    pub(crate) pending_column_styles: HashMap<String, HashMap<u32, StyleAttrEdit>>,
    /// Per-sheet whole-tab visibility (P2), keyed the same way as `merged_ranges`.
    /// Populated by `populate_from_sheets` from the reader's `WorkbookSheet::
    /// sheet_state`; sparse like `merged_ranges`/`sheet_visibility` -- only sheets
    /// with a non-`Visible` state get an entry, an absent key means `Visible`
    /// (`sheet_state()` returns that default rather than an error). Read-only this
    /// round: no writer support yet (no real fixture has a hidden/veryHidden sheet
    /// to validate the writer shape against -- see docs/openpyxl-gap-audit.md), so
    /// `save_xlsx_impl` does not yet re-emit `state="..."` and a loaded file's
    /// hidden sheet currently reverts to visible on save regardless of this map;
    /// disclosed in ROADMAP.md rather than silently left unmentioned.
    pub(crate) sheet_states: HashMap<String, SheetState>,
    /// Per-sheet, per-row explicit height in points (P2), keyed the same way as
    /// `merged_ranges`. Populated by `populate_from_sheets` from the reader's
    /// `WorkbookSheet::row_heights`; sparse -- only rows with an explicit
    /// `customHeight="1"` height get an entry. No Python write API yet
    /// (`set_row_height` needs a real fixture with genuine custom-height data to
    /// validate that from-scratch writer shape against, which this repo doesn't
    /// have) -- but an already-loaded value now survives a save (writer fix,
    /// see `ROADMAP.md`'s known gaps item 26) and shifts on a row-axis
    /// structural edit (0.14.0-B Tier 2, `shift_row_heights_for_structural_edit`).
    /// Deliberately NOT touched by `move_range_on_sheet` -- a row height belongs
    /// to the row itself, not to the cell content that moves through it, same
    /// reasoning as `sheet_visibility`.
    pub(crate) row_heights: HashMap<String, HashMap<u32, f64>>,
    /// Per-sheet column width ranges in "characters" (P2), 1-based inclusive
    /// `(min, max, width)`, keyed the same way as `merged_ranges`/`row_heights`.
    /// Populated by `populate_from_sheets` from the reader's
    /// `WorkbookSheet::column_widths`. Same write-API/preservation/transform
    /// status as `row_heights` above, on the column axis instead
    /// (`shift_column_widths_for_structural_edit`).
    pub(crate) column_widths: HashMap<String, Vec<(u32, u32, f64)>>,
    /// Per-sheet freeze-pane override set by `set_freeze_panes_on_sheet`, keyed
    /// the same way as `row_heights`. `Some((row, col))` freezes everything above
    /// `row` and left of `col` (the pane's top-left cell); `None` unfreezes. A
    /// sheet with no entry keeps its source `<sheetViews>` unchanged on save.
    pub(crate) freeze_panes: HashMap<String, Option<(u32, u32)>>,
    /// Per-sheet hyperlinks created or removed by `set_hyperlink_on_sheet`,
    /// keyed by 1-based `(row, col)`. `None` removes the cell's link. On save a
    /// touched cell drops every source `<hyperlink>` whose range contains it.
    pub(crate) hyperlink_edits: HashMap<String, HashMap<(u32, u32), Option<HyperlinkSpec>>>,
    /// Per-sheet notes loaded from the source, keyed by 1-based `(row, col)`.
    /// Read-only view for `comment_on_sheet`; the source XML is what's saved.
    pub(crate) source_comments: HashMap<String, HashMap<(u32, u32), CommentSpec>>,
    /// Per-sheet notes created (`Some`) or removed (`None`) by
    /// `set_comment_on_sheet`. On save an edited sheet's comments part is
    /// rewritten with untouched source notes kept verbatim.
    pub(crate) comment_edits: HashMap<String, HashMap<(u32, u32), Option<CommentSpec>>>,
    /// Per-sheet conditional-format rules created by
    /// `add_conditional_format_on_sheet`, written after the source's own
    /// `<conditionalFormatting>` blocks (which stay byte for byte).
    pub(crate) new_conditional_formats: HashMap<String, Vec<ConditionalFormatRule>>,
    /// `ws.PageSetup.X = v`: sheet key -> property -> value (see page_setup.rs).
    pub(crate) page_setups: HashMap<String, BTreeMap<String, Variant>>,
    /// Defined names a macro added (`Names.Add`, `Range.Name = ...`).
    pub(crate) added_names: Vec<page_setup::AddedName>,
    /// Defined names removed through `remove_defined_name` (only `name` and
    /// `local_sheet` are used); the writer drops the source's matching name.
    pub(crate) removed_names: Vec<page_setup::AddedName>,
    /// File-level sheet protection set through the host API: sheet key ->
    /// `Some(spec)` protect / `None` unprotect. Absent keeps the source's own.
    pub(crate) sheet_protections: HashMap<String, Option<protection::SheetProtectionSpec>>,
    /// Workbook protection set through the host API (`None` = keep the
    /// source's own, `Some(None)` = remove it).
    pub(crate) workbook_protection: Option<Option<protection::WorkbookProtectionSpec>>,
    /// Row/column outline levels by sheet key (see `outline.rs`). A key is
    /// present once the levels are authoritative; absent means "whatever the
    /// loaded sheet's XML has", which the writer reads at save.
    pub(crate) outlines: HashMap<String, outline::SheetOutline>,
    /// Core document properties set through the API (`None` removes one);
    /// the writer regenerates `docProps/core.xml` when this is non-empty.
    pub(crate) document_property_edits: BTreeMap<String, Option<String>>,
    /// `<sheetView>` attributes set through the API, by sheet key.
    pub(crate) sheet_view_edits: HashMap<String, BTreeMap<String, String>>,
    /// Manual page breaks by sheet key, once read or edited (absent keeps
    /// the source's `<rowBreaks>` / `<colBreaks>` as they are).
    pub(crate) page_breaks: HashMap<String, sheet_view::PageBreaks>,
    /// Loaded or API-set rich text by sheet key and
    /// 1-based `(row, col)`; see `rich_text.rs`.
    pub(crate) rich_text_cells: HashMap<String, HashMap<(u32, u32), rich_text::RichTextCell>>,
    /// `ws.Tab.Color = v`: sheet key -> ARGB (`None` = no colour).
    pub(crate) tab_colors: HashMap<String, Option<String>>,
    /// Per-sheet pictures added by `add_image_on_sheet`, written on save into
    /// the sheet's drawing (created when the sheet has none).
    pub(crate) new_images: HashMap<String, Vec<ImageSpec>>,
    /// Charts added by sheet; `drawing_part` is unused, `from_row`/`from_col`
    /// is the top-left anchor cell.
    pub(crate) new_charts: HashMap<String, Vec<ChartCreation>>,
    /// Sheets whose source `<conditionalFormatting>` blocks are dropped on save
    /// (`clear_conditional_formats_on_sheet`).
    pub(crate) conditional_formats_cleared: HashSet<String>,
    /// Per-sheet, per-row default style index (0.15.0-C2), keyed the same way as
    /// `row_heights`. Populated by `populate_from_sheets` from the reader's
    /// `WorkbookSheet::row_styles`. Write API: `set_row_style` (deferred via
    /// `pending_row_styles`, resolved at save time same as `set_style`). Shifts on a
    /// row-axis structural edit (`shift_row_styles_for_structural_edit`), same as
    /// `row_heights`; deliberately NOT touched by `move_range_on_sheet`, same
    /// reasoning as `row_heights`/`sheet_visibility` -- a row's default style belongs
    /// to the row, not to cell content moving through it.
    pub(crate) row_styles: HashMap<String, HashMap<u32, u32>>,
    /// Column-axis mirror of `row_styles` -- see that field's own doc comment.
    /// Write API: `set_column_style`. Shifts via
    /// `shift_column_styles_for_structural_edit`, same as `column_widths`.
    pub(crate) column_styles: HashMap<String, Vec<(u32, u32, u32)>>,
    /// Per-sheet tables (0.16.0-A1), keyed the same way as `merged_ranges`. Populated
    /// by `populate_from_sheets` from the reader's `WorkbookSheet::tables`. Read-only:
    /// there's no create/edit/delete API yet (0.16.0-A2/A3, separate future phases) --
    /// an unmodified table's real bytes keep surviving via the existing generic
    /// passthrough regardless of whether this field is populated (see
    /// `internal_docs/tables-0.16.0-a-design.md` Finding 2). Shifts on any structural
    /// edit (`shift_tables_for_structural_edit`) on BOTH axes, like `merged_ranges` --
    /// a table's `ref` is a 2D rect, not a row- or column-only dimension. Deliberately
    /// NOT touched by `move_range_on_sheet`: table-range-tracking through a cell move
    /// is real future work (0.16.0-A2/A3's own scope), not implicitly covered here.
    pub(crate) tables: HashMap<String, Vec<TableDef>>,
    /// Per-sheet data-validation rules (0.16.0-C), keyed the same way as `merged_ranges`.
    /// Populated by `populate_from_sheets` from the reader's
    /// `WorkbookSheet::data_validations`, then mutated directly by
    /// `add_data_validation_on_sheet`/`remove_data_validation_on_sheet` -- unlike the
    /// style engine's interned `<cellXfs>`/`<fonts>`/`<fills>`/`<borders>` tables, each
    /// `<dataValidation>` is its own independent record (no sharing, no dedup needed), so
    /// an edit mutates this map directly rather than going through a `pending_*`/
    /// `resolve_pending_*` deferred-resolution pass. `DataValidationRule::raw_span` is
    /// the write-time source of truth (preserves unknown attributes/extension GUIDs like
    /// `xr:uid` byte-for-byte for anything this struct doesn't model); the parsed fields
    /// exist for the read API and for locating/shifting `sqref` on a structural edit.
    /// Rule evaluation (does a given cell value satisfy the rule) is out of scope --
    /// persist-only, matching openpyxl's own non-evaluating behavior, the bar this whole
    /// milestone (`0.16.0`) is held to. Shifts on any structural edit
    /// (`shift_data_validations_for_structural_edit`) on BOTH axes, like `merged_ranges`/
    /// `tables` -- a `sqref` area is a 2D rect, not a row- or column-only dimension.
    pub(crate) data_validations: HashMap<String, Vec<DataValidationRule>>,
    /// Read-only conditional-format coverage used by Range.SpecialCells.
    pub(crate) conditional_format_ranges: HashMap<String, Vec<Vec<MergeRect>>>,
    /// Read-only legacy comment/note anchors used by Range.SpecialCells.
    pub(crate) comment_cells: HashMap<String, HashSet<(u32, u32)>>,
    /// Sheets whose `data_validations` have been touched (add/remove/a real
    /// structural-edit shift, or a copy landing on a sheet with no original XML of its
    /// own to fall back to) since load -- gates whether `build_xlsx_sheet` regenerates
    /// `<dataValidations>` from current `Vm` state or passes the ORIGINAL fragment
    /// through byte-identical (same "only reserialize what's actually pending"
    /// discipline as `pending_number_formats`/`pending_style_attrs`, applied per-sheet
    /// since `<dataValidations>` lives in the worksheet's own XML, not a shared
    /// workbook-wide part like `styles.xml`). Never cleared once set, matching
    /// `sheet_renames_since_load`'s own for-the-rest-of-this-`Vm`'s-life convention.
    pub(crate) data_validations_touched: HashSet<String>,
    /// Standalone (worksheet-level) autofilter, keyed by sheet, at most one entry per
    /// sheet (0.16.0-B) -- populated by `populate_from_sheets` from the reader's
    /// `WorkbookSheet::autofilter`, then mutated by `add_autofilter_on_sheet`/
    /// `set_filter_column_on_sheet`/`clear_filter_column_on_sheet`/
    /// `remove_autofilter_on_sheet`. Same "mutate directly, no `pending_*` deferred
    /// resolution" reasoning as `data_validations` -- an `<autoFilter>` is its own
    /// independent record, never interned/shared. Shifts on any structural edit
    /// (`shift_autofilters_for_structural_edit`) on both axes for `ref_range` (a 2D
    /// rect, like `merged_ranges`/`tables`); a column-axis edit also renumbers each
    /// `FilterColumn::col_offset` (relative to `ref_range`'s own left edge).
    pub(crate) autofilters: HashMap<String, AutoFilterDef>,
    /// Sheets whose `autofilters` entry has been touched (add/remove/set/clear-filter-
    /// column, a real structural-edit shift, or a copy landing with no original XML of
    /// its own) since load -- gates `build_xlsx_sheet`'s `<autoFilter>` emission exactly
    /// like `data_validations_touched` gates `<dataValidations>`. Never cleared once set.
    pub(crate) autofilters_touched: HashSet<String>,
    /// Ranges filtered in place by `Range.AdvancedFilter`, per sheet (the
    /// list including its header row), until `ShowAllData`.
    pub(crate) advanced_filters: HashMap<String, MergeRect>,
    /// Sheets edited since their formulas were last calculated. In automatic
    /// calculation a macro's next cell read recalculates them first, so it
    /// sees what Excel would (`refresh_formulas_for_read`).
    recalc_pending: HashSet<String>,
    /// Whether any cell may hold a formula: set when a run starts and when a
    /// formula is written, so macros on formula-free workbooks never pay for
    /// recalculation on reads.
    formula_cells_present: bool,
    /// Per-sheet origin facts (0.10.0-A), keyed the same way as `merged_ranges`.
    /// Populated unconditionally by `populate_from_sheets` for every sheet that came from
    /// a real `WorkbookSheet` (unlike `merged_ranges`/`sheet_visibility`/
    /// `cell_style_indices`, which only get an entry when there's non-empty data to
    /// store) — an all-`None` `WorksheetOrigin` is itself meaningful here (e.g. an `.ods`
    /// source has no `sheetId` concept at all, distinct from "never loaded"). A sheet
    /// with no entry at all was created purely in-VBA and has no source-file identity to
    /// preserve. `pub(crate)`: read directly by `save_xlsx_impl` (`src/lib.rs`) to
    /// preserve a sheet's original `sheetId` on save instead of renumbering it — see
    /// `WorksheetOrigin`'s own doc comment above.
    pub(crate) worksheet_origins: HashMap<String, WorksheetOrigin>,
    /// `Set`-assigned object variables (Milestone B7c) — lowercase name →
    /// `ObjectRef`, a namespace deliberately separate from `Vm::variables`
    /// (`Variant`s), matching VBA's own distinction between plain `=` and
    /// `Set`. Because the *cells themselves* live in `Vm::sheets` (keyed by
    /// coordinates, not by variable), storing the same `RangeRef` — sheet +
    /// area coordinates, nothing else — in two variables already gives
    /// real `Set` reference semantics for free: a write through one
    /// variable is a write to the shared cell store, immediately visible
    /// through the other. No `Rc<RefCell<_>>` indirection needed.
    object_variables: HashMap<String, ObjectRef>,
    /// Declared object type for each object variable. This preserves the
    /// static receiver type needed for VBA interface dispatch.
    object_variable_types: HashMap<String, String>,
    /// Built-in VBA Collection storage, keyed by stable VM-local identity.
    /// Object variables hold only the identity, so aliases observe the same
    /// Add/Remove operations. `Vm::clone` deep-clones this map, preserving
    /// the public fork-isolation contract.
    collections: HashMap<u64, VbaCollection>,
    next_collection_id: u64,
    dictionaries: HashMap<u64, VbaDictionary>,
    next_dictionary_id: u64,
    class_instances: HashMap<u64, ClassInstance>,
    next_class_instance_id: u64,
    object_arrays: HashMap<String, ObjectArray>,
    /// Local-variable frames of the procedures that are suspended while a
    /// callee runs, outermost first. VBA locals are procedure-scoped: each
    /// call starts with empty `variables`/`object_variables`/
    /// `object_variable_types`/`object_arrays` maps, and the caller's maps
    /// are parked here until the callee returns. The entry procedure of a
    /// run executes in the top-level maps, so its locals stay readable
    /// through the public `variables` field afterwards.
    suspended_frames: Vec<LocalFrame>,
    /// `Public` standard-module variables by lowercase name, mapped to the
    /// module scope that declared them (first declaration wins). They are
    /// visible from every module, as in VBA, after the caller's own module.
    public_module_variable_scopes: HashMap<String, Option<String>>,
    terminating_classes: HashSet<u64>,
    gc_running: bool,
    /// Pending object-graph mutations are collected in bounded batches.
    gc_pending_mutations: u16,
    deferred_gc_error: Option<String>,
    /// Temporary GC roots held while a Collection For Each snapshot is
    /// executing. The loop body may clear the source variable, but object
    /// entries scheduled for later iterations must remain live.
    collection_iteration_roots: Vec<u64>,
    /// Runtime `With` stack — the already-evaluated target of each active
    /// `With` block, innermost last. Pushed on block entry, popped on exit
    /// (including on `Exit Sub`/`Exit For` and on a runtime error, so it
    /// can't leak into whatever runs next), which is what makes nesting
    /// restore the outer target exactly. Every bare `.member` statement or
    /// expression resolves against `last()`, wherever in the AST it sits.
    with_stack: Vec<WithValue>,
    /// Names of Optional parameters omitted in each active call frame.
    /// This is deliberately separate from `Variant::Empty`: `IsMissing` is
    /// about call-site omission, not the current value of a variable.
    missing_parameter_frames: Vec<HashSet<String>>,
    /// Active scalar ByRef aliases. Each map is one procedure frame and maps
    /// its local parameter name to the caller's lvalue. The interpreter keeps
    /// the existing variable map for compatibility, then synchronizes these
    /// aliases at statement boundaries so `Call Add(x, x)` observes the same
    /// storage rather than two copied values.
    byref_aliases: Vec<HashMap<String, String>>,
    /// Active object ByRef aliases. Object identity is stored separately in
    /// `object_variables`, so object references do not share the scalar
    /// Variant alias map.
    object_byref_aliases: Vec<HashMap<String, String>>,
    /// Persistent values for procedure-local `Static` declarations.
    static_variables: HashMap<(String, String), Variant>,
    /// Static names registered by the currently executing procedure frames.
    active_static_names: Vec<Vec<String>>,
    /// Real VBA `Err.Number` — the runtime error number of the most recent
    /// failure caught by `On Error Resume Next`/`On Error GoTo <label>`, or
    /// set directly by `Err.Raise`. 0 means no error since the start of
    /// this `run_sub` call or the last `Err.Clear`. See
    /// `classify_vba_error_number` for which numbers are a confirmed match
    /// against Microsoft's own long-stable, publicly documented VBA
    /// runtime error constants versus a disclosed default (1004) for
    /// conditions elixcee itself raises that don't map to one of those.
    err_number: i64,
    /// Real VBA `Err.Description`, paired with `err_number`.
    err_description: String,
    /// Real VBA `Err.Source` — "" unless the most recent error was raised
    /// via `Err.Raise` with an explicit Source argument. This project
    /// doesn't model a VBA project/class name, so an internally-raised
    /// runtime error (division by zero, subscript out of range, ...) never
    /// sets this to anything but "".
    err_source: String,
    /// Real VBA `Err.HelpFile` — "" unless set by `Err.Raise`.
    err_help_file: String,
    /// Real VBA `Err.HelpContext` — 0 unless set by `Err.Raise`.
    err_help_context: i64,
    /// Set by `Err.Raise` immediately before it returns its `Err(String)`,
    /// so the next `On Error Resume Next`/`On Error GoTo` catch site uses
    /// the number/description/source/help-file/help-context the user
    /// actually raised instead of running that message text back through
    /// `classify_vba_error_number` (which would misclassify it as a
    /// generic 1004, since a raised description is arbitrary user text,
    /// not one of elixcee's own known message strings). Taken (cleared) by
    /// the first catch site that consumes it.
    pending_raised_error: Option<RaisedError>,
    /// The current module's `Option Base` value (real VBA: 0 or 1),
    /// default 0. Set from `Program::option_base` at the start of
    /// `run_sub`/`run_sub_multi` — see `eval_array_bounds`. `run_sub_multi`
    /// takes the first module that sets one rather than modeling true
    /// per-module `Option Base` scoping (this codebase's execution model
    /// is already a single flat `Vm` across all loaded modules).
    option_base: i64,
    /// Active module's string comparison mode. `Legacy` keeps the historical
    /// case-insensitive behavior for programs without a declaration.
    option_compare: OptionCompare,
    /// Per-module comparison modes used by multi-module procedure calls.
    option_compare_by_module: HashMap<String, OptionCompare>,
}

impl Vm {
    /// Resolve a UDT using the active procedure's module scope first. A
    /// qualified name is already unambiguous; a bare name falls back to the
    /// legacy flat namespace for hand-built/single-module programs.
    fn resolve_type_fields(&self, type_name: &str) -> Option<Vec<(String, String)>> {
        if type_name.contains('.') {
            return self.type_defs.get(type_name).cloned();
        }
        if let Some(module) = self.current_module_scope.as_deref()
            && let Some(fields) =
                self.type_defs
                    .get(&format!("{}.{}", module.to_lowercase(), type_name))
        {
            return Some(fields.clone());
        }
        self.type_defs.get(type_name).cloned()
    }

    pub fn new() -> Self {
        let mut sheets = HashMap::new();
        sheets.insert("sheet1".into(), CellMap::new());
        Vm {
            sheets,
            sheet_order: vec!["sheet1".into()],
            last_find: None,
            active_sheet: "sheet1".into(),
            sheet_code_names: HashMap::new(),
            sheet_code_names_loaded: false,
            variables: HashMap::new(),
            currency_locals: HashSet::new(),
            module_constants: HashMap::new(),
            module_variables: HashMap::new(),
            module_object_variables: HashMap::new(),
            module_object_types: HashMap::new(),
            current_module_scope: None,
            calc_mode: CalculationMode::Automatic,
            formula_locale: formula::FormulaLocale::default(),
            enable_events: true,
            error_on_msgbox: false,
            print_msgbox: false,
            debug_assert_policy: DebugAssertPolicy::Ignore,
            msgbox_log: Vec::new(),
            max_retained_bytes: Some(DEFAULT_MAX_VBA_RETAINED_BYTES),
            retained_bytes: 0,
            skipped: Vec::new(),
            skipped_overflow: 0,
            host_workbooks: Vec::new(),
            this_active_sheet: None,
            debug_output: Vec::new(),
            debug_output_bytes: 0,
            debug_output_truncated: false,
            trace_events: Vec::new(),
            trace_execution_id: None,
            trace_source_hash: None,
            trace_max_events: DEFAULT_MAX_TRACE_EVENTS,
            trace_max_bytes: DEFAULT_MAX_TRACE_BYTES,
            trace_bytes: 0,
            trace_truncated: false,
            current_span: None,
            last_runtime_failure: None,
            last_argument_failure: None,
            last_error_evidence: None,
            event_dispatch_depth: 0,
            auto_event_program: None,
            auto_event_suppression_depth: 0,
            pending_worksheet_changes: VecDeque::new(),
            automatic_event_chain_active: false,
            automatic_event_chain_count: 0,
            exit_flag: None,
            pending_goto: None,
            call_stack: Vec::new(),
            user_funcs: HashMap::new(),
            user_subs: HashMap::new(),
            class_defs: HashMap::new(),
            current_class_instances: Vec::new(),
            named_ranges: HashMap::new(),
            loaded_named_ranges: HashMap::new(),
            binary_source_defined_names: Vec::new(),
            binary_source_sheet_order: Vec::new(),
            scoped_named_ranges: HashMap::new(),
            loaded_local_names: Vec::new(),
            type_defs: HashMap::new(),
            cell_tile_cache: Arc::new(Mutex::new(HashMap::new())),
            cell_tile_cache_clock: Arc::new(AtomicU64::new(0)),
            next_append_rows: HashMap::new(),
            formula_ast_cache: HashMap::new(),
            formula_plan: HashMap::new(),
            formula_dirty_cells: HashMap::new(),
            workbook_formula_dirty: HashMap::new(),
            workbook_formula_tracking_valid: false,
            workbook_formula_structure_dirty: true,
            workbook_plan: Default::default(),
            ooxml_structural_edit_dirty: false,
            sheet_rename_only: false,
            chart_series_edits: HashMap::new(),
            chart_creations: Vec::new(),
            chart_series_line_color_edits: HashMap::new(),
            chart_series_fill_color_edits: HashMap::new(),
            chart_title_edits: HashMap::new(),
            chart_legend_position_edits: HashMap::new(),
            chart_style_edits: HashMap::new(),
            chart_legend_overlay_edits: HashMap::new(),
            chart_data_labels_edits: HashMap::new(),
            chart_axis_title_edits: HashMap::new(),
            pivot_source_edits: HashMap::new(),
            drawing_anchor_edits: HashMap::new(),
            drawing_shape_name_edits: HashMap::new(),
            drawing_shape_description_edits: HashMap::new(),
            drawing_shape_title_edits: HashMap::new(),
            drawing_shape_text_edits: HashMap::new(),
            drawing_shape_text_run_edits: HashMap::new(),
            drawing_shape_hidden_edits: HashMap::new(),
            drawing_shape_rotation_edits: HashMap::new(),
            drawing_shape_flip_edits: HashMap::new(),
            drawing_shape_fill_edits: HashMap::new(),
            drawing_shape_line_edits: HashMap::new(),
            drawing_shape_line_width_edits: HashMap::new(),
            drawing_shape_line_dash_edits: HashMap::new(),
            drawing_shape_geometry_edits: HashMap::new(),
            spill_rects: HashMap::new(),
            edit_undo: Vec::new(),
            edit_redo: Vec::new(),
            edit_transaction: None,
            defined_name_structural_edits: Vec::new(),
            sheet_renames_since_load: HashMap::new(),
            deadline: None,
            cancellation: None,
            max_instructions: Some(DEFAULT_MAX_VBA_INSTRUCTIONS),
            instruction_count: 0,
            max_call_depth: Some(DEFAULT_MAX_VBA_CALL_DEPTH),
            max_string_bytes: Some(DEFAULT_MAX_VBA_STRING_BYTES),
            max_array_elements: Some(DEFAULT_MAX_VBA_ARRAY_ELEMENTS),
            max_cells: Some(DEFAULT_MAX_VBA_CELLS),
            reject_blocked_external_effects: true,
            fail_on_unsupported: false,
            input_box_responses: VecDeque::new(),
            input_box_handler: None,
            dir_base: None,
            dir_listing: None,
            loaded_formats: None,
            host: None,
            selections: HashMap::new(),
            on_time_queue: Vec::new(),
            class_display_names: HashMap::new(),
            on_time_seq: 0,
            loop_iters: 0,
            strict_resolution: false,
            last_resolution_failure: None,
            loaded_workbook_name: None,
            loaded_workbook_path: None,
            loaded_sheet_shells: reader::SheetShells::new(),
            workbook_date1904: false,
            external_links_policy: ExternalLinksPolicy::Preserve,
            clipboard: None,
            protected_sheets: HashSet::new(),
            merged_ranges: HashMap::new(),
            sort_states: HashMap::new(),
            sheet_visibility: HashMap::new(),
            cell_style_indices: HashMap::new(),
            cell_number_formats: HashMap::new(),
            pending_number_formats: HashMap::new(),
            pending_style_attrs: HashMap::new(),
            pending_style_copies: HashMap::new(),
            pending_row_styles: HashMap::new(),
            pending_column_styles: HashMap::new(),
            sheet_states: HashMap::new(),
            row_heights: HashMap::new(),
            column_widths: HashMap::new(),
            freeze_panes: HashMap::new(),
            hyperlink_edits: HashMap::new(),
            source_comments: HashMap::new(),
            comment_edits: HashMap::new(),
            new_conditional_formats: HashMap::new(),
            page_setups: HashMap::new(),
            added_names: Vec::new(),
            removed_names: Vec::new(),
            sheet_protections: HashMap::new(),
            outlines: HashMap::new(),
            document_property_edits: BTreeMap::new(),
            sheet_view_edits: HashMap::new(),
            page_breaks: HashMap::new(),
            rich_text_cells: HashMap::new(),
            workbook_protection: None,
            tab_colors: HashMap::new(),
            new_images: HashMap::new(),
            new_charts: HashMap::new(),
            conditional_formats_cleared: HashSet::new(),
            row_styles: HashMap::new(),
            column_styles: HashMap::new(),
            tables: HashMap::new(),
            data_validations: HashMap::new(),
            conditional_format_ranges: HashMap::new(),
            comment_cells: HashMap::new(),
            data_validations_touched: HashSet::new(),
            autofilters: HashMap::new(),
            autofilters_touched: HashSet::new(),
            advanced_filters: HashMap::new(),
            recalc_pending: HashSet::new(),
            formula_cells_present: false,
            worksheet_origins: HashMap::new(),
            object_variables: HashMap::new(),
            object_variable_types: HashMap::new(),
            collections: HashMap::new(),
            next_collection_id: 1,
            dictionaries: HashMap::new(),
            next_dictionary_id: 1,
            class_instances: HashMap::new(),
            next_class_instance_id: 1,
            object_arrays: HashMap::new(),
            suspended_frames: Vec::new(),
            public_module_variable_scopes: HashMap::new(),
            terminating_classes: HashSet::new(),
            gc_running: false,
            gc_pending_mutations: 0,
            deferred_gc_error: None,
            collection_iteration_roots: Vec::new(),
            with_stack: Vec::new(),
            missing_parameter_frames: Vec::new(),
            byref_aliases: Vec::new(),
            object_byref_aliases: Vec::new(),
            static_variables: HashMap::new(),
            active_static_names: Vec::new(),
            err_number: 0,
            err_description: String::new(),
            err_source: String::new(),
            err_help_file: String::new(),
            err_help_context: 0,
            pending_raised_error: None,
            option_base: 0,
            option_compare: OptionCompare::Legacy,
            option_compare_by_module: HashMap::new(),
        }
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
        match self.pending_raised_error.take() {
            Some(r) => {
                self.err_number = r.number;
                self.err_description = r.description;
                self.err_source = r.source;
                self.err_help_file = r.help_file;
                self.err_help_context = r.help_context;
            }
            None => {
                let (number, description) = classify_vba_error_number(msg);
                self.err_number = number;
                self.err_description = description;
                self.err_source.clear();
                self.err_help_file.clear();
                self.err_help_context = 0;
            }
        }
    }

    /// Drains the resolution-failure evidence set by the most recent failed
    /// `run_sub`/`run_sub_multi` call, if the failure was a classified
    /// resolution failure (missing worksheet/workbook, array out of
    /// bounds) rather than some other runtime error. `None` either if the
    /// run succeeded or if it failed for an unrelated reason.
    pub fn take_resolution_failure(&mut self) -> Option<ResolutionFailureKind> {
        self.last_resolution_failure.take()
    }

    /// Checked once per outer-loop iteration by `For`/`ForEach`/`DoLoop` —
    /// not a per-statement check, so it doesn't touch the interpreter's hot
    /// path outside loop constructs. Only actually calls `Instant::now()`
    /// every 256th iteration (cheap counter increment otherwise), so a
    /// single slow iteration can overshoot the deadline by at most ~256
    /// iterations' worth of time, not indefinitely.
    fn check_deadline(&mut self) -> Result<(), String> {
        self.charge_instruction()?;
        self.loop_iters = self.loop_iters.wrapping_add(1);
        if self.loop_iters.is_multiple_of(256) {
            if self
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
        self.cancellation = cancellation;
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
        self.cancellation.as_deref()
    }

    fn charge_instruction(&mut self) -> Result<(), String> {
        self.instruction_count = self.instruction_count.saturating_add(1);
        if let Some(limit) = self.max_instructions
            && self.instruction_count > limit
        {
            return Err(format!(
                "BUDGET: VBA instruction limit exceeded ({}; maximum is {})",
                self.instruction_count, limit
            ));
        }
        Ok(())
    }

    fn check_call_depth(&self) -> Result<(), String> {
        if let Some(limit) = self.max_call_depth
            && self.call_stack.len() >= limit
        {
            return Err(format!(
                "BUDGET: VBA call depth limit exceeded ({}; maximum is {})",
                self.call_stack.len() + 1,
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
        self.retained_bytes = self.retained_bytes.saturating_add(bytes);
        match self.max_retained_bytes {
            Some(limit) if self.retained_bytes > limit => Err(format!(
                "BUDGET: VBA stored data limit exceeded ({} bytes; maximum is {limit})",
                self.retained_bytes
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

    /// Refuses a write to more cells than the workbook may hold, before the
    /// cell-by-cell loop starts.
    fn check_area_cells(&self, area: Rect) -> Result<(), String> {
        let cells = u64::from(area.rows()) * u64::from(area.cols());
        match self.max_cells {
            Some(limit) if cells > limit as u64 => Err(format!(
                "BUDGET: VBA cell limit exceeded ({cells} cells in one range; maximum is {limit})"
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

    pub(crate) fn check_cell_budget(&self) -> Result<(), String> {
        if let Some(limit) = self.max_cells {
            let count: usize = self.sheets.values().map(CellMap::len).sum();
            if count > limit {
                return Err(format!(
                    "BUDGET: VBA cell count limit exceeded ({}; maximum is {})",
                    count, limit
                ));
            }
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
