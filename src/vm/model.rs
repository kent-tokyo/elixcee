//! Public and internal types used by the VM.

use super::*;

/// A procedure's own `On Error` state — real VBA scopes this per Sub/
/// Function, not globally, which is exactly what `Vm::call_stack` models by
/// giving each `CallFrame` its own `ErrorMode`. Consumed (reset to
/// `Disabled`) the moment a `GoTo` handler actually fires, matching real
/// VBA: a second failure while already inside the handler (without the
/// handler itself running a fresh `On Error`) propagates to the caller
/// instead of re-entering the same handler.
#[derive(Debug, Clone, PartialEq)]
pub(super) enum ErrorMode {
    Disabled,
    ResumeNext,
    GoTo(String),
}

/// One entry in `Vm::call_stack` — the currently-executing procedure's name
/// (for future diagnostics; not yet surfaced anywhere, so genuinely unread —
/// confirmed by removing the `allow` and rebuilding, which reintroduces the
/// dead-code warning) and its own `ErrorMode`.
#[derive(Debug, Clone)]
pub(super) struct CallFrame {
    #[allow(dead_code)]
    pub(super) procedure_name: String,
    pub(super) error_mode: ErrorMode,
}

/// The full set of values `Err.Raise` supplies — real VBA's own five
/// `Err` properties, minus `Number`/`Description`'s own doc (see
/// `Vm::err_number`) since those two aren't new here.
#[derive(Debug, Clone)]
pub(super) struct RaisedError {
    pub(super) number: i64,
    pub(super) description: String,
    pub(super) source: String,
    pub(super) help_file: String,
    pub(super) help_context: i64,
}

/// Evidence for a resolution failure (Milestone B6a's `diagnose`
/// subcommand) — the requested key, what was actually available, and (for
/// name lookups) the closest match by edit distance, if any.
#[derive(Debug, Clone, PartialEq)]
pub struct ResolutionEvidence {
    pub expression: String,
    pub requested: String,
    pub available: Vec<String>,
    pub suggested: Option<String>,
}

/// Why a VBA "Subscript out of range" (Error 9)-shaped operation failed,
/// classified with evidence instead of only a formatted message string.
/// Set on `Vm::last_resolution_failure` immediately before the matching
/// `Err(String)` is returned — a side channel, same pattern as
/// `current_span`/`take_messages()` — so `diagnose` (or any caller) can
/// read structured detail after `run_sub`/`run_sub_multi` fails, while
/// every other caller that only wants the plain string is unaffected.
#[derive(Debug, Clone, PartialEq)]
pub enum ResolutionFailureKind {
    WorksheetNotFound(ResolutionEvidence),
    WorkbookNotFound(ResolutionEvidence),
    ArrayIndexOutOfBounds {
        name: String,
        index: i64,
        lower: i64,
        upper: i64,
    },
    /// A `.Paste`/`.PasteSpecial` destination's shape doesn't match what
    /// was copied (Milestone B6b) — `dest_row1`/`dest_col1` are the
    /// destination's 1-based anchor cell, used to render a "resize to..."
    /// suggestion. `copy_span` is the *Copy* statement's span (the Paste
    /// statement's own span is already `Vm::current_span()` by the time
    /// this fires), so a diagnosis can point at both statements.
    PasteShapeMismatch {
        source_addr: String,
        source_rows: u32,
        source_cols: u32,
        dest_addr: String,
        dest_rows: u32,
        dest_cols: u32,
        dest_row1: u32,
        dest_col1: u32,
        transpose: bool,
        copy_span: Option<SourceSpan>,
    },
    /// A `.Paste`/`.PasteSpecial` was attempted with nothing copied — either
    /// no prior `.Copy` ran, or `Application.CutCopyMode` was cleared since
    /// (Milestone B6b).
    PasteWithoutCopy {
        dest_addr: String,
    },
    /// A cell-mutating statement targeted a sheet that's been `.Protect`ed
    /// (Milestone B6c) — real Excel blocks any write/clear/insert/sort/
    /// paste/delete on a protected sheet, unconditionally.
    SheetProtected {
        sheet: String,
    },
    /// A `.Paste`/`.PasteSpecial` anchor cell is a covered (non-top-left)
    /// cell of an existing merged range on the destination sheet
    /// (Milestone B6c2) — real Excel refuses to paste directly into one.
    /// `merged_range` is the raw rect (not pre-formatted), matching
    /// `PasteShapeMismatch`'s `dest_row1`/`dest_col1` convention of leaving
    /// address formatting to `diagnose.rs`'s own `col_to_letters`.
    PasteIntoNonAnchorMergedCell {
        dest_addr: String,
        dest_sheet: String,
        merged_range: MergeRect,
        copy_span: Option<SourceSpan>,
    },
    /// A `.Paste`/`.PasteSpecial` destination range only partially
    /// overlaps one or more merged ranges on the destination sheet
    /// (Milestone B6c2) — pasting would split an existing merge.
    PastePartialMergedRange {
        dest_addr: String,
        dest_sheet: String,
        conflicts: Vec<MergeRect>,
        copy_span: Option<SourceSpan>,
    },
    /// The copied range and the paste destination have matching row/column
    /// counts (Milestone B6b's shape check passed) but differ in which
    /// relative cells are merged (Milestone B6c2) — e.g. the destination
    /// has a merged row where the source has none.
    PasteMergeLayoutMismatch {
        source_addr: String,
        source_sheet: String,
        dest_addr: String,
        dest_sheet: String,
        conflicts: Vec<MergeRect>,
        copy_span: Option<SourceSpan>,
    },
    /// A multi-area source (`Range("A1:A3,C1:C3")`, `Areas.Count > 1`) was
    /// pasted into a single-area destination (Milestone B7a) — real Excel
    /// can't determine a unique area-to-area correspondence. This is the
    /// foundation milestone's completion-condition scenario. Raw `Rect`s,
    /// not pre-formatted addresses — same precedent as
    /// `PasteIntoNonAnchorMergedCell`'s `MergeRect`; `diagnose.rs` formats
    /// them (via its existing private `rect_addr`) at JSON-serialization
    /// time.
    MultiAreaToSingleAreaPaste {
        source_areas: Vec<Rect>,
        /// Always exactly 1 element — kept as a `Vec` for field-shape
        /// symmetry with the other 3 multi-area kinds below.
        destination_areas: Vec<Rect>,
    },
    /// Both source and destination are multi-area, but their `Areas.Count`
    /// differ (Milestone B7a).
    MultiAreaCountMismatch {
        source_areas: Vec<Rect>,
        destination_areas: Vec<Rect>,
    },
    /// Both source and destination are multi-area with matching
    /// `Areas.Count`, but at least one area pair (by position) differs in
    /// rows/columns (Milestone B7a). Reports the first mismatching pair;
    /// `area_index` is 1-based, matching VBA's own `Areas(1)`-style
    /// indexing.
    MultiAreaShapeMismatch {
        area_index: usize,
        source_area: Rect,
        destination_area: Rect,
    },
    /// A multi-area paste shape that isn't diagnosed as structurally
    /// *wrong* but also still isn't executed: a single-area source into a
    /// multi-area destination, or (as of Milestone B7c item 5) the
    /// opposite, a multi-area source into a single-area destination. Real
    /// Excel would complete either of these; elixcee only executes the one
    /// shape both sides are multi-area with matching `Areas.Count` and
    /// matching per-area shapes (see `do_paste`'s B7c comment) — this
    /// variant reports the remaining limitation plainly rather than
    /// silently doing nothing or misreporting a mismatch that isn't there.
    MultiAreaPasteUnsupported {
        source_areas: Vec<Rect>,
        destination_areas: Vec<Rect>,
    },
}

/// Stable category for a runtime failure produced while executing VBA. The
/// plain `String` returned by `run_sub` remains the compatibility surface, but
/// callers that need machine-readable diagnostics can consume this side
/// channel without re-parsing presentation text.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum RuntimeFailureKind {
    UndefinedVariable,
    UndefinedSubOrFunction,
    SheetNotFound,
    MsgBoxBlocked,
    ObjectVariableNotSet,
    SecurityBlockedExternalEffect,
    /// A statement the runtime does not model was reached while
    /// `Vm::fail_on_unsupported` was set.
    UnsupportedConstruct,
    Generic,
}

/// One kind of statement the runtime reached but does not model, so it did
/// nothing. Recorded on every run (see `Vm::skipped_statements`) so a host
/// can tell a complete result from one that silently lost an effect.
#[derive(Debug, Clone, PartialEq)]
pub struct SkippedStatement {
    /// Why the statement had no effect, as `elixcee check` reports it (I1002).
    pub reason: String,
    /// Where the statement is, when known.
    pub span: Option<SourceSpan>,
    /// How many times it was reached during the run.
    pub count: u64,
}

/// Distinct skipped statements kept per run; later ones only bump
/// `Vm::skipped_overflow`.
pub const MAX_SKIPPED_STATEMENTS: usize = 1000;

/// Headless policy for a failed `Debug.Assert`. GUI/VBE break behavior is not
/// available in this runtime, so the host must choose whether assertions are
/// ignored for compatibility or surfaced as a runtime failure.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum DebugAssertPolicy {
    #[default]
    Ignore,
    Error,
}

/// Structured evidence for a user-defined procedure argument failure.
/// `position` is one-based, matching VBA diagnostics; zero means the failure
/// was about the call as a whole (for example an unknown named argument).
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ArgumentFailure {
    pub procedure: String,
    pub parameter: Option<String>,
    pub position: usize,
    pub message: String,
}

/// Structured `Err` state captured when a VBA run fails. This is separate
/// from the human-facing error string and mirrors the fields available to
/// `Err.Number`, `Err.Description`, and related expressions.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ErrorEvidence {
    pub number: i64,
    pub description: String,
    pub source: String,
    pub help_file: String,
    pub help_context: i64,
}

/// One redaction-safe event from an explicitly enabled execution trace.
/// Values are intentionally absent so workbook contents are not exported.
#[derive(Debug, Clone, PartialEq)]
pub struct TraceEvent {
    pub sequence: u64,
    pub execution_id: String,
    pub source_hash: String,
    pub kind: String,
    pub procedure: Option<String>,
    pub span: Option<SourceSpan>,
    pub detail: String,
}

pub(super) const DEFAULT_MAX_TRACE_BYTES: usize = 256 * 1024;
pub(super) const BYREF_ARRAY_PREFIX: &str = "__elixcee_byref_array__";
pub(super) const BYREF_RECORD_PREFIX: &str = "__elixcee_byref_record__";
pub(super) const BYREF_RECORD_ARRAY_PREFIX: &str = "__elixcee_byref_record_array__";
pub(super) const BYREF_PROPERTY_PREFIX: &str = "__elixcee_byref_property__";

#[derive(Debug, Clone, Copy)]
pub(super) enum ByRefArrayOwner<'a> {
    Local(&'a str),
    Module(Option<&'a str>, &'a str),
}

impl RuntimeFailureKind {
    pub(super) fn from_message(message: &str) -> Self {
        if message.starts_with("Undefined variable: '") {
            return Self::UndefinedVariable;
        }
        if message.starts_with("Sub/Function '")
            || message.starts_with("Unknown VBA function: '")
            || (message.starts_with("Sub '") && message.ends_with("' not found"))
        {
            return Self::UndefinedSubOrFunction;
        }
        if message.starts_with("Sheet '") && message.ends_with("' not found") {
            return Self::SheetNotFound;
        }
        if message.starts_with("MsgBox: ") {
            return Self::MsgBoxBlocked;
        }
        if message == OBJECT_NOT_SET {
            return Self::ObjectVariableNotSet;
        }
        if message.starts_with("SECURITY: blocked external VBA effect:") {
            return Self::SecurityBlockedExternalEffect;
        }
        if message.starts_with(UNSUPPORTED_PREFIX) {
            return Self::UnsupportedConstruct;
        }
        Self::Generic
    }
}

#[derive(Debug, Default, Clone, Copy, PartialEq, Eq)]
pub(super) enum PasteContent {
    #[default]
    All,
    Values,
    Formulas,
    Formats,
    ColumnWidths,
    FormulasAndNumberFormats,
    ValuesAndNumberFormats,
}

#[derive(Debug, Default, Clone, Copy, PartialEq, Eq)]
pub(super) enum PasteOperation {
    #[default]
    None,
    Add,
    Subtract,
    Multiply,
    Divide,
}

#[derive(Debug, Default, Clone, Copy)]
pub(super) struct PasteOptions {
    pub(super) content: PasteContent,
    pub(super) operation: PasteOperation,
    pub(super) skip_blanks: bool,
    pub(super) transpose: bool,
}

#[derive(Debug, Default, Clone)]
pub(super) struct CopiedCell {
    pub(super) formula: Option<(u32, u32, String)>,
    pub(super) style_index: Option<u32>,
    pub(super) number_format: Option<String>,
    pub(super) pending_number_format: Option<String>,
    pub(super) style_attributes: Option<StyleAttrEdit>,
    pub(super) rich: Option<rich_text::RichTextCell>,
    pub(super) array_formula: bool,
    pub(super) opaque_error: bool,
}

pub(super) type CopiedCells = HashMap<(u32, u32), CopiedCell>;

/// The VM's clipboard state, populated by `.Copy` and consumed by
/// `.Paste`/`.PasteSpecial` (Milestone B6b). Values are snapshotted at copy
/// time (`cells`), not re-read from the source range at paste time — this
/// matches real Excel's copy-then-mutate-then-paste semantics now that Copy
/// and Paste can be separate statements.
#[derive(Debug, Clone)]
pub(super) struct ClipboardState {
    pub(super) source_addr: String,
    /// The sheet `.Copy` ran against (Milestone B6c2) — `.Copy` always
    /// targets `self.active_sheet`, but nothing captured that name before
    /// this was needed to look up the source sheet's merged ranges.
    pub(super) src_sheet: String,
    pub(super) rows: u32,
    pub(super) cols: u32,
    pub(super) cells: Vec<Vec<Variant>>, // [row][col], 0-based offsets from the source's top-left
    pub(super) span: SourceSpan,
    /// Full area geometry of what was copied (Milestone B7a) — `rows`/
    /// `cols` above are only the *first* area's dimensions, kept so the
    /// existing `areas.len() == 1` fast path (every pre-B7a macro) is
    /// byte-identical to before. `cells` is only ever populated when
    /// `areas.len() == 1`: a multi-area paste is diagnose-only in v1 (see
    /// `do_paste`) and never reads per-area cell values, so none are
    /// snapshotted for `areas.len() > 1`.
    pub(super) areas: Vec<Rect>,
    /// Every area's own cell snapshot, `[area_index][row][col]`, parallel
    /// to `areas` (Milestone B7c item 5) — unlike `cells` (first-area-only,
    /// and only when `areas.len() == 1`, an existing-test invariant left
    /// untouched), this is always fully populated, feeding the one
    /// multi-area Paste shape that's now actually executed (matching
    /// `Areas.Count`s, matching per-area shapes) rather than only
    /// diagnosed — see `do_paste`.
    pub(super) area_cells: Vec<Vec<Vec<Variant>>>,
    /// Formula and style metadata keyed by offset within each copied area.
    pub(super) metadata: Vec<CopiedCells>,
    pub(super) column_widths: Vec<Option<f64>>,
}

#[derive(Debug, Clone, PartialEq)]
pub enum CalculationMode {
    Automatic,
    Manual,
}

/// Signals emitted by Exit For / Exit Do / Exit Sub / Exit Function.
#[derive(Debug, Clone, PartialEq)]
pub enum ExitKind {
    For,
    Do,
    Sub,
    Function,
    Resume { next: bool, label: Option<String> },
}

/// A 1-based inclusive `((row1,col1),(row2,col2))` rect (Milestone B6c2) —
/// a private per-module alias, not a shared type, matching this codebase's
/// existing per-module `col_to_letters` duplication convention rather than
/// a cross-module `utils` dependency.
pub(super) type MergeRect = ((u32, u32), (u32, u32));

/// A 1-based inclusive rectangular area (Milestone B7a) — the multi-area
/// foundation's basic building block. Same bounds convention as
/// `MergeRect`/`SheetRange`, but a named struct (not a bare tuple) since
/// `RangeRef` needs a `Vec` of these.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct Rect {
    pub start_row: u32,
    pub start_col: u32,
    pub end_row: u32,
    pub end_col: u32,
}

impl Rect {
    /// The one-cell rectangle at `(row, col)`.
    pub fn cell(row: u32, col: u32) -> Self {
        Rect {
            start_row: row,
            start_col: col,
            end_row: row,
            end_col: col,
        }
    }

    pub fn rows(&self) -> u32 {
        self.end_row - self.start_row + 1
    }

    pub fn cols(&self) -> u32 {
        self.end_col - self.start_col + 1
    }
}

/// A possibly-disjoint Excel range on one sheet — one or more rectangular
/// areas (Milestone B7a's foundation for `Areas.Count`-shaped ranges like
/// `"A1:A3,C1:C3"`, and eventually a filtered `SpecialCells
/// (xlCellTypeVisible)` result in B7c). Every existing single-rect call
/// site (`SheetRange`, `parse_range_addr`, every VBA statement except
/// Copy/Paste) is unchanged and keeps using the bare-tuple representation
/// — only Copy/Paste resolve through `Rect`/`RangeRef`, and only their
/// `areas.len() == 1` fast path is exercised by pre-B7a macros.
#[derive(Debug, Clone, PartialEq)]
pub struct RangeRef {
    pub sheet: String,
    pub areas: Vec<Rect>,
}

impl RangeRef {
    pub fn single(sheet: String, rect: Rect) -> Self {
        RangeRef {
            sheet,
            areas: vec![rect],
        }
    }

    pub fn is_single_area(&self) -> bool {
        self.areas.len() == 1
    }

    pub fn single_rect(&self) -> Option<&Rect> {
        if self.is_single_area() {
            self.areas.first()
        } else {
            None
        }
    }

    pub fn cell_count(&self) -> usize {
        self.areas
            .iter()
            .map(|r| r.rows() as usize * r.cols() as usize)
            .sum()
    }
}

/// A 1-based inclusive `[start, end]` row or column interval (Milestone
/// B7b). Deliberately one type for both rows and columns (structurally
/// identical), not two.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct Interval {
    pub start: u32,
    pub end: u32,
}

impl Interval {
    /// Clips this interval to `[lo, hi]`, returning `None` if they don't
    /// overlap at all (Milestone B7b).
    pub(super) fn clip(&self, lo: u32, hi: u32) -> Option<Interval> {
        let start = self.start.max(lo);
        let end = self.end.min(hi);
        if start <= end {
            Some(Interval { start, end })
        } else {
            None
        }
    }
}

/// Splits `[lo, hi]` into its maximal visible-only sub-intervals, given a
/// set of hidden intervals (not necessarily sorted, clipped, or
/// non-overlapping) on the same axis (Milestone B7c's `SpecialCells
/// (xlCellTypeVisible)`). Pure interval math shared by both the row and
/// column axis — see `Vm::visible_areas`.
pub(super) fn visible_runs(lo: u32, hi: u32, hidden: &[Interval]) -> Vec<Interval> {
    let mut clipped: Vec<Interval> = hidden.iter().filter_map(|iv| iv.clip(lo, hi)).collect();
    clipped.sort_by_key(|iv| iv.start);
    let mut runs = Vec::new();
    let mut cursor = lo;
    for h in &clipped {
        if h.start > cursor {
            runs.push(Interval {
                start: cursor,
                end: h.start - 1,
            });
        }
        cursor = cursor.max(h.end.saturating_add(1));
        if cursor > hi {
            break;
        }
    }
    if cursor <= hi {
        runs.push(Interval {
            start: cursor,
            end: hi,
        });
    }
    runs
}

pub(super) fn rect_has_cell(rect: Rect, row: u32, col: u32) -> bool {
    row >= rect.start_row && row <= rect.end_row && col >= rect.start_col && col <= rect.end_col
}

pub(super) fn merge_rects_have_cell(rects: &[MergeRect], row: u32, col: u32) -> bool {
    rects
        .iter()
        .any(|&((r1, c1), (r2, c2))| row >= r1 && row <= r2 && col >= c1 && col <= c2)
}

pub(super) fn special_value_matches(value: &Variant, mask: i64) -> bool {
    let bit = match value {
        Variant::Integer(_) | Variant::Float(_) | Variant::Date(_) => 1,
        Variant::Str(_) => 2,
        Variant::Boolean(_) => 4,
        Variant::Error(_) => 16,
        Variant::Empty
        | Variant::Null
        | Variant::Array(_)
        | Variant::VbaArray(_)
        | Variant::Record(_) => 0,
    };
    mask & bit != 0
}

pub(super) fn same_validation_criteria(
    left: &DataValidationRule,
    right: &DataValidationRule,
) -> bool {
    left.validation_type == right.validation_type
        && left.operator == right.operator
        && left.formula1 == right.formula1
        && left.formula2 == right.formula2
        && left.allow_blank == right.allow_blank
        && left.show_input_message == right.show_input_message
        && left.prompt_title == right.prompt_title
        && left.prompt == right.prompt
        && left.show_error_message == right.show_error_message
        && left.error_style == right.error_style
        && left.error_title == right.error_title
        && left.error == right.error
}

pub(super) fn format_group_ids(
    groups: Option<&Vec<Vec<MergeRect>>>,
    row: u32,
    col: u32,
) -> Vec<usize> {
    groups
        .into_iter()
        .flatten()
        .enumerate()
        .filter_map(|(index, rects)| merge_rects_have_cell(rects, row, col).then_some(index))
        .collect()
}

/// Turns cells, sorted by row and column without repeats, into deterministic
/// maximal rectangles. Horizontal runs are formed first, then identical runs
/// on adjacent rows are merged.
pub(super) fn coalesce_cells_to_rects(cells: &[(u32, u32)]) -> Vec<Rect> {
    let mut out: Vec<Rect> = Vec::new();
    // The rectangles the row above ended in, by their columns.
    let mut previous: Vec<usize> = Vec::new();
    let mut current: Vec<usize> = Vec::new();
    for cells in cells.chunk_by(|a, b| a.0 == b.0) {
        let row = cells[0].0;
        for span in cells.chunk_by(|a, b| a.1.checked_add(1) == Some(b.1)) {
            let (start_col, end_col) = (span[0].1, span[span.len() - 1].1);
            let index = previous
                .binary_search_by_key(&start_col, |&i| out[i].start_col)
                .ok()
                .map(|found| previous[found])
                .filter(|&i| {
                    out[i].end_col == end_col && out[i].end_row.checked_add(1) == Some(row)
                })
                .unwrap_or_else(|| {
                    out.push(Rect {
                        start_row: row,
                        start_col,
                        end_row: row,
                        end_col,
                    });
                    out.len() - 1
                });
            out[index].end_row = row;
            current.push(index);
        }
        std::mem::swap(&mut previous, &mut current);
        current.clear();
    }
    out
}

/// `true` iff `unit` falls inside any interval in `intervals` (not
/// necessarily sorted or non-overlapping). Used by `set_row_hidden_on_sheet`/
/// `set_column_hidden_on_sheet` to make hiding an already-hidden unit a
/// no-op rather than pushing a redundant single-unit interval alongside the
/// interval that already covers it.
pub(super) fn interval_list_contains(intervals: &[Interval], unit: u32) -> bool {
    intervals
        .iter()
        .any(|iv| iv.start <= unit && unit <= iv.end)
}

/// Removes a single 1-based `unit` from `intervals`, splitting any interval
/// that covers it as needed: dropped entirely (a single-unit interval),
/// shrunk from whichever end `unit` sits at, or split into two flanking
/// intervals if `unit` is strictly interior. Intervals that don't cover
/// `unit` pass through unchanged. Used by `set_row_hidden_on_sheet`/
/// `set_column_hidden_on_sheet`'s unhide path -- `visible_runs` (above)
/// computes visible gaps for a *range* and discards hidden-interval
/// identity, so it isn't reusable for this single-unit, identity-preserving
/// removal.
pub(super) fn remove_unit_from_intervals(intervals: &[Interval], unit: u32) -> Vec<Interval> {
    intervals
        .iter()
        .flat_map(|iv| {
            if unit < iv.start || unit > iv.end {
                vec![*iv]
            } else if iv.start == iv.end {
                vec![]
            } else if unit == iv.start {
                vec![Interval {
                    start: unit + 1,
                    end: iv.end,
                }]
            } else if unit == iv.end {
                vec![Interval {
                    start: iv.start,
                    end: unit - 1,
                }]
            } else {
                vec![
                    Interval {
                        start: iv.start,
                        end: unit - 1,
                    },
                    Interval {
                        start: unit + 1,
                        end: iv.end,
                    },
                ]
            }
        })
        .collect()
}

/// Which rows/columns are hidden on one sheet (Milestone B7b), read from
/// XLSX's `<row hidden="1">`/`<col min=".." max=".." hidden="1">` (ODS is
/// deferred — see `docs/agent-contract.md`). Threaded into
/// `Vm.sheet_visibility` the same way `merged_ranges` already is.
#[derive(Debug, Clone, Default)]
pub struct SheetVisibility {
    pub hidden_rows: Vec<Interval>,
    pub hidden_columns: Vec<Interval>,
}

/// A whole sheet's tab visibility -- XLSX's `<sheet state="...">` (`Visible` is the
/// default when the attribute is omitted or unrecognized), NOT to be confused with
/// `SheetVisibility` above, which is per-row/per-column hidden state *within* a
/// sheet -- a different, already-shipped mechanism (Milestone B7b). Threaded from
/// `reader::WorkbookSheet::sheet_state`'s raw attribute string into `Vm.sheet_states`
/// the same way `SheetVisibility` already is into `Vm.sheet_visibility`.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum SheetState {
    #[default]
    Visible,
    Hidden,
    VeryHidden,
}

impl SheetState {
    /// The exact XLSX `state="..."` attribute value this variant round-trips to on
    /// save -- `Visible` has none (the writer omits the attribute entirely, matching
    /// the default), so this returns `Option<&'static str>` rather than `&'static
    /// str`. Matches openpyxl's own `ws.sheet_state` string vocabulary exactly
    /// (confirmed live against openpyxl during this round's research) -- no
    /// translation needed for the Python-facing API.
    pub fn as_xml_attr(self) -> Option<&'static str> {
        match self {
            SheetState::Visible => None,
            SheetState::Hidden => Some("hidden"),
            SheetState::VeryHidden => Some("veryHidden"),
        }
    }

    /// The Python-facing string this variant reports through `sheet_state()` --
    /// unlike `as_xml_attr`, `Visible` has a real value here (`"visible"`), matching
    /// openpyxl's `ws.sheet_state` default, which is always a string never `None`.
    pub fn as_str(self) -> &'static str {
        match self {
            SheetState::Visible => "visible",
            SheetState::Hidden => "hidden",
            SheetState::VeryHidden => "veryHidden",
        }
    }

    /// Parses the raw XML `state="..."` attribute value (`WorkbookSheet::sheet_state`).
    /// Anything other than exactly `"hidden"`/`"veryHidden"` (including `"visible"`
    /// itself, a producer-written-but-redundant value some tools emit, or `None`)
    /// maps to `Visible` -- matching this attribute's own XSD default-on-absence
    /// semantics: an unrecognized value is no more meaningful than an absent one. A
    /// plain associated function rather than `impl FromStr`: this has exactly one
    /// call site (`populate_from_sheets`) and takes `Option<&str>` directly, matching
    /// the field it reads -- a trait impl would just add an `.as_deref()` dance there.
    pub fn from_attr(s: Option<&str>) -> SheetState {
        match s {
            Some("hidden") => SheetState::Hidden,
            Some("veryHidden") => SheetState::VeryHidden,
            _ => SheetState::Visible,
        }
    }
}

/// A loaded sheet's origin facts from its source file (0.10.0-A) — threaded from
/// `reader::WorkbookSheet`'s own `sheet_id`/`workbook_rel_id`/`source_part_name` fields
/// (see their doc comments) the same way `merged_ranges`/`SheetVisibility` already are,
/// via `Vm.worksheet_origins`. Exists so `save_xlsx_impl` (`src/lib.rs`) can preserve a
/// sheet's original `sheetId` on save instead of unconditionally renumbering it from
/// current position — see `docs/xlsx-worksheet-preservation-0.10.0-design.md` §2/§6 for
/// why that matters (it's the same `sheetId` `snapshot.rs`'s `stable_id` already treats
/// as the one cross-save-stable identifier a real `.xlsx` can offer).
///
/// Deliberately has no separate rename-stable "VM internal identity" field:
/// `Vm::rename_sheet` re-keys this map (and every other per-sheet map --
/// `merged_ranges`, `sheet_visibility`, `cell_style_indices`, `cell_number_formats`,
/// `protected_sheets`) atomically in one call, including updating this struct's own
/// `original_display_name` to the new name, so the sheet's lowercased name stays a
/// valid stable key across a rename -- no separate identity needed because the re-key
/// is atomic, not because rename doesn't happen.
#[derive(Debug, Clone, Default)]
pub struct WorksheetOrigin {
    pub original_sheet_id: Option<String>,
    pub original_workbook_rel_id: Option<String>,
    pub original_part_name: Option<String>,
    /// The sheet's name exactly as written in the source `<sheet name="...">`
    /// (not lowercased) -- every other per-sheet `Vm` map, including this
    /// struct's own home (`Vm.worksheet_origins`), is keyed by the
    /// lowercased name, so without this field a save had no way to recover
    /// the original casing: `Sheet1` round-tripped as `sheet1`, a visible
    /// tab-label change on every save with zero macro involvement (same
    /// class of bug as `Vm::sheet_order`, found via the same fixture).
    /// `Ensure_sheet` (backing both `Sheets.Add` and Python's `set_sheet()`) also
    /// populates this for a sheet with no loaded-file origin, from the caller's
    /// as-written name -- GitHub #2 was exactly this field being `None` for such a
    /// sheet and the writer falling back to the lowercased key instead. `None` here
    /// in practice only for `Vm::new()`'s own provisional default sheet, which
    /// `populate_from_sheets` always replaces before any save can observe it.
    pub original_display_name: Option<String>,
}

/// Evidence for the `RANGE_CONTAINS_HIDDEN_CELLS` observation (Milestone
/// B7b) — computed on demand by `Vm::hidden_cells_observation`, not stored
/// as a side channel. `hidden_rows`/`hidden_columns` are already clipped to
/// this range (not the sheet's full hidden-row/column list).
#[derive(Debug, Clone, PartialEq)]
pub struct HiddenCellsObservation {
    pub sheet: String,
    pub address: String,
    pub rows: u32,
    pub columns: u32,
    pub hidden_rows: Vec<Interval>,
    pub hidden_columns: Vec<Interval>,
    pub total_cells: u64,
    pub visible_cells: u64,
}

/// An object reference held by a `Set`-assigned variable (Milestone B7c;
/// `Worksheet`/`Workbook` added Phase 2C items 7/8). Kept as an enum (not a
/// bare `RangeRef`) so `Set ws = ActiveSheet`/`Set wb = ThisWorkbook` can
/// live in the same namespace as `Set rng = Range(...)`. Deliberately *not*
/// a variant on the shared `Variant` type from `elixcee-types` — see
/// `Vm::object_variables`'s doc for why.
#[derive(Debug, Clone, PartialEq)]
pub enum ObjectRef {
    Range(RangeRef),
    /// A built-in VBA Collection stored in `Vm::collections`. The numeric
    /// identity makes `Set alias = collection` share mutations while a
    /// cloned/forked VM still deep-clones the backing map.
    Collection(u64),
    /// A VM-local pure in-memory `Scripting.Dictionary` adapter.
    Dictionary(u64),
    /// One VM-local instance of an exported VBA class module.
    Class(u64),
    /// `Set ws = ActiveSheet` — the lowercase sheet key `ws` now refers to
    /// (a snapshot of whichever sheet was active at `Set`-time, same as
    /// real VBA fixing a Worksheet reference's identity at assignment, not
    /// at each later access — same convention `ObjectRef::Range`'s doc on
    /// `RangeLit` already established for `Set`).
    Worksheet(String),
    /// `Set wb = ThisWorkbook` (or `= ActiveWorkbook`). No payload: elixcee
    /// only ever has one workbook loaded (see `Expr::WorkbookQualifiedSheet`
    /// 's doc), so there's nothing to distinguish — this variant exists
    /// only so the *variable* is a real Workbook-typed object reference
    /// (`wb.Worksheets(...)`/`.Sheets(...)` resolve through it) instead of
    /// the pre-Phase-2C silent no-op.
    Workbook,
    /// A workbook the host provided (index into `Vm::host_workbooks`), as
    /// returned by `Workbooks.Open` / `Workbooks("name")`.
    HostWorkbook(usize),
    /// `ListObjects`, a `ListObject`, its `ListRows`/`ListColumns` or one
    /// of them (see `vm/tables.rs`).
    Table(TableRef),
    /// `r.Validation`, `r.FormatConditions` or one condition (see
    /// `vm/range_rules.rs`).
    Rule(RuleRef),
    /// The `AutoFilter` of a worksheet or table (see `vm/filters.rs`).
    AutoFilter(filters::AutoFilterRef),
    /// `ws.Sort`, `lo.Sort`, their `SortFields` or one field (see
    /// `vm/range_sort.rs`).
    Sort(SortRef),
    /// The null object reference: an object variable that exists but holds
    /// no live object. Two ways in — `Dim r As Range` (declared, never
    /// `Set`) and an explicit `Set r = Nothing` — and real VBA can't tell
    /// them apart either (`r Is Nothing` is `True` for both). Distinct from
    /// *absence* from `object_variables`, which means "not an object
    /// variable at all" (an ordinary scalar/UDT name, or an undeclared one)
    /// and must keep its pre-existing non-object behavior: making a missing
    /// key mean Nothing would turn every `p.field = 1` on an
    /// undeclared-but-legal UDT into a runtime error.
    Nothing,
}

pub(super) fn retarget_sheet_in_object_ref(object: &mut ObjectRef, old_key: &str, new_key: &str) {
    match object {
        ObjectRef::Range(range) if range.sheet == old_key => {
            range.sheet = new_key.to_string();
        }
        ObjectRef::Worksheet(sheet) if sheet == old_key => {
            *sheet = new_key.to_string();
        }
        _ => {}
    }
}

#[derive(Debug, Clone, PartialEq)]
pub(super) struct CollectionEntry {
    pub(super) value: CollectionValue,
    pub(super) key: Option<String>,
}

#[derive(Debug, Clone, PartialEq)]
pub(super) enum CollectionValue {
    Scalar(Variant),
    Object(ObjectRef),
}

#[derive(Debug, Clone, PartialEq)]
pub(super) struct DictionaryEntry {
    pub(super) key: String,
    pub(super) value: CollectionValue,
}

#[derive(Debug, Clone, Default, PartialEq)]
pub(super) struct VbaDictionary {
    /// In insertion order. Change only through the methods below, which
    /// keep `index` in step.
    pub(super) entries: Vec<DictionaryEntry>,
    pub(super) compare_mode: i64,
    /// Normalized key to position in `entries`.
    index: HashMap<String, usize>,
}

impl VbaDictionary {
    pub(super) fn position(&self, key: &str) -> Option<usize> {
        self.index.get(key).copied()
    }

    /// Appends an entry whose key is not already present.
    pub(super) fn push(&mut self, entry: DictionaryEntry) {
        self.index.insert(entry.key.clone(), self.entries.len());
        self.entries.push(entry);
    }

    pub(super) fn remove(&mut self, position: usize) {
        let removed = self.entries.remove(position);
        self.index.remove(&removed.key);
        for later in self.index.values_mut() {
            if *later > position {
                *later -= 1;
            }
        }
    }

    pub(super) fn clear(&mut self) {
        self.entries.clear();
        self.index.clear();
    }
}

#[derive(Debug, Clone)]
pub(super) enum RuntimeArg {
    Scalar(Variant),
    Object(ObjectRef),
}

pub(super) fn normalize_named_args<'a>(
    params: &[String],
    modes: &[ParamMode],
    args: &'a [Expr],
) -> Result<std::borrow::Cow<'a, [Expr]>, String> {
    // Nearly every call is positional: the arguments are used where they are.
    if !args.iter().any(|arg| matches!(arg, Expr::NamedArg { .. })) {
        return Ok(args.into());
    }
    if modes
        .iter()
        .any(|mode| matches!(mode, ParamMode::ParamArray))
    {
        return Err("named arguments cannot be combined with ParamArray yet".to_string());
    }
    let mut slots: Vec<Option<Expr>> = vec![None; params.len()];
    let mut positional = 0usize;
    let mut named_seen = false;
    for arg in args {
        match arg {
            Expr::NamedArg { name, value } => {
                named_seen = true;
                let index = params
                    .iter()
                    .position(|param| param.eq_ignore_ascii_case(name))
                    .ok_or_else(|| format!("unknown named argument '{name}'"))?;
                if slots[index].is_some() {
                    return Err(format!("duplicate named argument '{name}'"));
                }
                slots[index] = Some((**value).clone());
            }
            value => {
                if named_seen {
                    return Err("positional argument cannot follow a named argument".to_string());
                }
                while positional < slots.len() && slots[positional].is_some() {
                    positional += 1;
                }
                if positional == slots.len() {
                    return Err("too many positional arguments".to_string());
                }
                slots[positional] = Some(value.clone());
                positional += 1;
            }
        }
    }
    slots
        .into_iter()
        .enumerate()
        .map(|(index, value)| {
            value
                .or_else(|| {
                    modes
                        .get(index)
                        .is_some_and(|mode| {
                            matches!(
                                mode,
                                ParamMode::OptionalByRef(_) | ParamMode::OptionalByVal(_)
                            )
                        })
                        .then_some(Expr::OmittedArg)
                })
                .ok_or_else(|| format!("missing argument '{}' in named call", params[index]))
        })
        .collect()
}

pub(super) fn normalize_optional_args(
    params: &[String],
    modes: &[ParamMode],
    args: &[Expr],
) -> Result<Vec<Expr>, String> {
    let mut normalized = normalize_named_args(params, modes, args)?.into_owned();
    if normalized.len() > params.len() {
        return Err(format!(
            "too many arguments: expected at most {}, got {}",
            params.len(),
            normalized.len()
        ));
    }
    while normalized.len() < params.len() {
        let index = normalized.len();
        if !matches!(
            modes.get(index),
            Some(ParamMode::OptionalByRef(_) | ParamMode::OptionalByVal(_))
        ) {
            return Err(format!("missing argument '{}'", params[index]));
        }
        normalized.push(Expr::OmittedArg);
    }
    Ok(normalized)
}

pub(super) fn coerce_declared_argument(
    value: Variant,
    type_name: Option<&str>,
) -> Result<Variant, String> {
    let Some(type_name) = type_name else {
        return Ok(value);
    };
    // The parser lowercases type names, so this rarely allocates.
    let type_name: std::borrow::Cow<str> = if type_name.bytes().any(|b| b.is_ascii_uppercase()) {
        type_name.to_ascii_lowercase().into()
    } else {
        type_name.into()
    };
    match &*type_name {
        "variant" | "object" => Ok(value),
        "byte" | "integer" | "long" | "longlong" => {
            let integer = to_i64_rounded(&value)?;
            let (lower, upper) = match &*type_name {
                "byte" => (0, 255),
                "integer" => (i16::MIN as i64, i16::MAX as i64),
                "long" => (i32::MIN as i64, i32::MAX as i64),
                _ => (i64::MIN, i64::MAX),
            };
            if !(lower..=upper).contains(&integer) {
                return Err(format!(
                    "value {} is outside the declared {} range",
                    integer, type_name
                ));
            }
            Ok(Variant::Integer(integer))
        }
        "single" | "double" | "decimal" => Ok(Variant::Float(to_f64(&value)?)),
        "currency" => {
            // Variant currently stores Currency as f64. Keep the documented
            // four-decimal Currency scale at the typed boundary rather than
            // silently retaining arbitrary binary-float precision.
            let scaled = (to_f64(&value)? * 10_000.0).round_ties_even();
            Ok(Variant::Float(scaled / 10_000.0))
        }
        "date" => match value {
            Variant::Date(serial) => Ok(Variant::Date(serial)),
            Variant::Integer(serial) => Ok(Variant::Date(serial)),
            Variant::Float(serial)
                if serial.is_finite()
                    && serial.fract() == 0.0
                    && serial >= i64::MIN as f64
                    && serial <= i64::MAX as f64 =>
            {
                Ok(Variant::Date(serial as i64))
            }
            Variant::Null => Err("Invalid use of Null".into()),
            other => Err(format!("Cannot convert '{}' to Date", vba_to_str(&other))),
        },
        "string" => {
            if matches!(value, Variant::Null) {
                return Err("Invalid use of Null".into());
            }
            Ok(Variant::Str(vba_to_str(&value).into()))
        }
        "boolean" => Ok(Variant::Boolean(match value {
            Variant::Boolean(value) => value,
            other => to_f64(&other)? != 0.0,
        })),
        // User-defined types and object classes are validated by their own
        // dispatch paths. Do not coerce them into a scalar representation.
        _ => Ok(value),
    }
}

#[derive(Debug, Clone, Default, PartialEq)]
pub(super) struct VbaCollection {
    /// In collection order. Add and remove only through the methods below,
    /// which keep `keys` in step.
    pub(super) items: Vec<CollectionEntry>,
    /// Lowercased key (keys compare ignoring ASCII case) to position.
    keys: HashMap<String, usize>,
}

impl VbaCollection {
    pub(super) fn key_position(&self, key: &str) -> Option<usize> {
        self.keys.get(&key.to_ascii_lowercase()).copied()
    }

    /// Inserts an entry whose key, if any, is not already present.
    pub(super) fn insert(&mut self, position: usize, entry: CollectionEntry) {
        if position < self.items.len() {
            for later in self.keys.values_mut() {
                if *later >= position {
                    *later += 1;
                }
            }
        }
        if let Some(key) = &entry.key {
            self.keys.insert(key.to_ascii_lowercase(), position);
        }
        self.items.insert(position, entry);
    }

    pub(super) fn remove(&mut self, position: usize) {
        if let Some(key) = self.items.remove(position).key {
            self.keys.remove(&key.to_ascii_lowercase());
        }
        if position < self.items.len() {
            for later in self.keys.values_mut() {
                if *later > position {
                    *later -= 1;
                }
            }
        }
    }
}

#[derive(Debug, Clone)]
pub(super) struct ClassDefinition {
    pub(super) fields: HashMap<String, ClassFieldDef>,
    pub(super) methods: HashMap<String, SubDef>,
    pub(super) functions: HashMap<String, FuncDef>,
    pub(super) properties: HashMap<(String, PropertyKind), PropertyDef>,
    pub(super) implements: Vec<String>,
}

#[derive(Debug, Clone)]
pub(super) struct ClassInstance {
    pub(super) class_name: String,
    pub(super) fields: HashMap<String, Variant>,
    pub(super) object_fields: HashMap<String, ObjectRef>,
}

#[derive(Debug, Clone)]
pub(super) struct ObjectArray {
    pub(super) bounds: Vec<ArrayBound>,
    pub(super) class_name: String,
    pub(super) elements: Vec<ObjectRef>,
}

/// Real VBA's error 91 text, raised for any member access through an object
/// variable that holds no live reference. One constant rather than the
/// literal repeated per call site, so the wording can't drift between the
/// read path, the write path and the `.Copy`/sheet-qualifier paths.
pub const OBJECT_NOT_SET: &str = "Object variable or With block variable not set";
pub(super) const COLLECTION_INVALID_INDEX: &str = "Invalid procedure call or argument";
pub(super) const COLLECTION_DUPLICATE_KEY: &str =
    "This key is already associated with an element of this collection";
/// A formula's source text and its parse, shared with the `FormulaPlan`.
pub(super) type CachedFormulaAst = (String, Option<std::sync::Arc<formula::FormulaExpr>>);
pub(super) type FormulaAstCache = HashMap<String, HashMap<(u32, u32), CachedFormulaAst>>;

/// A bounded, explicit edit to one existing chart series. Formulas use the
/// chart XML spelling (for example `Sheet1!$A$1:$A$3`, without a leading `=`).
#[derive(Debug, Clone, Default, PartialEq)]
pub(crate) struct ChartSeriesEdit {
    pub name: Option<String>,
    pub categories: Option<String>,
    pub values: Option<String>,
    pub marker_symbol: Option<String>,
    pub marker_size: Option<u32>,
    pub smooth: Option<bool>,
    pub invert_if_negative: Option<bool>,
    pub deleted: Option<bool>,
    pub category_cache: Option<Vec<String>>,
    pub value_cache: Option<Vec<String>>,
}

/// A bounded request to create one chart in an existing Drawing part. The
/// writer assigns a collision-free chart part name during save.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct ChartCreation {
    pub drawing_part: String,
    pub chart_type: String,
    pub categories: String,
    pub values: String,
    pub category_cache: Vec<Variant>,
    pub value_cache: Vec<Variant>,
    pub additional_series: Vec<ChartCreationSeries>,
    pub title: Option<String>,
    pub from_row: u32,
    pub from_col: u32,
    pub to_row: u32,
    pub to_col: u32,
    /// Name of the first series (`add_chart` calls it "Series 1").
    pub first_title: Option<String>,
    pub first_sizes: String,
    pub first_size_cache: Vec<Variant>,
    pub first_style: SeriesStyle,
    pub options: ChartOptions,
}

/// Layout choices for a chart added with `add_sheet_chart`.
#[derive(Debug, Clone, PartialEq, Default)]
pub struct ChartOptions {
    /// Horizontal bars instead of columns.
    pub horizontal: bool,
    /// `"stacked"` or `"percentStacked"` (bar, line and area).
    pub grouping: Option<String>,
    pub x_title: Option<String>,
    pub y_title: Option<String>,
    /// Legend position `b`, `tr`, `r`, `l` or `t`; `None` hides the legend.
    pub legend: Option<String>,
    /// Size in EMUs; used only by charts anchored on one cell.
    pub size_emu: (u64, u64),
    /// Data labels on every series.
    pub labels: Option<DataLabels>,
    /// Scale, number format and visibility of the category (or x) axis.
    pub x_axis: AxisStyle,
    /// The same for the value axis.
    pub y_axis: AxisStyle,
}

/// What a chart's data labels show.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub struct DataLabels {
    pub value: bool,
    pub category: bool,
    pub series_name: bool,
    pub percent: bool,
}

/// Settings for one chart axis; the default is Excel's automatic axis.
#[derive(Debug, Clone, PartialEq, Default)]
pub struct AxisStyle {
    pub min: Option<f64>,
    pub max: Option<f64>,
    pub number_format: Option<String>,
    pub hide_gridlines: bool,
    pub hidden: bool,
}

/// How one series is drawn. Colors are `RRGGBB`.
#[derive(Debug, Clone, PartialEq, Default)]
pub struct SeriesStyle {
    pub fill: Option<String>,
    pub line: Option<String>,
    /// Line width in EMUs.
    pub line_width: Option<u32>,
    pub smooth: bool,
    /// Marker symbol such as `circle`, `square` or `none`.
    pub marker: Option<String>,
    /// Fill colors of single points, by 0-based index.
    pub points: Vec<(u32, String)>,
    /// `exp`, `linear`, `log`, `movingAvg`, `poly` or `power`.
    pub trendline: Option<String>,
    /// Draw this series as another chart type over the main one (`bar`,
    /// `line` or `area`).
    pub kind: Option<String>,
    /// Plot this series against a second value axis on the right.
    pub secondary: bool,
}

/// One series of a chart added with `add_sheet_chart`. A `title` starting
/// with `=` is a cell reference; other text is used as is.
#[derive(Debug, Clone, PartialEq, Default)]
pub struct SheetChartSeries {
    pub values: String,
    /// Category labels, or the x values of a scatter chart.
    pub categories: String,
    pub title: Option<String>,
    /// Bubble sizes of a bubble chart.
    pub sizes: String,
    pub style: SeriesStyle,
}

#[derive(Debug, Clone, PartialEq)]
pub(crate) struct ChartCreationSeries {
    pub categories: String,
    pub values: String,
    pub category_cache: Vec<Variant>,
    pub value_cache: Vec<Variant>,
    pub title: Option<String>,
    pub sizes: String,
    pub size_cache: Vec<Variant>,
    pub style: SeriesStyle,
}

/// A bounded edit to the textual title of one existing chart part.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct ChartTitleEdit {
    pub text: String,
}

/// A bounded edit to an existing chart legend position (`b`, `tr`, `r`, `l`,
/// or `t`).
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct ChartLegendPositionEdit {
    pub position: String,
}

/// A bounded edit to an existing chart legend overlay flag.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct ChartLegendOverlayEdit {
    pub overlay: bool,
}

/// A bounded edit to the first chart data-labels `showVal` flag.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub(crate) struct ChartDataLabelsEdit {
    pub show_value: Option<bool>,
    pub show_category: Option<bool>,
    pub show_series_name: Option<bool>,
    pub show_percent: Option<bool>,
    pub show_leader_lines: Option<bool>,
    pub show_bubble_size: Option<bool>,
    pub show_legend_key: Option<bool>,
    pub position: Option<String>,
    pub number_format: Option<String>,
    pub separator: Option<String>,
}

/// A bounded edit to an existing chart style (`1..=48`).
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct ChartStyleEdit {
    pub style: u32,
}

/// A bounded edit to one existing worksheet-backed Pivot cache source.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct PivotWorksheetSourceEdit {
    pub sheet: Option<String>,
    pub reference: Option<String>,
    pub refresh_on_load: Option<bool>,
    pub field_captions: HashMap<usize, String>,
}

/// A bounded edit to one existing two-cell drawing anchor. Public API
/// coordinates are 1-based worksheet cells; OOXML marker coordinates are
/// written as zero-based offsets by the writer.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct DrawingAnchorEdit {
    pub from_row: u32,
    pub from_col: u32,
    pub to_row: u32,
    pub to_col: u32,
}

pub(crate) type DrawingShapeFlipEdit = (Option<bool>, Option<bool>);

pub(super) const CELL_TILE_SIZE: u32 = 32;
pub(super) const MAX_CELL_TILES_PER_SHEET: usize = 256;
pub(super) const DENSE_TILE_CELL_THRESHOLD: usize = 128;
pub(super) const INCREMENTAL_TILE_UPDATE_MAX_CELLS: usize = 512;
/// A `None` entry is a known-empty tile. Keeping the negative result avoids
/// rescanning sparse sheets without allocating 1,024 `Variant::Empty` values.
#[derive(Clone)]
pub(super) enum CellTileValues {
    Sparse(HashMap<usize, Variant>),
    Dense(Vec<Variant>),
}
pub(super) type CellTileCache = HashMap<String, HashMap<(u32, u32), (Option<CellTileValues>, u64)>>;

/// Default `Err.Description` text for a well-known VBA error number — what
/// real VBA fills in automatically when `Err.Raise <number>` is called
/// without an explicit description. Only covers the numbers
/// `classify_vba_error_number` below confidently matches; anything else
/// gets 1004's own generic text, real VBA's own catch-all.
pub(super) fn default_description_for_vba_error_number(number: i64) -> &'static str {
    match number {
        5 => "Invalid procedure call or argument",
        6 => "Overflow",
        9 => "Subscript out of range",
        11 => "Division by zero",
        13 => "Type mismatch",
        20 => "Resume without error",
        91 => OBJECT_NOT_SET,
        94 => "Invalid use of Null",
        424 => "Object required",
        457 => COLLECTION_DUPLICATE_KEY,
        _ => "Application-defined or object-defined error",
    }
}

/// Maps one of elixcee's own internal runtime-error message strings to real
/// VBA's `Err.Number`/`Err.Description`. The numbers below are confirmed
/// matches against Microsoft's own long-stable, publicly documented VBA
/// runtime error constants (unchanged since VB6 — a fact independent of
/// this project's own lack of a live Excel/VBA oracle, see `ROADMAP.md`'s
/// "Known gaps" #1). Every other elixcee-internal condition — undefined
/// variable, sheet/sub/workbook not found, and so on — has no single
/// confidently-correct real VBA number (several, like calling an undefined
/// Sub/Function, would actually be a *compile*-time failure in real VBA,
/// never reaching `On Error` at runtime at all — a known, disclosed
/// divergence, not fixed here) and defaults to 1004, real VBA's own
/// generic "Application-defined or object-defined error" — the number it
/// commonly raises for Excel-object-related failures itself.
pub(super) fn classify_vba_error_number(msg: &str) -> (i64, String) {
    let mapped = if msg == "Division by zero" {
        Some(11)
    } else if msg == "Subscript out of range" {
        Some(9)
    } else if msg == "Type mismatch" {
        Some(13)
    } else if msg == "Invalid procedure call or argument" {
        Some(5)
    } else if msg == "Resume without error" {
        Some(20)
    } else if msg == "Invalid use of Null" {
        Some(94)
    } else if msg == OBJECT_NOT_SET {
        Some(91)
    } else if msg == "Object required" {
        Some(424)
    } else if msg == COLLECTION_DUPLICATE_KEY {
        Some(457)
    } else if msg == "Overflow" {
        Some(6)
    } else if msg == "Integer division overflow" {
        // elixcee's own wording (i64-based overflow, not real VBA's native
        // 32-bit Long overflow) — the *number* still matches VBA's own
        // Overflow (6), the description text is kept as elixcee's own
        // rather than substituted, since it wasn't independently confirmed.
        Some(6)
    } else {
        None
    };
    match mapped {
        Some(number) => (number, msg.to_string()),
        None => (1004, msg.to_string()),
    }
}

/// One entry on the VM's runtime `With` stack: the *already-evaluated*
/// target of an active `With` block. Pushed on entry, popped on exit
/// (including on an early `Exit Sub`/`Exit For` or a runtime error), so
/// nesting works and an outer target is restored exactly.
///
/// This is what replaced the parser's old textual With rewrite. The target
/// expression is evaluated once, here, when the block is entered — not
/// re-evaluated per `.member` access, and not substituted into the body's
/// statements at parse time.
#[derive(Debug, Clone, PartialEq)]
pub(super) enum WithValue {
    /// `With Range("A1")`, `With Cells(r, c)`, or a `Set`-assigned Range
    /// object variable.
    Range(RangeRef),
    /// A built-in Collection identity. Member reads/method statements use
    /// the same CollectionTarget::CurrentWith path as a named variable.
    Collection(u64),
    /// A VM-local `Scripting.Dictionary` identity. Keeping this as an
    /// explicit With value lets `.Count` and method calls use the same
    /// object-target path as a named module variable.
    Dictionary(u64),
    /// A VBA class-module instance.
    Class(u64, Option<String>),
    /// `With Worksheets("X")`, or a `Set`-assigned Worksheet object
    /// variable. Holds the lowercase sheet key.
    Sheet(String),
    /// `With Range(...).Font` / `.Interior`: the range and the group name.
    Format(RangeRef, String),
    /// A table or rule object (`With lo`, `With r.Validation`,
    /// `With r.FormatConditions.Add(...)`): `.member = v` and `.Method`
    /// go through the object-chain setters and methods.
    Object(ObjectRef),
    /// `With p` where `p` is a UDT record — `.field` resolves against
    /// `Vm::variables`, not `object_variables`.
    Record(String),
    /// A target elixcee doesn't model (`With Application`, an unset object
    /// variable, an unrecognized header). The body still runs; every bare
    /// `.member` inside it is a no-op, matching the pre-existing behavior
    /// for an unrecognized `With` header.
    Unmodeled,
}

/// Narrows an `ObjectRef` to its `Range` payload, or a descriptive error —
/// `Union`/`.Areas(n)`/`.SpecialCells(...)` only make sense on a Range
/// object; a `Worksheet`/`Workbook` reference reaching one of them (e.g.
/// `Union(ws, Range("A1"))` where `ws` came from `Set ws = ActiveSheet`) is
/// a real VBA type error, not a case any of the three should silently
/// mishandle.
pub(super) fn expect_range_ref(obj: ObjectRef, context: &str) -> Result<RangeRef, String> {
    match obj {
        ObjectRef::Range(r) => Ok(r),
        ObjectRef::Collection(_) => Err(format!(
            "{}: expected a Range object, got a Collection reference",
            context
        )),
        ObjectRef::Dictionary(_) => Err(format!(
            "{}: expected a Range object, got a Dictionary reference",
            context
        )),
        ObjectRef::Class(_) => Err(format!(
            "{}: expected a Range object, got a class-module reference",
            context
        )),
        ObjectRef::Worksheet(_) => Err(format!(
            "{}: expected a Range object, got a Worksheet reference",
            context
        )),
        ObjectRef::Workbook | ObjectRef::HostWorkbook(_) => Err(format!(
            "{}: expected a Range object, got a Workbook reference",
            context
        )),
        ObjectRef::Table(table) => Err(format!(
            "{}: expected a Range object, got a {} reference",
            context,
            tables::table_type_name(&table)
        )),
        ObjectRef::Rule(rule) => Err(format!(
            "{}: expected a Range object, got a {} reference",
            context,
            range_rules::rule_type_name(&rule)
        )),
        ObjectRef::AutoFilter(_) => Err(format!(
            "{}: expected a Range object, got an AutoFilter reference",
            context
        )),
        ObjectRef::Sort(sort) => Err(format!(
            "{}: expected a Range object, got a {} reference",
            context,
            range_sort::sort_type_name(&sort)
        )),
        ObjectRef::Nothing => Err(OBJECT_NOT_SET.to_string()),
    }
}

/// `pending_style_copies`' shape (0.15.0-C1) -- destination cell -> source cell, per
/// sheet. Named to satisfy clippy's `type_complexity` lint, same convention as
/// `src/lib.rs`'s `StyleIndexMap`.
pub(crate) type StyleCopyMap = HashMap<String, HashMap<(u32, u32), (u32, u32)>>;

/// 0.15.0-B `set_style` fill request -- literal RGB/ARGB only, matching this phase's
/// scope decision (theme-relative color minting is 0.15.0-C's job; copying an existing
/// theme color forward when a fill isn't touched at all stays free, since `set_style`
/// only ever replaces a fill it was actually asked to touch). `color_argb` is already
/// normalized 8-hex-digit ARGB, same convention as `reader::FontEdit::color_argb` --
/// normalization from a caller-supplied 6-digit RGB happens at the Python-API boundary.
#[derive(Debug, Clone)]
pub struct FillEdit {
    pub color_argb: String,
}

/// One cell's accumulated `set_style` request (0.15.0-B) -- each field independently
/// `Option`, so a cell can receive font/fill/border/alignment/protection edits across
/// separate `set_style` calls before one save, all preserved. See
/// `Vm::pending_style_attrs`'s own doc comment for the merge-not-overwrite contract
/// `set_style_on_sheet` maintains when a cell already has a pending edit.
#[derive(Debug, Clone, Default)]
pub struct StyleAttrEdit {
    pub font: Option<reader::FontEdit>,
    pub fill: Option<FillEdit>,
    pub border: Option<reader::BorderEdit>,
    pub alignment: Option<reader::AlignmentEdit>,
    pub protection: Option<reader::ProtectionEdit>,
    /// A named-style-by-name request (0.15.0-C1) -- e.g. `"Hyperlink"`. Unlike the other
    /// five fields (which each touch one property of the cell's OWN direct `<xf>`), this
    /// one REPLACES the whole candidate `<xf>` with a clone of the referenced
    /// `<cellStyleXfs>` entry (plus `xfId` set to point at it) before any other pending
    /// field on this same edit is applied -- matching real Excel's own behavior of baking
    /// the named style's font/fill/border/numFmt/alignment/protection directly onto the
    /// cell's `<cellXfs>` entry rather than relying on `xfId`-based inheritance alone
    /// (confirmed against `fixture4`'s real `xfId="1"` cell, which also carries that
    /// style's own `fontId="2"` explicitly). No minting fallback: applying a name this
    /// file's `<cellStyles>` doesn't define is a `resolve_pending_style_attrs` error, not
    /// a new style creation (0.15.0-C's named-style CREATE is explicitly out of scope).
    pub named_style: Option<String>,
}

/// Merges `edit`'s fields onto `existing` in place -- shared by `set_style_on_sheet`
/// (per-cell), `set_row_style_on_sheet`, and `set_column_style_on_sheet` (0.15.0-C2),
/// since all three need the identical "don't overwrite a field already pending from an
/// earlier call" contract described on `StyleAttrEdit`'s own doc comment.
pub(super) fn merge_style_attr_edit(existing: &mut StyleAttrEdit, edit: &StyleAttrEdit) {
    if let Some(font) = &edit.font {
        existing
            .font
            .get_or_insert_with(Default::default)
            .merge_from(font);
    }
    if edit.fill.is_some() {
        existing.fill = edit.fill.clone();
    }
    if let Some(border) = &edit.border {
        existing
            .border
            .get_or_insert_with(Default::default)
            .merge_from(border);
    }
    if let Some(alignment) = &edit.alignment {
        existing
            .alignment
            .get_or_insert_with(Default::default)
            .merge_from(alignment);
    }
    if let Some(protection) = &edit.protection {
        existing
            .protection
            .get_or_insert_with(Default::default)
            .merge_from(protection);
    }
    if edit.named_style.is_some() {
        existing.named_style = edit.named_style.clone();
    }
}

#[derive(Clone)]
pub(super) struct FormulaPlan {
    pub(super) cells: Vec<(u32, u32, std::sync::Arc<formula::FormulaExpr>)>,
    pub(super) order: Vec<usize>,
    pub(super) position_to_index: HashMap<(u32, u32), usize>,
    pub(super) reverse: HashMap<(u32, u32), Vec<usize>>,
    pub(super) range_dependents: Vec<((u32, u32, u32, u32), usize)>,
    /// Every formula uses only functions whose inputs `reverse` and
    /// `range_dependents` list in full, so a value edit cannot change a result
    /// the plan does not know about.
    pub(super) value_edit_safe: bool,
    /// Single-cell edits tracked since the last recalculation.
    pub(super) tracked_edits: u32,
}

pub(super) const MAX_EDIT_HISTORY: usize = 128;

#[derive(Clone)]
pub(super) struct EditHistoryState {
    pub(super) sheets: HashMap<String, CellMap>,
    pub(super) active_sheet: String,
    pub(super) next_append_rows: HashMap<String, u32>,
    pub(super) formula_ast_cache: FormulaAstCache,
    pub(super) formula_plan: HashMap<String, FormulaPlan>,
    pub(super) formula_dirty_cells: HashMap<String, HashSet<(u32, u32)>>,
    pub(super) workbook_formula_dirty: HashMap<String, HashSet<(u32, u32)>>,
    pub(super) workbook_formula_tracking_valid: bool,
    pub(super) workbook_formula_structure_dirty: bool,
    pub(super) ooxml_structural_edit_dirty: bool,
    pub(super) spill_rects: HashMap<String, HashMap<(u32, u32), SpillRect>>,
    pub(super) cell_style_indices: crate::StyleIndexMap,
    pub(super) cell_number_formats: HashMap<String, HashMap<(u32, u32), String>>,
    pub(super) pending_number_formats: HashMap<String, HashMap<(u32, u32), String>>,
    pub(super) pending_style_attrs: HashMap<String, HashMap<(u32, u32), StyleAttrEdit>>,
    pub(super) pending_style_copies: StyleCopyMap,
    pub(super) rich_text_cells: HashMap<String, HashMap<(u32, u32), rich_text::RichTextCell>>,
}

/// One undo/redo step. A plain cell edit records only the cells it can touch
/// (`Cells`), so undo history no longer copies the whole workbook on every
/// edit; anything else keeps a full snapshot (`Full`).
#[derive(Clone)]
pub(super) enum EditHistoryEntry {
    Full(Box<EditHistoryState>),
    Cells(Box<CellEditDelta>),
}

/// The pre-edit contents of the cells one edit may change on one sheet: the
/// edited rectangle plus every spill range on that sheet (an edit can clear a
/// spill). Undoing swaps them back and returns the inverse delta for redo.
#[derive(Clone)]
pub(super) struct CellEditDelta {
    pub(super) sheet: String,
    pub(super) cells: Vec<((u32, u32), Option<CellContent>)>,
    pub(super) opaque_errors: HashSet<(u32, u32)>,
    pub(super) sort_permutation: Option<range_sort::SortPermutation>,
    pub(super) rich_text: HashMap<(u32, u32), rich_text::RichTextCell>,
    /// The parsed formulas among `cells`; a cell not listed had none.
    pub(super) asts: Vec<((u32, u32), CachedFormulaAst)>,
    pub(super) spill_rects: Option<HashMap<(u32, u32), SpillRect>>,
    pub(super) active_sheet: String,
    pub(super) next_append_rows: HashMap<String, u32>,
    pub(super) ooxml_structural_edit_dirty: bool,
}

#[derive(Clone)]
pub(super) struct EditTransaction {
    pub(super) state: EditHistoryState,
    pub(super) undo_len: usize,
}

/// Where a hyperlink created by `set_hyperlink_on_sheet` points.
#[derive(Debug, Clone, PartialEq)]
pub enum HyperlinkTarget {
    /// An external address (`https://...`, `mailto:...`, a file path), stored
    /// as a `TargetMode="External"` worksheet relationship.
    Url(String),
    /// A place in this workbook, e.g. `Sheet2!A1` or a defined name.
    Location(String),
}

/// A hyperlink to write on save: target plus optional tooltip and display text.
#[derive(Debug, Clone, PartialEq)]
pub struct HyperlinkSpec {
    pub target: HyperlinkTarget,
    pub tooltip: Option<String>,
    pub display: Option<String>,
}

/// What a conditional-format rule created by `add_conditional_format_on_sheet`
/// tests. Names follow the OOXML `cfRule/@type` values.
#[derive(Debug, Clone, PartialEq)]
pub enum ConditionalFormatKind {
    /// `cellIs`: compare the cell with one or two formulas (`between`).
    CellIs {
        operator: String,
        formula1: String,
        formula2: Option<String>,
    },
    /// `expression`: a formula written for the range's top-left cell.
    Expression {
        formula: String,
    },
    /// `containsText`, `notContainsText`, `beginsWith` or `endsWith`.
    Text {
        rule_type: String,
        text: String,
    },
    DuplicateValues,
    UniqueValues,
    /// `top10`: the top (or `bottom`) `rank` items, or `rank` percent.
    Top10 {
        rank: u32,
        percent: bool,
        bottom: bool,
    },
    /// `aboveAverage`; `above == false` highlights below-average values.
    AboveAverage {
        above: bool,
        equal: bool,
    },
    /// Two (min, max) or three (min, 50th percentile, max) ARGB colors.
    ColorScale {
        colors: Vec<String>,
    },
    /// A data bar in one ARGB color.
    DataBar {
        color: String,
    },
}

/// A conditional-format rule to write on save. `style` becomes a `<dxf>` in
/// `xl/styles.xml`; color scales and data bars carry their own colors instead.
#[derive(Debug, Clone, PartialEq)]
pub struct ConditionalFormatRule {
    pub sqref: Vec<MergeRect>,
    pub kind: ConditionalFormatKind,
    pub style: Option<crate::reader::ConditionalFormatStyle>,
    pub stop_if_true: bool,
}

/// A picture to embed on save (`add_image_on_sheet`), anchored at its
/// top-left cell and sized in pixels.
#[derive(Debug, Clone, PartialEq)]
pub struct ImageSpec {
    pub data: std::sync::Arc<Vec<u8>>,
    /// `png`, `jpeg` or `gif`: the media part's extension and content type.
    pub format: &'static str,
    pub row: u32,
    pub col: u32,
    pub width_px: u32,
    pub height_px: u32,
    pub description: Option<String>,
}

/// Detects a PNG, JPEG or GIF and reads its pixel size from the header.
pub fn image_format_and_size(data: &[u8]) -> Result<(&'static str, u32, u32), String> {
    if data.len() >= 24 && data.starts_with(b"\x89PNG\r\n\x1a\n") {
        let w = u32::from_be_bytes(data[16..20].try_into().unwrap());
        let h = u32::from_be_bytes(data[20..24].try_into().unwrap());
        return Ok(("png", w, h));
    }
    if data.len() >= 10 && (data.starts_with(b"GIF87a") || data.starts_with(b"GIF89a")) {
        let w = u16::from_le_bytes([data[6], data[7]]) as u32;
        let h = u16::from_le_bytes([data[8], data[9]]) as u32;
        return Ok(("gif", w, h));
    }
    if data.starts_with(&[0xFF, 0xD8]) {
        let mut i = 2;
        while i + 9 < data.len() {
            if data[i] != 0xFF {
                i += 1;
                continue;
            }
            let marker = data[i + 1];
            if marker == 0xFF {
                i += 1;
                continue;
            }
            let len = u16::from_be_bytes([data[i + 2], data[i + 3]]) as usize;
            // SOF0..SOF15 carry the frame size, except DHT (C4), JPG (C8), DAC (CC).
            if (0xC0..=0xCF).contains(&marker) && !matches!(marker, 0xC4 | 0xC8 | 0xCC) {
                let h = u16::from_be_bytes([data[i + 5], data[i + 6]]) as u32;
                let w = u16::from_be_bytes([data[i + 7], data[i + 8]]) as u32;
                return Ok(("jpeg", w, h));
            }
            i += 2 + len;
        }
        return Err("JPEG image has no frame header".into());
    }
    Err("image must be PNG, JPEG or GIF".into())
}

/// A legacy cell note ("comment" in openpyxl and the OOXML part name): the
/// text Excel shows in the yellow box and the author shown in its status line.
#[derive(Debug, Clone, PartialEq)]
pub struct CommentSpec {
    pub text: String,
    pub author: String,
}

/// One procedure's local variables, parked while a callee runs. See
/// `Vm::suspended_frames`.
#[derive(Clone, Default)]
pub(super) struct LocalFrame {
    pub(super) variables: HashMap<String, Variant>,
    pub(super) object_variables: HashMap<String, ObjectRef>,
    pub(super) object_variable_types: HashMap<String, String>,
    pub(super) object_arrays: HashMap<String, ObjectArray>,
}

/// The search settings of one `Range.Find`, kept for `FindNext`.
#[derive(Clone, Debug)]
pub(super) struct FindSettings {
    pub(super) what: String,
    pub(super) formulas: bool,
    pub(super) whole: bool,
    pub(super) by_columns: bool,
    pub(super) match_case: bool,
}

impl FindSettings {
    /// A test for one cell, with the pattern and a text buffer built once for
    /// the whole search.
    pub(super) fn matcher(&self) -> impl FnMut(&CellContent) -> bool + '_ {
        let fold_into = |text: &str, out: &mut Vec<char>, match_case: bool| {
            out.clear();
            if match_case {
                out.extend(text.chars());
            } else if text.is_ascii() {
                out.extend(text.bytes().map(|b| b.to_ascii_lowercase() as char));
            } else {
                out.extend(text.to_lowercase().chars());
            }
        };
        let mut pattern = Vec::new();
        fold_into(&self.what, &mut pattern, self.match_case);
        let literal = !pattern.iter().any(|c| matches!(c, '*' | '?' | '~'));
        if !self.whole && !literal {
            pattern.insert(0, '*');
            pattern.push('*');
        }
        let mut buffer = Vec::new();
        // A whole-cell search for plain ASCII text compares the text in
        // place, and numbers are formatted into one reused string.
        let plain = literal && self.whole && self.what.is_ascii();
        let mut number = String::new();
        move |content| {
            let owned;
            let text: &str = match (&content.formula, self.formulas) {
                (Some(formula), true) => formula,
                _ => match &content.value {
                    Variant::Empty => return false,
                    Variant::Str(text) => text,
                    Variant::Integer(n) => {
                        number.clear();
                        let _ = std::fmt::Write::write_fmt(&mut number, format_args!("{n}"));
                        &number
                    }
                    value => {
                        owned = vba_to_str(value);
                        &owned
                    }
                },
            };
            if plain && text.is_ascii() {
                return if self.match_case {
                    text == self.what
                } else {
                    text.eq_ignore_ascii_case(&self.what)
                };
            }
            fold_into(text, &mut buffer, self.match_case);
            match (literal, self.whole, pattern.first()) {
                (false, ..) => find_wildcard_match(&buffer, &pattern),
                (true, true, _) => buffer == pattern,
                (true, false, None) => true,
                (true, false, Some(&head)) => buffer
                    .windows(pattern.len())
                    .any(|window| window[0] == head && window == pattern.as_slice()),
            }
        }
    }
}

/// Excel's Find/Replace wildcards: `*` any run, `?` one character, `~`
/// escapes the next character.
pub(super) fn find_wildcard_match(text: &[char], pattern: &[char]) -> bool {
    match pattern.split_first() {
        None => text.is_empty(),
        Some(('*', rest)) => (0..=text.len()).any(|skip| find_wildcard_match(&text[skip..], rest)),
        Some(('?', rest)) => !text.is_empty() && find_wildcard_match(&text[1..], rest),
        Some(('~', rest)) if !rest.is_empty() => {
            text.first() == rest.first() && find_wildcard_match(&text[1..], &rest[1..])
        }
        Some((c, rest)) => text.first() == Some(c) && find_wildcard_match(&text[1..], rest),
    }
}
