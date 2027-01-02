use super::*;

/// A procedure's own `On Error` state — real VBA scopes this per Sub/
/// Function, not globally, which is exactly what `Vm::call_stack` models by
/// giving each `CallFrame` its own `ErrorMode`. Consumed (reset to
/// `Disabled`) the moment a `GoTo` handler actually fires, matching real
/// VBA: a second failure while already inside the handler (without the
/// handler itself running a fresh `On Error`) propagates to the caller
/// instead of re-entering the same handler.
#[derive(Debug, Clone, PartialEq)]
#[doc(hidden)]
pub enum ErrorMode {
    Disabled,
    ResumeNext,
    GoTo(String),
}

/// One entry in `Vm::call_stack` — the currently-executing procedure's name
/// (for future diagnostics; not yet surfaced anywhere, so genuinely unread —
/// confirmed by removing the `allow` and rebuilding, which reintroduces the
/// dead-code warning) and its own `ErrorMode`.
#[derive(Debug, Clone)]
#[doc(hidden)]
pub struct CallFrame {
    #[allow(dead_code)]
    pub procedure_name: String,
    pub error_mode: ErrorMode,
}

/// An `On Error GoTo` handler that ends in `Resume` / `Resume Next`, kept
/// while a block statement runs: an error inside the block runs the handler
/// there, so that resuming continues the loop instead of leaving it.
#[derive(Clone)]
#[doc(hidden)]
pub struct ResumeHandler {
    /// Call depth of the procedure that owns the handler.
    pub depth: usize,
    pub label: String,
    pub body: std::sync::Arc<[SpannedStmt]>,
    /// How falling off the end of the handler leaves the procedure.
    pub exit: ExitKind,
}

/// The full set of values `Err.Raise` supplies — real VBA's own five
/// `Err` properties, minus `Number`/`Description`'s own doc (see
/// `Vm::err_number`) since those two aren't new here.
#[derive(Debug, Clone)]
#[doc(hidden)]
pub struct RaisedError {
    pub number: i64,
    pub description: String,
    pub source: String,
    pub help_file: String,
    pub help_context: i64,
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

#[doc(hidden)]
pub const DEFAULT_MAX_TRACE_BYTES: usize = 256 * 1024;

#[doc(hidden)]
pub const BYREF_ARRAY_PREFIX: &str = "__elixcee_byref_array__";

#[doc(hidden)]
pub const BYREF_RECORD_PREFIX: &str = "__elixcee_byref_record__";

#[doc(hidden)]
pub const BYREF_RECORD_ARRAY_PREFIX: &str = "__elixcee_byref_record_array__";

#[doc(hidden)]
pub const BYREF_PROPERTY_PREFIX: &str = "__elixcee_byref_property__";

#[derive(Debug, Clone, Copy)]
#[doc(hidden)]
pub enum ByRefArrayOwner<'a> {
    Local(&'a str),
    Module(Option<&'a str>, &'a str),
}

impl RuntimeFailureKind {
    #[doc(hidden)]
    pub fn from_message(message: &str) -> Self {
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
#[doc(hidden)]
pub type MergeRect = ((u32, u32), (u32, u32));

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
    AutoFilter(AutoFilterRef),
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

#[derive(Debug, Clone, PartialEq)]
#[doc(hidden)]
pub struct CollectionEntry {
    pub value: CollectionValue,
    pub key: Option<String>,
}

#[derive(Debug, Clone, PartialEq)]
#[doc(hidden)]
pub enum CollectionValue {
    Scalar(Variant),
    Object(ObjectRef),
}

#[derive(Debug, Clone, PartialEq)]
#[doc(hidden)]
pub struct DictionaryEntry {
    pub key: String,
    pub value: CollectionValue,
}

#[derive(Debug, Clone, Default, PartialEq)]
#[doc(hidden)]
pub struct VbaDictionary {
    /// In insertion order. Change only through the methods below, which
    /// keep `index` in step.
    pub entries: Vec<DictionaryEntry>,
    pub compare_mode: i64,
    /// Normalized key to position in `entries`.
    index: HashMap<String, usize>,
}

impl VbaDictionary {
    #[doc(hidden)]
    pub fn position(&self, key: &str) -> Option<usize> {
        self.index.get(key).copied()
    }

    /// Appends an entry whose key is not already present.
    #[doc(hidden)]
    pub fn push(&mut self, entry: DictionaryEntry) {
        self.index.insert(entry.key.clone(), self.entries.len());
        self.entries.push(entry);
    }

    #[doc(hidden)]
    pub fn remove(&mut self, position: usize) {
        let removed = self.entries.remove(position);
        self.index.remove(&removed.key);
        for later in self.index.values_mut() {
            if *later > position {
                *later -= 1;
            }
        }
    }

    #[doc(hidden)]
    pub fn clear(&mut self) {
        self.entries.clear();
        self.index.clear();
    }
}

#[derive(Debug, Clone)]
#[doc(hidden)]
pub enum RuntimeArg {
    Scalar(Variant),
    Object(ObjectRef),
}

#[doc(hidden)]
pub fn normalize_named_args<'a>(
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

#[doc(hidden)]
pub fn normalize_optional_args(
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

/// A declared scalar type whose values are converted on every assignment.
/// `Date` and `Variant` are not converted (`Date` is recorded so that
/// `TypeName` can report it in the Excel-compatible mode).
#[doc(hidden)]
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ScalarType {
    Byte,
    Integer,
    Long,
    LongLong,
    Single,
    Double,
    Currency,
    Boolean,
    Str,
    Date,
}

#[doc(hidden)]
pub fn scalar_type(name: &str) -> Option<ScalarType> {
    use ScalarType::*;
    [
        ("byte", Byte),
        ("integer", Integer),
        ("long", Long),
        ("longlong", LongLong),
        ("single", Single),
        ("double", Double),
        ("currency", Currency),
        ("boolean", Boolean),
        ("string", Str),
        ("date", Date),
    ]
    .into_iter()
    .find(|(n, _)| name.eq_ignore_ascii_case(n))
    .map(|(_, ty)| ty)
}

/// Converts `value` for a variable declared `As <ty>`, raising VBA's own
/// Overflow / Type mismatch / Invalid use of Null.
#[doc(hidden)]
#[inline]
pub fn coerce_to_scalar_type(
    value: Variant,
    ty: ScalarType,
    locale: formula::FormulaLocale,
) -> Result<Variant, String> {
    // Values that already have the declared type, the common case.
    match (&value, ty) {
        (Variant::Integer(n), ScalarType::Long)
            if (i32::MIN as i64..=i32::MAX as i64).contains(n) =>
        {
            Ok(value)
        }
        (Variant::Float(_), ScalarType::Double) | (Variant::Str(_), ScalarType::Str) => Ok(value),
        (_, ScalarType::Date) => Ok(value),
        _ => convert_to_scalar_type(value, ty, locale),
    }
}

fn convert_to_scalar_type(
    value: Variant,
    ty: ScalarType,
    locale: formula::FormulaLocale,
) -> Result<Variant, String> {
    match &value {
        Variant::Null => return Err("Invalid use of Null".into()),
        Variant::Array(_) | Variant::VbaArray(_) | Variant::Record(_) | Variant::Error(_) => {
            return Err("Type mismatch".into());
        }
        _ => {}
    }
    let (lower, upper) = match ty {
        ScalarType::Str => return Ok(Variant::Str(vba_to_str(&value).into())),
        ScalarType::Date => return Ok(value),
        ScalarType::Currency => return coerce_currency(&value, locale),
        ScalarType::Boolean => {
            return match &value {
                Variant::Boolean(_) => Ok(value),
                Variant::Str(text) if text.eq_ignore_ascii_case("true") => {
                    Ok(Variant::Boolean(true))
                }
                Variant::Str(text) if text.eq_ignore_ascii_case("false") => {
                    Ok(Variant::Boolean(false))
                }
                _ => Ok(Variant::Boolean(coerce_vba_numeric(&value, locale)? != 0.0)),
            };
        }
        ScalarType::Single | ScalarType::Double => {
            return Ok(Variant::Float(coerce_vba_numeric(&value, locale)?));
        }
        ScalarType::Byte => (0, 255),
        ScalarType::Integer => (i16::MIN as i64, i16::MAX as i64),
        ScalarType::Long => (i32::MIN as i64, i32::MAX as i64),
        ScalarType::LongLong => (i64::MIN, i64::MAX),
    };
    if let Variant::Integer(n) = value
        && (lower..=upper).contains(&n)
    {
        return Ok(value);
    }
    round_into_range(coerce_vba_numeric(&value, locale)?, lower, upper).map(Variant::Integer)
}

/// `number` rounded to the nearest whole number, ties to even, or Overflow
/// when that is outside `lower..=upper`.
fn round_into_range(number: f64, lower: i64, upper: i64) -> Result<i64, String> {
    let number = number.round_ties_even();
    if !(number >= lower as f64 && number <= upper as f64) {
        return Err("Overflow".into());
    }
    Ok(number as i64)
}

#[doc(hidden)]
pub fn coerce_declared_argument(
    value: Variant,
    type_name: Option<&str>,
    locale: formula::FormulaLocale,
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
        "currency" => coerce_currency(&value, locale),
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
#[doc(hidden)]
pub struct VbaCollection {
    /// In collection order. Add and remove only through the methods below,
    /// which keep `keys` in step.
    pub items: Vec<CollectionEntry>,
    /// Lowercased key (keys compare ignoring ASCII case) to position.
    keys: HashMap<String, usize>,
}

impl VbaCollection {
    #[doc(hidden)]
    pub fn key_position(&self, key: &str) -> Option<usize> {
        self.keys.get(&key.to_ascii_lowercase()).copied()
    }

    /// Inserts an entry whose key, if any, is not already present.
    #[doc(hidden)]
    pub fn insert(&mut self, position: usize, entry: CollectionEntry) {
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

    #[doc(hidden)]
    pub fn remove(&mut self, position: usize) {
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
#[doc(hidden)]
pub struct ClassDefinition {
    pub fields: HashMap<String, ClassFieldDef>,
    pub methods: HashMap<String, SubDef>,
    pub functions: HashMap<String, FuncDef>,
    pub properties: HashMap<(String, PropertyKind), PropertyDef>,
    pub implements: Vec<String>,
    pub events: HashMap<String, EventDef>,
}

#[derive(Debug, Clone)]
#[doc(hidden)]
pub struct ClassInstance {
    pub class_name: String,
    pub fields: HashMap<String, Variant>,
    pub object_fields: HashMap<String, ObjectRef>,
}

#[derive(Debug, Clone)]
#[doc(hidden)]
pub struct ObjectArray {
    pub bounds: Vec<ArrayBound>,
    pub class_name: String,
    pub elements: Vec<ObjectRef>,
}

/// Real VBA's error 91 text, raised for any member access through an object
/// variable that holds no live reference. One constant rather than the
/// literal repeated per call site, so the wording can't drift between the
/// read path, the write path and the `.Copy`/sheet-qualifier paths.
pub const OBJECT_NOT_SET: &str = "Object variable or With block variable not set";

#[doc(hidden)]
pub const COLLECTION_INVALID_INDEX: &str = "Invalid procedure call or argument";

#[doc(hidden)]
pub const COLLECTION_DUPLICATE_KEY: &str =
    "This key is already associated with an element of this collection";
/// Default `Err.Description` text for a well-known VBA error number — what
/// real VBA fills in automatically when `Err.Raise <number>` is called
/// without an explicit description. Only covers the numbers
/// `classify_vba_error_number` below confidently matches; anything else
/// gets 1004's own generic text, real VBA's own catch-all.
#[doc(hidden)]
pub fn default_description_for_vba_error_number(number: i64) -> &'static str {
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
#[doc(hidden)]
pub fn classify_vba_error_number(msg: &str) -> (i64, String) {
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
    } else if msg.starts_with("Sheet '") && msg.ends_with("' not found") {
        Some(9)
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
#[doc(hidden)]
pub enum WithValue {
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

/// One procedure's local variables, parked while a callee runs. See
/// `Vm::suspended_frames`.
#[derive(Clone, Default)]
#[doc(hidden)]
pub struct LocalFrame {
    pub variables: VariableMap,
    pub typed_locals: foldhash::HashMap<String, ScalarType>,
    pub object_variables: HashMap<String, ObjectRef>,
    pub object_variable_types: HashMap<String, String>,
    pub object_arrays: HashMap<String, ObjectArray>,
}

/// `Worksheet.Sort`, `ListObject.Sort`, their `SortFields`, or one field.
#[derive(Debug, Clone, PartialEq)]
pub struct SortRef {
    /// Lowercase sheet key.
    pub sheet: String,
    /// The table's internal name for `ListObject.Sort`.
    pub table: Option<String>,
    pub kind: SortKind,
}

#[derive(Debug, Clone, Copy, PartialEq)]
pub enum SortKind {
    Sort,
    SortFields,
    /// The 0-based position of a field in `SortFields`.
    SortField(usize),
}

#[doc(hidden)]
pub fn sort_type_name(sort: &SortRef) -> &'static str {
    match sort.kind {
        SortKind::Sort => "Sort",
        SortKind::SortFields => "SortFields",
        SortKind::SortField(_) => "SortField",
    }
}

/// The `AutoFilter` object of a worksheet (`table: None`) or of a table.
#[derive(Debug, Clone, PartialEq)]
pub struct AutoFilterRef {
    pub sheet: String,
    pub table: Option<String>,
}

/// A rule object reached from a Range.
#[derive(Debug, Clone, PartialEq)]
pub enum RuleRef {
    /// `r.Validation`
    Validation(RangeRef),
    /// `r.FormatConditions`
    FormatConditions(RangeRef),
    /// `r.FormatConditions.Add(...)` / `r.FormatConditions(i)`: index into
    /// `Vm::new_conditional_formats[sheet]`.
    FormatCondition { sheet: String, index: usize },
    /// `r.Borders` (`index` None) or `r.Borders(xlEdgeBottom)`.
    Borders { range: RangeRef, index: Option<i64> },
    /// `ws.PageSetup` (sheet key).
    PageSetup(String),
    /// `ws.Tab` (sheet key).
    Tab(String),
    /// `ws.Hyperlinks` (sheet key).
    Hyperlinks(String),
    /// `ThisWorkbook.Names` (`None`) or `ws.Names` (sheet key).
    Names(Option<String>),
}

#[doc(hidden)]
pub fn rule_type_name(rule: &RuleRef) -> &'static str {
    match rule {
        RuleRef::Validation(_) => "Validation",
        RuleRef::FormatConditions(_) => "FormatConditions",
        RuleRef::FormatCondition { .. } => "FormatCondition",
        RuleRef::Borders { index: None, .. } => "Borders",
        RuleRef::Borders { .. } => "Border",
        RuleRef::PageSetup(_) => "PageSetup",
        RuleRef::Names(_) => "Names",
        RuleRef::Tab(_) => "Tab",
        RuleRef::Hyperlinks(_) => "Hyperlinks",
    }
}

/// A table object reached from a worksheet.
#[derive(Debug, Clone, PartialEq)]
pub enum TableRef {
    /// `ws.ListObjects`
    ListObjects(String),
    /// `ws.ListObjects("Sales")` / `ws.ListObjects(1)`
    ListObject { sheet: String, name: String },
    /// `lo.ListRows`
    ListRows { sheet: String, name: String },
    /// `lo.ListColumns`
    ListColumns { sheet: String, name: String },
    /// `lo.ListRows(i)`: 1-based data row.
    ListRow {
        sheet: String,
        name: String,
        index: u32,
    },
    /// `lo.ListColumns(i)` / `lo.ListColumns("Amount")`: 1-based column.
    ListColumn {
        sheet: String,
        name: String,
        index: u32,
    },
}

#[doc(hidden)]
pub fn table_type_name(table: &TableRef) -> &'static str {
    match table {
        TableRef::ListObjects(_) => "ListObjects",
        TableRef::ListObject { .. } => "ListObject",
        TableRef::ListRows { .. } => "ListRows",
        TableRef::ListColumns { .. } => "ListColumns",
        TableRef::ListRow { .. } => "ListRow",
        TableRef::ListColumn { .. } => "ListColumn",
    }
}

/// Marks a formula written in R1C1 notation until it is stored.
#[doc(hidden)]
pub const R1C1_MARK: char = '\u{1}';

impl ObjectRef {
    /// Whether the spreadsheet model, not the language runtime, owns the
    /// members of this object.
    #[doc(hidden)]
    pub fn is_excel(&self) -> bool {
        !matches!(
            self,
            ObjectRef::Nothing
                | ObjectRef::Collection(_)
                | ObjectRef::Dictionary(_)
                | ObjectRef::Class(_)
        )
    }

    /// Whether `<var>.<field> = value` goes to the spreadsheet model.
    #[doc(hidden)]
    pub fn takes_excel_properties(&self) -> bool {
        matches!(
            self,
            ObjectRef::Worksheet(_)
                | ObjectRef::Table(_)
                | ObjectRef::Rule(_)
                | ObjectRef::Sort(_)
                | ObjectRef::Range(_)
        )
    }
}

#[cfg(kani)]
mod proofs {
    use super::*;

    /// The ranges of `Byte`, `Integer` and `Long`.
    fn integer_range() -> (i64, i64) {
        match kani::any::<u8>() % 3 {
            0 => (0, 255),
            1 => (i64::from(i16::MIN), i64::from(i16::MAX)),
            _ => (i64::from(i32::MIN), i64::from(i32::MAX)),
        }
    }

    // The proofs call the rounding step itself: going through
    // `coerce_to_scalar_type` pulls float formatting into the model, which
    // CBMC does not finish.

    /// A whole number is kept exactly when it fits, and overflows otherwise.
    #[kani::proof]
    fn whole_numbers_are_kept_or_overflow() {
        let (lower, upper) = integer_range();
        let n: i16 = kani::any();
        let shift: u8 = kani::any();
        kani::assume(shift <= 24);
        let n = i64::from(n) << shift;
        match round_into_range(n as f64, lower, upper) {
            Ok(kept) => assert!(kept == n && n >= lower && n <= upper),
            Err(_) => assert!(n < lower || n > upper),
        }
    }

    /// A Double rounds to the nearest whole number that fits, or overflows.
    #[kani::proof]
    fn doubles_round_or_overflow() {
        let (lower, upper) = integer_range();
        let value: f64 = kani::any();
        match round_into_range(value, lower, upper) {
            Ok(kept) => {
                assert!(kept >= lower && kept <= upper);
                assert!((kept as f64 - value).abs() <= 0.5);
            }
            Err(_) => assert!(
                value.is_nan() || value <= lower as f64 - 0.5 || value >= upper as f64 + 0.5
            ),
        }
    }
}
