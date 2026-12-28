//! The two halves of a [`Vm`]'s private state: what the VBA language needs to
//! run, and what the spreadsheet model needs. The public fields of `Vm`
//! stay on `Vm` itself.
//!
//! [`Vm`]: super::Vm

use super::*;

/// State of the VBA language runtime. Nothing here knows about worksheets.
#[derive(Clone)]
pub(super) struct VbaState {
    /// Locale for number, date and currency text conversions.
    pub(super) formula_locale: formula::FormulaLocale,
    pub(super) currency_locals: HashSet<String>,
    /// Immutable module-level constants, keyed by `(module scope, name)`.
    /// They stay separate from `variables` so VBA cannot accidentally assign
    /// through the ordinary mutable-variable path.
    pub(super) module_constants: HashMap<(Option<String>, String), Variant>,
    /// Mutable standard-module variables, keyed by module scope and name.
    /// Unlike procedure locals, these values survive calls and are not exposed
    /// through the public local-variable map.
    pub(super) module_variables: HashMap<(Option<String>, String), Variant>,
    /// Object references declared at standard-module scope, kept separately
    /// from procedure-local object bindings so `Set` state survives calls.
    pub(super) module_object_variables: HashMap<(Option<String>, String), ObjectRef>,
    pub(super) module_object_types: HashMap<(Option<String>, String), String>,
    /// Module scope of the currently executing standard/class procedure.
    /// Bare UDT names resolve against this module before the compatibility
    /// fallback to the flat type namespace.
    pub(super) current_module_scope: Option<String>,
    /// Every MsgBox message shown during the current `run_sub` call, in
    /// order — populated regardless of `print_msgbox`, so callers (e.g. the
    /// `--json` CLI path) can surface them without relying on stdout
    /// printing. Cleared at the start of each `run_sub`; use
    /// `take_messages()` to read (and drain) it. Private so external callers
    /// can't mutate it directly.
    pub(super) msgbox_log: Vec<String>,
    /// `Debug.Print` records, kept separate from MsgBox and stdout.
    pub(super) debug_output: Vec<String>,
    /// Unmodeled statements reached during the current run, one entry per
    /// (span, reason). Cleared at the start of each run.
    pub(super) skipped: Vec<SkippedStatement>,
    /// Skipped statements past `MAX_SKIPPED_STATEMENTS` distinct entries.
    pub(super) skipped_overflow: u64,
    pub(super) debug_output_bytes: usize,
    pub(super) debug_output_truncated: bool,
    /// Opt-in, bounded, redaction-safe execution trace.
    pub(super) trace_events: Vec<TraceEvent>,
    pub(super) trace_execution_id: Option<String>,
    pub(super) trace_source_hash: Option<String>,
    pub(super) trace_max_events: usize,
    pub(super) trace_max_bytes: usize,
    pub(super) trace_bytes: usize,
    pub(super) trace_truncated: bool,
    /// Span of the statement currently executing (set on every `exec_stmt`
    /// call, at every nesting level) — so a caller can locate where a
    /// runtime error happened via `current_span()` after `run_sub` fails.
    /// `None` until the first statement actually starts executing (e.g. a
    /// "Sub not found" failure happens before this is ever set).
    pub(super) current_span: Option<SourceSpan>,
    /// Structured category for the most recent uncaught execution failure.
    /// The string returned by `run_sub` remains the human-facing contract;
    /// machine-readable consumers can use this side channel instead.
    pub(super) last_runtime_failure: Option<RuntimeFailureKind>,
    pub(super) last_argument_failure: Option<ArgumentFailure>,
    pub(super) last_error_evidence: Option<ErrorEvidence>,
    /// Non-zero while an explicit event is being dispatched. A nested event
    /// is suppressed rather than recursively re-entering VBA.
    pub(super) event_dispatch_depth: usize,
    /// Pending unconditional jump target (`GoTo <label>`).
    pub(super) pending_goto: Option<String>,
    /// One frame per currently-executing Sub/Function call, innermost last —
    /// pushed/popped around every `call_sub_def`/`call_func_def` invocation
    /// (including the entrypoint's own call, so this is never empty while a
    /// statement is executing). Each frame's own `error_mode` is what makes
    /// `On Error GoTo`/`Resume Next` a per-procedure scope instead of a
    /// single VM-wide flag a callee could see and mistakenly resolve its
    /// label against — see `exec_body`'s doc comment for the bug this
    /// replaced.
    pub(super) call_stack: Vec<CallFrame>,
    /// Immutable standard-module procedures are shared across calls and VM forks.
    /// The AST remains owned by the VM, but a call only clones an `Arc` handle.
    pub(super) user_funcs: HashMap<String, Arc<FuncDef>>,
    pub(super) user_subs: HashMap<String, Arc<SubDef>>,
    /// Exported VBA class modules, kept outside the flat standard-module
    /// procedure namespace.
    pub(super) class_defs: HashMap<String, ClassDefinition>,
    /// Active receiver stack for nested class method/function calls.
    pub(super) current_class_instances: Vec<u64>,
    /// User-defined types: lowercase type name → vec of (field_name, vba_type).
    pub(super) type_defs: HashMap<String, Vec<(String, String)>>,
    /// Cooperative cancellation flag shared with a host or CLI watcher.
    /// `None` preserves the zero-overhead default for direct Rust callers.
    pub(super) cancellation: Option<Arc<std::sync::atomic::AtomicBool>>,
    pub(super) instruction_count: u64,
    pub(super) retained_bytes: u64,
    /// Canonical directory `Dir` may list (see `Vm::allow_dir`). `None`, the
    /// default, makes `Dir` a blocked external effect.
    pub(super) dir_base: Option<std::path::PathBuf>,
    pub(super) dir_listing: Option<host_io::DirListing>,
    /// Prototype host application (see `host_object.rs`).
    pub(super) host: Option<host_object::SharedHost>,
    /// Class module names as written (`TypeName` of an instance), keyed by
    /// the lowercase name `class_defs` uses.
    pub(super) class_display_names: HashMap<String, String>,
    /// Counts outer-loop iterations across `For`/`ForEach`/`DoLoop` so the
    /// deadline is only actually checked (a real `Instant::now()` call)
    /// every 256th iteration, not every one.
    pub(super) loop_iters: u64,
    /// Set immediately before returning an `Err` for a resolution failure
    /// (missing worksheet/workbook, array out of bounds) — a side channel
    /// read by `diagnose` after `run_sub`/`run_sub_multi` fails, same
    /// pattern as `current_span`. Cleared at the start of each `run_sub`.
    pub(super) last_resolution_failure: Option<ResolutionFailureKind>,
    /// `Set`-assigned object variables (Milestone B7c) — lowercase name →
    /// `ObjectRef`, a namespace deliberately separate from `Vm::variables`
    /// (`Variant`s), matching VBA's own distinction between plain `=` and
    /// `Set`. Because the *cells themselves* live in `ExcelState::sheets` (keyed by
    /// coordinates, not by variable), storing the same `RangeRef` — sheet +
    /// area coordinates, nothing else — in two variables already gives
    /// real `Set` reference semantics for free: a write through one
    /// variable is a write to the shared cell store, immediately visible
    /// through the other. No `Rc<RefCell<_>>` indirection needed.
    pub(super) object_variables: HashMap<String, ObjectRef>,
    /// Declared object type for each object variable. This preserves the
    /// static receiver type needed for VBA interface dispatch.
    pub(super) object_variable_types: HashMap<String, String>,
    /// Built-in VBA Collection storage, keyed by stable VM-local identity.
    /// Object variables hold only the identity, so aliases observe the same
    /// Add/Remove operations. `Vm::clone` deep-clones this map, preserving
    /// the public fork-isolation contract.
    pub(super) collections: HashMap<u64, VbaCollection>,
    pub(super) next_collection_id: u64,
    pub(super) dictionaries: HashMap<u64, VbaDictionary>,
    pub(super) next_dictionary_id: u64,
    pub(super) class_instances: HashMap<u64, ClassInstance>,
    pub(super) next_class_instance_id: u64,
    pub(super) object_arrays: HashMap<String, ObjectArray>,
    /// Local-variable frames of the procedures that are suspended while a
    /// callee runs, outermost first. VBA locals are procedure-scoped: each
    /// call starts with empty `variables`/`object_variables`/
    /// `object_variable_types`/`object_arrays` maps, and the caller's maps
    /// are parked here until the callee returns. The entry procedure of a
    /// run executes in the top-level maps, so its locals stay readable
    /// through the public `variables` field afterwards.
    pub(super) suspended_frames: Vec<LocalFrame>,
    /// `Public` standard-module variables by lowercase name, mapped to the
    /// module scope that declared them (first declaration wins). They are
    /// visible from every module, as in VBA, after the caller's own module.
    pub(super) public_module_variable_scopes: HashMap<String, Option<String>>,
    pub(super) terminating_classes: HashSet<u64>,
    pub(super) gc_running: bool,
    /// Pending object-graph mutations are collected in bounded batches.
    pub(super) gc_pending_mutations: u16,
    pub(super) deferred_gc_error: Option<String>,
    /// Temporary GC roots held while a Collection For Each snapshot is
    /// executing. The loop body may clear the source variable, but object
    /// entries scheduled for later iterations must remain live.
    pub(super) collection_iteration_roots: Vec<u64>,
    /// Runtime `With` stack — the already-evaluated target of each active
    /// `With` block, innermost last. Pushed on block entry, popped on exit
    /// (including on `Exit Sub`/`Exit For` and on a runtime error, so it
    /// can't leak into whatever runs next), which is what makes nesting
    /// restore the outer target exactly. Every bare `.member` statement or
    /// expression resolves against `last()`, wherever in the AST it sits.
    pub(super) with_stack: Vec<WithValue>,
    /// Names of Optional parameters omitted in each active call frame.
    /// This is deliberately separate from `Variant::Empty`: `IsMissing` is
    /// about call-site omission, not the current value of a variable.
    pub(super) missing_parameter_frames: Vec<HashSet<String>>,
    /// Active scalar ByRef aliases. Each map is one procedure frame and maps
    /// its local parameter name to the caller's lvalue. The interpreter keeps
    /// the existing variable map for compatibility, then synchronizes these
    /// aliases at statement boundaries so `Call Add(x, x)` observes the same
    /// storage rather than two copied values.
    pub(super) byref_aliases: Vec<HashMap<String, String>>,
    /// Active object ByRef aliases. Object identity is stored separately in
    /// `object_variables`, so object references do not share the scalar
    /// Variant alias map.
    pub(super) object_byref_aliases: Vec<HashMap<String, String>>,
    /// Persistent values for procedure-local `Static` declarations.
    pub(super) static_variables: HashMap<(String, String), Variant>,
    /// Static names registered by the currently executing procedure frames.
    pub(super) active_static_names: Vec<Vec<String>>,
    /// Real VBA `Err.Number` — the runtime error number of the most recent
    /// failure caught by `On Error Resume Next`/`On Error GoTo <label>`, or
    /// set directly by `Err.Raise`. 0 means no error since the start of
    /// this `run_sub` call or the last `Err.Clear`. See
    /// `classify_vba_error_number` for which numbers are a confirmed match
    /// against Microsoft's own long-stable, publicly documented VBA
    /// runtime error constants versus a disclosed default (1004) for
    /// conditions elixcee itself raises that don't map to one of those.
    pub(super) err_number: i64,
    /// Real VBA `Err.Description`, paired with `err_number`.
    pub(super) err_description: String,
    /// Real VBA `Err.Source` — "" unless the most recent error was raised
    /// via `Err.Raise` with an explicit Source argument. This project
    /// doesn't model a VBA project/class name, so an internally-raised
    /// runtime error (division by zero, subscript out of range, ...) never
    /// sets this to anything but "".
    pub(super) err_source: String,
    /// Real VBA `Err.HelpFile` — "" unless set by `Err.Raise`.
    pub(super) err_help_file: String,
    /// Real VBA `Err.HelpContext` — 0 unless set by `Err.Raise`.
    pub(super) err_help_context: i64,
    /// Set by `Err.Raise` immediately before it returns its `Err(String)`,
    /// so the next `On Error Resume Next`/`On Error GoTo` catch site uses
    /// the number/description/source/help-file/help-context the user
    /// actually raised instead of running that message text back through
    /// `classify_vba_error_number` (which would misclassify it as a
    /// generic 1004, since a raised description is arbitrary user text,
    /// not one of elixcee's own known message strings). Taken (cleared) by
    /// the first catch site that consumes it.
    pub(super) pending_raised_error: Option<RaisedError>,
    /// The current module's `Option Base` value (real VBA: 0 or 1),
    /// default 0. Set from `Program::option_base` at the start of
    /// `run_sub`/`run_sub_multi` — see `eval_array_bounds`. `run_sub_multi`
    /// takes the first module that sets one rather than modeling true
    /// per-module `Option Base` scoping (this codebase's execution model
    /// is already a single flat `Vm` across all loaded modules).
    pub(super) option_base: i64,
    /// Active module's string comparison mode. `Legacy` keeps the historical
    /// case-insensitive behavior for programs without a declaration.
    pub(super) option_compare: OptionCompare,
    /// Per-module comparison modes used by multi-module procedure calls.
    pub(super) option_compare_by_module: HashMap<String, OptionCompare>,
}

impl VbaState {
    pub(super) fn new() -> Self {
        Self {
            formula_locale: formula::FormulaLocale::default(),
            currency_locals: HashSet::new(),
            module_constants: HashMap::new(),
            module_variables: HashMap::new(),
            module_object_variables: HashMap::new(),
            module_object_types: HashMap::new(),
            current_module_scope: None,
            msgbox_log: Vec::new(),
            debug_output: Vec::new(),
            skipped: Vec::new(),
            skipped_overflow: 0,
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
            pending_goto: None,
            call_stack: Vec::new(),
            user_funcs: HashMap::new(),
            user_subs: HashMap::new(),
            class_defs: HashMap::new(),
            current_class_instances: Vec::new(),
            type_defs: HashMap::new(),
            cancellation: None,
            instruction_count: 0,
            retained_bytes: 0,
            dir_base: None,
            dir_listing: None,
            host: None,
            class_display_names: HashMap::new(),
            loop_iters: 0,
            last_resolution_failure: None,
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
}

/// State of the spreadsheet model: cells, formats, formulas, and the edits
/// the workbook writer applies on save.
#[derive(Clone)]
pub(crate) struct ExcelState {
    /// Per-sheet cell storage. Key is sheet name (lowercase for lookup).
    pub(super) sheets: HashMap<String, CellMap>,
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
    pub(super) last_find: Option<FindSettings>,
    /// Excel worksheet `sheetPr@codeName` values, keyed by the lowercase
    /// display name. These names are VBA module identities and may differ
    /// from the visible tab name; they are used only for deterministic
    /// Worksheet_Change owner selection.
    pub(super) sheet_code_names: HashMap<String, String>,
    /// Whether `sheet_code_names` reflects the loaded workbook yet.
    pub(super) sheet_code_names_loaded: bool,
    /// Workbooks the host made available to `Workbooks.Open` (see
    /// `vm/workbooks.rs`).
    pub(crate) host_workbooks: Vec<HostWorkbook>,
    /// ThisWorkbook's active sheet while a host workbook is active.
    pub(super) this_active_sheet: Option<String>,
    /// Program used for opt-in automatic Worksheet_Change dispatch while
    /// `run_sub_with_events` executes. Kept separate from the ordinary
    /// cached program so `run_sub` remains event-free for compatibility.
    pub(super) auto_event_program: Option<Program>,
    pub(super) auto_event_suppression_depth: usize,
    pub(super) pending_worksheet_changes: VecDeque<Rect>,
    pub(super) automatic_event_chain_active: bool,
    pub(super) automatic_event_chain_count: usize,
    /// Simple workbook-defined names loaded from `xl/workbook.xml`. Kept
    /// separate from `named_ranges`, which is the VBA runtime table.
    pub(super) loaded_named_ranges: HashMap<String, String>,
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
    /// Lazily materialized 32x32 value tiles for repeated large rectangle reads.
    /// Thread-safe interior mutability keeps the established `read_rect(&self, ...)` API
    /// and preserves the `Send + Sync` contract of the Python wrapper.
    pub(super) cell_tile_cache: Arc<Mutex<CellTileCache>>,
    pub(super) cell_tile_cache_clock: Arc<AtomicU64>,
    /// Cached 1-based destination row for the Python `append_row` API.
    /// Any general cell mutation invalidates the affected sheet entry; a
    /// successful append immediately advances it, making repeated appends
    /// O(1) after the first used-range scan instead of rescanning every cell.
    pub(super) next_append_rows: HashMap<String, u32>,
    /// Parsed formula text cached by sheet and coordinate. The source string
    /// is retained beside the AST so direct/native cell-map edits remain
    /// correct: a changed string is reparsed on the next recalculation.
    pub(super) formula_ast_cache: FormulaAstCache,
    /// Persistent evaluation plan for the active-sheet formula graph. The plan is
    /// rebuilt only when formula structure changes; ordinary value writes use its
    /// reverse dependencies to recalculate the affected closure.
    pub(super) formula_plan: HashMap<String, FormulaPlan>,
    /// Formula cells whose cached values are invalidated by ordinary cell writes.
    pub(super) formula_dirty_cells: HashMap<String, HashSet<(u32, u32)>>,
    /// Cross-sheet formula inputs changed since the last workbook recalculation.
    pub(super) workbook_formula_dirty: HashMap<String, HashSet<(u32, u32)>>,
    /// Direct `cells_mut()` callers can bypass change tracking; force a safe
    /// workbook rebuild after that escape hatch is used.
    pub(super) workbook_formula_tracking_valid: bool,
    pub(super) workbook_formula_structure_dirty: bool,
    /// The last workbook recalculation's dependency order, reused while the
    /// formulas, names and sheets stay the same.
    pub(super) workbook_plan: formula::WorkbookPlanCache,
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
    pub(super) spill_rects: HashMap<String, HashMap<(u32, u32), SpillRect>>,
    /// Bounded snapshots for explicit cell/formula edits. Other VM state is
    /// deliberately not included: these commands only mutate worksheet data
    /// and formula caches, while VBA execution state is never rewound.
    pub(super) edit_undo: Vec<EditHistoryEntry>,
    pub(super) edit_redo: Vec<EditHistoryEntry>,
    pub(super) edit_transaction: Option<EditTransaction>,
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
    /// The loaded workbook's cell formats, parsed on the first formatting
    /// read (see `formatting.rs`).
    pub(super) loaded_formats: Option<Arc<formatting::LoadedFormats>>,
    /// Each sheet's selection (`Range.Select`), keyed like `sheets`. A
    /// sheet without one has A1 selected. `ActiveCell` is the top-left cell
    /// of the active sheet's selection.
    pub(super) selections: HashMap<String, RangeRef>,
    /// Procedures scheduled by `Application.OnTime`: (EarliestTime, order,
    /// name). They run after the entrypoint returns, earliest first, without
    /// waiting for the clock.
    pub(super) on_time_queue: Vec<(f64, u64, String)>,
    pub(super) on_time_seq: u64,
    /// The file name (not full path) of the workbook loaded via
    /// `load_workbook_file`, if any — elixcee only ever has one workbook
    /// loaded at a time, so this is only enough to detect a `Workbooks("x")`
    /// reference that doesn't match it (Milestone B6a), not to model real
    /// multi-workbook switching.
    pub(super) loaded_workbook_name: Option<String>,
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
    pub(super) workbook_date1904: bool,
    /// External-link handling selected at workbook load. No policy fetches a URL.
    pub(crate) external_links_policy: ExternalLinksPolicy,
    /// The clipboard populated by `.Copy` and consumed by
    /// `.Paste`/`.PasteSpecial` (Milestone B6b). `None` initially, and
    /// whenever `Application.CutCopyMode` is set to `False`.
    pub(super) clipboard: Option<ClipboardState>,
    /// `Application` settings a macro has assigned, to read back.
    pub(super) screen_updating: Option<bool>,
    pub(super) display_alerts: Option<bool>,
    pub(super) status_bar: Option<Variant>,
    /// Lowercase sheet keys currently `.Protect`ed (Milestone B6c) — same
    /// key space as `sheets`/`active_sheet`/`ensure_sheet`. Empty by
    /// default; blocks any cell-mutating statement on that sheet.
    pub(super) protected_sheets: HashSet<String>,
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
    pub(super) sort_states: HashMap<(String, String), range_sort::SortState>,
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
    pub(super) recalc_pending: HashSet<String>,
    /// Whether any cell may hold a formula: set when a run starts and when a
    /// formula is written, so macros on formula-free workbooks never pay for
    /// recalculation on reads.
    pub(super) formula_cells_present: bool,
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
}

impl ExcelState {
    pub(super) fn new() -> Self {
        let mut sheets = HashMap::new();
        sheets.insert("sheet1".into(), CellMap::new());
        Self {
            sheets,
            sheet_order: vec!["sheet1".into()],
            last_find: None,
            sheet_code_names: HashMap::new(),
            sheet_code_names_loaded: false,
            host_workbooks: Vec::new(),
            this_active_sheet: None,
            auto_event_program: None,
            auto_event_suppression_depth: 0,
            pending_worksheet_changes: VecDeque::new(),
            automatic_event_chain_active: false,
            automatic_event_chain_count: 0,
            loaded_named_ranges: HashMap::new(),
            binary_source_defined_names: Vec::new(),
            binary_source_sheet_order: Vec::new(),
            scoped_named_ranges: HashMap::new(),
            loaded_local_names: Vec::new(),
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
            loaded_formats: None,
            selections: HashMap::new(),
            on_time_queue: Vec::new(),
            on_time_seq: 0,
            loaded_workbook_name: None,
            loaded_workbook_path: None,
            loaded_sheet_shells: reader::SheetShells::new(),
            workbook_date1904: false,
            external_links_policy: ExternalLinksPolicy::Preserve,
            clipboard: None,
            screen_updating: None,
            display_alerts: None,
            status_bar: None,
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
            workbook_protection: None,
            outlines: HashMap::new(),
            document_property_edits: BTreeMap::new(),
            sheet_view_edits: HashMap::new(),
            page_breaks: HashMap::new(),
            rich_text_cells: HashMap::new(),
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
        }
    }
}
