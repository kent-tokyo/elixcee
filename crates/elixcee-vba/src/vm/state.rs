use super::*;

/// State of the VBA language runtime. Nothing here knows about worksheets.
impl VbaState {
    /// The comparison mode a module runs with.
    pub fn effective_compare(&self, mode: OptionCompare) -> OptionCompare {
        match mode {
            OptionCompare::Legacy if self.excel_compat => OptionCompare::Binary,
            other => other,
        }
    }
}

#[derive(Clone)]
#[doc(hidden)]
pub struct VbaState {
    /// Locale for number, date and currency text conversions.
    pub formula_locale: formula::FormulaLocale,
    /// Scalar variables of the current frame declared with a type.
    /// Follow Excel where elixcee's default differs: cells read assigned text
    /// as typed input, comparison is Binary without `Option Compare`, small
    /// integer literals are `Integer` and a missing sheet is an error.
    pub excel_compat: bool,
    pub resume_handler: Option<ResumeHandler>,
    pub typed_locals: foldhash::HashMap<String, ScalarType>,
    /// Zero values of the typed arrays declared so far in this run.
    pub array_defaults: foldhash::HashMap<String, Variant>,
    /// Declared types of module-level scalar variables.
    pub module_variable_types: HashMap<(Option<String>, String), ScalarType>,
    /// Immutable module-level constants, keyed by `(module scope, name)`.
    /// They stay separate from `variables` so VBA cannot accidentally assign
    /// through the ordinary mutable-variable path.
    pub module_constants: HashMap<(Option<String>, String), Variant>,
    /// Mutable standard-module variables, keyed by module scope and name.
    /// Unlike procedure locals, these values survive calls and are not exposed
    /// through the public local-variable map.
    pub module_variables: HashMap<(Option<String>, String), Variant>,
    /// Object references declared at standard-module scope, kept separately
    /// from procedure-local object bindings so `Set` state survives calls.
    pub module_object_variables: HashMap<(Option<String>, String), ObjectRef>,
    pub module_object_types: HashMap<(Option<String>, String), String>,
    /// Module scope of the currently executing standard/class procedure.
    /// Bare UDT names resolve against this module before the compatibility
    /// fallback to the flat type namespace.
    pub current_module_scope: Option<String>,
    /// Every MsgBox message shown during the current `run_sub` call, in
    /// order — populated regardless of `print_msgbox`, so callers (e.g. the
    /// `--json` CLI path) can surface them without relying on stdout
    /// printing. Cleared at the start of each `run_sub`; use
    /// `take_messages()` to read (and drain) it. Private so external callers
    /// can't mutate it directly.
    pub msgbox_log: Vec<String>,
    /// `Debug.Print` records, kept separate from MsgBox and stdout.
    pub debug_output: Vec<String>,
    /// Unmodeled statements reached during the current run, one entry per
    /// (span, reason). Cleared at the start of each run.
    pub skipped: Vec<SkippedStatement>,
    /// Skipped statements past `MAX_SKIPPED_STATEMENTS` distinct entries.
    pub skipped_overflow: u64,
    pub debug_output_bytes: usize,
    pub debug_output_truncated: bool,
    /// Opt-in, bounded, redaction-safe execution trace.
    pub trace_events: Vec<TraceEvent>,
    pub trace_execution_id: Option<String>,
    pub trace_source_hash: Option<String>,
    pub trace_max_events: usize,
    pub trace_max_bytes: usize,
    pub trace_bytes: usize,
    pub trace_truncated: bool,
    /// Span of the statement currently executing (set on every `exec_stmt`
    /// call, at every nesting level) — so a caller can locate where a
    /// runtime error happened via `current_span()` after `run_sub` fails.
    /// `None` until the first statement actually starts executing (e.g. a
    /// "Sub not found" failure happens before this is ever set).
    pub current_span: Option<SourceSpan>,
    /// Structured category for the most recent uncaught execution failure.
    /// The string returned by `run_sub` remains the human-facing contract;
    /// machine-readable consumers can use this side channel instead.
    pub last_runtime_failure: Option<RuntimeFailureKind>,
    pub last_argument_failure: Option<ArgumentFailure>,
    pub last_error_evidence: Option<ErrorEvidence>,
    /// Non-zero while an explicit event is being dispatched. A nested event
    /// is suppressed rather than recursively re-entering VBA.
    pub event_dispatch_depth: usize,
    /// Pending unconditional jump target (`GoTo <label>`).
    pub pending_goto: Option<String>,
    /// One frame per currently-executing Sub/Function call, innermost last —
    /// pushed/popped around every `call_sub_def`/`call_func_def` invocation
    /// (including the entrypoint's own call, so this is never empty while a
    /// statement is executing). Each frame's own `error_mode` is what makes
    /// `On Error GoTo`/`Resume Next` a per-procedure scope instead of a
    /// single VM-wide flag a callee could see and mistakenly resolve its
    /// label against — see `exec_body`'s doc comment for the bug this
    /// replaced.
    pub call_stack: Vec<CallFrame>,
    /// Immutable standard-module procedures are shared across calls and VM forks.
    /// The AST remains owned by the VM, but a call only clones an `Arc` handle.
    pub user_funcs: HashMap<String, Arc<FuncDef>>,
    pub user_subs: HashMap<String, Arc<SubDef>>,
    /// Exported VBA class modules, kept outside the flat standard-module
    /// procedure namespace.
    pub class_defs: HashMap<String, ClassDefinition>,
    /// Active receiver stack for nested class method/function calls.
    pub current_class_instances: Vec<u64>,
    /// User-defined types: lowercase type name → vec of (field_name, vba_type).
    pub type_defs: HashMap<String, Vec<(String, String)>>,
    /// Cooperative cancellation flag shared with a host or CLI watcher.
    /// `None` preserves the zero-overhead default for direct Rust callers.
    pub cancellation: Option<Arc<std::sync::atomic::AtomicBool>>,
    pub instruction_count: u64,
    pub retained_bytes: u64,
    /// Canonical directory `Dir` may list (see `Vm::allow_dir`). `None`, the
    /// default, makes `Dir` a blocked external effect.
    pub dir_base: Option<std::path::PathBuf>,
    pub dir_listing: Option<host_io::DirListing>,
    /// Prototype host application (see `host_object.rs`).
    pub host: Option<host_object::SharedHost>,
    /// Class module names as written (`TypeName` of an instance), keyed by
    /// the lowercase name `class_defs` uses.
    pub class_display_names: HashMap<String, String>,
    /// Counts outer-loop iterations across `For`/`ForEach`/`DoLoop` so the
    /// deadline is only actually checked (a real `Instant::now()` call)
    /// every 256th iteration, not every one.
    pub loop_iters: u64,
    /// Set immediately before returning an `Err` for a resolution failure
    /// (missing worksheet/workbook, array out of bounds) — a side channel
    /// read by `diagnose` after `run_sub`/`run_sub_multi` fails, same
    /// pattern as `current_span`. Cleared at the start of each `run_sub`.
    pub last_resolution_failure: Option<ResolutionFailureKind>,
    /// `Set`-assigned object variables (Milestone B7c) — lowercase name →
    /// `ObjectRef`, a namespace deliberately separate from `Vm::variables`
    /// (`Variant`s), matching VBA's own distinction between plain `=` and
    /// `Set`. Because the *cells themselves* live in `ExcelState::sheets` (keyed by
    /// coordinates, not by variable), storing the same `RangeRef` — sheet +
    /// area coordinates, nothing else — in two variables already gives
    /// real `Set` reference semantics for free: a write through one
    /// variable is a write to the shared cell store, immediately visible
    /// through the other. No `Rc<RefCell<_>>` indirection needed.
    pub object_variables: HashMap<String, ObjectRef>,
    /// Declared object type for each object variable. This preserves the
    /// static receiver type needed for VBA interface dispatch.
    pub object_variable_types: HashMap<String, String>,
    /// Built-in VBA Collection storage, keyed by stable VM-local identity.
    /// Object variables hold only the identity, so aliases observe the same
    /// Add/Remove operations. `Vm::clone` deep-clones this map, preserving
    /// the public fork-isolation contract.
    pub collections: HashMap<u64, VbaCollection>,
    pub next_collection_id: u64,
    pub dictionaries: HashMap<u64, VbaDictionary>,
    pub next_dictionary_id: u64,
    pub class_instances: HashMap<u64, ClassInstance>,
    pub next_class_instance_id: u64,
    pub object_arrays: HashMap<String, ObjectArray>,
    /// Names the entry procedures of earlier runs created in the top-level
    /// maps. VBA locals do not outlive their procedure, so the next run
    /// removes them; names a host put there itself are left alone.
    pub run_locals: HashSet<String>,
    /// Local-variable frames of the procedures that are suspended while a
    /// callee runs, outermost first. VBA locals are procedure-scoped: each
    /// call starts with empty `variables`/`object_variables`/
    /// `object_variable_types`/`object_arrays` maps, and the caller's maps
    /// are parked here until the callee returns. The entry procedure of a
    /// run executes in the top-level maps, so its locals stay readable
    /// through the public `variables` field afterwards.
    pub suspended_frames: Vec<LocalFrame>,
    /// `Public` standard-module variables by lowercase name, mapped to the
    /// module scope that declared them (first declaration wins). They are
    /// visible from every module, as in VBA, after the caller's own module.
    pub public_module_variable_scopes: HashMap<String, Option<String>>,
    pub terminating_classes: HashSet<u64>,
    pub gc_running: bool,
    /// Pending object-graph mutations are collected in bounded batches.
    pub gc_pending_mutations: u16,
    pub deferred_gc_error: Option<String>,
    /// Temporary GC roots held while a Collection For Each snapshot is
    /// executing. The loop body may clear the source variable, but object
    /// entries scheduled for later iterations must remain live.
    pub collection_iteration_roots: Vec<u64>,
    /// Runtime `With` stack — the already-evaluated target of each active
    /// `With` block, innermost last. Pushed on block entry, popped on exit
    /// (including on `Exit Sub`/`Exit For` and on a runtime error, so it
    /// can't leak into whatever runs next), which is what makes nesting
    /// restore the outer target exactly. Every bare `.member` statement or
    /// expression resolves against `last()`, wherever in the AST it sits.
    pub with_stack: Vec<WithValue>,
    /// Names of Optional parameters omitted in each active call frame.
    /// This is deliberately separate from `Variant::Empty`: `IsMissing` is
    /// about call-site omission, not the current value of a variable.
    pub missing_parameter_frames: Vec<HashSet<String>>,
    /// Active scalar ByRef aliases. Each map is one procedure frame and maps
    /// its local parameter name to the caller's lvalue. The interpreter keeps
    /// the existing variable map for compatibility, then synchronizes these
    /// aliases at statement boundaries so `Call Add(x, x)` observes the same
    /// storage rather than two copied values.
    pub byref_aliases: Vec<HashMap<String, String>>,
    /// Active object ByRef aliases. Object identity is stored separately in
    /// `object_variables`, so object references do not share the scalar
    /// Variant alias map.
    pub object_byref_aliases: Vec<HashMap<String, String>>,
    /// Persistent values for procedure-local `Static` declarations.
    pub static_variables: HashMap<(String, String), Variant>,
    /// Static names registered by the currently executing procedure frames.
    pub active_static_names: Vec<Vec<String>>,
    /// Real VBA `Err.Number` — the runtime error number of the most recent
    /// failure caught by `On Error Resume Next`/`On Error GoTo <label>`, or
    /// set directly by `Err.Raise`. 0 means no error since the start of
    /// this `run_sub` call or the last `Err.Clear`. See
    /// `classify_vba_error_number` for which numbers are a confirmed match
    /// against Microsoft's own long-stable, publicly documented VBA
    /// runtime error constants versus a disclosed default (1004) for
    /// conditions elixcee itself raises that don't map to one of those.
    pub err_number: i64,
    /// Real VBA `Err.Description`, paired with `err_number`.
    pub err_description: String,
    /// Real VBA `Err.Source` — "" unless the most recent error was raised
    /// via `Err.Raise` with an explicit Source argument. This project
    /// doesn't model a VBA project/class name, so an internally-raised
    /// runtime error (division by zero, subscript out of range, ...) never
    /// sets this to anything but "".
    pub err_source: String,
    /// Real VBA `Err.HelpFile` — "" unless set by `Err.Raise`.
    pub err_help_file: String,
    /// Real VBA `Err.HelpContext` — 0 unless set by `Err.Raise`.
    pub err_help_context: i64,
    /// Set by `Err.Raise` immediately before it returns its `Err(String)`,
    /// so the next `On Error Resume Next`/`On Error GoTo` catch site uses
    /// the number/description/source/help-file/help-context the user
    /// actually raised instead of running that message text back through
    /// `classify_vba_error_number` (which would misclassify it as a
    /// generic 1004, since a raised description is arbitrary user text,
    /// not one of elixcee's own known message strings). Taken (cleared) by
    /// the first catch site that consumes it.
    pub pending_raised_error: Option<RaisedError>,
    /// The current module's `Option Base` value (real VBA: 0 or 1),
    /// default 0. Set from `Program::option_base` at the start of
    /// `run_sub`/`run_sub_multi` — see `eval_array_bounds`. `run_sub_multi`
    /// takes the first module that sets one rather than modeling true
    /// per-module `Option Base` scoping (this codebase's execution model
    /// is already a single flat `Vm` across all loaded modules).
    pub option_base: i64,
    /// Active module's string comparison mode. `Legacy` keeps the historical
    /// case-insensitive behavior for programs without a declaration.
    pub option_compare: OptionCompare,
    /// Any module of the run declares `Option Explicit`.
    pub option_explicit: bool,
    /// Per-module comparison modes used by multi-module procedure calls.
    pub option_compare_by_module: HashMap<String, OptionCompare>,
}

impl VbaState {
    #[doc(hidden)]
    pub fn new() -> Self {
        Self {
            formula_locale: formula::FormulaLocale::default(),
            excel_compat: false,
            resume_handler: None,
            typed_locals: Default::default(),
            array_defaults: Default::default(),
            module_variable_types: HashMap::new(),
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
            run_locals: HashSet::new(),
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
            option_explicit: false,
            option_compare_by_module: HashMap::new(),
        }
    }
}
