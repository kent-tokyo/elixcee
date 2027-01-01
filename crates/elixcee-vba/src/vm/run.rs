//! Entrypoints and worksheet events.

use super::*;

impl<X: Backend> Engine<X> {
    /// Dispatch one explicitly requested, zero-argument event procedure.
    ///
    /// Returns `true` when the handler ran and `false` when events are
    /// disabled or a handler is already running (re-entry suppression). The
    /// handler name is resolved case-insensitively by `run_sub`; automatic
    /// Workbook/Worksheet event discovery and `Target` argument binding are
    /// intentionally outside this first bounded event slice.
    pub fn run_event(&mut self, program: &Program, event_name: &str) -> Result<bool, String> {
        if !self.enable_events || self.vba.event_dispatch_depth != 0 {
            return Ok(false);
        }
        let name = event_name.trim();
        if name.is_empty() {
            return Err("event name cannot be empty".to_string());
        }
        let normalized = name.to_lowercase();
        if !matches!(
            normalized.as_str(),
            "workbook_open"
                | "workbook_beforeclose"
                | "worksheet_change"
                | "worksheet_calculate"
                | "worksheet_selectionchange"
        ) {
            return Err(format!(
                "unsupported event '{}': explicit event dispatch supports Workbook_Open, Workbook_BeforeClose, Worksheet_Change, Worksheet_Calculate, and Worksheet_SelectionChange",
                event_name
            ));
        }
        let matching: Vec<_> = program
            .subs
            .iter()
            .filter(|sub| sub.name.eq_ignore_ascii_case(&normalized))
            .collect();
        if matching.len() > 1 {
            return Err(format!(
                "duplicate event '{}' in one module — dispatch order is ambiguous",
                event_name
            ));
        }
        let sub = matching
            .first()
            .ok_or_else(|| format!("event '{}' not found", event_name))?;
        if !sub.params.is_empty() {
            return Err(format!(
                "event '{}' requires arguments; Target binding is not implemented",
                event_name
            ));
        }
        self.vba.event_dispatch_depth = 1;
        let result = self.run_sub(program, &normalized);
        self.vba.event_dispatch_depth = 0;
        result.map(|()| true)
    }

    pub fn run_sub(&mut self, program: &Program, sub_name: &str) -> Result<(), String> {
        self.run_entry(program, sub_name, Vec::new())
    }

    /// `run_sub`, with arguments the host already holds.
    #[doc(hidden)]
    pub fn run_entry(
        &mut self,
        program: &Program,
        sub_name: &str,
        args: Vec<RuntimeArg>,
    ) -> Result<(), String> {
        X::excel_before_run(self);
        self.vba.dir_listing = None;
        // Each run starts with a clean message log — otherwise a Vm reused
        // across multiple run_sub calls (e.g. from the Python bindings)
        // would leak the previous run's MsgBox text into this run's result.
        self.vba.msgbox_log.clear();
        self.vba.retained_bytes = 0;
        self.vba.skipped.clear();
        self.vba.skipped_overflow = 0;
        self.vba.debug_output.clear();
        self.vba.debug_output_bytes = 0;
        self.vba.debug_output_truncated = false;
        self.vba.trace_events.clear();
        self.vba.trace_bytes = 0;
        self.vba.trace_truncated = false;
        self.vba.last_resolution_failure = None;
        self.vba.last_runtime_failure = None;
        self.vba.last_argument_failure = None;
        self.vba.last_error_evidence = None;
        self.vba.err_number = 0;
        self.vba.err_description.clear();
        self.vba.err_source.clear();
        self.vba.err_help_file.clear();
        self.vba.err_help_context = 0;
        self.vba.pending_raised_error = None;
        self.vba.deferred_gc_error = None;
        self.vba.instruction_count = 0;
        // `variables` is public for the native API, so validate values that a
        // caller may have inserted directly before execution starts. Values
        // created by VBA are checked at their mutation boundary below; this
        // one-time scan replaces the former full recursive scan after every
        // statement.
        self.check_variable_budget()?;
        // A Vm reused across multiple run_sub calls must not carry the
        // previous run's call frames (or their On Error state) into this
        // one — call_sub_def pushes the entrypoint's own frame below, so
        // this only needs to be empty, not seeded.
        self.vba.call_stack.clear();
        self.vba.typed_locals.clear();
        self.vba.array_defaults.clear();
        self.vba.option_base = program.option_base;
        self.vba.option_explicit = program.option_explicit;
        self.vba.option_compare = self.vba.effective_compare(program.option_compare);
        self.vba.option_compare_by_module.clear();
        if let Some(module) = program.module_name.as_deref() {
            self.vba
                .option_compare_by_module
                .insert(module.to_lowercase(), program.option_compare);
        }
        self.vba.current_module_scope =
            program.module_name.as_ref().map(|name| name.to_lowercase());
        self.vba.module_constants.clear();
        self.load_module_variables(program)?;
        self.load_module_constants(program)?;
        // Cache user-defined functions, subs, and type definitions.
        self.vba.current_class_instances.clear();
        self.vba.missing_parameter_frames.clear();
        self.vba.object_byref_aliases.clear();
        self.vba.active_static_names.clear();
        if program.is_class_module {
            let display = program
                .module_name
                .clone()
                .unwrap_or_else(|| "Class1".to_string());
            let class_name = display.to_lowercase();
            self.vba
                .class_display_names
                .insert(class_name.clone(), display);
            self.vba.class_defs.insert(
                class_name,
                ClassDefinition {
                    fields: program
                        .class_fields
                        .iter()
                        .map(|field| (field.name.clone(), field.clone()))
                        .collect(),
                    methods: program
                        .subs
                        .iter()
                        .map(|sub| (sub.name.clone(), sub.clone()))
                        .collect(),
                    functions: program
                        .funcs
                        .iter()
                        .map(|function| (function.name.clone(), function.clone()))
                        .collect(),
                    properties: program
                        .properties
                        .iter()
                        .map(|property| ((property.name.clone(), property.kind), property.clone()))
                        .collect(),
                    implements: program.implements.clone(),
                    events: program
                        .events
                        .iter()
                        .map(|event| (event.name.clone(), event.clone()))
                        .collect(),
                },
            );
            self.vba.user_funcs.clear();
            self.vba.user_subs.clear();
        } else {
            reject_events_outside_class(program)?;
            self.vba.user_funcs = program
                .funcs
                .iter()
                .map(|f| (f.name.clone(), Arc::new(f.clone())))
                .collect();
            self.vba.user_subs = program
                .subs
                .iter()
                .map(|s| (s.name.clone(), Arc::new(s.clone())))
                .collect();
        }
        let duplicate_types = parser::find_type_collisions(program);
        if let Some(name) = duplicate_types.first() {
            return Err(format!(
                "duplicate Type '{}' in one module — UDT declarations must be unique",
                name
            ));
        }
        for td in &program.type_defs {
            self.vba
                .type_defs
                .insert(td.name.clone(), td.fields.clone());
            if let Some(module_name) = program.module_name.as_deref() {
                self.vba.type_defs.insert(
                    format!("{}.{}", module_name.to_lowercase(), td.name),
                    td.fields.clone(),
                );
            }
        }
        self.validate_and_bind_implements()?;

        // Pre-flight compile-time check, run before any statement (including
        // the entrypoint's own first line) executes — see
        // `check::compile_check_errors`'s own doc comment for exactly what
        // this catches. Running it here, ahead of `call_sub_def`, is what
        // makes these errors uncatchable by `On Error` for free: no `On
        // Error` statement has had a chance to take effect yet, matching
        // real VBA (these are compile errors, not runtime ones).
        let strict = self.strict_resolution && program.option_explicit;
        let compile_error = X::compile_check(program, &HashSet::new(), strict);
        if let Some((msg, span)) = compile_error {
            self.vba.current_span = Some(span);
            return Err(msg);
        }

        let name = sub_name.to_lowercase();
        let sub = self
            .vba
            .user_subs
            .get(&name)
            .ok_or_else(|| format!("Sub '{}' not found", sub_name))?
            .clone();
        X::excel_before_entry(self);
        let result = self.with_fresh_locals(|engine| {
            if args.is_empty() {
                engine.call_sub_def(&sub, &[])
            } else {
                engine.call_sub_with_values(&sub, args)
            }
            .and_then(|()| X::excel_after_entry(engine))
        });
        self.capture_runtime_failure(&result);
        self.reclaim_unreachable_collections();
        result
    }

    /// Multi-module entrypoint (Milestone B2): `modules` is a list of
    /// (module_name, Program) pairs. Rejects the run at load time if any
    /// bare Sub or Function name collides across modules — the flat merge
    /// used for in-body calls can't express VBA's own-module-first/Private
    /// scoping, so a colliding procedure is refused rather than resolved
    /// silently. UDT names are module-scoped and may legitimately collide.
    /// Otherwise behaves like `run_sub`, generalized to N modules;
    /// `entrypoint` may be a bare name or a `Module.Sub`-qualified one.
    pub fn run_sub_multi(
        &mut self,
        modules: &[(String, Program)],
        entrypoint: &str,
    ) -> Result<(), String> {
        self.run_sub_multi_impl(modules, entrypoint, false)
    }

    #[doc(hidden)]
    pub fn run_sub_multi_impl(
        &mut self,
        modules: &[(String, Program)],
        entrypoint: &str,
        allow_worksheet_change_collision: bool,
    ) -> Result<(), String> {
        self.run_modules(modules, allow_worksheet_change_collision, |vm, modules| {
            let sub = match parser::resolve_entrypoint(modules, entrypoint) {
                EntrypointResolution::Found(sub) => sub.clone(),
                EntrypointResolution::NotFound => {
                    return Err(format!("Sub '{}' not found", entrypoint));
                }
            };
            X::excel_before_entry(vm);
            vm.call_sub_def(&sub, &[])
                .and_then(|()| X::excel_after_entry(vm))
        })
    }

    /// Loads `modules` as one project, then runs `entry` in it.
    #[doc(hidden)]
    pub fn run_modules(
        &mut self,
        modules: &[(String, Program)],
        allow_worksheet_change_collision: bool,
        entry: impl FnOnce(&mut Self, &[(String, Program)]) -> Result<(), String>,
    ) -> Result<(), String> {
        X::excel_before_load(self);
        self.vba.dir_listing = None;
        self.vba.last_runtime_failure = None;
        let sub_collisions = parser::find_cross_module_sub_collisions(modules);
        if let Some((name, mods)) = sub_collisions
            .iter()
            .find(|(name, _)| !(allow_worksheet_change_collision && name == "worksheet_change"))
        {
            return Err(format!(
                "duplicate Sub '{}' across modules '{}' — cross-module name collisions aren't supported yet; own-module-first/Private scoping isn't modeled — rename one of them",
                name,
                mods.join("', '")
            ));
        }
        let func_collisions = parser::find_cross_module_func_collisions(modules);
        if let Some((name, mods)) = func_collisions.first() {
            return Err(format!(
                "duplicate Function '{}' across modules '{}' — cross-module name collisions aren't supported yet; own-module-first/Private scoping isn't modeled — rename one of them",
                name,
                mods.join("', '")
            ));
        }
        for (_, program) in modules {
            if let Some(name) = parser::find_type_collisions(program).first() {
                return Err(format!(
                    "duplicate Type '{}' in one module — UDT declarations must be unique",
                    name
                ));
            }
        }

        // Files without `Attribute VB_Name` still receive a stable module
        // name from the multi-module loader. Stamp that name onto cloned
        // procedure definitions so bare UDT lookup works for both declared
        // and derived module names.
        for (module_name, program) in modules {
            if program.is_class_module {
                self.vba.class_display_names.insert(
                    module_name.to_lowercase(),
                    program
                        .module_name
                        .clone()
                        .unwrap_or_else(|| module_name.clone()),
                );
            }
        }
        let scoped_modules: Vec<(String, Program)> = modules
            .iter()
            .map(|(module_name, program)| {
                let mut program = program.clone();
                let scope = Some(module_name.to_lowercase());
                program.module_name = scope.clone();
                for sub in &mut program.subs {
                    sub.module_name = scope.clone();
                }
                for func in &mut program.funcs {
                    func.module_name = scope.clone();
                }
                (module_name.to_lowercase(), program)
            })
            .collect();
        let modules = scoped_modules;

        self.vba.msgbox_log.clear();
        self.vba.retained_bytes = 0;
        self.vba.skipped.clear();
        self.vba.skipped_overflow = 0;
        self.vba.last_resolution_failure = None;
        self.vba.last_argument_failure = None;
        self.vba.last_error_evidence = None;
        self.vba.trace_events.clear();
        self.vba.trace_bytes = 0;
        self.vba.trace_truncated = false;
        self.vba.err_number = 0;
        self.vba.err_description.clear();
        self.vba.err_source.clear();
        self.vba.err_help_file.clear();
        self.vba.err_help_context = 0;
        self.vba.pending_raised_error = None;
        self.vba.deferred_gc_error = None;
        self.vba.instruction_count = 0;
        self.vba.call_stack.clear();
        self.vba.typed_locals.clear();
        self.check_variable_budget()?;
        // Real VBA scopes `Option Base` per module; this codebase's `Vm`
        // is a single flat namespace across every loaded module (same
        // simplification `user_funcs`/`user_subs`/`type_defs` already
        // make), so this takes the first module that declares one rather
        // than modeling true per-module scoping.
        self.vba.option_base = modules
            .iter()
            .map(|(_, p)| p.option_base)
            .find(|&b| b != 0)
            .unwrap_or(0);
        self.vba.option_compare_by_module = modules
            .iter()
            .map(|(name, program)| (name.to_lowercase(), program.option_compare))
            .collect();
        self.vba.option_explicit = modules.iter().any(|(_, p)| p.option_explicit);
        self.vba.option_compare = modules
            .first()
            .map(|(_, program)| program.option_compare)
            .unwrap_or_default();
        self.vba.user_funcs.clear();
        self.vba.user_subs.clear();
        self.vba.current_class_instances.clear();
        self.vba.missing_parameter_frames.clear();
        self.vba.object_byref_aliases.clear();
        self.vba.active_static_names.clear();
        self.vba.module_constants.clear();
        for (module_name, program) in &modules {
            if program.is_class_module {
                self.vba.class_defs.insert(
                    module_name.clone(),
                    ClassDefinition {
                        fields: program
                            .class_fields
                            .iter()
                            .map(|field| (field.name.clone(), field.clone()))
                            .collect(),
                        methods: program
                            .subs
                            .iter()
                            .map(|sub| (sub.name.clone(), sub.clone()))
                            .collect(),
                        functions: program
                            .funcs
                            .iter()
                            .map(|function| (function.name.clone(), function.clone()))
                            .collect(),
                        properties: program
                            .properties
                            .iter()
                            .map(|property| {
                                ((property.name.clone(), property.kind), property.clone())
                            })
                            .collect(),
                        implements: program.implements.clone(),
                        events: program
                            .events
                            .iter()
                            .map(|event| (event.name.clone(), event.clone()))
                            .collect(),
                    },
                );
            } else {
                reject_events_outside_class(program)?;
                for f in &program.funcs {
                    self.vba
                        .user_funcs
                        .insert(f.name.clone(), Arc::new(f.clone()));
                }
                for s in &program.subs {
                    self.vba
                        .user_subs
                        .insert(s.name.clone(), Arc::new(s.clone()));
                }
            }
            for td in &program.type_defs {
                self.vba
                    .type_defs
                    .insert(td.name.clone(), td.fields.clone());
                self.vba.type_defs.insert(
                    format!("{}.{}", module_name.to_lowercase(), td.name),
                    td.fields.clone(),
                );
            }
        }
        // Module variables load once every class is registered, so a
        // `Public current As SomeClass` in a module listed before the class
        // module is still typed as an object variable.
        for (module_name, program) in &modules {
            self.vba.current_module_scope = Some(module_name.clone());
            self.load_module_variables(program)?;
            self.load_module_constants(program)?;
        }
        self.vba.current_module_scope = None;
        self.validate_and_bind_implements()?;

        // Same pre-flight compile-time check as `run_sub`, run once per
        // module — each module only sees its own `Program`, so
        // `other_module_names` (every bare Sub/Function name declared in
        // every *other* module) is built the same way
        // `main.rs`'s own multi-module `elixcee check` path already does,
        // or a legitimate unqualified cross-module call would be
        // misreported as undefined.
        for (name, program) in &modules {
            let mut other_module_names: HashSet<String> = HashSet::new();
            for (other_name, other_program) in &modules {
                if other_name != name && !other_program.is_class_module {
                    other_module_names.extend(other_program.subs.iter().map(|s| s.name.clone()));
                    other_module_names.extend(other_program.funcs.iter().map(|f| f.name.clone()));
                }
            }
            let strict = self.strict_resolution && program.option_explicit;
            let compile_error = X::compile_check(program, &other_module_names, strict);
            if let Some((msg, span)) = compile_error {
                self.vba.current_span = Some(span);
                return Err(msg);
            }
        }

        let result = self.with_fresh_locals(|engine| entry(engine, &modules));
        self.capture_runtime_failure(&result);
        self.reclaim_unreachable_collections();
        result
    }

    /// Runs an entry procedure without the locals earlier runs left in the
    /// top-level maps, which stay readable until then. An event handler only
    /// hides the earlier run's values, so that they are still there after it.
    fn with_fresh_locals<T>(&mut self, entry: impl FnOnce(&mut Self) -> T) -> T {
        let event = self.vba.event_dispatch_depth > 0;
        let mut hidden = Vec::new();
        for name in std::mem::take(&mut self.vba.run_locals) {
            if let Some(value) = self.variables.remove(&name) {
                hidden.push((name.clone(), value));
            }
            if !event {
                self.vba.object_variables.remove(&name);
                self.vba.object_variable_types.remove(&name);
                self.vba.object_arrays.remove(&name);
            }
        }
        let before: HashSet<String> = self.local_names().cloned().collect();
        let result = entry(self);
        let created: HashSet<String> = self
            .local_names()
            .filter(|name| !before.contains(*name))
            .cloned()
            .collect();
        self.vba.run_locals = created;
        for (name, value) in hidden {
            if event {
                self.variables.entry(name.clone()).or_insert(value);
                self.vba.run_locals.insert(name);
            }
        }
        result
    }

    fn local_names(&self) -> impl Iterator<Item = &String> {
        self.variables
            .keys()
            .chain(self.vba.object_variables.keys())
            .chain(self.vba.object_variable_types.keys())
            .chain(self.vba.object_arrays.keys())
    }

    #[doc(hidden)]
    pub fn capture_runtime_failure(&mut self, result: &Result<(), String>) {
        if let Err(message) = result {
            if self.vba.last_runtime_failure.is_none() {
                self.vba.last_runtime_failure = Some(RuntimeFailureKind::from_message(message));
            }
            let evidence = match self.vba.pending_raised_error.as_ref() {
                Some(raised) => ErrorEvidence {
                    number: raised.number,
                    description: raised.description.clone(),
                    source: raised.source.clone(),
                    help_file: raised.help_file.clone(),
                    help_context: raised.help_context,
                },
                None => {
                    let (number, description) =
                        if self.vba.err_number != 0 || !self.vba.err_description.is_empty() {
                            (self.vba.err_number, self.vba.err_description.clone())
                        } else {
                            classify_vba_error_number(message)
                        };
                    ErrorEvidence {
                        number,
                        description,
                        source: self.vba.err_source.clone(),
                        help_file: self.vba.err_help_file.clone(),
                        help_context: self.vba.err_help_context,
                    }
                }
            };
            self.vba.last_error_evidence = Some(evidence);
        }
    }
}

fn reject_events_outside_class(program: &Program) -> Result<(), String> {
    if !program.events.is_empty() || program.module_variables.iter().any(|v| v.with_events) {
        return Err("Event and WithEvents are only valid in a class module".to_string());
    }
    Ok(())
}
