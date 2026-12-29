//! Workbook and worksheet events, and `Application.OnTime`.

use super::*;

const MAX_ON_TIME_RUNS: usize = 100;

impl Vm {
    /// Dispatch `Worksheet_Change(Target)` with an explicitly supplied A1
    /// target range on the active sheet. The handler must have exactly one
    /// `As Range` parameter; the binding is temporary and restored afterward.
    /// This is explicit only: ordinary cell writes do not trigger it.
    pub fn run_worksheet_change(
        &mut self,
        program: &Program,
        target_address: &str,
    ) -> Result<bool, String> {
        if !self.0.enable_events || self.0.vba.event_dispatch_depth != 0 {
            return Ok(false);
        }
        let matching: Vec<_> = program
            .subs
            .iter()
            .filter(|sub| sub.name.eq_ignore_ascii_case("worksheet_change"))
            .collect();
        if matching.len() > 1 {
            return Err(
                "duplicate event 'Worksheet_Change' in one module — dispatch order is ambiguous"
                    .to_string(),
            );
        }
        let sub = matching
            .first()
            .ok_or_else(|| "event 'Worksheet_Change' not found".to_string())?;
        if sub.params.len() != 1
            || sub.param_types.first().and_then(Option::as_deref) != Some("range")
        {
            return Err(
                "event 'Worksheet_Change' requires exactly one parameter declared As Range"
                    .to_string(),
            );
        }
        let ((start_row, start_col), (end_row, end_col)) = self
            .resolve_range_addr(target_address)
            .filter(|&((start_row, start_col), (end_row, end_col))| {
                start_row > 0 && start_col > 0 && end_row >= start_row && end_col >= start_col
            })
            .ok_or_else(|| format!("Worksheet_Change: invalid target range '{target_address}'"))?;
        let target_name = sub.params[0].clone();
        let old_target = self.0.vba.object_variables.insert(
            target_name.clone(),
            ObjectRef::Range(RangeRef::single(
                self.0.active_sheet.clone(),
                Rect {
                    start_row,
                    start_col,
                    end_row,
                    end_col,
                },
            )),
        );
        let old_type = self
            .0
            .vba
            .object_variable_types
            .insert(target_name.clone(), "range".to_string());
        self.0.vba.event_dispatch_depth = 1;
        let result = self.run_sub(program, "Worksheet_Change");
        self.0.vba.event_dispatch_depth = 0;
        match old_target {
            Some(value) => {
                self.0
                    .vba
                    .object_variables
                    .insert(target_name.clone(), value);
            }
            None => {
                self.0.vba.object_variables.remove(&target_name);
            }
        }
        match old_type {
            Some(value) => {
                self.0.vba.object_variable_types.insert(target_name, value);
            }
            None => {
                self.0.vba.object_variable_types.remove(&target_name);
            }
        }
        let mut result = result.map(|()| true);
        if result.is_err() {
            self.0.xl.pending_worksheet_changes.clear();
        } else if self.0.vba.event_dispatch_depth == 0 {
            while let Some(area) = self.0.xl.pending_worksheet_changes.pop_front() {
                if self.0.xl.automatic_event_chain_count >= MAX_AUTOMATIC_WORKSHEET_CHANGES {
                    result = Err(format!(
                        "Worksheet_Change event chain exceeded {} dispatches",
                        MAX_AUTOMATIC_WORKSHEET_CHANGES
                    ));
                    self.0.xl.pending_worksheet_changes.clear();
                    break;
                }
                self.0.xl.automatic_event_chain_count += 1;
                let target_address = format!(
                    "{}{}:{}{}",
                    column_letters(area.start_col),
                    area.start_row,
                    column_letters(area.end_col),
                    area.end_row
                );
                if let Err(error) = self.run_worksheet_change(program, &target_address) {
                    result = Err(error);
                    self.0.xl.pending_worksheet_changes.clear();
                    break;
                }
            }
        }
        result
    }

    pub(super) fn dispatch_worksheet_change_after_range_write(
        &mut self,
        sheet: &str,
        area: Rect,
    ) -> Result<(), String> {
        let has_handler = self
            .0
            .xl
            .auto_event_program
            .as_ref()
            .is_some_and(|program| {
                program
                    .subs
                    .iter()
                    .any(|sub| sub.name.eq_ignore_ascii_case("worksheet_change"))
            });
        if self.0.xl.auto_event_suppression_depth != 0
            || !self.0.enable_events
            || sheet != self.0.active_sheet
            || !has_handler
        {
            return Ok(());
        }
        if self.0.vba.event_dispatch_depth != 0 {
            if self.0.xl.pending_worksheet_changes.len() >= MAX_AUTOMATIC_WORKSHEET_CHANGES {
                return Err(format!(
                    "Worksheet_Change event chain exceeded {} queued changes",
                    MAX_AUTOMATIC_WORKSHEET_CHANGES
                ));
            }
            self.0.xl.pending_worksheet_changes.push_back(area);
            return Ok(());
        }
        let program = self
            .0
            .xl
            .auto_event_program
            .as_ref()
            .expect("worksheet handler was checked above")
            .clone();
        let target_address = format!(
            "{}{}:{}{}",
            column_letters(area.start_col),
            area.start_row,
            column_letters(area.end_col),
            area.end_row
        );
        let outer_chain = !self.0.xl.automatic_event_chain_active;
        if outer_chain {
            self.0.xl.automatic_event_chain_active = true;
            self.0.xl.automatic_event_chain_count = 1;
        }
        let result = self
            .run_worksheet_change(&program, &target_address)
            .map(|_| ());
        if outer_chain {
            self.0.xl.automatic_event_chain_active = false;
            self.0.xl.pending_worksheet_changes.clear();
        }
        result
    }

    /// Run an entrypoint with an opt-in `Workbook_Open` dispatch first.
    ///
    /// The ordinary `run_sub` contract remains event-free for compatibility.
    /// If the program contains `Workbook_Open`, this method runs it only when
    /// events are enabled, then runs `sub_name`; an event failure prevents the
    /// main entrypoint from running.
    pub fn run_sub_with_events(&mut self, program: &Program, sub_name: &str) -> Result<(), String> {
        // Sheet code names are only consulted when selecting an automatic
        // worksheet event handler. Defer loading them until event dispatch so
        // ordinary workbook editing does not reopen every worksheet XML part.
        self.ensure_sheet_code_names_loaded()?;
        let previous = self.0.xl.auto_event_program.replace(program.clone());
        let result = (|| {
            if program
                .subs
                .iter()
                .any(|sub| sub.name.eq_ignore_ascii_case("workbook_open"))
            {
                self.run_event(program, "Workbook_Open")?;
            }
            self.run_sub(program, sub_name)
        })();
        self.0.xl.auto_event_program = previous;
        result
    }

    /// Run the opted-in macro and its Workbook_BeforeSave handler while
    /// the host still controls whether the output file is published.
    pub fn run_sub_for_save(&mut self, program: &Program, sub_name: &str) -> Result<(), String> {
        self.run_sub_with_events(program, sub_name)?;
        if !self.0.enable_events || self.0.vba.event_dispatch_depth != 0 {
            return Ok(());
        }
        let mut handlers = program
            .subs
            .iter()
            .filter(|sub| sub.name.eq_ignore_ascii_case("workbook_beforesave"));
        let Some(handler) = handlers.next() else {
            return Ok(());
        };
        if handlers.next().is_some() {
            return Err("duplicate Workbook_BeforeSave handler".into());
        }
        if handler.params.len() != 2
            || !matches!(
                handler.param_types.as_slice(),
                [Some(save_as_ui), Some(cancel)] if save_as_ui == "boolean" && cancel == "boolean"
            )
            || !matches!(
                handler.param_modes.get(1),
                Some(ParamMode::ByRef | ParamMode::DefaultByRef)
            )
        {
            return Err(
                "Workbook_BeforeSave requires Boolean SaveAsUI and ByRef Boolean Cancel".into(),
            );
        }

        // No Save As dialog is shown by the headless API. Bind Cancel to
        // a caller slot that cannot be named by VBA source.
        let cancel_slot = "\0workbook_before_save_cancel";
        self.0
            .variables
            .insert(cancel_slot.into(), Variant::Boolean(false));
        self.0.vba.event_dispatch_depth = 1;
        let result = self.call_sub_def_with_bindings(
            handler,
            vec![Variant::Boolean(false), Variant::Boolean(false)],
            &[None, Some(cancel_slot.into())],
            &HashSet::new(),
        );
        self.0.vba.event_dispatch_depth = 0;
        let canceled = self
            .0
            .variables
            .remove(cancel_slot)
            .is_some_and(|value| is_truthy(&value));
        result?;
        if canceled {
            return Err("CANCELED: Workbook_BeforeSave set Cancel to True".into());
        }
        Ok(())
    }

    /// Run a multi-module entrypoint with an opt-in, uniquely resolved
    /// `Workbook_Open` dispatch first. Class modules are not workbook event
    /// owners here. Multiple standard-module handlers are rejected rather
    /// than resolved by source traversal order.
    pub fn run_sub_multi_with_events(
        &mut self,
        modules: &[(String, Program)],
        entrypoint: &str,
    ) -> Result<(), String> {
        let open_handlers: Vec<_> = modules
            .iter()
            .filter(|(_, program)| !program.is_class_module)
            .filter(|(_, program)| {
                program
                    .subs
                    .iter()
                    .any(|sub| sub.name.eq_ignore_ascii_case("workbook_open"))
            })
            .collect();
        if open_handlers.len() > 1 {
            return Err(format!(
                "duplicate Workbook_Open across modules '{}' — event dispatch order is ambiguous",
                open_handlers
                    .iter()
                    .map(|(name, _)| name.as_str())
                    .collect::<Vec<_>>()
                    .join("', '")
            ));
        }
        let change_handlers: Vec<_> = modules
            .iter()
            .filter(|(_, program)| !program.is_class_module)
            .filter(|(_, program)| {
                program
                    .subs
                    .iter()
                    .any(|sub| sub.name.eq_ignore_ascii_case("worksheet_change"))
            })
            .collect();
        let selected_change_handler = match change_handlers.as_slice() {
            [] => None,
            [handler] => Some(*handler),
            _ => {
                let worksheet_handlers: Vec<_> = change_handlers
                    .iter()
                    .filter(|(name, _)| {
                        name.eq_ignore_ascii_case(&self.0.active_sheet)
                            || self
                                .0
                                .xl
                                .sheet_code_names
                                .get(&self.0.active_sheet)
                                .is_some_and(|code_name| name.eq_ignore_ascii_case(code_name))
                    })
                    .collect();
                if worksheet_handlers.len() == 1 {
                    Some(*worksheet_handlers[0])
                } else {
                    return Err(format!(
                        "duplicate Worksheet_Change across modules '{}' — event dispatch order is ambiguous",
                        change_handlers
                            .iter()
                            .map(|(name, _)| name.as_str())
                            .collect::<Vec<_>>()
                            .join("', '")
                    ));
                }
            }
        };
        let previous = self.0.xl.auto_event_program.take();
        if let Some((_, program)) = selected_change_handler {
            self.0.xl.auto_event_program = Some(program.clone());
        }
        let result = (|| {
            if let Some((_, program)) = open_handlers.first() {
                self.run_event(program, "Workbook_Open")?;
            }
            self.run_sub_multi_impl(modules, entrypoint, true)
        })();
        self.0.xl.auto_event_program = previous;
        result
    }

    /// `Application.OnTime EarliestTime, Procedure, [LatestTime], [Schedule]`.
    /// A headless run has no clock to wait on, so the procedure is queued
    /// and runs after the entrypoint returns; `Schedule:=False` cancels it.
    pub(super) fn application_on_time(&mut self, args: &[Expr]) -> Result<Variant, String> {
        let values = self.chain_args(
            args,
            &["earliesttime", "procedure", "latesttime", "schedule"],
            "Application.OnTime",
        )?;
        let time = to_f64(
            values[0]
                .as_ref()
                .ok_or_else(|| "Application.OnTime requires EarliestTime".to_string())?,
        )?;
        let procedure = vba_to_str(
            values[1]
                .as_ref()
                .ok_or_else(|| "Application.OnTime requires Procedure".to_string())?,
        );
        let schedule = values[3].as_ref().is_none_or(is_truthy);
        if schedule {
            self.0.xl.on_time_seq += 1;
            self.0
                .xl
                .on_time_queue
                .push((time, self.0.xl.on_time_seq, procedure));
        } else {
            self.0.xl.on_time_queue.retain(|(queued_time, _, name)| {
                !(name.eq_ignore_ascii_case(&procedure) && (*queued_time - time).abs() < 1e-9)
            });
        }
        Ok(Variant::Empty)
    }

    /// Runs the `Application.OnTime` queue, earliest first. A procedure that
    /// keeps rescheduling itself stops after `MAX_ON_TIME_RUNS` runs.
    pub(super) fn run_on_time_queue(&mut self) -> Result<(), String> {
        let mut runs = 0;
        while !self.0.xl.on_time_queue.is_empty() {
            let next = self
                .0
                .xl
                .on_time_queue
                .iter()
                .enumerate()
                .min_by(|(_, a), (_, b)| a.0.total_cmp(&b.0).then(a.1.cmp(&b.1)))
                .map(|(index, _)| index)
                .expect("queue is not empty");
            let (_, _, procedure) = self.0.xl.on_time_queue.remove(next);
            runs += 1;
            if runs > MAX_ON_TIME_RUNS {
                self.0.xl.on_time_queue.clear();
                return Err(format!(
                    "Application.OnTime: more than {MAX_ON_TIME_RUNS} scheduled runs; '{procedure}' keeps rescheduling itself"
                ));
            }
            self.application_run(&[Expr::Str(procedure)])?;
        }
        Ok(())
    }
}
