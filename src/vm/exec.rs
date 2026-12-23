//! Statement execution.

use super::*;

impl Vm {
    pub(super) fn exec_stmt(&mut self, spanned: &SpannedStmt) -> Result<(), String> {
        if self.exit_flag.is_some() {
            return Ok(());
        }
        self.charge_instruction()?;
        self.current_span = Some(spanned.span);
        self.record_trace("statement", Some(spanned.span), "started".to_string());
        self.sync_object_byref_aliases_from_targets();
        self.sync_byref_aliases_from_targets();
        let object_alias_values_before: HashMap<String, ObjectRef> = self
            .object_byref_aliases
            .iter()
            .flat_map(|frame| frame.keys())
            .filter_map(|parameter| {
                self.object_variables
                    .get(parameter)
                    .cloned()
                    .map(|value| (parameter.clone(), value))
            })
            .collect();
        let alias_values_before: HashMap<String, Variant> = self
            .byref_aliases
            .iter()
            .flat_map(|frame| frame.keys())
            .filter_map(|parameter| {
                self.variables
                    .get(parameter)
                    .cloned()
                    .map(|value| (parameter.clone(), value))
            })
            .collect();
        let mut result = if spanned.range_addrs.is_empty() {
            self.exec_stmt_inner(&spanned.stmt)
        } else {
            self.filled_range_addr_stmt(spanned)
                .and_then(|stmt| self.exec_stmt_inner(&stmt))
        }
        .and_then(|()| self.check_cell_budget());
        if result.is_ok()
            && let Some(error) = self.deferred_gc_error.take()
        {
            result = Err(error);
        }
        if let Err(alias_error) = self.reconcile_byref_aliases(&alias_values_before)
            && result.is_ok()
        {
            result = Err(alias_error);
        }
        if let Err(alias_error) = self.reconcile_object_byref_aliases(&object_alias_values_before)
            && result.is_ok()
        {
            result = Err(alias_error);
        }
        match result {
            Ok(()) => Ok(()),
            // `On Error Resume Next` is not honored in strict-resolution
            // mode (`diagnose`) — see the field doc on `strict_resolution`.
            Err(e)
                if !self.strict_resolution
                    && !e.starts_with("BUDGET:")
                    && !e.starts_with("SECURITY:")
                    && !e.starts_with(UNSUPPORTED_PREFIX)
                    && matches!(self.current_error_mode(), Some(ErrorMode::ResumeNext)) =>
            {
                self.record_error(&e);
                Ok(())
            }
            Err(e) => {
                self.record_trace("failure", Some(spanned.span), e.clone());
                Err(e)
            }
        }
    }

    /// Runs `name args` as a statement-position call to a user procedure
    /// (a method of the current class first, then a standard-module
    /// Function or Sub). Returns `Ok(false)` when no such procedure exists.
    pub(super) fn call_procedure_statement(
        &mut self,
        name: &str,
        args: &[Expr],
    ) -> Result<bool, String> {
        let class_id = self.current_class_instance_id();
        let class_has_sub = class_id.is_some_and(|id| {
            self.class_instances
                .get(&id)
                .and_then(|instance| self.class_defs.get(&instance.class_name))
                .is_some_and(|definition| definition.methods.contains_key(name))
        });
        let class_has_func = class_id.is_some_and(|id| {
            self.class_instances
                .get(&id)
                .and_then(|instance| self.class_defs.get(&instance.class_name))
                .is_some_and(|definition| definition.functions.contains_key(name))
        });
        if class_has_sub {
            self.call_class_sub_expr(class_id.expect("checked above"), name, args, None)?;
        } else if class_has_func {
            let _ =
                self.call_class_func_expr(class_id.expect("checked above"), name, args, None)?;
        } else if let Some(func) = self.user_funcs.get(name).cloned() {
            let _ = self.call_func_def_exprs(&func, args)?;
        } else if let Some(sub) = self.user_subs.get(name).cloned() {
            self.call_sub_def_exprs(&sub, args)?;
        } else {
            return Ok(false);
        }
        Ok(true)
    }

    /// A copy of `spanned.stmt` with its computed `Range(...)` addresses
    /// (`Range("A" & n)`, `Range(Cells(1, 1), Cells(n, 2))`) evaluated and
    /// filled in. A computed `With Worksheets(...)` key is resolved like any
    /// other sheet key, so a number there is a 1-based tab index.
    pub(super) fn filled_range_addr_stmt(&mut self, spanned: &SpannedStmt) -> Result<Stmt, String> {
        let mut stmt = spanned.stmt.clone();
        if let Stmt::WithSheet { sheet_name, .. } = &mut stmt
            && let Some(index) = sheet_name.strip_prefix(RANGE_ADDR_SLOT)
            && let Ok(index) = index.parse::<usize>()
            && let Some(key) = spanned.range_addrs.get(index)
        {
            let (key, _) = self.resolve_sheet_expr(key)?;
            *sheet_name = key;
            return Ok(stmt);
        }
        let values = self.eval_range_addrs(&spanned.range_addrs)?;
        stmt.fill_range_addrs(&values);
        Ok(stmt)
    }

    /// The address named by the arguments of `ws.Range(...)`: one address
    /// string, or two corners (`ws.Range("A1", "C3")`,
    /// `ws.Range(ws.Cells(1, 1), ws.Cells(n, 3))`).
    pub(super) fn range_args_addr(&mut self, args: &[Expr], what: &str) -> Result<String, String> {
        let parts: Vec<Expr> = args.iter().cloned().map(parser::range_addr_part).collect();
        let parts = self.eval_range_addrs(&parts)?;
        match parts.as_slice() {
            [addr] => Ok(addr.clone()),
            [first, second] => Ok(format!("{first}:{second}")),
            _ => Err(format!("{what} requires one address or two cells")),
        }
    }

    /// Evaluates computed `Range(...)` arguments to address text.
    pub(super) fn eval_range_addrs(&mut self, addrs: &[Expr]) -> Result<Vec<String>, String> {
        addrs
            .iter()
            .map(|addr| {
                let value = self.eval_expr(addr)?;
                let text = match &value {
                    Variant::Str(text) => text.trim().to_string(),
                    Variant::Empty => String::new(),
                    other => {
                        return Err(format!(
                            "Range(...) expects an address string, got {}",
                            vba_to_str(other)
                        ));
                    }
                };
                if text.is_empty() {
                    return Err("Range(...) address is empty".to_string());
                }
                // Sheet names keep their case; the A1 part is uppercased,
                // the same as a literal address.
                let text = match text.rsplit_once('!') {
                    Some((sheet, cells)) => format!("{}!{}", sheet, cells.to_uppercase()),
                    None => text.to_uppercase(),
                };
                Ok(parser::normalize_range_span(&text))
            })
            .collect()
    }

    pub(super) fn exec_stmt_inner(&mut self, stmt: &Stmt) -> Result<(), String> {
        match stmt {
            Stmt::ObjectPropertySet {
                object,
                property,
                value,
            } => {
                return self.exec_object_property_set(object, property, value);
            }
            Stmt::ObjectMethod {
                object,
                method,
                args,
            } => {
                return self.exec_object_method(object, method, args);
            }
            Stmt::WorkbookMethod {
                workbook,
                method,
                args,
            } => {
                let workbook = match workbook {
                    ObjectExpr::Var(name) if name == "thisworkbook" => ObjectRef::Workbook,
                    ObjectExpr::Var(name) if name == "activeworkbook" => self.active_workbook_ref(),
                    other => self.eval_object_expr(other)?,
                };
                if method.is_empty() {
                    return Ok(());
                }
                return self.workbook_method(workbook, method, args);
            }
            Stmt::DebugPrint { values } => {
                let mut fields = Vec::with_capacity(values.len());
                for value in values {
                    fields.push(self.eval_expr(value)?.to_string());
                }
                self.record_debug_output(fields.join("\t"));
            }
            Stmt::DebugAssert { condition } => {
                if !is_truthy(&self.eval_expr(condition)?)
                    && matches!(self.debug_assert_policy, DebugAssertPolicy::Error)
                {
                    return Err("Debug.Assert failed".to_string());
                }
            }
            Stmt::Assignment { var, value } => {
                let v = self.eval_expr(value)?;
                self.check_variant_budget(&v)?;
                self.assign_scalar_variable(var, v)?;
            }
            Stmt::CellWrite { row, col, value } => {
                let r = to_cell_index(self.eval_expr(row)?, "row")?;
                let c = to_cell_index(self.eval_expr(col)?, "col")?;
                let v = self.eval_expr(value)?;
                self.set_cell_value(r, c, v)?;
            }
            Stmt::SetCalcMode(mode) => {
                let m = match mode {
                    CalcModeValue::Automatic => CalculationMode::Automatic,
                    CalcModeValue::Manual => CalculationMode::Manual,
                };
                self.set_calc_mode(m)?;
            }
            Stmt::For {
                var,
                from,
                to,
                step,
                body,
            } => {
                let mut i = to_f64(&self.eval_expr(from)?)?;
                let to_f = to_f64(&self.eval_expr(to)?)?;
                let step_f = match step {
                    Some(s) => to_f64(&self.eval_expr(s)?)?,
                    None => 1.0,
                };
                if step_f == 0.0 {
                    return Err("For loop: step cannot be zero".into());
                }
                let mut exited = false;
                'for_loop: while (step_f > 0.0 && i <= to_f) || (step_f < 0.0 && i >= to_f) {
                    self.check_deadline()?;
                    self.variables.insert(var.clone(), as_int_if_whole(i));
                    for s in body {
                        self.exec_stmt(s)?;
                        if matches!(self.exit_flag, Some(ExitKind::For)) {
                            self.exit_flag = None;
                            exited = true;
                            break 'for_loop;
                        }
                        if self.exit_flag.is_some() {
                            return Ok(());
                        }
                    }
                    // VBA re-reads the counter each pass, so an assignment
                    // to it inside the body moves the loop.
                    if let Some(value) = self.variables.get(var) {
                        i = to_f64(value)?;
                    }
                    i += step_f;
                }
                // On normal completion the counter is left one step past
                // the end (`For i = 1 To 3` leaves i = 4), or at the start
                // value when the body never ran.
                if !exited {
                    self.variables.insert(var.clone(), as_int_if_whole(i));
                }
            }
            Stmt::ForEach { var, source, body } => match source {
                ForEachSource::Range(range_addr) => {
                    let ((r1, c1), (r2, c2)) = self
                        .resolve_range_addr(range_addr)
                        .ok_or_else(|| format!("ForEach: invalid range '{}'", range_addr))?;
                    'fe_range: for r in r1..=r2 {
                        for c in c1..=c2 {
                            self.check_deadline()?;
                            let v = self.get_cell(r, c);
                            self.check_variant_budget(&v)?;
                            self.variables.insert(var.clone(), v);
                            // A Range iteration variable exposes both its
                            // default value and the single-cell Range object.
                            self.assign_object_variable(
                                var.clone(),
                                ObjectRef::Range(RangeRef::single(
                                    self.active_sheet.clone(),
                                    Rect {
                                        start_row: r,
                                        start_col: c,
                                        end_row: r,
                                        end_col: c,
                                    },
                                )),
                            )?;
                            for s in body {
                                self.exec_stmt(s)?;
                                if matches!(self.exit_flag, Some(ExitKind::For)) {
                                    self.exit_flag = None;
                                    break 'fe_range;
                                }
                                if self.exit_flag.is_some() {
                                    return Ok(());
                                }
                            }
                        }
                    }
                }
                ForEachSource::ObjectVar(collection_var) => {
                    // A name that is not an object variable may still hold a
                    // Variant array (`For Each v In arr`, a ParamArray, the
                    // result of `Split`/`Array`). Real VBA visits its
                    // elements in storage order, first subscript fastest.
                    if self.object_variable_ref(collection_var).is_none()
                        && let Ok(value) = self.eval_expr(&Expr::Var(collection_var.clone()))
                        && let Some(values) = for_each_array_values(&value)
                    {
                        let values = values.into_iter().map(CollectionValue::Scalar).collect();
                        self.run_dictionary_for_each(var, values, body)?;
                    } else if let Some(ObjectRef::Range(range)) =
                        self.object_variable_ref(collection_var)
                    {
                        // `For Each c In r` over a Range variable.
                        let values = range_cell_objects(&range)?;
                        self.run_dictionary_for_each(var, values, body)?;
                    } else {
                        let id = self.collection_id(collection_var)?;
                        self.run_collection_for_each(var, id, body)?;
                    }
                }
                ForEachSource::Worksheets => {
                    let workbook = self.active_workbook_ref();
                    let values = self.workbook_sheet_objects(&workbook)?;
                    self.run_dictionary_for_each(var, values, body)?;
                }
                ForEachSource::WorkbookWorksheets(name) => {
                    let workbook = match name.as_str() {
                        "thisworkbook" => ObjectRef::Workbook,
                        "activeworkbook" => self.active_workbook_ref(),
                        _ => match self.object_variable_ref(name) {
                            Some(reference) => reference,
                            None => return Err(format!("Object variable '{}' is not set", name)),
                        },
                    };
                    let values = self.workbook_sheet_objects(&workbook)?;
                    self.run_dictionary_for_each(var, values, body)?;
                }
                ForEachSource::Expr(source)
                    if matches!(
                        source,
                        Expr::ObjectRead { member, .. } if member.is_empty()
                    ) || matches!(source, Expr::WithRangeAddrs { expr, .. }
                        if matches!(expr.as_ref(), Expr::ObjectRead { member, .. } if member.is_empty())) =>
                {
                    let values = match self.expr_to_object(source)? {
                        ObjectRef::Range(range) => range_cell_objects(&range)?,
                        ObjectRef::Table(table) => self
                            .table_for_each_items(&table)?
                            .into_iter()
                            .map(CollectionValue::Object)
                            .collect(),
                        _ => {
                            return Err("For Each over this object is not supported".to_string());
                        }
                    };
                    self.run_dictionary_for_each(var, values, body)?;
                }
                ForEachSource::Expr(source) => {
                    let value = self.eval_expr(source)?;
                    let values = for_each_array_values(&value).ok_or_else(|| {
                        "For Each may only iterate over a collection object or an array".to_string()
                    })?;
                    let values = values.into_iter().map(CollectionValue::Scalar).collect();
                    self.run_dictionary_for_each(var, values, body)?;
                }
                ForEachSource::DictionaryKeys(dictionary_var) => {
                    let id = self.dictionary_id(dictionary_var)?;
                    let keys = self
                        .dictionaries
                        .get(&id)
                        .ok_or_else(|| OBJECT_NOT_SET.to_string())?
                        .entries
                        .iter()
                        .map(|entry| Self::dictionary_display_key(&entry.key))
                        .collect::<Vec<_>>();
                    let values = keys
                        .into_iter()
                        .map(|key| CollectionValue::Scalar(Variant::Str(key.into())))
                        .collect();
                    self.run_dictionary_for_each(var, values, body)?;
                }
                ForEachSource::DictionaryItems(dictionary_var) => {
                    let id = self.dictionary_id(dictionary_var)?;
                    let values = self
                        .dictionaries
                        .get(&id)
                        .ok_or_else(|| OBJECT_NOT_SET.to_string())?
                        .entries
                        .iter()
                        .map(|entry| entry.value.clone())
                        .collect();
                    self.run_dictionary_for_each(var, values, body)?;
                }
            },
            Stmt::If {
                condition,
                then_body,
                else_body,
            } => {
                let branch = if is_truthy(&self.eval_expr(condition)?) {
                    then_body
                } else {
                    else_body
                };
                for s in branch {
                    self.exec_stmt(s)?;
                    if self.exit_flag.is_some() {
                        return Ok(());
                    }
                }
            }
            Stmt::DoLoop {
                pre_cond,
                post_cond,
                body,
            } => {
                let check = |vm: &mut Vm, cond: &Option<(bool, Expr)>| -> Result<bool, String> {
                    match cond {
                        None => Ok(true),
                        Some((is_until, expr)) => {
                            let v = vm.eval_expr(expr)?;
                            Ok(if *is_until {
                                !is_truthy(&v)
                            } else {
                                is_truthy(&v)
                            })
                        }
                    }
                };
                'do_loop: while check(self, pre_cond)? {
                    self.check_deadline()?;
                    for s in body {
                        self.exec_stmt(s)?;
                        if matches!(self.exit_flag, Some(ExitKind::Do)) {
                            self.exit_flag = None;
                            break 'do_loop;
                        }
                        if self.exit_flag.is_some() {
                            return Ok(());
                        }
                    }
                    if !check(self, post_cond)? {
                        break 'do_loop;
                    }
                }
            }
            Stmt::SelectCase {
                expr,
                cases,
                else_body,
            } => {
                let val = self.eval_expr(expr)?;
                let mut matched = false;
                'outer: for (matchers, body) in cases {
                    for m in matchers {
                        let hit = match m {
                            CaseMatch::Value(v) => {
                                vba_eq_with_compare(&val, &self.eval_expr(v)?, self.option_compare)
                            }
                            CaseMatch::Range(lo, hi) => {
                                let l = self.eval_expr(lo)?;
                                let h = self.eval_expr(hi)?;
                                vba_cmp_with_compare(&val, &l, self.option_compare)?
                                    != std::cmp::Ordering::Less
                                    && vba_cmp_with_compare(&val, &h, self.option_compare)?
                                        != std::cmp::Ordering::Greater
                            }
                            CaseMatch::IsOp(op, rhs) => {
                                let r = self.eval_expr(rhs)?;
                                match op {
                                    VbaBinOp::Eq => {
                                        vba_eq_with_compare(&val, &r, self.option_compare)
                                    }
                                    VbaBinOp::Ne => {
                                        !vba_eq_with_compare(&val, &r, self.option_compare)
                                    }
                                    VbaBinOp::Lt => {
                                        vba_cmp_with_compare(&val, &r, self.option_compare)?
                                            == std::cmp::Ordering::Less
                                    }
                                    VbaBinOp::Le => {
                                        vba_cmp_with_compare(&val, &r, self.option_compare)?
                                            != std::cmp::Ordering::Greater
                                    }
                                    VbaBinOp::Gt => {
                                        vba_cmp_with_compare(&val, &r, self.option_compare)?
                                            == std::cmp::Ordering::Greater
                                    }
                                    VbaBinOp::Ge => {
                                        vba_cmp_with_compare(&val, &r, self.option_compare)?
                                            != std::cmp::Ordering::Less
                                    }
                                    _ => false,
                                }
                            }
                        };
                        if hit {
                            for s in body {
                                self.exec_stmt(s)?;
                            }
                            matched = true;
                            break 'outer;
                        }
                    }
                }
                if !matched {
                    for s in else_body {
                        self.exec_stmt(s)?;
                    }
                }
            }
            Stmt::ExitFor => self.exit_flag = Some(ExitKind::For),
            Stmt::ExitDo => self.exit_flag = Some(ExitKind::Do),
            Stmt::ExitSub => self.exit_flag = Some(ExitKind::Sub),
            Stmt::ExitFunction => self.exit_flag = Some(ExitKind::Function),
            Stmt::OnError { resume_next } => {
                // `On Error Resume Next` (true) / `On Error GoTo 0` (false)
                // — both scoped to the current frame only.
                self.set_current_error_mode(if *resume_next {
                    ErrorMode::ResumeNext
                } else {
                    ErrorMode::Disabled
                });
            }
            Stmt::OnErrorGoTo(label) => {
                self.set_current_error_mode(ErrorMode::GoTo(label.clone()));
            }
            Stmt::ErrClear => {
                self.err_number = 0;
                self.err_description.clear();
                self.err_source.clear();
                self.err_help_file.clear();
                self.err_help_context = 0;
            }
            Stmt::ErrRaise {
                number,
                source,
                description,
                help_file,
                help_context,
            } => {
                let number = to_i64_rounded(&self.eval_expr(number)?)?;
                let source = match source {
                    Some(s) => self.eval_expr(s)?.to_string(),
                    None => String::new(),
                };
                let description = match description {
                    Some(d) => self.eval_expr(d)?.to_string(),
                    None => default_description_for_vba_error_number(number).to_string(),
                };
                let help_file = match help_file {
                    Some(h) => self.eval_expr(h)?.to_string(),
                    None => String::new(),
                };
                let help_context = match help_context {
                    Some(h) => to_i64_rounded(&self.eval_expr(h)?)?,
                    None => 0,
                };
                self.pending_raised_error = Some(RaisedError {
                    number,
                    description: description.clone(),
                    source,
                    help_file,
                    help_context,
                });
                return Err(description);
            }
            Stmt::Label(_) => {} // no-op during normal execution
            Stmt::GoTo(label) => {
                self.pending_goto = Some(label.clone());
            }
            Stmt::Resume { .. } => {
                // After error handler runs: clear error state, continue.
                // Already `Disabled` by the time a `GoTo` handler's own
                // body reaches a `Resume` (consumed on the jump itself —
                // see `exec_body`), so this only matters if the handler
                // ran under `Resume Next` instead.
                self.set_current_error_mode(ErrorMode::Disabled);
            }
            Stmt::CallSub { name, args } => {
                if !self.call_procedure_statement(name, args)? {
                    return Err(format!("Sub/Function '{}' not found", name));
                }
            }
            Stmt::BareCall { name, args } => {
                // `DoEvents`: nothing else is waiting to run.
                if name == "doevents" && args.is_empty() && !self.user_subs.contains_key(name) {
                    return Ok(());
                }
                if self.call_procedure_statement(name, args)? {
                    // A user procedure, which wins over a built-in name.
                } else if name == "randomize" && args.len() <= 1 {
                    let seed = match args.first() {
                        Some(arg) => Some(to_f64(&self.eval_expr(arg)?)?),
                        None => None,
                    };
                    crate::formula::eval::vba_randomize(seed);
                } else {
                    // Not a procedure: an unmodeled built-in statement such
                    // as `Beep` or `Shell "..."`, skipped as before.
                    let reason = parser::bare_statement_reason(name);
                    self.skip_unsupported(&reason)?;
                }
            }
            Stmt::ObjectMethodCall {
                target,
                method,
                args,
            } => {
                let reference = self.object_target_ref(target)?;
                if let Some(workbook @ (ObjectRef::Workbook | ObjectRef::HostWorkbook(_))) =
                    reference
                {
                    if matches!(workbook, ObjectRef::Workbook)
                        && !matches!(
                            method.as_str(),
                            "close" | "activate" | "save" | "saveas" | "savecopyas"
                        )
                    {
                        // Unchanged: other ThisWorkbook methods are not modeled.
                        let reason = object_method_noop_reason(target, method);
                        return self.skip_unsupported(&reason);
                    }
                    return self.workbook_method(workbook, method, args);
                }
                if let Some(ObjectRef::Worksheet(key)) = reference {
                    self.worksheet_method(&key, method, args)?;
                } else if let Some(ObjectRef::Dictionary(id)) = reference {
                    if method == "removeall" && args.is_empty() {
                        self.dictionaries
                            .get_mut(&id)
                            .ok_or_else(|| OBJECT_NOT_SET.to_string())?
                            .entries
                            .clear();
                    } else {
                        return Err(format!("Dictionary method '{}' is not implemented", method));
                    }
                } else if let Some(ObjectRef::Rule(rule)) = reference {
                    return self.rule_method(rule, method, args);
                } else if let Some(ObjectRef::Sort(sort)) = reference {
                    return self.sort_method(sort, method, args);
                } else if let Some(ObjectRef::Table(table)) = reference {
                    return self.table_method(table, method, args);
                } else if let Some(ObjectRef::AutoFilter(filter)) = reference {
                    return self.autofilter_method(filter, method, args);
                } else if let Some(ObjectRef::Range(range)) = reference {
                    if method == "sort" {
                        return self.range_sort(range, args);
                    }
                    if method == "autofilter" {
                        return self.range_autofilter(range, args);
                    } else if method == "advancedfilter" {
                        return self.range_advanced_filter(range, args);
                    } else if matches!(method.as_str(), "merge" | "unmerge") {
                        self.range_merge_method(&range, method, args)?;
                    } else if matches!(method.as_str(), "clear" | "clearcontents") {
                        if !args.is_empty() {
                            return Err(format!("Range.{} expects no arguments", method));
                        }
                        let area = *range.single_rect().ok_or_else(|| {
                            format!("Range.{}: multi-area range cannot be cleared", method)
                        })?;
                        self.clear_range_on_sheet(&range.sheet, area, method == "clearcontents")?;
                    } else {
                        // `r.Delete`, `r.Insert Shift:=xlDown`, `r.Copy dst`,
                        // `r.Select`, ...: the same methods a chained
                        // `Range("A1").Offset(1).Delete` runs.
                        let result = self.range_object_method(range, method, args);
                        if result.is_err()
                            && matches!(target, ObjectTarget::CurrentWith)
                            && args.is_empty()
                        {
                            // An unmodeled `.Method` inside `With r` stays a
                            // reported no-op, as before.
                            return self.skip_unsupported(&format!(
                                "Range method '{}' is not implemented",
                                method
                            ));
                        }
                        return result;
                    }
                } else if let Some(ObjectRef::Class(id)) = reference {
                    let static_type = self.object_target_static_type(target);
                    if self
                        .class_sub_for(id, method, static_type.as_deref())
                        .is_ok()
                    {
                        self.call_class_sub_expr(id, method, args, static_type.as_deref())?;
                    } else if let Ok((function, _)) =
                        self.class_func_for(id, method, static_type.as_deref())
                    {
                        if self.is_object_type_name(function.return_type.as_deref()) {
                            let _ = self.call_class_object_func_expr(
                                id,
                                method,
                                args,
                                static_type.as_deref(),
                            )?;
                        } else {
                            let _ = self.call_class_func_expr(
                                id,
                                method,
                                args,
                                static_type.as_deref(),
                            )?;
                        }
                    } else {
                        let _ = self.call_property_get_scalar(
                            id,
                            method,
                            args,
                            static_type.as_deref(),
                        )?;
                    }
                    self.reclaim_unreachable_collections();
                } else {
                    // Not a modeled object: the call has no effect, except
                    // that an external effect (`wb.Save`, `wb.Close`) is
                    // still refused when blocking is on.
                    let reason = object_method_noop_reason(target, method);
                    self.skip_unsupported(&reason)?;
                }
            }
            Stmt::SetAppProp { prop, value } => {
                let v = self.eval_expr(value)?;
                if prop == "cutcopymode" && !is_truthy(&v) {
                    self.clipboard = None;
                }
                if prop == "enableevents" {
                    self.enable_events = is_truthy(&v);
                }
            }
            Stmt::RangeName { addr, name } => {
                self.named_ranges.insert(name.to_lowercase(), addr.clone());
            }
            Stmt::RangeWrite {
                addr,
                is_formula,
                value,
            } => {
                let active = self.active_sheet.clone();
                self.check_sheet_not_protected(&active, &active)?;
                let v = self.eval_expr(value)?;
                self.check_variant_budget(&v)?;
                let ((r1, c1), (r2, c2)) = self
                    .resolve_range_addr(addr)
                    .ok_or_else(|| format!("RangeWrite: invalid address '{}'", addr))?;
                if *is_formula {
                    let s = vba_to_str(&v);
                    self.auto_event_suppression_depth += 1;
                    let result = (|| -> Result<(), String> {
                        for r in r1..=r2 {
                            for c in c1..=c2 {
                                self.set_cell_formula(r, c, &s)?;
                            }
                        }
                        Ok(())
                    })();
                    self.auto_event_suppression_depth -= 1;
                    result?;
                    self.dispatch_worksheet_change_after_range_write(
                        &active,
                        Rect {
                            start_row: r1,
                            start_col: c1,
                            end_row: r2,
                            end_col: c2,
                        },
                    )?;
                } else {
                    let sheet = self.active_sheet.clone();
                    self.set_scalar_range_on_sheet(
                        &sheet,
                        Rect {
                            start_row: r1,
                            start_col: c1,
                            end_row: r2,
                            end_col: c2,
                        },
                        &v,
                    )?;
                }
            }
            Stmt::RangeClear {
                addr,
                contents_only,
            } => {
                let ((r1, c1), (r2, c2)) = self
                    .resolve_range_addr(addr)
                    .ok_or_else(|| format!("RangeClear: invalid address '{}'", addr))?;
                let sheet = self.active_sheet.clone();
                self.clear_range_on_sheet(
                    &sheet,
                    Rect {
                        start_row: r1,
                        start_col: c1,
                        end_row: r2,
                        end_col: c2,
                    },
                    *contents_only,
                )?;
            }
            Stmt::RangeOffsetWrite {
                addr,
                row_off,
                col_off,
                value,
            } => {
                let active = self.active_sheet.clone();
                self.check_sheet_not_protected(&active, &active)?;
                let v = self.eval_expr(value)?;
                let (base_r, base_c) = parse_cell_addr(addr)
                    .ok_or_else(|| format!("RangeOffsetWrite: invalid address '{}'", addr))?;
                let ro = to_f64(&self.eval_expr(row_off)?)? as i64;
                let co = to_f64(&self.eval_expr(col_off)?)? as i64;
                let row = base_r as i64 + ro;
                let col = base_c as i64 + co;
                if !(1..=u32::MAX as i64).contains(&row) || !(1..=u32::MAX as i64).contains(&col) {
                    return Err(
                        "RangeOffsetWrite: offset resolves outside worksheet coordinates"
                            .to_string(),
                    );
                }
                self.set_cell_value_on_sheet(&active, row as u32, col as u32, v)?;
            }
            Stmt::RangeDelete { addr, axis } => {
                let active = self.active_sheet.clone();
                self.check_sheet_not_protected(&active, &active)?;
                // `Range("A:C")` / `Range("2:3")` -- a whole-column/-row address
                // names its own axis, whatever qualifier came with it.
                if let Some((axis, start, count)) = parse_whole_line_spec(addr) {
                    return self.delete_or_insert_lines(axis, start, count, true);
                }
                let ((r1, c1), (r2, c2)) = self
                    .resolve_range_addr(addr)
                    .ok_or_else(|| format!("RangeDelete: invalid address '{}'", addr))?;
                match axis {
                    Axis::Row => self.delete_rows(r1, r2 - r1 + 1)?,
                    Axis::Column => self.delete_cols(c1, c2 - c1 + 1)?,
                }
            }
            Stmt::RangeInsert { addr, axis } => {
                let active = self.active_sheet.clone();
                self.check_sheet_not_protected(&active, &active)?;
                if let Some((axis, start, count)) = parse_whole_line_spec(addr) {
                    return self.delete_or_insert_lines(axis, start, count, false);
                }
                let ((r1, c1), (r2, c2)) = self
                    .resolve_range_addr(addr)
                    .ok_or_else(|| format!("RangeInsert: invalid address '{}'", addr))?;
                match axis {
                    Axis::Row => self.insert_rows(r1, r2 - r1 + 1)?,
                    Axis::Column => self.insert_cols(c1, c2 - c1 + 1)?,
                }
            }
            Stmt::RowColDelete { axis, index } => {
                let active = self.active_sheet.clone();
                self.check_sheet_not_protected(&active, &active)?;
                let (start, count) = self.resolve_row_col_index(*axis, index, "RowColDelete")?;
                return self.delete_or_insert_lines(*axis, start, count, true);
            }
            Stmt::RowColInsert { axis, index } => {
                let active = self.active_sheet.clone();
                self.check_sheet_not_protected(&active, &active)?;
                let (start, count) = self.resolve_row_col_index(*axis, index, "RowColInsert")?;
                return self.delete_or_insert_lines(*axis, start, count, false);
            }
            Stmt::SheetRowColEdit {
                sheet,
                axis,
                index,
                delete,
            } => {
                let (key, display) = self.resolve_sheet_expr(sheet)?;
                self.check_strict_sheet_exists(&display, &key)?;
                if !self.sheets.contains_key(&key) {
                    return Err(format!("Sheets(\"{}\"): no such sheet", display));
                }
                self.check_sheet_not_protected(&key, &display)?;
                let (start, count) = self.resolve_row_col_index(*axis, index, "SheetRowColEdit")?;
                match (axis, delete) {
                    (Axis::Row, true) => self.delete_rows_on_sheet(&key, start, count)?,
                    (Axis::Column, true) => self.delete_cols_on_sheet(&key, start, count)?,
                    (Axis::Row, false) => self.insert_rows_on_sheet(&key, start, count)?,
                    (Axis::Column, false) => self.insert_cols_on_sheet(&key, start, count)?,
                }
            }
            Stmt::RangeSort { addr, args } => {
                let ((r1, c1), (r2, c2)) = self
                    .resolve_range_addr(addr)
                    .ok_or_else(|| format!("RangeSort: invalid address '{}'", addr))?;
                let range = RangeRef::single(
                    self.active_sheet.clone(),
                    Rect {
                        start_row: r1,
                        start_col: c1,
                        end_row: r2,
                        end_col: c2,
                    },
                );
                self.range_sort(range, args)?;
            }
            Stmt::RangeAutoFilter { addr, args } => {
                let active = self.active_sheet.clone();
                let ((r1, c1), (r2, c2)) = self
                    .resolve_range_addr(addr)
                    .ok_or_else(|| format!("RangeAutoFilter: invalid address '{}'", addr))?;
                let range = RangeRef::single(
                    active,
                    Rect {
                        start_row: r1,
                        start_col: c1,
                        end_row: r2,
                        end_col: c2,
                    },
                );
                return self.range_autofilter(range, args);
            }
            Stmt::RangeCopy { src, dst } => {
                let areas = self
                    .resolve_multi_area_addr(src)
                    .ok_or_else(|| format!("RangeCopy: invalid source range '{}'", src))?;
                // `resolve_multi_area_addr` never returns `Some(vec![])` — every
                // comma-separated piece (at least 1) must itself parse.
                let sheet = self.active_sheet.clone();
                self.copy_areas_to_clipboard(sheet, areas, src.clone());
                if let Some(dst_addr) = dst {
                    self.do_paste(dst_addr, false)?;
                }
            }
            Stmt::RangeObjectCopy { var, dst } => {
                self.require_live_object(var)?;
                let obj = self
                    .object_variable_ref(var)
                    .ok_or_else(|| format!("'{}' is Nothing — Set was never called", var))?;
                let r = expect_range_ref(obj, "Copy")?;
                let display = format!("<{}>", var);
                self.copy_areas_to_clipboard(r.sheet, r.areas, display);
                if let Some(dst_addr) = dst {
                    self.do_paste(dst_addr, false)?;
                }
            }
            Stmt::CollectionAdd {
                target,
                item,
                key,
                before,
                after,
            } => {
                if let Some(id) = self.collection_target_class_id(target)? {
                    let mut args = vec![self.eval_expr(item)?];
                    for optional in [key, before, after].into_iter().flatten() {
                        args.push(self.eval_expr(optional)?);
                    }
                    self.call_class_sub(id, "add", &args)?;
                    self.reclaim_unreachable_collections();
                    return Ok(());
                }
                if let Some(id) = self.dictionary_target_id(target)? {
                    if before.is_some() || after.is_some() || key.is_none() {
                        return Err(
                            "Dictionary.Add requires a key and does not support Before/After"
                                .to_string(),
                        );
                    }
                    let key_expr = key.as_ref().unwrap();
                    let key = Self::dictionary_key(
                        self.eval_expr(item)?,
                        self.dictionaries
                            .get(&id)
                            .ok_or_else(|| OBJECT_NOT_SET.to_string())?
                            .compare_mode,
                    )?;
                    let item = self.eval_collection_value(key_expr)?;
                    if let CollectionValue::Scalar(value) = &item {
                        self.check_variant_budget(value)?;
                    }
                    let current_len = self
                        .dictionaries
                        .get(&id)
                        .ok_or_else(|| OBJECT_NOT_SET.to_string())?
                        .entries
                        .len();
                    self.check_collection_capacity(current_len)?;
                    let dictionary = self
                        .dictionaries
                        .get_mut(&id)
                        .ok_or_else(|| OBJECT_NOT_SET.to_string())?;
                    if dictionary.entries.iter().any(|entry| entry.key == key) {
                        return Err("Key already exists".to_string());
                    }
                    dictionary
                        .entries
                        .push(DictionaryEntry { key, value: item });
                    self.reclaim_unreachable_collections();
                    return Ok(());
                }
                let id = self.collection_target_id(target)?;
                let item = self.eval_collection_value(item)?;
                if let CollectionValue::Scalar(value) = &item {
                    self.check_variant_budget(value)?;
                }
                let key = match key {
                    Some(expr) => Some(Self::collection_key(self.eval_expr(expr)?)?),
                    None => None,
                };
                let before = match before {
                    Some(expr) => Some(self.eval_expr(expr)?),
                    None => None,
                };
                let after = match after {
                    Some(expr) => Some(self.eval_expr(expr)?),
                    None => None,
                };
                if before.is_some() && after.is_some() {
                    return Err(COLLECTION_INVALID_INDEX.to_string());
                }
                let current_len = self
                    .collections
                    .get(&id)
                    .ok_or_else(|| OBJECT_NOT_SET.to_string())?
                    .items
                    .len();
                self.check_collection_capacity(current_len)?;
                if let Some(ref candidate) = key
                    && self.collections.get(&id).is_some_and(|collection| {
                        collection.items.iter().any(|entry| {
                            entry
                                .key
                                .as_deref()
                                .is_some_and(|existing| existing.eq_ignore_ascii_case(candidate))
                        })
                    })
                {
                    return Err(COLLECTION_DUPLICATE_KEY.to_string());
                }
                let position = if let Some(index) = before.as_ref() {
                    self.collection_position(id, index)?
                } else if let Some(index) = after.as_ref() {
                    self.collection_position(id, index)? + 1
                } else {
                    current_len
                };
                self.collections
                    .get_mut(&id)
                    .ok_or_else(|| OBJECT_NOT_SET.to_string())?
                    .items
                    .insert(position, CollectionEntry { value: item, key });
            }
            Stmt::CollectionRemove { target, index } => {
                if let Some(id) = self.collection_target_class_id(target)? {
                    let arg = self.eval_expr(index)?;
                    self.call_class_sub(id, "remove", &[arg])?;
                    self.reclaim_unreachable_collections();
                    return Ok(());
                }
                if let Some(id) = self.dictionary_target_id(target)? {
                    let key = self.eval_expr(index)?;
                    let dictionary = self
                        .dictionaries
                        .get_mut(&id)
                        .ok_or_else(|| OBJECT_NOT_SET.to_string())?;
                    let normalized = Self::dictionary_key(key, dictionary.compare_mode)?;
                    let position = dictionary
                        .entries
                        .iter()
                        .position(|entry| entry.key == normalized)
                        .ok_or_else(|| COLLECTION_INVALID_INDEX.to_string())?;
                    dictionary.entries.remove(position);
                    self.reclaim_unreachable_collections();
                    return Ok(());
                }
                let id = self.collection_target_id(target)?;
                let index = self.eval_expr(index)?;
                let position = self.collection_position(id, &index)?;
                self.collections
                    .get_mut(&id)
                    .ok_or_else(|| OBJECT_NOT_SET.to_string())?
                    .items
                    .remove(position);
                self.reclaim_unreachable_collections();
            }
            Stmt::Set { var, value } => {
                if let Some(id) = self.current_class_instance_id()
                    && self
                        .class_field_def(id, var)
                        .is_some_and(|field| self.is_object_type_name(field.type_name.as_deref()))
                {
                    let obj = self.eval_object_expr(value)?;
                    self.set_class_object_field(id, var, obj)?;
                    self.reclaim_unreachable_collections();
                    return Ok(());
                }
                if let ObjectExpr::Var(name) = value {
                    // `Set ws = ActiveSheet` / `Set wb = ThisWorkbook` /
                    // `Set wb = ActiveWorkbook` (Phase 2C items 7/8) — these
                    // three parse as a bare `ObjectExpr::Var` the same as
                    // any other identifier in object position (the parser
                    // can't distinguish them from a real object-variable
                    // reference at parse time — see `ast::ObjectExpr::Var`'s
                    // doc), so they're recognized here by name, ahead of the
                    // generic "not a live object variable" no-op below.
                    // Previously all three fell into that no-op — a bare
                    // `Set ws = ActiveSheet` silently did nothing.
                    match name.as_str() {
                        "activesheet" => {
                            self.assign_object_variable(
                                var.clone(),
                                ObjectRef::Worksheet(self.active_sheet.clone()),
                            )?;
                            return Ok(());
                        }
                        "thisworkbook" => {
                            self.assign_object_variable(var.clone(), ObjectRef::Workbook)?;
                            return Ok(());
                        }
                        "activeworkbook" => {
                            let workbook = self.active_workbook_ref();
                            self.assign_object_variable(var.clone(), workbook)?;
                            return Ok(());
                        }
                        // `Set r = Nothing` clears ONLY this variable's own
                        // reference. Any variable previously assigned *from*
                        // it (`Set r2 = r`) keeps pointing at the real object
                        // — `ObjectRef` is copied by value into each
                        // variable's own slot, so there is no shared cell to
                        // clear. Matched here by name, ahead of the generic
                        // "not a live object variable" no-op below, which is
                        // where this used to land (silently doing nothing).
                        "nothing" => {
                            self.assign_object_variable(var.clone(), ObjectRef::Nothing)?;
                            return Ok(());
                        }
                        _ => {}
                    }
                }
                if let ObjectExpr::Var(name) = value
                    && self.object_variable_ref(name).is_none()
                    && !self
                        .current_class_instance_id()
                        .is_some_and(|id| self.class_object_field(id, name).is_some())
                    && !(name == "me" && self.current_class_instance_id().is_some())
                {
                    // A bare identifier in object position that isn't a
                    // live object variable and isn't one of the three names
                    // handled above — either a genuinely unset `Set b = a`
                    // or another unmodeled VBA object keyword the parser
                    // can't distinguish from a variable reference at parse
                    // time (`Selection`, `Nothing`, ... — `Nothing` in
                    // particular needs this: `Set rng = Nothing` must stay a
                    // no-op, never a hard error). No-op, same precedent as
                    // `Stmt::Dim`/`Stmt::Unsupported` for any other
                    // unmodeled construct — safer than guessing wrong and
                    // raising a confusing runtime error. Errors from a
                    // *resolvable* object expression (an out-of-range
                    // `Areas(n)`, a cross-sheet `Union`, an invalid
                    // `Range(...)` address) are unaffected and still
                    // propagate below.
                    return Ok(());
                }
                let obj = self.eval_object_expr(value)?;
                self.assign_object_variable(var.clone(), obj)?;
            }
            Stmt::SetObjectMember {
                target,
                member,
                args,
                value,
            } => {
                let Some(ObjectRef::Class(id)) = self.object_target_ref(target)? else {
                    return Err(format!(
                        "Object member '{}' requires a class instance",
                        member
                    ));
                };
                let static_type = self.object_target_static_type(target);
                if self
                    .class_property_for(id, member, PropertyKind::Set, static_type.as_deref())
                    .is_ok()
                {
                    self.call_property_set_expr(id, member, args, value, static_type.as_deref())?;
                } else {
                    if !args.is_empty() {
                        return Err(format!("Property Set '{}' not found", member));
                    }
                    let value = self.eval_object_expr(value)?;
                    self.set_class_object_field(id, member, value)?;
                }
                self.reclaim_unreachable_collections();
            }
            Stmt::ObjectPropertyLet {
                target,
                member,
                args,
                value,
            } => {
                let reference = self.object_target_ref(target)?;
                if let Some(ObjectRef::Dictionary(id)) = reference
                    && member == "item"
                    && args.len() == 1
                {
                    let key = self.eval_expr(&args[0])?;
                    let v = self.eval_expr(value)?;
                    return self.dictionary_set(id, key, v);
                }
                let Some(ObjectRef::Class(id)) = reference else {
                    return Err(format!(
                        "Object member '{}' requires a class instance",
                        member
                    ));
                };
                let static_type = self.object_target_static_type(target);
                self.call_property_let_expr(id, member, args, value, static_type.as_deref())?;
            }
            Stmt::SetObjectArray {
                name,
                indices,
                value,
            } => {
                let value = self.eval_object_expr(value)?;
                let indices = self.eval_array_indices(indices)?;
                let (bounds, expected_type) = self
                    .object_arrays
                    .get(name)
                    .map(|array| (array.bounds.clone(), array.class_name.clone()))
                    .ok_or_else(|| format!("'{}' is not an object array", name))?;
                if !self.object_ref_matches_type(&value, &expected_type) {
                    return Err(format!(
                        "Object array '{}' requires '{}'",
                        name, expected_type
                    ));
                }
                let index = VbaArray::linear_index_for(&bounds, &indices)?;
                self.object_arrays
                    .get_mut(name)
                    .expect("checked above")
                    .elements[index] = value;
                self.reclaim_unreachable_collections();
            }
            Stmt::RangePaste {
                dest_addr,
                transpose,
            } => {
                let t = match transpose {
                    Some(e) => is_truthy(&self.eval_expr(e)?),
                    None => false,
                };
                self.do_paste(dest_addr, t)?;
            }
            Stmt::SheetRangePaste { sheet, dest_addr } => {
                let (key, display) = self.resolve_sheet_expr(sheet)?;
                self.check_strict_sheet_exists(&display, &key)?;
                let prev = self.active_sheet.clone();
                if !self.strict_resolution {
                    self.ensure_sheet(&key);
                }
                self.active_sheet = key;
                self.cell_index_dirty = true;
                let result = self.do_paste(dest_addr, false);
                self.active_sheet = prev;
                self.cell_index_dirty = true;
                result?;
            }
            Stmt::SheetCellWrite {
                sheet,
                row,
                col,
                value,
            } => {
                if let Expr::ObjectVarSheet(name) = sheet
                    && let Some(base) = self.object_variable_range(name)?
                {
                    let target = self.relative_cell_ref(&base, row, col)?;
                    let value = self.eval_expr(value)?;
                    self.write_range_ref_value(&target, false, &value)?;
                    return Ok(());
                }
                let (key, display) = self.resolve_sheet_expr(sheet)?;
                self.check_strict_sheet_exists(&display, &key)?;
                self.check_sheet_not_protected(&key, &display)?;
                let r = to_cell_index(self.eval_expr(row)?, "row")?;
                let c = to_cell_index(self.eval_expr(col)?, "col")?;
                let v = self.eval_expr(value)?;
                if !self.strict_resolution {
                    self.ensure_sheet(&key);
                }
                self.set_cell_value_on_sheet(&key, r, c, v)?;
            }
            Stmt::SheetRangeWrite {
                sheet,
                addr,
                is_formula,
                value,
            } => {
                if let Expr::ObjectVarSheet(name) = sheet
                    && let Some(target) = self.object_variable_address(name, addr)?
                {
                    let value = self.eval_expr(value)?;
                    self.write_range_ref_value(&target, *is_formula, &value)?;
                    return Ok(());
                }
                let (key, display) = self.resolve_sheet_expr(sheet)?;
                self.check_strict_sheet_exists(&display, &key)?;
                self.check_sheet_not_protected(&key, &display)?;
                let ((r1, c1), (r2, c2)) = parse_range_addr(addr)
                    .ok_or_else(|| format!("SheetRangeWrite: invalid address '{}'", addr))?;
                let v = self.eval_expr(value)?;
                if !self.strict_resolution {
                    self.ensure_sheet(&key);
                }
                if *is_formula {
                    let s = vba_to_str(&v);
                    let prev = self.active_sheet.clone();
                    self.active_sheet = key.clone();
                    self.auto_event_suppression_depth += 1;
                    let result = (|| -> Result<(), String> {
                        for r in r1..=r2 {
                            for c in c1..=c2 {
                                self.set_cell_formula(r, c, &s)?;
                            }
                        }
                        Ok(())
                    })();
                    self.auto_event_suppression_depth -= 1;
                    let notify = result.and_then(|()| {
                        self.dispatch_worksheet_change_after_range_write(
                            &key,
                            Rect {
                                start_row: r1,
                                start_col: c1,
                                end_row: r2,
                                end_col: c2,
                            },
                        )
                    });
                    self.active_sheet = prev;
                    notify?;
                } else if matches!(v, Variant::Array(_) | Variant::VbaArray(_)) {
                    // `ws.Range("A1:C1").Value = Array(...)` spreads the
                    // array over the range, like the unqualified form.
                    let target = RangeRef::single(
                        key.clone(),
                        Rect {
                            start_row: r1,
                            start_col: c1,
                            end_row: r2,
                            end_col: c2,
                        },
                    );
                    self.write_range_ref_value(&target, false, &v)?;
                } else {
                    for r in r1..=r2 {
                        for c in c1..=c2 {
                            self.set_cell_value_on_sheet(&key, r, c, v.clone())?;
                        }
                    }
                }
            }
            Stmt::SheetPropertySet {
                sheet,
                property,
                value,
            } => {
                self.set_worksheet_property(sheet, property, value)?;
            }
            Stmt::SheetActivate { sheet } => {
                self.activate_worksheet(sheet)?;
            }
            Stmt::WithSheet { sheet_name, body } => {
                // `With Worksheets("Data")` while a host workbook is active
                // names that workbook's sheet.
                let host_key;
                let sheet_name = if let WorkbookScope::Host(index) = self.active_scope()
                    && self.host_of_key(sheet_name).is_none()
                {
                    let display = self.sheet_display_name(sheet_name);
                    host_key = self
                        .resolve_sheet_in_scope(
                            WorkbookScope::Host(index),
                            Variant::Str(display.into()),
                        )?
                        .0;
                    &host_key
                } else {
                    sheet_name
                };
                self.check_strict_sheet_exists(sheet_name, &sheet_name.to_lowercase())?;
                let prev = self.active_sheet.clone();
                if !self.strict_resolution {
                    self.ensure_sheet(sheet_name);
                }
                let key = sheet_name.to_lowercase();
                self.active_sheet = key.clone();
                self.cell_index_dirty = true;
                // Pushes onto the runtime With stack *as well as* swapping
                // the active sheet: the swap is what makes an ordinary
                // `Range(...)`/`Cells(...)` statement in the body land on
                // this sheet, the stack entry is what makes a bare
                // `.member` resolve against it (bare `.member` is no longer
                // rewritten at parse time, so without this push it would
                // find an empty stack).
                let result = self.run_with_body(WithValue::Sheet(key), body);
                self.active_sheet = prev;
                self.cell_index_dirty = true;
                result?;
            }
            Stmt::SheetsAdd => {
                let active = self.active_sheet.clone();
                self.reject_host_structure_edit(&active, "adding a sheet")?;
                // `self.sheets.len() + 1` alone collides whenever the sheet
                // set has a gap (e.g. Sheet2 was deleted, leaving Sheet1/
                // Sheet3 -- len()==2 would compute "sheet3", which already
                // exists). ensure_sheet() no-ops on an existing key, so an
                // unguarded collision silently drops the Add entirely.
                // Probe upward from the same starting point until a free
                // name is found.
                let mut n = self.sheets.len() + 1;
                let mut new_name = format!("sheet{n}");
                while self.sheets.contains_key(&new_name) {
                    n += 1;
                    new_name = format!("sheet{n}");
                }
                self.ensure_sheet(&new_name);
                self.assign_new_sheet_code_name(&new_name);
            }
            Stmt::SheetsDelete { sheet } => {
                let (key, display) = self.resolve_sheet_expr(sheet)?;
                self.remove_sheet(&key, &display)?;
            }
            Stmt::SheetProtection {
                sheet,
                protect,
                ui_only,
            } => {
                let (key, display) = self.resolve_sheet_expr(sheet)?;
                self.require_sheet_exists(&display, &key)?;
                if *protect {
                    // UserInterfaceOnly:=True means real Excel blocks manual
                    // UI edits but not macro writes — since elixcee has no
                    // UI to block, that leaves the sheet macro-writable.
                    let ui_only = match ui_only {
                        Some(e) => is_truthy(&self.eval_expr(e)?),
                        None => false,
                    };
                    if !ui_only {
                        self.protected_sheets.insert(key);
                    }
                } else {
                    self.protected_sheets.remove(&key);
                }
            }
            Stmt::Dim => {}
            Stmt::StaticDecl { declaration } => {
                self.register_static_declaration(declaration)?;
            }
            Stmt::DimBare { var } => {
                // Registers the name as a real, Empty-valued variable —
                // `IsEmpty(x)` must be True right after `Dim x` runs, not
                // "Undefined variable" (the old bare `Stmt::Dim` never
                // recorded the name at all). `entry(...).or_insert(...)`
                // rather than an unconditional `insert`: if this statement
                // somehow re-executes (e.g. inside a loop body — unusual
                // VBA style, but not illegal), it must not reset an
                // already-assigned value back to Empty, matching real
                // VBA's own Dim-is-a-declaration-not-a-reset semantics.
                self.variables.entry(var.clone()).or_insert(Variant::Empty);
            }
            Stmt::DimMulti(decls) => {
                for s in decls {
                    self.exec_stmt_inner(s)?;
                }
            }
            Stmt::Unsupported { reason } => {
                self.skip_unsupported(reason)?;
            }
            Stmt::DimArray { name, sizes } => {
                if sizes.is_empty() {
                    // `Dim arr()` — dynamic array, unsized until a later
                    // `ReDim`. Rank-0 rather than rank-1-empty: it doesn't
                    // yet have a shape at all, so any subscript access on it
                    // (rank always mismatches) correctly errors with
                    // "Subscript out of range", same as real VBA.
                    self.variables.insert(
                        name.clone(),
                        Variant::VbaArray(Box::new(VbaArray {
                            bounds: vec![],
                            elements: vec![],
                        })),
                    );
                } else {
                    let bounds = self.eval_array_bounds(sizes)?;
                    let arr = VbaArray::new_zeroed(bounds)?;
                    let value = Variant::VbaArray(Box::new(arr));
                    self.check_variant_budget(&value)?;
                    self.variables.insert(name.clone(), value);
                }
            }
            Stmt::ReDim {
                name,
                sizes,
                preserve,
            } => {
                let bounds = self.eval_array_bounds(sizes)?;
                if let Some(old) = self.object_arrays.get(name).cloned() {
                    let mut new = self.new_object_array(bounds, old.class_name)?;
                    if *preserve {
                        if old.bounds.len() != new.bounds.len()
                            || old
                                .bounds
                                .iter()
                                .zip(&new.bounds)
                                .take(old.bounds.len().saturating_sub(1))
                                .any(|(a, b)| a != b)
                        {
                            return Err(
                                "ReDim Preserve can only change the last object-array dimension"
                                    .to_string(),
                            );
                        }
                        for (old_index, value) in old.elements.into_iter().enumerate() {
                            let mut remaining = old_index;
                            let mut indices = vec![0i64; old.bounds.len()];
                            for dimension in (0..old.bounds.len()).rev() {
                                let len = old.bounds[dimension].len() as usize;
                                if len == 0 {
                                    break;
                                }
                                indices[dimension] =
                                    old.bounds[dimension].lower + (remaining % len) as i64;
                                remaining /= len;
                            }
                            if let Ok(new_index) = VbaArray::linear_index_for(&new.bounds, &indices)
                            {
                                new.elements[new_index] = value;
                            }
                        }
                    }
                    self.object_arrays.insert(name.clone(), new);
                    self.reclaim_unreachable_collections();
                    return Ok(());
                }
                if let Some(key) = self.module_variable_key(name) {
                    let new_arr = if *preserve {
                        match self.module_variables.get(&key) {
                            Some(Variant::VbaArray(old)) if old.rank() == bounds.len() => {
                                redim_preserve(old, &bounds)?
                            }
                            _ => VbaArray::new_zeroed(bounds)?,
                        }
                    } else {
                        VbaArray::new_zeroed(bounds)?
                    };
                    let value = Variant::VbaArray(Box::new(new_arr));
                    self.check_variant_budget(&value)?;
                    self.module_variables.insert(key, value);
                    return Ok(());
                }
                let new_arr = if *preserve {
                    match self.variables.get(name) {
                        Some(Variant::VbaArray(old)) if old.rank() == bounds.len() => {
                            redim_preserve(old, &bounds)?
                        }
                        _ => VbaArray::new_zeroed(bounds)?,
                    }
                } else {
                    VbaArray::new_zeroed(bounds)?
                };
                let value = Variant::VbaArray(Box::new(new_arr));
                self.check_variant_budget(&value)?;
                self.variables.insert(name.clone(), value);
            }
            Stmt::Erase { name } => {
                if let Some(array) = self.object_arrays.get_mut(name) {
                    array.elements.fill(ObjectRef::Nothing);
                    self.reclaim_unreachable_collections();
                    return Ok(());
                }
                if let Some(Variant::VbaArray(arr)) = self.variables.get_mut(name) {
                    for v in arr.elements.iter_mut() {
                        *v = Variant::Empty;
                    }
                    return Ok(());
                }
                if let Some(key) = self.module_variable_key(name)
                    && let Some(Variant::VbaArray(arr)) = self.module_variables.get_mut(&key)
                {
                    for v in arr.elements.iter_mut() {
                        *v = Variant::Empty;
                    }
                }
            }
            Stmt::ArrayWrite {
                name,
                indices,
                value,
            } => {
                let v = self.eval_expr(value)?;
                self.check_variant_budget(&v)?;
                if let Some(ObjectRef::Range(base)) = self.object_variable_ref(name) {
                    let target = self.range_default_item(&base, indices)?;
                    self.write_range_ref_value(&target, false, &v)?;
                    return Ok(());
                }
                if let Some(ObjectRef::Dictionary(id)) = self.object_variable_ref(name) {
                    if indices.len() != 1 {
                        return Err(format!(
                            "Dictionary '{}' Item requires exactly one key",
                            name
                        ));
                    }
                    let key_value = self.eval_expr(&indices[0])?;
                    self.dictionary_set(id, key_value, v)?;
                    return Ok(());
                }
                let idx = self.eval_array_indices(indices)?;
                if let Some(key) = self.module_variable_key(name) {
                    let bounds = match self.module_variables.get(&key) {
                        Some(Variant::VbaArray(arr)) => arr.bounds.clone(),
                        _ => return Err(format!("'{}' is not an array", name)),
                    };
                    match VbaArray::linear_index_for(&bounds, &idx) {
                        Ok(i) => {
                            if let Some(Variant::VbaArray(arr)) =
                                self.module_variables.get_mut(&key)
                            {
                                arr.elements[i] = v;
                            }
                            return Ok(());
                        }
                        Err(_) => {
                            return Err(self.vba_array_oob_error_for(name, &idx, &bounds));
                        }
                    }
                }
                let bounds = match self.variables.get(name) {
                    Some(Variant::VbaArray(arr)) => arr.bounds.clone(),
                    _ => return Err(format!("'{}' is not an array", name)),
                };
                match VbaArray::linear_index_for(&bounds, &idx) {
                    Ok(i) => {
                        if let Some(Variant::VbaArray(arr)) = self.variables.get_mut(name) {
                            arr.elements[i] = v;
                        }
                    }
                    Err(_) => return Err(self.vba_array_oob_error_for(name, &idx, &bounds)),
                }
            }
            Stmt::With { target, body } => {
                // Resolve the target ONCE, here, on block entry — not per
                // `.member` access and not at parse time.
                let value = self.eval_with_target(target)?;
                self.run_with_body(value, body)?;
            }
            Stmt::WithDot { member, value } => {
                let v = self.eval_expr(value)?;
                self.write_with_member(member, v)?;
            }
            Stmt::MsgBox { message } => {
                let msg = self.eval_expr(message)?;
                // Record before checking error_on_msgbox: `messages` should
                // reflect every MsgBox the macro attempted to show, even
                // ones that are then treated as a blocking error.
                self.msgbox_log.push(msg.to_string());
                if self.error_on_msgbox {
                    self.last_runtime_failure = Some(RuntimeFailureKind::MsgBoxBlocked);
                    return Err(format!("MsgBox: {}", msg));
                }
                if self.print_msgbox {
                    println!("{}", msg);
                }
            }
            Stmt::DimRecord { var, type_name } => {
                if let Some(fields) = self.resolve_type_fields(type_name) {
                    let record = make_record_default(
                        &fields,
                        &self.type_defs,
                        self.current_module_scope.as_deref(),
                    );
                    self.variables.insert(var.clone(), record);
                } else if matches!(
                    type_name.as_str(),
                    "object"
                        | "range"
                        | "worksheet"
                        | "workbook"
                        | "collection"
                        | "dictionary"
                        | "scripting.dictionary"
                ) || self.class_defs.contains_key(type_name)
                {
                    self.object_variable_types
                        .insert(var.clone(), type_name.clone());
                    // `Dim r As Range` declares an *object* variable holding
                    // no reference yet — real VBA's `r Is Nothing` is True
                    // here, and any member access through it raises error 91
                    // until a `Set` gives it one. Registering it (rather than
                    // the previous silent no-op) is what makes both of those
                    // observable. Guarded on there being no user-defined
                    // `Type` of the same name, so a `Type Range ... End Type`
                    // module still wins — VBA's own name resolution prefers
                    // the user type too.
                    self.object_variables
                        .entry(var.clone())
                        .or_insert(ObjectRef::Nothing);
                }
                // Any other unknown type name → no-op (built-in type)
            }
            Stmt::DimObjectNew {
                var,
                type_name,
                value,
            } => {
                self.object_variable_types
                    .insert(var.clone(), type_name.clone());
                let value = self.eval_object_expr(value)?;
                self.assign_object_variable(var.clone(), value)?;
            }
            Stmt::DimArrayRecord {
                name,
                sizes,
                type_name,
            } => {
                if self.is_object_type_name(Some(type_name)) {
                    let bounds = if sizes.is_empty() {
                        Vec::new()
                    } else {
                        self.eval_array_bounds(sizes)?
                    };
                    let array = self.new_object_array(bounds, type_name.clone())?;
                    self.object_arrays.insert(name.clone(), array);
                    return Ok(());
                }
                let upper = sizes
                    .first()
                    .map(|dimension| self.eval_expr(&dimension.upper))
                    .transpose()?
                    .map(|value| to_f64(&value))
                    .transpose()?
                    .unwrap_or(-1.0) as i64;
                let len = upper.saturating_add(1) as usize;
                let element = if let Some(fields) = self.resolve_type_fields(type_name) {
                    make_record_default(
                        &fields,
                        &self.type_defs,
                        self.current_module_scope.as_deref(),
                    )
                } else {
                    Variant::Empty
                };
                let value = Variant::Array(vec![element; len].into());
                self.check_variant_budget(&value)?;
                self.variables.insert(name.clone(), value);
            }
            Stmt::RecordSetNested { var, fields, value } => {
                let v = self.eval_expr(value)?;
                self.check_variant_budget(&v)?;
                // `fc.Font.Bold = True` on a FormatCondition variable.
                if let Some(ObjectRef::Rule(rule)) = self.object_variable_ref(var) {
                    return self.rule_property_set(rule, &fields.join("."), &v);
                }
                // `ws.PageSetup.Zoom = 80`, `r.Borders.LineStyle = 1`: a
                // navigation member on a Range/Worksheet/Table variable.
                if let Some(
                    reference @ (ObjectRef::Range(_)
                    | ObjectRef::Worksheet(_)
                    | ObjectRef::Table(_)),
                ) = self.object_variable_ref(var)
                    && fields.len() >= 2
                    && crate::parser::TABLE_NAV_MEMBERS.contains(&fields[0].as_str())
                {
                    let target = self.object_nav(reference, &fields[0], &[])?;
                    let path = fields[1..].join(".");
                    return match target {
                        ObjectRef::Rule(rule) => self.rule_property_set(rule, &path, &v),
                        ObjectRef::Range(range) if FORMAT_PROPERTIES.contains(&path.as_str()) => {
                            self.range_format_write(&range, &path, &v)
                        }
                        _ => self.skip_unsupported(&format!(
                            "property '{}.{}' is not implemented",
                            fields[0], path
                        )),
                    };
                }
                if let Some(ObjectRef::Worksheet(_)) = self.object_variable_ref(var) {
                    return self.skip_unsupported(&format!(
                        "Worksheet property '{}' is not implemented",
                        fields.join(".")
                    ));
                }
                // `r.Font.Bold = True` on a Range variable.
                if let Some(ObjectRef::Range(range)) = self.object_variable_ref(var) {
                    let path = fields.join(".");
                    if FORMAT_PROPERTIES.contains(&path.as_str()) {
                        return self.range_format_write(&range, &path, &v);
                    }
                    // Other Range properties (`Borders.LineStyle`, ...): no
                    // effect, but reported.
                    return self.skip_unsupported(&format!(
                        "Range property '{}' is not implemented",
                        path
                    ));
                }
                if let Some(key) = self.module_variable_key(var)
                    && let Some(target) = self.module_variables.get_mut(&key)
                    && matches!(target, Variant::Record(_))
                {
                    nested_set(target, fields, v);
                    return Ok(());
                }
                let target = self
                    .variables
                    .entry(var.clone())
                    .or_insert_with(|| Variant::Record(Box::default()));
                nested_set(target, fields, v);
            }
            Stmt::ArrayRecordSet {
                name,
                indices,
                field,
                value,
            } => {
                let v = self.eval_expr(value)?;
                self.check_variant_budget(&v)?;
                if let Some(key) = self.module_variable_key(name) {
                    let index_values = self.eval_array_indices(indices)?;
                    let array = self
                        .module_variables
                        .get_mut(&key)
                        .ok_or_else(|| format!("'{name}' is not an array"))?;
                    let Variant::VbaArray(array) = array else {
                        return Err(format!("'{name}' is not an array"));
                    };
                    let index = array
                        .linear_index(&index_values)
                        .map_err(|_| "Subscript out of range".to_string())?;
                    let record = array
                        .elements
                        .get_mut(index)
                        .ok_or_else(|| "Subscript out of range".to_string())?;
                    if let Variant::Record(fields) = record {
                        fields.insert(field.clone(), v);
                    } else {
                        let mut fields = HashMap::new();
                        fields.insert(field.clone(), v);
                        *record = Variant::Record(Box::new(fields));
                    }
                    return Ok(());
                }
                let first = indices
                    .first()
                    .ok_or_else(|| format!("'{name}' is not an array"))?;
                let idx = to_f64(&self.eval_expr(first)?)? as usize;
                let oob_len = match self.variables.get(name) {
                    Some(Variant::Array(arr)) if idx >= arr.len() => Some(arr.len()),
                    Some(Variant::Array(_)) => None,
                    _ => return Err(format!("'{}' is not an array", name)),
                };
                if let Some(len) = oob_len {
                    // DimArrayRecord/ArrayRecordSet don't track a lower
                    // bound (see `eval_array_dim0`'s doc) — always 0.
                    return Err(self.array_oob_error(name, idx as i64, 0, len));
                }
                if let Some(Variant::Array(arr)) = self.variables.get_mut(name) {
                    match &mut arr[idx] {
                        Variant::Record(m) => {
                            m.insert(field.clone(), v);
                        }
                        slot => {
                            let mut m = HashMap::new();
                            m.insert(field.clone(), v);
                            *slot = Variant::Record(Box::new(m));
                        }
                    }
                }
            }
            Stmt::RecordSet { var, field, value } => {
                // `<var>.Value = ...` / `<var>.Formula = ...` where `var`
                // is a `Set`-assigned object variable (Milestone B7c) —
                // shares this statement's `<var>.<field> = <value>`
                // grammar with plain record-field assignment (no separate
                // AST node needed), disambiguated here at runtime by which
                // namespace actually holds `var`. `object_variables` is
                // only ever populated by `Set`, so this can't misfire
                // against a genuine `Type`-based record that happens to
                // have a field literally named "value"/"formula".
                self.require_live_object(var)?;
                let class_id = if var == "me" {
                    self.current_class_instance_id()
                } else {
                    match self.object_variable_ref(var).as_ref() {
                        Some(ObjectRef::Class(id)) => Some(*id),
                        _ => None,
                    }
                };
                if let Some(id) = class_id {
                    let static_type = if var == "me" {
                        None
                    } else {
                        self.object_variable_types.get(var).cloned().or_else(|| {
                            self.module_object_key(var)
                                .and_then(|key| self.module_object_types.get(&key).cloned())
                        })
                    };
                    if self
                        .class_property_for(id, field, PropertyKind::Let, static_type.as_deref())
                        .is_ok()
                    {
                        self.call_property_let_expr(id, field, &[], value, static_type.as_deref())?;
                    } else {
                        let v = self.eval_expr(value)?;
                        self.check_variant_budget(&v)?;
                        self.set_class_field(id, field, v)?;
                    }
                    return Ok(());
                }
                if let Some(ObjectRef::Worksheet(key)) = self.object_variable_ref(var) {
                    self.set_worksheet_property(&Vm::sheet_key_expr(&key), field, value)?;
                    return Ok(());
                }
                if let Some(ObjectRef::Table(table)) = self.object_variable_ref(var) {
                    return self.table_property_set(table, field, value);
                }
                if let Some(ObjectRef::Rule(rule)) = self.object_variable_ref(var) {
                    let value = self.eval_expr(value)?;
                    return self.rule_property_set(rule, field, &value);
                }
                if let Some(ObjectRef::Sort(sort)) = self.object_variable_ref(var) {
                    let value = self.eval_expr(value)?;
                    return self.sort_property_set(sort, field, &value);
                }
                if let Some(ObjectRef::Range(r)) = self.object_variable_ref(var) {
                    if matches!(field.as_str(), "value" | "value2" | "formula") {
                        let v = self.eval_expr(value)?;
                        self.write_range_ref_value(&r, field == "formula", &v)?;
                        return Ok(());
                    }
                    if field == "mergecells" {
                        let v = self.eval_expr(value)?;
                        return self.range_merge_cells_write(&r, &v);
                    }
                    if field == "numberformat" || FORMAT_PROPERTIES.contains(&field.as_str()) {
                        let v = self.eval_expr(value)?;
                        if field == "numberformat" {
                            let code = vba_to_str(&v);
                            for area in &r.areas {
                                self.set_number_format_on_sheet(
                                    &r.sheet,
                                    area.start_row,
                                    area.start_col,
                                    area.end_row,
                                    area.end_col,
                                    &code,
                                );
                            }
                            return Ok(());
                        }
                        return self.range_format_write(&r, field, &v);
                    }
                    // Any other property: no effect, but reported.
                    return self.skip_unsupported(&format!(
                        "Range property '{}' is not implemented",
                        field
                    ));
                }
                if let Some(ObjectRef::Dictionary(id)) = self.object_variable_ref(var) {
                    if field != "comparemode" {
                        return Ok(());
                    }
                    let mode = to_f64(&self.eval_expr(value)?)? as i64;
                    if !matches!(mode, 0 | 1) {
                        return Err("Invalid CompareMode".to_string());
                    }
                    let dictionary = self
                        .dictionaries
                        .get_mut(&id)
                        .ok_or_else(|| OBJECT_NOT_SET.to_string())?;
                    if !dictionary.entries.is_empty() && dictionary.compare_mode != mode {
                        return Err(
                            "Cannot change CompareMode after items have been added".to_string()
                        );
                    }
                    dictionary.compare_mode = mode;
                    return Ok(());
                }
                let v = self.eval_expr(value)?;
                self.check_variant_budget(&v)?;
                if let Some(key) = self.module_variable_key(var)
                    && let Some(target) = self.module_variables.get_mut(&key)
                    && let Variant::Record(fields) = target
                {
                    fields.insert(field.clone(), v);
                    return Ok(());
                }
                let entry = self
                    .variables
                    .entry(var.clone())
                    .or_insert(Variant::Record(Box::default()));
                if let Variant::Record(m) = entry {
                    m.insert(field.clone(), v);
                } else {
                    self.variables.insert(
                        var.clone(),
                        Variant::Record({
                            let mut m = std::collections::HashMap::new();
                            m.insert(field.clone(), v);
                            Box::new(m)
                        }),
                    );
                }
            }
        }
        Ok(())
    }
}
