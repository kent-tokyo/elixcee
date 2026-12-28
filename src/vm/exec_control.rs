//! Statement execution: loops, conditionals, exits and error handling.

use super::*;

impl Vm {
    pub(super) fn exec_control_stmt(&mut self, stmt: &Stmt) -> Result<(), String> {
        match stmt {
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
                    self.set_loop_counter(var, as_int_if_whole(i));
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
                    self.set_loop_counter(var, as_int_if_whole(i));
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
                    if let Some(id) = self.host_variable(collection_var) {
                        let values = self.host_items(id)?;
                        self.run_dictionary_for_each(var, values, body)?;
                    } else if self.object_variable_ref(collection_var).is_none()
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
                ForEachSource::Expr(source) if self.host_chain(source).is_some() => {
                    let chain = self.host_chain(source).expect("checked by the guard");
                    let object = self.eval_object_expr(&chain)?;
                    let id = host_object::host_id(&object)
                        .ok_or_else(|| "For Each needs a host collection".to_string())?;
                    let values = self.host_items(id)?;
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
                        .vba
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
                        .vba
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
                            CaseMatch::Value(v) => vba_eq_with_compare(
                                &val,
                                &self.eval_expr(v)?,
                                self.vba.option_compare,
                            ),
                            CaseMatch::Range(lo, hi) => {
                                let l = self.eval_expr(lo)?;
                                let h = self.eval_expr(hi)?;
                                vba_cmp_with_compare(&val, &l, self.vba.option_compare)?
                                    != std::cmp::Ordering::Less
                                    && vba_cmp_with_compare(&val, &h, self.vba.option_compare)?
                                        != std::cmp::Ordering::Greater
                            }
                            CaseMatch::IsOp(op, rhs) => {
                                let r = self.eval_expr(rhs)?;
                                match op {
                                    VbaBinOp::Eq => {
                                        vba_eq_with_compare(&val, &r, self.vba.option_compare)
                                    }
                                    VbaBinOp::Ne => {
                                        !vba_eq_with_compare(&val, &r, self.vba.option_compare)
                                    }
                                    VbaBinOp::Lt => {
                                        vba_cmp_with_compare(&val, &r, self.vba.option_compare)?
                                            == std::cmp::Ordering::Less
                                    }
                                    VbaBinOp::Le => {
                                        vba_cmp_with_compare(&val, &r, self.vba.option_compare)?
                                            != std::cmp::Ordering::Greater
                                    }
                                    VbaBinOp::Gt => {
                                        vba_cmp_with_compare(&val, &r, self.vba.option_compare)?
                                            == std::cmp::Ordering::Greater
                                    }
                                    VbaBinOp::Ge => {
                                        vba_cmp_with_compare(&val, &r, self.vba.option_compare)?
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
                self.clear_vba_error();
            }
            Stmt::OnErrorGoTo(label) => {
                self.set_current_error_mode(ErrorMode::GoTo(label.clone()));
                self.clear_vba_error();
            }
            Stmt::ErrClear => self.clear_vba_error(),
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
                self.vba.pending_raised_error = Some(RaisedError {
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
                self.vba.pending_goto = Some(label.clone());
            }
            Stmt::Resume { next, label } => {
                self.exit_flag = Some(ExitKind::Resume {
                    next: *next,
                    label: label.clone(),
                });
            }
            _ => unreachable!("not a control statement"),
        }
        Ok(())
    }

    pub(super) fn clear_vba_error(&mut self) {
        self.vba.err_number = 0;
        self.vba.err_description.clear();
        self.vba.err_source.clear();
        self.vba.err_help_file.clear();
        self.vba.err_help_context = 0;
    }

    /// Stores a `For` counter, keeping the name already stored.
    fn set_loop_counter(&mut self, var: &str, value: Variant) {
        match self.variables.get_mut(var) {
            Some(slot) => *slot = value,
            None => {
                self.variables.insert(var.to_string(), value);
            }
        }
    }
}
