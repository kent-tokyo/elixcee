//! Statement execution.

use super::*;

impl<X: Backend> Engine<X> {
    #[doc(hidden)]
    pub fn exec_stmt(&mut self, spanned: &SpannedStmt) -> Result<(), String> {
        if self.exit_flag.is_some() {
            return Ok(());
        }
        self.charge_instruction()?;
        self.vba.current_span = Some(spanned.span);
        if self.tracing() {
            self.record_trace("statement", Some(spanned.span), "started".to_string());
        }
        // Most statements run with nothing passed ByRef to a shared name:
        // then there is nothing to refresh or write back afterwards.
        if self.vba.byref_aliases.iter().all(HashMap::is_empty)
            && self.vba.object_byref_aliases.iter().all(HashMap::is_empty)
        {
            let result = self.run_stmt(spanned);
            return self.finish_stmt(spanned, result);
        }
        self.sync_object_byref_aliases_from_targets();
        self.sync_byref_aliases_from_targets();
        let object_alias_values_before: HashMap<String, ObjectRef> = self
            .vba
            .object_byref_aliases
            .iter()
            .flat_map(|frame| frame.keys())
            .filter_map(|parameter| {
                self.vba
                    .object_variables
                    .get(parameter)
                    .cloned()
                    .map(|value| (parameter.clone(), value))
            })
            .collect();
        let alias_values_before: HashMap<String, Variant> = self
            .vba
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
        let mut result = self.run_stmt(spanned);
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
        self.finish_stmt(spanned, result)
    }

    /// The statement itself, with its budget and collector errors.
    fn run_stmt(&mut self, spanned: &SpannedStmt) -> Result<(), String> {
        let mut result = if spanned.range_addrs.is_empty() {
            self.exec_stmt_inner(&spanned.stmt)
        } else {
            self.filled_range_addr_stmt(spanned)
                .and_then(|stmt| self.exec_stmt_inner(&stmt))
        }
        .and_then(|()| X::check_cell_budget(self));
        if result.is_ok()
            && let Some(error) = self.vba.deferred_gc_error.take()
        {
            result = Err(error);
        }
        result
    }

    /// Applies `On Error Resume Next` and traces a failure.
    fn finish_stmt(
        &mut self,
        spanned: &SpannedStmt,
        result: Result<(), String>,
    ) -> Result<(), String> {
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
    #[doc(hidden)]
    pub fn call_procedure_statement(&mut self, name: &str, args: &[Expr]) -> Result<bool, String> {
        let class_id = self.current_class_instance_id();
        let class_has_sub = class_id.is_some_and(|id| {
            self.vba
                .class_instances
                .get(&id)
                .and_then(|instance| self.vba.class_defs.get(&instance.class_name))
                .is_some_and(|definition| definition.methods.contains_key(name))
        });
        let class_has_func = class_id.is_some_and(|id| {
            self.vba
                .class_instances
                .get(&id)
                .and_then(|instance| self.vba.class_defs.get(&instance.class_name))
                .is_some_and(|definition| definition.functions.contains_key(name))
        });
        if class_has_sub {
            self.call_class_sub_expr(class_id.expect("checked above"), name, args, None)?;
        } else if class_has_func {
            let _ =
                self.call_class_func_expr(class_id.expect("checked above"), name, args, None)?;
        } else if let Some(func) = self.vba.user_funcs.get(name).cloned() {
            let _ = self.call_func_def_exprs(&func, args)?;
        } else if let Some(sub) = self.vba.user_subs.get(name).cloned() {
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
    #[doc(hidden)]
    pub fn filled_range_addr_stmt(&mut self, spanned: &SpannedStmt) -> Result<Stmt, String> {
        let mut stmt = spanned.stmt.clone();
        if let Stmt::WithSheet { sheet_name, .. } = &mut stmt
            && let Some(index) = sheet_name.strip_prefix(RANGE_ADDR_SLOT)
            && let Ok(index) = index.parse::<usize>()
            && let Some(key) = spanned.range_addrs.get(index)
        {
            let (key, _) = X::resolve_sheet_expr(self, key)?;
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
    #[doc(hidden)]
    pub fn range_args_addr(&mut self, args: &[Expr], what: &str) -> Result<String, String> {
        let parts: Vec<Expr> = args.iter().cloned().map(parser::range_addr_part).collect();
        let parts = self.eval_range_addrs(&parts)?;
        match parts.as_slice() {
            [addr] => Ok(addr.clone()),
            [first, second] => Ok(format!("{first}:{second}")),
            _ => Err(format!("{what} requires one address or two cells")),
        }
    }

    /// Evaluates computed `Range(...)` arguments to address text.
    #[doc(hidden)]
    pub fn eval_range_addrs(&mut self, addrs: &[Expr]) -> Result<Vec<String>, String> {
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

    #[doc(hidden)]
    pub fn exec_stmt_inner(&mut self, stmt: &Stmt) -> Result<(), String> {
        match stmt {
            Stmt::ObjectPropertySet {
                object,
                property,
                value,
            } => {
                return X::exec_object_property_set(self, object, property, value);
            }
            Stmt::ObjectMethod {
                object,
                method,
                args,
            } => {
                return X::exec_object_method(self, object, method, args);
            }
            Stmt::WorkbookMethod {
                workbook,
                method,
                args,
            } => {
                let workbook = match workbook {
                    ObjectExpr::Var(name) if name == "thisworkbook" => ObjectRef::Workbook,
                    ObjectExpr::Var(name) if name == "activeworkbook" => {
                        X::active_workbook_ref(self)
                    }
                    other => X::eval_object_expr(self, other)?,
                };
                if method.is_empty() {
                    return Ok(());
                }
                return X::workbook_method(self, workbook, method, args);
            }
            Stmt::RaiseEvent { name, args } => {
                return self.raise_event(name, args);
            }
            Stmt::HostPropertySet {
                object,
                property,
                args,
                value,
            } => {
                let object = X::eval_object_expr(self, object)?;
                let id = host_object::host_id(&object)
                    .ok_or_else(|| format!("'{property}(…) =' needs a host object"))?;
                let value = host_object::HostValue::Value(self.eval_expr(value)?);
                return self.host_set(id, property, args, value);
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
                if !self.append_to_variable(var, value)? {
                    // The assignment checks the value against the limits.
                    let v = self.eval_expr(value)?;
                    self.assign_scalar_variable(var, v)?;
                }
            }
            Stmt::CellWrite { row, col, value } => {
                let r = to_cell_index(self.eval_expr(row)?, "row")?;
                let c = to_cell_index(self.eval_expr(col)?, "col")?;
                let v = self.eval_expr(value)?;
                X::set_cell_value(self, r, c, v)?;
            }
            Stmt::SetCalcMode(mode) => {
                let m = match mode {
                    CalcModeValue::Automatic => CalculationMode::Automatic,
                    CalcModeValue::Manual => CalculationMode::Manual,
                };
                X::set_calc_mode(self, m)?;
            }
            Stmt::CallSub { name, args } => {
                if !self.call_procedure_statement(name, args)? {
                    return Err(format!("Sub/Function '{}' not found", name));
                }
            }
            Stmt::BareCall { name, args } => {
                // `DoEvents`: nothing else is waiting to run.
                if name == "doevents" && args.is_empty() && !self.vba.user_subs.contains_key(name) {
                    return Ok(());
                }
                if self.call_procedure_statement(name, args)? {
                    // A user procedure, which wins over a built-in name.
                } else if name == "callbyname" {
                    self.call_by_name(args)?;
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
            Stmt::SetAppProp { prop, value } => {
                let v = self.eval_expr(value)?;
                X::excel_app_property_set(self, prop, &v);
                if prop == "enableevents" {
                    self.enable_events = is_truthy(&v);
                }
            }
            Stmt::Unsupported { reason } => {
                self.skip_unsupported(reason)?;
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
                self.charge_retained(&msg)?;
                self.vba.msgbox_log.push(msg.to_string());
                if self.error_on_msgbox {
                    self.vba.last_runtime_failure = Some(RuntimeFailureKind::MsgBoxBlocked);
                    return Err(format!("MsgBox: {}", msg));
                }
                if self.print_msgbox {
                    println!("{}", msg);
                }
            }
            Stmt::For { .. }
            | Stmt::ForEach { .. }
            | Stmt::If { .. }
            | Stmt::DoLoop { .. }
            | Stmt::SelectCase { .. }
            | Stmt::ExitFor
            | Stmt::ExitDo
            | Stmt::ExitSub
            | Stmt::ExitFunction
            | Stmt::OnError { .. }
            | Stmt::OnErrorGoTo(..)
            | Stmt::ErrClear
            | Stmt::ErrRaise { .. }
            | Stmt::Label(..)
            | Stmt::GoTo(..)
            | Stmt::Resume { .. } => self.exec_control_stmt(stmt)?,
            Stmt::RangeName { .. }
            | Stmt::RangeWrite { .. }
            | Stmt::RangeClear { .. }
            | Stmt::RangeOffsetWrite { .. }
            | Stmt::RangeDelete { .. }
            | Stmt::RangeInsert { .. }
            | Stmt::RowColDelete { .. }
            | Stmt::RowColInsert { .. }
            | Stmt::SheetRowColEdit { .. }
            | Stmt::RangeSort { .. }
            | Stmt::RangeAutoFilter { .. }
            | Stmt::RangeCopy { .. }
            | Stmt::RangeObjectCopy { .. }
            | Stmt::RangePaste { .. }
            | Stmt::SheetRangePaste { .. } => X::exec_range_stmt(self, stmt)?,
            Stmt::ObjectMethodCall { .. }
            | Stmt::CollectionAdd { .. }
            | Stmt::CollectionRemove { .. }
            | Stmt::Set { .. }
            | Stmt::SetObjectMember { .. }
            | Stmt::ObjectPropertyLet { .. }
            | Stmt::SetObjectArray { .. } => self.exec_object_stmt(stmt)?,
            Stmt::SheetCellWrite { .. }
            | Stmt::SheetRangeWrite { .. }
            | Stmt::SheetPropertySet { .. }
            | Stmt::SheetActivate { .. }
            | Stmt::WithSheet { .. }
            | Stmt::SheetsAdd
            | Stmt::SheetsDelete { .. }
            | Stmt::SheetProtection { .. } => X::exec_sheet_stmt(self, stmt)?,
            Stmt::Dim
            | Stmt::StaticDecl { .. }
            | Stmt::DimBare { .. }
            | Stmt::DimMulti(..)
            | Stmt::DimArray { .. }
            | Stmt::ReDim { .. }
            | Stmt::Erase { .. }
            | Stmt::ArrayWrite { .. }
            | Stmt::DimRecord { .. }
            | Stmt::DimObjectNew { .. }
            | Stmt::DimArrayRecord { .. }
            | Stmt::ArrayElementType { .. }
            | Stmt::RecordSetNested { .. }
            | Stmt::ArrayRecordSet { .. }
            | Stmt::RecordPathSet { .. }
            | Stmt::RecordSet { .. } => self.exec_declare_stmt(stmt)?,
        }
        Ok(())
    }
}
