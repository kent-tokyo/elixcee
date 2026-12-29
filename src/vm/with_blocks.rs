//! `With` blocks.

use super::*;

impl<X: Backend> Engine<X> {
    /// Evaluates a `With` block's target once, on block entry.
    pub(super) fn eval_with_target(&mut self, target: &WithTarget) -> Result<WithValue, String> {
        Ok(match target {
            WithTarget::Object(obj) => match X::eval_object_expr(self, obj)? {
                reference if host_object::host_id(&reference).is_some() => {
                    WithValue::Object(reference)
                }
                ObjectRef::Range(r) => WithValue::Range(r),
                ObjectRef::Collection(id) => WithValue::Collection(id),
                ObjectRef::Class(id) => WithValue::Class(
                    id,
                    match obj {
                        ObjectExpr::Var(name) => self.vba.object_variable_types.get(name).cloned(),
                        _ => None,
                    },
                ),
                ObjectRef::Worksheet(key) => WithValue::Sheet(key),
                ObjectRef::Dictionary(id) => WithValue::Dictionary(id),
                reference @ (ObjectRef::Table(_)
                | ObjectRef::Rule(_)
                | ObjectRef::AutoFilter(_)
                | ObjectRef::Sort(_)) => WithValue::Object(reference),
                ObjectRef::Workbook | ObjectRef::HostWorkbook(_) | ObjectRef::Nothing => {
                    WithValue::Unmodeled
                }
            },
            WithTarget::Cells(row, col) => {
                let r = to_cell_index(self.eval_expr(row)?, "row")?;
                let c = to_cell_index(self.eval_expr(col)?, "col")?;
                WithValue::Range(X::active_cell_range(self, r, c))
            }
            // A bare identifier: the parser can't know its type, so decide
            // here. An object variable wins over a same-named record, the
            // same precedence `Stmt::RecordSet`/`Expr::RecordGet` already
            // use. A name that is neither is left Unmodeled (a no-op body)
            // rather than erroring — the pre-existing behavior for a
            // `With <unknown>` target.
            WithTarget::Var(name) => match self.object_variable_ref(name) {
                Some(reference) if host_object::host_id(&reference).is_some() => {
                    WithValue::Object(reference)
                }
                Some(ObjectRef::Range(r)) => WithValue::Range(r),
                Some(ObjectRef::Collection(id)) => WithValue::Collection(id),
                Some(ObjectRef::Class(id)) => {
                    WithValue::Class(id, self.vba.object_variable_types.get(name).cloned())
                }
                Some(ObjectRef::Worksheet(key)) => WithValue::Sheet(key),
                Some(ObjectRef::Nothing) => return Err(OBJECT_NOT_SET.to_string()),
                Some(
                    reference @ (ObjectRef::Table(_)
                    | ObjectRef::Rule(_)
                    | ObjectRef::AutoFilter(_)
                    | ObjectRef::Sort(_)),
                ) => WithValue::Object(reference),
                Some(ObjectRef::Workbook | ObjectRef::HostWorkbook(_)) => WithValue::Unmodeled,
                Some(ObjectRef::Dictionary(id)) => WithValue::Dictionary(id),
                None => WithValue::Record(name.clone()),
            },
            WithTarget::Format { object, group } => match X::eval_object_expr(self, object)? {
                ObjectRef::Range(range) => WithValue::Format(range, group.clone()),
                ObjectRef::Nothing => return Err(OBJECT_NOT_SET.to_string()),
                _ => return Err(format!("With .{group} requires a Range")),
            },
            WithTarget::Unmodeled => WithValue::Unmodeled,
        })
    }

    /// Runs a `With` body with `value` pushed as the innermost target.
    ///
    /// The pop happens on *every* exit path — normal completion, an early
    /// `Exit Sub`/`Exit For`, and a runtime error (which is why the error is
    /// held and returned after popping rather than propagated with `?`).
    /// Leaking an entry here would silently mis-resolve whatever `.member`
    /// ran next, which is exactly the kind of bug a stack invites.
    pub(super) fn run_with_body(
        &mut self,
        value: WithValue,
        body: &[SpannedStmt],
    ) -> Result<(), String> {
        self.vba.with_stack.push(value);
        let mut result = Ok(());
        for s in body {
            result = self.exec_stmt(s);
            if result.is_err() || self.exit_flag.is_some() {
                break;
            }
        }
        self.vba.with_stack.pop();
        self.reclaim_unreachable_collections();
        result
    }

    /// The innermost active `With` target, or the error real VBA's own
    /// error-91 text describes ("… or With block variable not set") when a
    /// bare `.member` appears with no enclosing `With` at all. Before the
    /// runtime stack existed this was a *parse* error; it stays an error,
    /// just a runtime one, since a bare `.member` can now appear anywhere a
    /// statement or expression can.
    pub(super) fn current_with(&self) -> Result<WithValue, String> {
        self.vba
            .with_stack
            .last()
            .cloned()
            .ok_or_else(|| OBJECT_NOT_SET.to_string())
    }

    /// `.member = value` inside a With body.
    pub(super) fn write_with_member(
        &mut self,
        member: &WithMember,
        v: Variant,
    ) -> Result<(), String> {
        self.check_variant_budget(&v)?;
        if let WithMember::Cells { fields, .. } | WithMember::Range { fields, .. } = member {
            X::excel_with_write_qualified(self, member, fields, &v)?;
            return Ok(());
        }
        let WithMember::Fields(fields) = member else {
            unreachable!("guarded above")
        };
        match self.current_with()? {
            value @ (WithValue::Range(_) | WithValue::Format(..) | WithValue::Sheet(_)) => {
                X::excel_with_write(self, value, fields, v)?;
            }
            WithValue::Class(id, static_type) => {
                let field = fields
                    .first()
                    .ok_or_else(|| "Class member name is empty".to_string())?;
                if self
                    .class_property_for(id, field, PropertyKind::Let, static_type.as_deref())
                    .is_ok()
                {
                    self.call_property_let(id, field, &[], v, None, static_type.as_deref())?;
                } else {
                    self.set_class_field(id, field, v)?;
                }
            }
            WithValue::Object(reference) => {
                if let Some(id) = host_object::host_id(&reference) {
                    return self.host_path_set(id, fields, host_object::HostValue::Value(v));
                }
                X::excel_object_write(self, reference, &fields.join("."), v)?;
            }
            WithValue::Collection(_) | WithValue::Dictionary(_) | WithValue::Unmodeled => {}
            WithValue::Record(var) => {
                // `.a = 1` / `.a.b = 1` on a UDT target — the same
                // `nested_set` path `Stmt::RecordSetNested` uses, which also
                // covers the single-field case.
                let target = self
                    .variables
                    .entry(var)
                    .or_insert_with(|| Variant::Record(Box::default()));
                nested_set(target, fields, v);
            }
        }
        Ok(())
    }
}
