//! `With` blocks.

use super::*;

impl Vm {
    /// Evaluates a `With` block's target once, on block entry.
    pub(super) fn eval_with_target(&mut self, target: &WithTarget) -> Result<WithValue, String> {
        Ok(match target {
            WithTarget::Object(obj) => match self.eval_object_expr(obj)? {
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
                WithValue::Range(RangeRef::single(
                    self.active_sheet.clone(),
                    Rect {
                        start_row: r,
                        start_col: c,
                        end_row: r,
                        end_col: c,
                    },
                ))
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
            WithTarget::Format { object, group } => match self.eval_object_expr(object)? {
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

    /// Resolves a `.Cells(r, c)` / `.Range("addr")` qualifier inside a With
    /// body to the `(sheet_key, row, col)` it addresses.
    ///
    /// For a Worksheet target these are that sheet's own cells — the fix
    /// for `With ws` + `.Cells(i, 1)`, which used to silently write to the
    /// *active* sheet instead. For a Range target they keep their
    /// pre-existing meaning (an independent reference on the active sheet,
    /// pinned by `with_range_nested_range_reference_still_works`); real
    /// VBA's `Range.Range`/`Range.Cells` are relative to the base range's
    /// top-left, which elixcee does not model — see this project's
    /// disclosure list.
    pub(super) fn resolve_with_qualified_range(
        &mut self,
        member: &WithMember,
    ) -> Result<Option<RangeRef>, String> {
        let with_value = self.current_with()?;
        let sheet = match &with_value {
            WithValue::Sheet(key) => key.clone(),
            // Every non-Worksheet target keeps the pre-existing behavior: a
            // `.Cells(...)`/`.Range(...)` qualifier inside a With body was
            // always an independent, absolute reference on the active sheet
            // (that's what the parse-time rewrite emitted for it, whatever
            // the target was). Notably that includes `With Sheet1`, where
            // `Sheet1` is a worksheet *code name* elixcee doesn't model —
            // the active sheet is the closest available reading.
            WithValue::Range(_)
            | WithValue::Format(..)
            | WithValue::Collection(_)
            | WithValue::Dictionary(_)
            | WithValue::Class(_, _)
            | WithValue::Record(_)
            | WithValue::Object(_)
            | WithValue::Unmodeled => self.active_sheet.clone(),
        };
        Ok(match member {
            WithMember::Cells { row, col, .. } => {
                if let WithValue::Range(base) = &with_value {
                    Some(self.relative_cell_ref(base, row, col)?)
                } else {
                    let r = to_cell_index(self.eval_expr(row)?, "row")?;
                    let c = to_cell_index(self.eval_expr(col)?, "col")?;
                    Some(RangeRef::single(
                        sheet,
                        Rect {
                            start_row: r,
                            start_col: c,
                            end_row: r,
                            end_col: c,
                        },
                    ))
                }
            }
            WithMember::Range { addr, .. } => {
                if let WithValue::Range(base) = &with_value {
                    Some(self.relative_address_ref(base, addr)?)
                } else {
                    let ((start_row, start_col), (end_row, end_col)) = parse_range_addr(addr)
                        .ok_or_else(|| format!("Invalid range address '{}'", addr))?;
                    Some(RangeRef::single(
                        sheet,
                        Rect {
                            start_row,
                            start_col,
                            end_row,
                            end_col,
                        },
                    ))
                }
            }
            WithMember::Fields(_) => None,
        })
    }

    /// `.member = value` inside a With body.
    pub(super) fn write_with_member(
        &mut self,
        member: &WithMember,
        v: Variant,
    ) -> Result<(), String> {
        self.check_variant_budget(&v)?;
        if let WithMember::Cells { fields, .. } | WithMember::Range { fields, .. } = member {
            let path = fields.join(".");
            if let Some(target) = self.resolve_with_qualified_range(member)? {
                match path.as_str() {
                    "" | "value" | "value2" | "formula" => {
                        self.write_range_ref_value(&target, path == "formula", &v)?;
                    }
                    _ if FORMAT_PROPERTIES.contains(&path.as_str()) => {
                        self.range_format_write(&target, &path, &v)?;
                    }
                    "numberformat" => {
                        let code = vba_to_str(&v);
                        for area in &target.areas {
                            self.set_number_format_on_sheet(
                                &target.sheet,
                                area.start_row,
                                area.start_col,
                                area.end_row,
                                area.end_col,
                                &code,
                            );
                        }
                    }
                    // Other properties aren't modeled; never write them as
                    // the cell's value.
                    _ => {}
                }
            }
            return Ok(());
        }
        let WithMember::Fields(fields) = member else {
            unreachable!("guarded above")
        };
        match self.current_with()? {
            WithValue::Range(r) => {
                let f = fields.first().map(String::as_str).unwrap_or("");
                let path = fields.join(".");
                if matches!(f, "value" | "value2" | "formula") {
                    self.write_range_ref_value(&r, f == "formula", &v)?;
                } else if FORMAT_PROPERTIES.contains(&path.as_str()) {
                    self.range_format_write(&r, &path, &v)?;
                } else if path == "mergecells" {
                    self.range_merge_cells_write(&r, &v)?;
                } else if path == "numberformat" {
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
                } else {
                    // Any other property: no effect, but reported.
                    self.skip_unsupported(&format!(
                        "Range property '{}' is not implemented",
                        path
                    ))?;
                }
            }
            // A worksheet property write (`.Name = "x"`, …) isn't modeled.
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
            WithValue::Sheet(key) => {
                let property = fields
                    .first()
                    .ok_or_else(|| "Worksheet member name is empty".to_string())?;
                let value = match v {
                    Variant::Integer(value) => Expr::Integer(value),
                    Variant::Float(value) => Expr::Float(value),
                    Variant::Str(value) => Expr::Str(value.into()),
                    Variant::Boolean(value) => Expr::Bool(value),
                    other => {
                        return Err(format!(
                            "Worksheet property '{}' cannot accept {}",
                            property,
                            vba_to_str(&other)
                        ));
                    }
                };
                self.set_worksheet_property(&Vm::sheet_key_expr(&key), property, &value)?;
            }
            WithValue::Format(r, group) => {
                let path = format!("{}.{}", group, fields.join("."));
                if !FORMAT_PROPERTIES.contains(&path.as_str()) {
                    return Err(format!("Range property '{}' is not implemented", path));
                }
                self.range_format_write(&r, &path, &v)?;
            }
            WithValue::Object(reference) => {
                if let Some(id) = host_object::host_id(&reference) {
                    return self.host_path_set(id, fields, host_object::HostValue::Value(v));
                }
                let path = fields.join(".");
                match reference {
                    ObjectRef::Rule(rule) => self.rule_property_set(rule, &path, &v)?,
                    ObjectRef::Sort(sort) => self.sort_property_set(sort, &path, &v)?,
                    ObjectRef::Table(table) => {
                        let value = variant_literal_expr(&v)?;
                        self.table_property_set(table, &path, &value)?;
                    }
                    _ => {
                        return Err(format!("Object property '{path}' can't be set here"));
                    }
                }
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
