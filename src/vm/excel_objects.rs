//! Members of spreadsheet objects held in variables, `With` targets and
//! `For Each` sources: the property reads and writes and the method calls
//! the language runtime hands over.

use super::*;

impl Vm {
    /// `<var>.<field>`; `None` when `var` holds no spreadsheet object.
    pub(super) fn excel_variable_read(
        &mut self,
        object: Option<&ObjectRef>,
        var: &str,
        field: &str,
    ) -> Option<Result<Variant, String>> {
        if let Some(ObjectRef::Worksheet(key)) = object {
            return Some(self.eval_worksheet_property(&Vm::sheet_key_expr(key), field));
        }
        if let Some(ObjectRef::HostWorkbook(index)) = object {
            return Some(self.host_workbook_property(*index, field));
        }
        if var == "activeworkbook"
            && let ObjectRef::HostWorkbook(index) = self.active_workbook_ref()
        {
            return Some(self.host_workbook_property(index, field));
        }
        if matches!(object, Some(ObjectRef::Workbook))
            || matches!(var, "thisworkbook" | "activeworkbook")
        {
            return Some(self.workbook_property(field));
        }
        if let Some(ObjectRef::Range(r)) = object {
            return Some(match field {
                "value" | "value2" => self.read_range_ref_value(r),
                "address" => Ok(Variant::Str(range_address(r).into())),
                "row" => Ok(Variant::Integer(
                    r.single_rect().map_or(0, |area| area.start_row) as i64,
                )),
                "column" => Ok(Variant::Integer(
                    r.single_rect().map_or(0, |area| area.start_col) as i64,
                )),
                other => self.object_member_value(ObjectRef::Range(r.clone()), other, &[]),
            });
        }
        if let Some(reference @ (ObjectRef::Table(_) | ObjectRef::Rule(_) | ObjectRef::Sort(_))) =
            object
        {
            return Some(self.object_member_value(reference.clone(), field, &[]));
        }
        None
    }

    /// `<var>.<a>.<b>`; `None` when no spreadsheet object answers it.
    pub(super) fn excel_variable_read_nested(
        &mut self,
        var: &str,
        fields: &[String],
    ) -> Option<Result<Variant, String>> {
        if let Some(ObjectRef::Worksheet(key)) = self.object_variable_ref(var)
            && fields == ["listobjects", "count"]
        {
            return Some(
                self.eval_worksheet_property(&Vm::sheet_key_expr(&key), "listobjects_count"),
            );
        }
        if let Some(ObjectRef::Range(r)) = self.object_variable_ref(var) {
            let path = fields.join(".");
            if FORMAT_PROPERTIES.contains(&path.as_str()) {
                return Some(self.range_format_read(&r, &path));
            }
            if fields == ["parent", "name"] {
                return Some(Ok(Variant::Str(self.sheet_display_name(&r.sheet).into())));
            }
            if fields.len() == 2 && fields[1] == "count" {
                return Some(match fields[0].as_str() {
                    "areas" => Ok(Variant::Integer(r.areas.len() as i64)),
                    "rows" => Ok(Variant::Integer(
                        r.single_rect().map_or(0, Rect::rows) as i64
                    )),
                    "columns" => Ok(Variant::Integer(
                        r.single_rect().map_or(0, Rect::cols) as i64
                    )),
                    "cells" => Ok(Variant::Integer(
                        r.single_rect()
                            .map_or(0, |area| area.rows().saturating_mul(area.cols()))
                            as i64,
                    )),
                    _ => Ok(Variant::Empty),
                });
            }
            let (last, path) = fields.split_last().expect("nested fields");
            let mut object = ObjectExpr::Var(var.to_string());
            for member in path {
                object = ObjectExpr::Nav {
                    base: Box::new(object),
                    member: member.clone(),
                    args: Vec::new(),
                };
            }
            return Some(self.eval_object_read(&object, last, &[]));
        }
        if let Some(ObjectRef::Worksheet(_) | ObjectRef::Table(_)) = self.object_variable_ref(var) {
            let (last, path) = fields.split_last().expect("nested fields");
            let mut object = ObjectExpr::Var(var.to_string());
            for member in path {
                object = ObjectExpr::Nav {
                    base: Box::new(object),
                    member: member.clone(),
                    args: Vec::new(),
                };
            }
            return Some(self.eval_object_read(&object, last, &[]));
        }
        // `t.Child.Address`: a class field (or Property Get) holding a
        // Range or Worksheet, read through like a Range variable.
        if fields.len() >= 2
            && let Some(ObjectRef::Class(_)) = self.object_variable_ref(var)
        {
            let member = ObjectExpr::Member {
                target: ObjectTarget::Variable(var.to_string()),
                member: fields[0].clone(),
            };
            if let Ok(ObjectRef::Range(_) | ObjectRef::Worksheet(_)) =
                self.eval_object_expr(&member)
            {
                let (last, path) = fields[1..].split_last().expect("nested fields");
                let mut object = member;
                for member in path {
                    object = ObjectExpr::Nav {
                        base: Box::new(object),
                        member: member.clone(),
                        args: Vec::new(),
                    };
                }
                return Some(self.eval_object_read(&object, last, &[]));
            }
        }
        if fields.len() == 2
            && matches!(fields[0].as_str(), "worksheets" | "sheets")
            && fields[1] == "count"
        {
            let workbook = match var {
                "thisworkbook" => Some(ObjectRef::Workbook),
                "activeworkbook" => Some(self.active_workbook_ref()),
                _ => self.object_variable_ref(var),
            };
            match workbook {
                Some(ObjectRef::Workbook) => {
                    return Some(Ok(Variant::Integer(self.0.xl.sheet_order.len() as i64)));
                }
                Some(ObjectRef::HostWorkbook(index)) => {
                    return Some(Ok(Variant::Integer(self.host_workbook_sheet_count(index))));
                }
                _ => {}
            }
        }
        None
    }

    /// `<var>.<a>.<b> = v`; `None` when `var` holds no spreadsheet object.
    pub(super) fn excel_variable_write_nested(
        &mut self,
        var: &str,
        fields: &[String],
        v: &Variant,
    ) -> Option<Result<(), String>> {
        if let Some(ObjectRef::Rule(rule)) = self.object_variable_ref(var) {
            return Some(self.rule_property_set(rule, &fields.join("."), v));
        }
        // `row.Range.Value = x`, `table.DataBodyRange.Value = x`: the value
        // of a Range reached from a table object.
        if let Some(reference @ ObjectRef::Table(_)) = self.object_variable_ref(var)
            && let [member, property] = fields
            && matches!(property.as_str(), "value" | "value2" | "formula")
        {
            return Some(match self.object_nav(reference, member, &[]) {
                Ok(ObjectRef::Range(range)) => {
                    self.write_range_ref_value(&range, property == "formula", v)
                }
                Ok(_) => Err(OBJECT_NOT_SET.to_string()),
                Err(error) => Err(error),
            });
        }
        // `ws.PageSetup.Zoom = 80`, `r.Borders.LineStyle = 1`: a
        // navigation member on a Range/Worksheet/Table variable.
        if let Some(
            reference @ (ObjectRef::Range(_) | ObjectRef::Worksheet(_) | ObjectRef::Table(_)),
        ) = self.object_variable_ref(var)
            && fields.len() >= 2
            && crate::parser::TABLE_NAV_MEMBERS.contains(&fields[0].as_str())
        {
            let target = match self.object_nav(reference, &fields[0], &[]) {
                Ok(target) => target,
                Err(error) => return Some(Err(error)),
            };
            let path = fields[1..].join(".");
            return Some(match target {
                ObjectRef::Rule(rule) => self.rule_property_set(rule, &path, v),
                ObjectRef::Range(range) if FORMAT_PROPERTIES.contains(&path.as_str()) => {
                    self.range_format_write(&range, &path, v)
                }
                _ => self.skip_unsupported(&format!(
                    "property '{}.{}' is not implemented",
                    fields[0], path
                )),
            });
        }
        if let Some(ObjectRef::Worksheet(_)) = self.object_variable_ref(var) {
            return Some(self.skip_unsupported(&format!(
                "Worksheet property '{}' is not implemented",
                fields.join(".")
            )));
        }
        // `r.Font.Bold = True` on a Range variable.
        if let Some(ObjectRef::Range(range)) = self.object_variable_ref(var) {
            let path = fields.join(".");
            if FORMAT_PROPERTIES.contains(&path.as_str()) {
                return Some(self.range_format_write(&range, &path, v));
            }
            // Other Range properties (`Borders.LineStyle`, ...): no
            // effect, but reported.
            return Some(
                self.skip_unsupported(&format!("Range property '{}' is not implemented", path)),
            );
        }
        None
    }

    /// `<var>.<field> = value` on a spreadsheet object.
    pub(super) fn excel_variable_write(
        &mut self,
        object: ObjectRef,
        field: &str,
        value: &Expr,
    ) -> Result<(), String> {
        match object {
            ObjectRef::Worksheet(key) => {
                self.set_worksheet_property(&Vm::sheet_key_expr(&key), field, value)
            }
            ObjectRef::Table(table) => self.table_property_set(table, field, value),
            ObjectRef::Rule(rule) => {
                let value = self.eval_expr(value)?;
                self.rule_property_set(rule, field, &value)
            }
            ObjectRef::Sort(sort) => {
                let value = self.eval_expr(value)?;
                self.sort_property_set(sort, field, &value)
            }
            ObjectRef::Range(r) => {
                if matches!(field, "value" | "value2" | "formula") {
                    let v = self.eval_expr(value)?;
                    self.write_range_ref_value(&r, field == "formula", &v)?;
                    return Ok(());
                }
                if field == "mergecells" {
                    let v = self.eval_expr(value)?;
                    return self.range_merge_cells_write(&r, &v);
                }
                if field == "numberformat" || FORMAT_PROPERTIES.contains(&field) {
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
                self.skip_unsupported(&format!("Range property '{}' is not implemented", field))
            }
            _ => unreachable!("guarded by takes_excel_properties"),
        }
    }

    /// `.Cells(...).member = v` / `.Range(...).member = v` inside `With`.
    pub(super) fn excel_with_write_qualified(
        &mut self,
        member: &WithMember,
        fields: &[String],
        v: &Variant,
    ) -> Result<(), String> {
        let path = fields.join(".");
        if let Some(target) = self.resolve_with_qualified_range(member)? {
            match path.as_str() {
                "" | "value" | "value2" | "formula" => {
                    self.write_range_ref_value(&target, path == "formula", v)?;
                }
                _ if FORMAT_PROPERTIES.contains(&path.as_str()) => {
                    self.range_format_write(&target, &path, v)?;
                }
                "numberformat" => {
                    let code = vba_to_str(v);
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
        Ok(())
    }

    /// `.member = v` inside `With` on a range, a format group or a worksheet.
    pub(super) fn excel_with_write(
        &mut self,
        target: WithValue,
        fields: &[String],
        v: Variant,
    ) -> Result<(), String> {
        match target {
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
            _ => {}
        }
        Ok(())
    }

    /// `.member = v` inside `With` on any other spreadsheet object.
    pub(super) fn excel_object_write(
        &mut self,
        reference: ObjectRef,
        path: &str,
        v: Variant,
    ) -> Result<(), String> {
        match reference {
            ObjectRef::Rule(rule) => self.rule_property_set(rule, path, &v)?,
            ObjectRef::Sort(sort) => self.sort_property_set(sort, path, &v)?,
            ObjectRef::Table(table) => {
                let value = variant_literal_expr(&v)?;
                self.table_property_set(table, path, &value)?;
            }
            _ => {
                return Err(format!("Object property '{path}' can't be set here"));
            }
        }
        Ok(())
    }

    /// `<object>.<method> args` as a statement.
    pub(super) fn excel_method(
        &mut self,
        object: ObjectRef,
        target: &ObjectTarget,
        method: &str,
        args: &[Expr],
    ) -> Result<(), String> {
        if let workbook @ (ObjectRef::Workbook | ObjectRef::HostWorkbook(_)) = object {
            if matches!(workbook, ObjectRef::Workbook)
                && !matches!(
                    method,
                    "close" | "activate" | "save" | "saveas" | "savecopyas"
                )
            {
                // Unchanged: other ThisWorkbook methods are not modeled.
                let reason = object_method_noop_reason(target, method);
                return self.skip_unsupported(&reason);
            }
            return self.workbook_method(workbook, method, args);
        }
        if let ObjectRef::Worksheet(key) = object {
            self.worksheet_method(&key, method, args)?;
        } else if let ObjectRef::Rule(rule) = object {
            return self.rule_method(rule, method, args);
        } else if let ObjectRef::Sort(sort) = object {
            return self.sort_method(sort, method, args);
        } else if let ObjectRef::Table(table) = object {
            return self.table_method(table, method, args);
        } else if let ObjectRef::AutoFilter(filter) = object {
            return self.autofilter_method(filter, method, args);
        } else if let ObjectRef::Range(range) = object {
            if method == "sort" {
                return self.range_sort(range, args);
            }
            if method == "autofilter" {
                return self.range_autofilter(range, args);
            } else if method == "advancedfilter" {
                return self.range_advanced_filter(range, args);
            } else if matches!(method, "merge" | "unmerge") {
                self.range_merge_method(&range, method, args)?;
            } else if matches!(method, "clear" | "clearcontents") {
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
                if result.is_err() && matches!(target, ObjectTarget::CurrentWith) && args.is_empty()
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
        }
        Ok(())
    }

    /// The sheets `For Each ws In Worksheets` visits, of the active workbook
    /// or of the one `workbook` names.
    pub(super) fn excel_sheets_to_visit(
        &self,
        workbook: Option<&str>,
    ) -> Result<Vec<CollectionValue>, String> {
        let workbook = match workbook {
            None | Some("activeworkbook") => self.active_workbook_ref(),
            Some("thisworkbook") => ObjectRef::Workbook,
            Some(name) => self
                .object_variable_ref(name)
                .ok_or_else(|| format!("Object variable '{}' is not set", name))?,
        };
        self.workbook_sheet_objects(&workbook)
    }

    /// What `For Each` visits in a range or a table.
    pub(super) fn excel_items_to_visit(
        &mut self,
        source: &Expr,
    ) -> Result<Vec<CollectionValue>, String> {
        Ok(match self.expr_to_object(source)? {
            ObjectRef::Range(range) => match line_source(source) {
                Some(by_rows) => range_line_objects(&range, by_rows),
                None => range_cell_objects(&range)?,
            },
            ObjectRef::Table(table) => self
                .table_for_each_items(&table)?
                .into_iter()
                .map(CollectionValue::Object)
                .collect(),
            _ => {
                return Err("For Each over this object is not supported".to_string());
            }
        })
    }
}

/// `Some(true)` when `source` ends in `.Rows`, `Some(false)` for `.Columns`.
fn line_source(source: &Expr) -> Option<bool> {
    let source = match source {
        Expr::WithRangeAddrs { expr, .. } => expr,
        other => other,
    };
    let Expr::ObjectRead { object, .. } = source else {
        return None;
    };
    match object.as_ref() {
        ObjectExpr::Nav { member, args, .. } if args.is_empty() => match member.as_str() {
            "rows" => Some(true),
            "columns" => Some(false),
            _ => None,
        },
        _ => None,
    }
}
