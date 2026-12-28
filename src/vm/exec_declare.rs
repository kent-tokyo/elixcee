//! Statement execution: dim, ReDim, array and record statements.

use super::*;

impl Vm {
    pub(super) fn exec_declare_stmt(&mut self, stmt: &Stmt) -> Result<(), String> {
        match stmt {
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
                if let Some(old) = self.vba.object_arrays.get(name).cloned() {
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
                    self.vba.object_arrays.insert(name.clone(), new);
                    self.reclaim_unreachable_collections();
                    return Ok(());
                }
                if *preserve && let [bound] = bounds.as_slice() {
                    let max_elements = self.max_array_elements;
                    let existing = match self.module_variable_key(name) {
                        Some(key) => self.vba.module_variables.get_mut(&key),
                        None => self.variables.get_mut(name),
                    };
                    if let Some(Variant::VbaArray(array)) = existing
                        && array.rank() == 1
                    {
                        redim_preserve_in_place(array, *bound, max_elements)?;
                        return Ok(());
                    }
                }
                if let Some(key) = self.module_variable_key(name) {
                    let new_arr = if *preserve {
                        match self.vba.module_variables.get(&key) {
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
                    self.vba.module_variables.insert(key, value);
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
                if let Some(array) = self.vba.object_arrays.get_mut(name) {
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
                    && let Some(Variant::VbaArray(arr)) = self.vba.module_variables.get_mut(&key)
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
                self.charge_retained(&v)?;
                let idx = self.eval_array_indices(indices)?;
                if let Some(key) = self.module_variable_key(name) {
                    let bounds = match self.vba.module_variables.get(&key) {
                        Some(Variant::VbaArray(arr)) => arr.bounds.clone(),
                        _ => return Err(format!("'{}' is not an array", name)),
                    };
                    match VbaArray::linear_index_for(&bounds, &idx) {
                        Ok(i) => {
                            if let Some(Variant::VbaArray(arr)) =
                                self.vba.module_variables.get_mut(&key)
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
            Stmt::DimRecord { var, type_name } => {
                if let Some(fields) = self.resolve_type_fields(type_name) {
                    let record = make_record_default(
                        &fields,
                        &self.vba.type_defs,
                        self.vba.current_module_scope.as_deref(),
                    );
                    self.variables.insert(var.clone(), record);
                } else if type_name == "currency" {
                    if self.vba.currency_locals.insert(var.clone()) {
                        self.variables.insert(var.clone(), Variant::Currency(0));
                    }
                } else if matches!(
                    type_name.as_str(),
                    "object"
                        | "range"
                        | "worksheet"
                        | "workbook"
                        | "collection"
                        | "dictionary"
                        | "scripting.dictionary"
                ) || self.vba.class_defs.contains_key(type_name)
                {
                    self.vba
                        .object_variable_types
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
                    self.vba
                        .object_variables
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
                self.vba
                    .object_variable_types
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
                    self.vba.object_arrays.insert(name.clone(), array);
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
                        &self.vba.type_defs,
                        self.vba.current_module_scope.as_deref(),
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
                if let Some(id) = self.host_variable(var) {
                    return self.host_path_set(id, fields, host_object::HostValue::Value(v));
                }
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
                    && let Some(target) = self.vba.module_variables.get_mut(&key)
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
                if let Some(id) = self.host_element(name, indices)? {
                    let value = host_object::HostValue::Value(v);
                    return self.host_set(id, field, &[], value);
                }
                if let Some(key) = self.module_variable_key(name) {
                    let index_values = self.eval_array_indices(indices)?;
                    let array = self
                        .vba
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
                // Looked up once: each lookup hashes the name several times.
                let object = self.object_variable_ref(var);
                if matches!(object, Some(ObjectRef::Nothing)) {
                    return Err(OBJECT_NOT_SET.to_string());
                }
                if let Some(id) = object.as_ref().and_then(host_object::host_id) {
                    let value = host_object::HostValue::Value(self.eval_expr(value)?);
                    return self.host_set(id, field, &[], value);
                }
                let class_id = if var == "me" {
                    self.current_class_instance_id()
                } else {
                    match object.as_ref() {
                        Some(ObjectRef::Class(id)) => Some(*id),
                        _ => None,
                    }
                };
                if let Some(id) = class_id {
                    let static_type = if var == "me" {
                        None
                    } else {
                        self.vba
                            .object_variable_types
                            .get(var)
                            .cloned()
                            .or_else(|| {
                                self.module_object_key(var)
                                    .and_then(|key| self.vba.module_object_types.get(&key).cloned())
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
                if let Some(ObjectRef::Worksheet(key)) = object.clone() {
                    self.set_worksheet_property(&Vm::sheet_key_expr(&key), field, value)?;
                    return Ok(());
                }
                if let Some(ObjectRef::Table(table)) = object.clone() {
                    return self.table_property_set(table, field, value);
                }
                if let Some(ObjectRef::Rule(rule)) = object.clone() {
                    let value = self.eval_expr(value)?;
                    return self.rule_property_set(rule, field, &value);
                }
                if let Some(ObjectRef::Sort(sort)) = object.clone() {
                    let value = self.eval_expr(value)?;
                    return self.sort_property_set(sort, field, &value);
                }
                if let Some(ObjectRef::Range(r)) = object.clone() {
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
                if let Some(ObjectRef::Dictionary(id)) = object.clone() {
                    if field != "comparemode" {
                        return Ok(());
                    }
                    let mode = to_f64(&self.eval_expr(value)?)? as i64;
                    if !matches!(mode, 0 | 1) {
                        return Err("Invalid CompareMode".to_string());
                    }
                    let dictionary = self
                        .vba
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
                    && let Some(target) = self.vba.module_variables.get_mut(&key)
                    && let Variant::Record(fields) = target
                {
                    fields.insert(field.clone(), v);
                    return Ok(());
                }
                // Writing a field that is already there allocates nothing.
                if let Some(Variant::Record(fields)) = self.variables.get_mut(var)
                    && let Some(slot) = fields.get_mut(field)
                {
                    *slot = v;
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
            _ => unreachable!("not a declare statement"),
        }
        Ok(())
    }
}
