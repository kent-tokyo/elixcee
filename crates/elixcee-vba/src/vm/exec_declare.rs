//! Statement execution: dim, ReDim, array and record statements.

use super::*;

impl<X: Backend> Engine<X> {
    #[doc(hidden)]
    pub fn exec_declare_stmt(&mut self, stmt: &Stmt) -> Result<(), String> {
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
            Stmt::ArrayElementType { name, type_name } => {
                let zero = Self::default_module_variable(Some(type_name));
                self.vba.array_defaults.insert(name.clone(), zero);
                self.fill_empty_elements(name);
            }
            Stmt::DimArray { name, sizes } => {
                self.vba.array_defaults.remove(name);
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
                        self.fill_empty_elements(name);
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
                self.fill_empty_elements(name);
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
                    self.fill_empty_elements(name);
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
                    X::write_range_ref_value(self, &target, false, &v)?;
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
                // A fixed array of a `Type` is a plain list from 0.
                if let (Some(Variant::Array(items)), [index]) =
                    (self.variables.get_mut(name), idx.as_slice())
                {
                    let len = items.len();
                    let slot = usize::try_from(*index).ok().and_then(|i| items.get_mut(i));
                    return match slot {
                        Some(slot) => {
                            *slot = v;
                            Ok(())
                        }
                        None => Err(self.array_oob_error(name, *index, 0, len)),
                    };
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
                } else if scalar_type(type_name) == Some(ScalarType::Date) {
                    // Only the declared type is recorded: the variable starts
                    // out Empty, like an untyped one, but date 0 (as in Excel)
                    // in the Excel-compatible mode.
                    self.vba.typed_locals.insert(var.clone(), ScalarType::Date);
                    let start = if self.vba.excel_compat {
                        Variant::Date(0)
                    } else {
                        Variant::Empty
                    };
                    self.variables.entry(var.clone()).or_insert(start);
                } else if let Some(ty) = scalar_type(type_name) {
                    if self.vba.typed_locals.insert(var.clone(), ty).is_none() {
                        self.variables
                            .insert(var.clone(), Self::default_module_variable(Some(type_name)));
                    }
                } else if self.is_object_type_name(Some(type_name)) {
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
                let value = X::eval_object_expr(self, value)?;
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
                if let Some(done) = X::excel_variable_write_nested(self, var, fields, &v) {
                    return done;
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
            Stmt::RecordPathSet { var, path, value } => {
                let value = self.eval_expr(value)?;
                self.check_variant_budget(&value)?;
                let steps = self.resolve_path(path)?;
                self.record_path_set(var, &steps, value)?;
            }
            Stmt::ArrayRecordSet {
                name,
                indices,
                field,
                value,
            } => {
                // `c(1).Name = x`: a member of an object held by a Collection.
                if let Some(ObjectRef::Collection(id)) = self.object_variable_ref(name)
                    && let [index] = indices.as_slice()
                {
                    let index = self.eval_expr(index)?;
                    let ObjectRef::Class(id) = self.collection_object_value(id, &index)? else {
                        return Err(format!("Object member '{field}' requires a class instance"));
                    };
                    if self
                        .class_property_for(id, field, PropertyKind::Let, None)
                        .is_ok()
                    {
                        return self.call_property_let_expr(id, field, &[], value, None);
                    }
                    let value = self.eval_expr(value)?;
                    self.check_variant_budget(&value)?;
                    return self.set_class_field(id, field, value);
                }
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
                if let Some(object) = &object
                    && object.takes_excel_properties()
                {
                    return X::excel_variable_write(self, object.clone(), field, value);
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

    /// Gives the unset elements of a typed array its zero value.
    fn fill_empty_elements(&mut self, name: &str) {
        let Some(zero) = self.vba.array_defaults.get(name).cloned() else {
            return;
        };
        let key = self.module_variable_key(name);
        let array = match self.variables.get_mut(name) {
            Some(array) => Some(array),
            None => key.and_then(|key| self.vba.module_variables.get_mut(&key)),
        };
        if let Some(Variant::VbaArray(array)) = array {
            for element in &mut array.elements {
                if matches!(element, Variant::Empty) {
                    *element = zero.clone();
                }
            }
        }
    }
}
