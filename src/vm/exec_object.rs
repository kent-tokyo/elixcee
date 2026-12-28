//! Statement execution: collection, object and Set statements.

use super::*;

impl Vm {
    pub(super) fn exec_object_stmt(&mut self, stmt: &Stmt) -> Result<(), String> {
        match stmt {
            Stmt::ObjectMethodCall {
                target,
                method,
                args,
            } => {
                let reference = self.object_target_ref(target)?;
                if let Some(id) = reference.as_ref().and_then(host_object::host_id) {
                    return self.host_call(id, method, args);
                }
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
                        self.vba
                            .dictionaries
                            .get_mut(&id)
                            .ok_or_else(|| OBJECT_NOT_SET.to_string())?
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
                        self.vba
                            .dictionaries
                            .get(&id)
                            .ok_or_else(|| OBJECT_NOT_SET.to_string())?
                            .compare_mode,
                    )?;
                    let item = self.eval_collection_value(key_expr)?;
                    if let CollectionValue::Scalar(value) = &item {
                        self.check_variant_budget(value)?;
                        self.charge_retained(value)?;
                    }
                    let current_len = self
                        .vba
                        .dictionaries
                        .get(&id)
                        .ok_or_else(|| OBJECT_NOT_SET.to_string())?
                        .entries
                        .len();
                    self.check_collection_capacity(current_len)?;
                    let dictionary = self
                        .vba
                        .dictionaries
                        .get_mut(&id)
                        .ok_or_else(|| OBJECT_NOT_SET.to_string())?;
                    if dictionary.position(&key).is_some() {
                        return Err("Key already exists".to_string());
                    }
                    dictionary.push(DictionaryEntry { key, value: item });
                    self.reclaim_unreachable_collections();
                    return Ok(());
                }
                let id = self.collection_target_id(target)?;
                let item = self.eval_collection_value(item)?;
                if let CollectionValue::Scalar(value) = &item {
                    self.check_variant_budget(value)?;
                    self.charge_retained(value)?;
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
                    .vba
                    .collections
                    .get(&id)
                    .ok_or_else(|| OBJECT_NOT_SET.to_string())?
                    .items
                    .len();
                self.check_collection_capacity(current_len)?;
                if let Some(ref candidate) = key
                    && self
                        .vba
                        .collections
                        .get(&id)
                        .is_some_and(|collection| collection.key_position(candidate).is_some())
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
                self.vba
                    .collections
                    .get_mut(&id)
                    .ok_or_else(|| OBJECT_NOT_SET.to_string())?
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
                        .vba
                        .dictionaries
                        .get_mut(&id)
                        .ok_or_else(|| OBJECT_NOT_SET.to_string())?;
                    let normalized = Self::dictionary_key(key, dictionary.compare_mode)?;
                    let position = dictionary
                        .position(&normalized)
                        .ok_or_else(|| COLLECTION_INVALID_INDEX.to_string())?;
                    dictionary.remove(position);
                    self.reclaim_unreachable_collections();
                    return Ok(());
                }
                let id = self.collection_target_id(target)?;
                let index = self.eval_expr(index)?;
                let position = self.collection_position(id, &index)?;
                self.vba
                    .collections
                    .get_mut(&id)
                    .ok_or_else(|| OBJECT_NOT_SET.to_string())?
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
                let reference = self.object_target_ref(target)?;
                if let Some(id) = reference.as_ref().and_then(host_object::host_id) {
                    let object = self.eval_object_expr(value)?;
                    let object = host_object::host_id(&object)
                        .ok_or_else(|| format!("'{member}' requires a host object"))?;
                    let value = host_object::HostValue::Object(object);
                    return self.host_set(id, member, args, value);
                }
                let Some(ObjectRef::Class(id)) = reference else {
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
                    .vba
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
                self.vba
                    .object_arrays
                    .get_mut(name)
                    .expect("checked above")
                    .elements[index] = value;
                self.reclaim_unreachable_collections();
            }
            _ => unreachable!("not a object statement"),
        }
        Ok(())
    }
}
