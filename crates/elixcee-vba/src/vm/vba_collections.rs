//! VBA Collection, Dictionary and object arrays.

use super::*;

impl<X: Backend> Engine<X> {
    /// `d.Count`, `d.Keys`, `d.Items` as values.
    #[doc(hidden)]
    pub fn dictionary_property(&mut self, id: u64, member: &str) -> Result<Variant, String> {
        let dictionary = self.vba.dictionaries.get(&id).ok_or(OBJECT_NOT_SET)?;
        match member {
            "count" => Ok(Variant::Integer(dictionary.entries.len() as i64)),
            "comparemode" => Ok(Variant::Integer(dictionary.compare_mode)),
            "keys" => Ok(Variant::Array(
                dictionary
                    .entries
                    .iter()
                    .map(|entry| Variant::Str(Self::dictionary_display_key(&entry.key).into()))
                    .collect(),
            )),
            "items" => dictionary
                .entries
                .iter()
                .map(|entry| match &entry.value {
                    CollectionValue::Scalar(value) => Ok(value.clone()),
                    CollectionValue::Object(_) => Err(
                        "Dictionary.Items: object-valued items can't be read as an array; use For Each k In d.Keys"
                            .to_string(),
                    ),
                })
                .collect::<Result<ThinVec<_>, _>>()
                .map(Variant::Array),
            other => Err(format!("Dictionary property '{}' is not implemented", other)),
        }
    }

    #[doc(hidden)]
    pub fn collection_target_id(&self, target: &CollectionTarget) -> Result<u64, String> {
        match target {
            CollectionTarget::Variable(var) => self.collection_id(var),
            CollectionTarget::CurrentWith => match self.current_with()? {
                WithValue::Collection(id) => Ok(id),
                _ => Err("With target is not a Collection".to_string()),
            },
        }
    }

    #[doc(hidden)]
    pub fn dictionary_target_id(&self, target: &CollectionTarget) -> Result<Option<u64>, String> {
        match target {
            CollectionTarget::Variable(name) => Ok(match self.object_variable_ref(name) {
                Some(ObjectRef::Dictionary(id)) => Some(id),
                Some(ObjectRef::Nothing) => return Err(OBJECT_NOT_SET.to_string()),
                _ => None,
            }),
            CollectionTarget::CurrentWith => Ok(match self.current_with()? {
                WithValue::Dictionary(id) => Some(id),
                _ => None,
            }),
        }
    }

    #[doc(hidden)]
    pub fn collection_target_static_type(&self, target: &CollectionTarget) -> Option<String> {
        match target {
            CollectionTarget::Variable(name) => self
                .vba
                .object_variable_types
                .get(name)
                .cloned()
                .or_else(|| {
                    self.module_object_key(name)
                        .and_then(|key| self.vba.module_object_types.get(&key).cloned())
                }),
            CollectionTarget::CurrentWith => match self.vba.with_stack.last() {
                Some(WithValue::Class(_, static_type)) => static_type.clone(),
                _ => None,
            },
        }
    }

    #[doc(hidden)]
    pub fn new_object_array(
        &self,
        bounds: Vec<ArrayBound>,
        class_name: String,
    ) -> Result<ObjectArray, String> {
        if bounds.is_empty() {
            return Ok(ObjectArray {
                bounds,
                class_name,
                elements: Vec::new(),
            });
        }
        let total = bounds.iter().try_fold(1usize, |total, bound| {
            total
                .checked_mul(bound.len() as usize)
                .filter(|count| *count <= self.max_array_elements.unwrap_or(MAX_ARRAY_ELEMENTS))
                .ok_or_else(|| "Out of memory".to_string())
        })?;
        Ok(ObjectArray {
            bounds,
            class_name,
            elements: vec![ObjectRef::Nothing; total],
        })
    }

    #[doc(hidden)]
    pub fn object_array_item(&mut self, name: &str, indices: &[Expr]) -> Result<ObjectRef, String> {
        let indices = self.eval_array_indices(indices)?;
        let array = self
            .vba
            .object_arrays
            .get(name)
            .ok_or_else(|| format!("'{}' is not an object array", name))?;
        let index = VbaArray::linear_index_for(&array.bounds, &indices)?;
        Ok(array.elements[index].clone())
    }

    #[doc(hidden)]
    pub fn collection_target_class_id(
        &self,
        target: &CollectionTarget,
    ) -> Result<Option<u64>, String> {
        Ok(match target {
            CollectionTarget::Variable(var) => {
                self.require_live_object(var)?;
                match self.object_variable_ref(var).as_ref() {
                    Some(ObjectRef::Class(id)) => Some(*id),
                    _ => None,
                }
            }
            CollectionTarget::CurrentWith => match self.current_with()? {
                WithValue::Class(id, _) => Some(id),
                _ => None,
            },
        })
    }

    /// Resolves VBA Collection's 1-based numeric index or case-insensitive
    /// string key to the backing vector position.
    #[doc(hidden)]
    pub fn collection_position(&self, id: u64, index: &Variant) -> Result<usize, String> {
        let collection = self
            .vba
            .collections
            .get(&id)
            .ok_or_else(|| OBJECT_NOT_SET.to_string())?;
        match index {
            Variant::Str(key) => collection
                .key_position(key)
                .ok_or_else(|| COLLECTION_INVALID_INDEX.to_string()),
            other => {
                let one_based = to_f64(other)? as i64;
                if one_based < 1 || one_based as usize > collection.items.len() {
                    // Excel for Mac: 9 past the end, 5 otherwise.
                    if collection.items.is_empty() || one_based < 1 {
                        return Err(COLLECTION_INVALID_INDEX.to_string());
                    }
                    return Err("Subscript out of range".to_string());
                }
                Ok(one_based as usize - 1)
            }
        }
    }

    #[doc(hidden)]
    pub fn collection_value(&self, id: u64, index: &Variant) -> Result<CollectionValue, String> {
        let position = self.collection_position(id, index)?;
        self.vba
            .collections
            .get(&id)
            .and_then(|collection| collection.items.get(position))
            .map(|entry| entry.value.clone())
            .ok_or_else(|| COLLECTION_INVALID_INDEX.to_string())
    }

    #[doc(hidden)]
    pub fn collection_scalar_value(&self, id: u64, index: &Variant) -> Result<Variant, String> {
        match self.collection_value(id, index)? {
            CollectionValue::Scalar(value) => Ok(value),
            CollectionValue::Object(_) => Err("Object required Set assignment".to_string()),
        }
    }

    #[doc(hidden)]
    pub fn dictionary_id(&self, var: &str) -> Result<u64, String> {
        match self.object_variable_ref(var).as_ref() {
            Some(ObjectRef::Dictionary(id)) => Ok(*id),
            Some(_) => Err(format!("'{}' is not a Dictionary object variable", var)),
            None => Err(OBJECT_NOT_SET.to_string()),
        }
    }

    #[doc(hidden)]
    pub fn dictionary_key(value: Variant, compare_mode: i64) -> Result<String, String> {
        let (kind, key) = match value {
            Variant::Str(key) => ("s", key.into()),
            Variant::Integer(value) => ("i", value.to_string()),
            Variant::Float(value) => ("f", value.to_string()),
            Variant::Boolean(value) => ("b", value.to_string()),
            Variant::Empty => ("e", String::new()),
            Variant::Null => ("n", String::new()),
            other => ("v", vba_to_str(&other)),
        };
        // "" and Empty are ordinary keys (blank cells used as keys); Null
        // is not a valid key.
        if kind == "n" {
            return Err(COLLECTION_INVALID_INDEX.to_string());
        }
        let key = if kind == "s" && compare_mode == 1 {
            key.to_lowercase()
        } else {
            key
        };
        Ok(format!("{kind}:{key}"))
    }

    #[doc(hidden)]
    pub fn dictionary_display_key(key: &str) -> String {
        key.split_once(':')
            .map(|(_, value)| value.to_string())
            .unwrap_or_else(|| key.to_string())
    }

    #[doc(hidden)]
    pub fn dictionary_value(&self, id: u64, key: &Variant) -> Result<CollectionValue, String> {
        let dictionary = self
            .vba
            .dictionaries
            .get(&id)
            .ok_or_else(|| OBJECT_NOT_SET.to_string())?;
        let normalized = Self::dictionary_key(key.clone(), dictionary.compare_mode)?;
        dictionary
            .position(&normalized)
            .map(|at| dictionary.entries[at].value.clone())
            .ok_or_else(|| COLLECTION_INVALID_INDEX.to_string())
    }

    /// `d(key) = v` / `d.Item(key) = v`: update or add.
    #[doc(hidden)]
    pub fn dictionary_set(
        &mut self,
        id: u64,
        key_value: Variant,
        v: Variant,
    ) -> Result<(), String> {
        let compare_mode = self
            .vba
            .dictionaries
            .get(&id)
            .ok_or_else(|| OBJECT_NOT_SET.to_string())?
            .compare_mode;
        let key = Self::dictionary_key(key_value, compare_mode)?;
        self.charge_retained(&v)?;
        let is_new = self
            .vba
            .dictionaries
            .get(&id)
            .ok_or_else(|| OBJECT_NOT_SET.to_string())?
            .position(&key)
            .is_none();
        if is_new {
            let current_len = self
                .vba
                .dictionaries
                .get(&id)
                .ok_or_else(|| OBJECT_NOT_SET.to_string())?
                .entries
                .len();
            self.check_collection_capacity(current_len)?;
        }
        let dictionary = self
            .vba
            .dictionaries
            .get_mut(&id)
            .ok_or_else(|| OBJECT_NOT_SET.to_string())?;
        if let Some(at) = dictionary.position(&key) {
            dictionary.entries[at].value = CollectionValue::Scalar(v);
        } else {
            dictionary.push(DictionaryEntry {
                key,
                value: CollectionValue::Scalar(v),
            });
        }
        Ok(())
    }

    /// `d(key)` / `d.Item(key)` read. A key that isn't there is added with
    /// an Empty value, as Scripting.Dictionary does, so the common
    /// `d(k) = d(k) + x` running-total idiom works.
    #[doc(hidden)]
    pub fn dictionary_scalar_value(&mut self, id: u64, key: &Variant) -> Result<Variant, String> {
        let dictionary = self
            .vba
            .dictionaries
            .get_mut(&id)
            .ok_or_else(|| OBJECT_NOT_SET.to_string())?;
        let normalized = Self::dictionary_key(key.clone(), dictionary.compare_mode)?;
        if dictionary.position(&normalized).is_none() {
            dictionary.push(DictionaryEntry {
                key: normalized,
                value: CollectionValue::Scalar(Variant::Empty),
            });
            return Ok(Variant::Empty);
        }
        match self.dictionary_value(id, key)? {
            CollectionValue::Scalar(value) => Ok(value),
            CollectionValue::Object(_) => Err("Object required Set assignment".to_string()),
        }
    }

    #[doc(hidden)]
    pub fn collection_object_value(&self, id: u64, index: &Variant) -> Result<ObjectRef, String> {
        match self.collection_value(id, index)? {
            CollectionValue::Object(ObjectRef::Nothing) => Err(OBJECT_NOT_SET.to_string()),
            CollectionValue::Object(reference) => Ok(reference),
            CollectionValue::Scalar(_) => Err("Object required".to_string()),
        }
    }

    /// Collection.Add's Item argument is syntactically an ordinary
    /// expression, but a bare Set-assigned object variable or another
    /// Collection item keeps object identity instead of being coerced to a
    /// scalar Variant.
    #[doc(hidden)]
    pub fn eval_collection_value(&mut self, expr: &Expr) -> Result<CollectionValue, String> {
        if let Expr::Var(name) = expr
            && let Some(reference) = self.object_variable_ref(name)
        {
            return match reference {
                ObjectRef::Nothing => Err(OBJECT_NOT_SET.to_string()),
                live => Ok(CollectionValue::Object(live)),
            };
        }
        if self.is_host_expr(expr) {
            return self.host_eval(expr);
        }
        if let Expr::CollectionItem { target, index } = expr {
            let id = self.collection_target_id(target)?;
            let index = self.eval_expr(index)?;
            return self.collection_value(id, &index);
        }
        if let Expr::FuncCall { name, args } = expr
            && let Some(ObjectRef::Collection(id)) = self.object_variable_ref(name.as_str())
        {
            if args.len() != 1 {
                return Err(format!(
                    "Collection '{}' Item requires exactly one index or key",
                    name
                ));
            }
            let index = self.eval_expr(&args[0])?;
            return self.collection_value(id, &index);
        }
        Ok(CollectionValue::Scalar(self.eval_expr(expr)?))
    }

    #[doc(hidden)]
    pub fn collection_key(value: Variant) -> Result<String, String> {
        let key = match value {
            Variant::Str(value) => value,
            other => vba_to_str(&other).into(),
        };
        if key.is_empty() {
            return Err(COLLECTION_INVALID_INDEX.to_string());
        }
        Ok(key.into())
    }

    #[doc(hidden)]
    pub fn check_collection_capacity(&self, current_len: usize) -> Result<(), String> {
        if let Some(limit) = self.max_array_elements
            && current_len >= limit
        {
            return Err(format!(
                "BUDGET: VBA Collection element limit exceeded ({}; maximum is {})",
                current_len + 1,
                limit
            ));
        }
        Ok(())
    }

    /// Replaces one object-variable reference and reclaims every Collection
    /// or class instance not reachable from a variable, active execution
    /// root, or reachable Collection. Graph reachability handles aliases
    /// and Collection cycles.
    #[doc(hidden)]
    pub fn assign_object_variable(&mut self, var: String, value: ObjectRef) -> Result<(), String> {
        let declared_type = self
            .vba
            .object_variable_types
            .get(&var)
            .cloned()
            .or_else(|| {
                self.module_object_key(&var)
                    .and_then(|key| self.vba.module_object_types.get(&key).cloned())
            });
        if let Some(type_name) = declared_type.as_deref()
            && !self.object_ref_matches_type(&value, type_name)
        {
            return Err(format!(
                "Object variable '{}' requires '{}'",
                var, type_name
            ));
        }
        if let Some(key) = self.module_object_key(&var)
            && !self.vba.object_variables.contains_key(&var)
        {
            self.vba.module_object_variables.insert(key, value);
        } else {
            self.vba.object_variables.insert(var, value);
        }
        self.vba.gc_pending_mutations = self.vba.gc_pending_mutations.saturating_add(1);
        if !self.vba.gc_running && self.vba.gc_pending_mutations >= 32 {
            self.vba.gc_pending_mutations = 0;
            self.reclaim_unreachable_collections();
        }
        Ok(())
    }

    /// Starts a fresh local scope for a procedure call. A call made while no
    /// procedure is running (the entry point of a run, or an event fired
    /// from the host API) keeps using the top-level maps. Returns whether a
    /// frame was entered, to be handed back to `leave_local_frame`.
    #[doc(hidden)]
    pub fn enter_local_frame(&mut self) -> bool {
        if self.vba.call_stack.is_empty() {
            return false;
        }
        let caller = self.replace_local_frame(LocalFrame::default());
        self.vba.suspended_frames.push(caller);
        true
    }

    /// Ends the scope opened by `enter_local_frame`, dropping the callee's
    /// locals and restoring the caller's.
    #[doc(hidden)]
    pub fn leave_local_frame(&mut self, entered: bool) {
        if entered && let Some(caller) = self.vba.suspended_frames.pop() {
            self.replace_local_frame(caller);
        }
    }

    #[doc(hidden)]
    pub fn replace_local_frame(&mut self, frame: LocalFrame) -> LocalFrame {
        LocalFrame {
            variables: std::mem::replace(&mut self.variables, frame.variables),
            typed_locals: std::mem::replace(&mut self.vba.typed_locals, frame.typed_locals),
            object_variables: std::mem::replace(
                &mut self.vba.object_variables,
                frame.object_variables,
            ),
            object_variable_types: std::mem::replace(
                &mut self.vba.object_variable_types,
                frame.object_variable_types,
            ),
            object_arrays: std::mem::replace(&mut self.vba.object_arrays, frame.object_arrays),
        }
    }

    /// Runs `f` against the calling procedure's locals. ByRef parameters
    /// name lvalues in the caller's scope, so alias reads and write-through
    /// during a call resolve there rather than in the callee's own frame.
    #[doc(hidden)]
    pub fn with_caller_frame<R>(&mut self, f: impl FnOnce(&mut Self) -> R) -> R {
        let Some(caller) = self.vba.suspended_frames.pop() else {
            return f(self);
        };
        let callee = self.replace_local_frame(caller);
        self.vba.suspended_frames.push(callee);
        let result = f(self);
        let callee = self
            .vba
            .suspended_frames
            .pop()
            .expect("callee frame parked by with_caller_frame");
        let caller = self.replace_local_frame(callee);
        self.vba.suspended_frames.push(caller);
        result
    }

    #[doc(hidden)]
    pub fn reclaim_unreachable_collections(&mut self) {
        if self.vba.gc_running {
            return;
        }
        self.vba.gc_pending_mutations = 0;
        let mut pending: Vec<ObjectRef> = self.vba.object_variables.values().cloned().collect();
        pending.extend(self.vba.module_object_variables.values().cloned());
        for array in self.vba.object_arrays.values() {
            pending.extend(array.elements.iter().cloned());
        }
        for frame in &self.vba.suspended_frames {
            pending.extend(frame.object_variables.values().cloned());
            for array in frame.object_arrays.values() {
                pending.extend(array.elements.iter().cloned());
            }
        }
        for value in &self.vba.with_stack {
            match value {
                WithValue::Collection(id) => pending.push(ObjectRef::Collection(*id)),
                WithValue::Dictionary(id) => pending.push(ObjectRef::Dictionary(*id)),
                WithValue::Class(id, _) => pending.push(ObjectRef::Class(*id)),
                _ => {}
            }
        }
        pending.extend(
            self.vba
                .collection_iteration_roots
                .iter()
                .copied()
                .map(ObjectRef::Collection),
        );
        pending.extend(
            self.vba
                .current_class_instances
                .iter()
                .copied()
                .map(ObjectRef::Class),
        );

        let mut reachable_collections = HashSet::new();
        let mut reachable_dictionaries = HashSet::new();
        let mut reachable_classes = HashSet::new();
        while let Some(reference) = pending.pop() {
            match reference {
                ObjectRef::Collection(id) => {
                    if !reachable_collections.insert(id) {
                        continue;
                    }
                    if let Some(collection) = self.vba.collections.get(&id) {
                        for entry in &collection.items {
                            if let CollectionValue::Object(reference) = &entry.value {
                                pending.push(reference.clone());
                            }
                        }
                    }
                }
                ObjectRef::Class(id) => {
                    if !reachable_classes.insert(id) {
                        continue;
                    }
                    if let Some(instance) = self.vba.class_instances.get(&id) {
                        pending.extend(instance.object_fields.values().cloned());
                    }
                }
                ObjectRef::Dictionary(id) => {
                    if !reachable_dictionaries.insert(id) {
                        continue;
                    }
                    if let Some(dictionary) = self.vba.dictionaries.get(&id) {
                        for entry in &dictionary.entries {
                            if let CollectionValue::Object(reference) = &entry.value {
                                pending.push(reference.clone());
                            }
                        }
                    }
                }
                ObjectRef::Range(_)
                | ObjectRef::Worksheet(_)
                | ObjectRef::Workbook
                | ObjectRef::HostWorkbook(_)
                | ObjectRef::Table(_)
                | ObjectRef::Rule(_)
                | ObjectRef::AutoFilter(_)
                | ObjectRef::Sort(_)
                | ObjectRef::Nothing => {}
            }
        }
        self.vba
            .collections
            .retain(|id, _| reachable_collections.contains(id));
        self.vba
            .dictionaries
            .retain(|id, _| reachable_dictionaries.contains(id));
        let unreachable: Vec<u64> = self
            .vba
            .class_instances
            .keys()
            .copied()
            .filter(|id| {
                !reachable_classes.contains(id) && !self.vba.terminating_classes.contains(id)
            })
            .collect();
        if !unreachable.is_empty() {
            self.vba.gc_running = true;
            for id in unreachable {
                self.vba.terminating_classes.insert(id);
                let has_terminate = self
                    .vba
                    .class_instances
                    .get(&id)
                    .and_then(|instance| self.vba.class_defs.get(&instance.class_name))
                    .is_some_and(|definition| definition.methods.contains_key("class_terminate"));
                if has_terminate && let Err(error) = self.call_class_sub(id, "class_terminate", &[])
                {
                    self.vba.deferred_gc_error.get_or_insert(error);
                }
            }
            self.vba.gc_running = false;
            self.reclaim_unreachable_collections();
            return;
        }
        self.vba
            .class_instances
            .retain(|id, _| reachable_classes.contains(id));
        self.vba
            .terminating_classes
            .retain(|id| self.vba.class_instances.contains_key(id));
    }

    #[doc(hidden)]
    pub fn run_collection_for_each(
        &mut self,
        var: &str,
        id: u64,
        body: &[SpannedStmt],
    ) -> Result<(), String> {
        let values: Vec<CollectionValue> = self
            .vba
            .collections
            .get(&id)
            .ok_or_else(|| OBJECT_NOT_SET.to_string())?
            .items
            .iter()
            .map(|entry| entry.value.clone())
            .collect();
        self.vba.collection_iteration_roots.push(id);

        let mut result = Ok(());
        'items: for value in values {
            if let Err(error) = self.check_deadline() {
                result = Err(error);
                break;
            }
            self.vba.object_variables.remove(var);
            match value {
                CollectionValue::Scalar(value) => {
                    if let Err(error) = self.check_variant_budget(&value) {
                        result = Err(error);
                        break;
                    }
                    self.variables.insert(var.to_string(), value);
                }
                CollectionValue::Object(reference) => {
                    self.variables.remove(var);
                    self.vba.object_variables.insert(var.to_string(), reference);
                }
            }
            for statement in body {
                if let Err(error) = self.exec_stmt(statement) {
                    result = Err(error);
                    break 'items;
                }
                if matches!(self.exit_flag, Some(ExitKind::For)) {
                    self.exit_flag = None;
                    break 'items;
                }
                if self.exit_flag.is_some() {
                    break 'items;
                }
            }
        }

        self.vba.collection_iteration_roots.pop();
        self.reclaim_unreachable_collections();
        result
    }

    /// Iterate over a Dictionary's start-of-iteration value snapshot. The
    /// snapshot keeps additions/removals in the body from changing the set
    /// of values being visited, while object-valued items retain identity.
    #[doc(hidden)]
    pub fn run_dictionary_for_each(
        &mut self,
        var: &str,
        values: Vec<CollectionValue>,
        body: &[SpannedStmt],
    ) -> Result<(), String> {
        for value in values {
            self.vba.object_variables.remove(var);
            match value {
                CollectionValue::Scalar(value) => {
                    self.check_variant_budget(&value)?;
                    self.variables.insert(var.to_string(), value);
                }
                CollectionValue::Object(reference) => {
                    self.variables.remove(var);
                    self.vba.object_variables.insert(var.to_string(), reference);
                }
            }
            for statement in body {
                self.exec_stmt(statement)?;
                if matches!(self.exit_flag, Some(ExitKind::For)) {
                    self.exit_flag = None;
                    return Ok(());
                }
                if self.exit_flag.is_some() {
                    return Ok(());
                }
            }
        }
        self.reclaim_unreachable_collections();
        Ok(())
    }
}
