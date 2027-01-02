//! Object variables, class fields and module variables.

use super::*;

impl<X: Backend> Engine<X> {
    /// Rejects a member access through an object variable that holds no live
    /// reference (`Dim r As Range` with no `Set`, or an explicit `Set r =
    /// Nothing`) with real VBA's own error-91 wording.
    ///
    /// Deliberately checks only for a registered `ObjectRef::Nothing`, never
    /// for *absence* from `object_variables`: a name that isn't an object
    /// variable at all is an ordinary scalar/UDT name, and `p.field = 1` on
    /// one of those must keep its pre-existing behavior (auto-create the
    /// record), not start erroring. That is the whole difference between
    /// "declared object variable, unset" and "not an object variable".
    #[doc(hidden)]
    pub fn require_live_object(&self, var: &str) -> Result<(), String> {
        if matches!(self.object_variable_ref(var), Some(ObjectRef::Nothing)) {
            return Err(OBJECT_NOT_SET.to_string());
        }
        Ok(())
    }

    #[doc(hidden)]
    pub fn collection_id(&self, var: &str) -> Result<u64, String> {
        self.require_live_object(var)?;
        match self.object_variable_ref(var).as_ref() {
            Some(ObjectRef::Collection(id)) => Ok(*id),
            Some(_) => Err(format!("'{}' is not a Collection object variable", var)),
            None => Err(format!("'{}' is Nothing — Set was never called", var)),
        }
    }

    #[doc(hidden)]
    pub fn object_target_ref(&self, target: &ObjectTarget) -> Result<Option<ObjectRef>, String> {
        match target {
            ObjectTarget::Variable(var) => {
                if var == "activesheet" {
                    return Ok(Some(X::active_sheet_ref(self)));
                }
                if var == "thisworkbook" {
                    return Ok(Some(ObjectRef::Workbook));
                }
                if var == "activeworkbook" {
                    return Ok(Some(X::active_workbook_ref(self)));
                }
                let value = self.resolve_object_name(var)?;
                if value == ObjectRef::Nothing {
                    return Err(OBJECT_NOT_SET.to_string());
                }
                Ok(Some(value))
            }
            ObjectTarget::CurrentWith => Ok(match self.current_with()? {
                WithValue::Range(value) => Some(ObjectRef::Range(value)),
                WithValue::Collection(id) => Some(ObjectRef::Collection(id)),
                WithValue::Dictionary(id) => Some(ObjectRef::Dictionary(id)),
                WithValue::Class(id, _) => Some(ObjectRef::Class(id)),
                WithValue::Sheet(value) => Some(ObjectRef::Worksheet(value)),
                WithValue::Object(reference) => Some(reference),
                WithValue::Record(_) | WithValue::Format(..) | WithValue::Unmodeled => None,
            }),
        }
    }

    #[doc(hidden)]
    pub fn collection_target_range_ref(
        &self,
        target: &CollectionTarget,
    ) -> Result<Option<RangeRef>, String> {
        Ok(match target {
            CollectionTarget::Variable(name) => match self.resolve_object_name(name)? {
                ObjectRef::Range(value) => Some(value),
                _ => None,
            },
            CollectionTarget::CurrentWith => match self.current_with()? {
                WithValue::Range(value) => Some(value),
                _ => None,
            },
        })
    }

    #[doc(hidden)]
    pub fn relative_cell_ref(
        &mut self,
        base: &RangeRef,
        row: &Expr,
        col: &Expr,
    ) -> Result<RangeRef, String> {
        let row = to_cell_index(self.eval_expr(row)?, "row")?;
        let col = to_cell_index(self.eval_expr(col)?, "col")?;
        let anchor = base
            .areas
            .first()
            .ok_or_else(|| "Range has no areas".to_string())?;
        let absolute_row = anchor
            .start_row
            .checked_add(row - 1)
            .ok_or_else(|| "Range.Cells row is out of bounds".to_string())?;
        let absolute_col = anchor
            .start_col
            .checked_add(col - 1)
            .ok_or_else(|| "Range.Cells column is out of bounds".to_string())?;
        Ok(RangeRef::single(
            base.sheet.clone(),
            Rect {
                start_row: absolute_row,
                start_col: absolute_col,
                end_row: absolute_row,
                end_col: absolute_col,
            },
        ))
    }

    #[doc(hidden)]
    pub fn relative_address_ref(&self, base: &RangeRef, addr: &str) -> Result<RangeRef, String> {
        let ((start_row, start_col), (end_row, end_col)) = parse_range_addr(addr)
            .ok_or_else(|| format!("Range.Range: invalid relative address '{}'", addr))?;
        let anchor = base
            .areas
            .first()
            .ok_or_else(|| "Range has no areas".to_string())?;
        let translate = |origin: u32, offset: u32, axis: &str| {
            origin
                .checked_add(offset - 1)
                .ok_or_else(|| format!("Range.Range {} is out of bounds", axis))
        };
        Ok(RangeRef::single(
            base.sheet.clone(),
            Rect {
                start_row: translate(anchor.start_row, start_row, "row")?,
                start_col: translate(anchor.start_col, start_col, "column")?,
                end_row: translate(anchor.start_row, end_row, "row")?,
                end_col: translate(anchor.start_col, end_col, "column")?,
            },
        ))
    }

    #[doc(hidden)]
    pub fn range_default_item(
        &mut self,
        base: &RangeRef,
        args: &[Expr],
    ) -> Result<RangeRef, String> {
        match args {
            [row, col] => self.relative_cell_ref(base, row, col),
            [index] => {
                let one_based = to_cell_index(self.eval_expr(index)?, "Range.Item index")?;
                let area = base
                    .areas
                    .first()
                    .ok_or_else(|| "Range has no areas".to_string())?;
                let width = area.end_col - area.start_col + 1;
                let height = area.end_row - area.start_row + 1;
                if one_based > width.saturating_mul(height) {
                    return Err("Range.Item index is out of bounds".to_string());
                }
                let zero_based = one_based - 1;
                let row = Expr::Integer((zero_based / width + 1) as i64);
                let col = Expr::Integer((zero_based % width + 1) as i64);
                self.relative_cell_ref(base, &row, &col)
            }
            _ => Err(format!(
                "Range default member expects one or two arguments, got {}",
                args.len()
            )),
        }
    }

    #[doc(hidden)]
    pub fn current_class_instance_id(&self) -> Option<u64> {
        self.vba.current_class_instances.last().copied()
    }

    #[doc(hidden)]
    pub fn class_field(&self, id: u64, name: &str) -> Option<Variant> {
        self.vba
            .class_instances
            .get(&id)
            .and_then(|instance| instance.fields.get(name))
            .cloned()
    }

    #[doc(hidden)]
    pub fn class_declares_field(&self, id: u64, name: &str) -> bool {
        self.vba
            .class_instances
            .get(&id)
            .and_then(|instance| self.vba.class_defs.get(&instance.class_name))
            .is_some_and(|definition| definition.fields.contains_key(name))
    }

    #[doc(hidden)]
    pub fn class_field_def(&self, id: u64, name: &str) -> Option<&ClassFieldDef> {
        self.vba
            .class_instances
            .get(&id)
            .and_then(|instance| self.vba.class_defs.get(&instance.class_name))
            .and_then(|definition| definition.fields.get(name))
    }

    #[doc(hidden)]
    pub fn is_object_type_name(&self, type_name: Option<&str>) -> bool {
        type_name.is_some_and(|name| {
            matches!(
                name,
                "object"
                    | "range"
                    | "worksheet"
                    | "workbook"
                    | "collection"
                    | "dictionary"
                    | "scripting.dictionary"
            ) || self.vba.class_defs.contains_key(name)
                || self.is_host_type(name)
        })
    }

    #[doc(hidden)]
    pub fn object_ref_matches_type(&self, value: &ObjectRef, type_name: &str) -> bool {
        match (type_name, value) {
            (_, ObjectRef::Nothing) | ("object", _) => true,
            ("range", ObjectRef::Range(_))
            | ("worksheet", ObjectRef::Worksheet(_))
            | ("workbook", ObjectRef::Workbook | ObjectRef::HostWorkbook(_))
            | ("listobject", ObjectRef::Table(TableRef::ListObject { .. }))
            | ("listrow", ObjectRef::Table(TableRef::ListRow { .. }))
            | ("listcolumn", ObjectRef::Table(TableRef::ListColumn { .. }))
            | ("validation", ObjectRef::Rule(RuleRef::Validation(_)))
            | ("formatconditions", ObjectRef::Rule(RuleRef::FormatConditions(_)))
            | ("formatcondition", ObjectRef::Rule(RuleRef::FormatCondition { .. }))
            | (
                "sort",
                ObjectRef::Sort(SortRef {
                    kind: SortKind::Sort,
                    ..
                }),
            )
            | (
                "sortfields",
                ObjectRef::Sort(SortRef {
                    kind: SortKind::SortFields,
                    ..
                }),
            )
            | (
                "sortfield",
                ObjectRef::Sort(SortRef {
                    kind: SortKind::SortField(_),
                    ..
                }),
            )
            | ("collection", ObjectRef::Collection(_))
            | ("scripting.dictionary", ObjectRef::Dictionary(_))
            | ("dictionary", ObjectRef::Dictionary(_)) => true,
            (expected, reference @ ObjectRef::Class(_))
                if let Some(id) = host_object::host_id(reference) =>
            {
                let expected = expected.rsplit('.').next().unwrap_or(expected);
                self.host_type_name(id).eq_ignore_ascii_case(expected)
            }
            (expected, ObjectRef::Class(id)) => {
                self.vba.class_instances.get(id).is_some_and(|instance| {
                    instance.class_name == expected
                        || self
                            .vba
                            .class_defs
                            .get(&instance.class_name)
                            .is_some_and(|definition| {
                                definition.implements.iter().any(|name| name == expected)
                            })
                })
            }
            _ => false,
        }
    }

    #[doc(hidden)]
    pub fn private_access_allowed(&self, id: u64) -> bool {
        let Some(caller) = self.current_class_instance_id() else {
            return false;
        };
        let caller_name = self.vba.class_instances.get(&caller).map(|v| &v.class_name);
        let target_name = self.vba.class_instances.get(&id).map(|v| &v.class_name);
        caller_name.is_some() && caller_name == target_name
    }

    #[doc(hidden)]
    pub fn enforce_access(
        &self,
        id: u64,
        member: &str,
        access: AccessModifier,
    ) -> Result<(), String> {
        if access == AccessModifier::Private && !self.private_access_allowed(id) {
            return Err(format!("Class member '{}' is Private", member));
        }
        Ok(())
    }

    #[doc(hidden)]
    pub fn set_class_field(&mut self, id: u64, name: &str, value: Variant) -> Result<(), String> {
        self.check_variant_budget(&value)?;
        let field = self
            .class_field_def(id, name)
            .cloned()
            .ok_or_else(|| format!("Class member '{}' not found", name))?;
        self.enforce_access(id, name, field.access)?;
        if self.is_object_type_name(field.type_name.as_deref()) {
            return Err(format!("Object field '{}' requires Set", name));
        }
        if !self.class_declares_field(id, name) {
            return Err(format!("Class member '{}' not found", name));
        }
        self.vba
            .class_instances
            .get_mut(&id)
            .ok_or_else(|| OBJECT_NOT_SET.to_string())?
            .fields
            .insert(name.to_string(), value);
        Ok(())
    }

    #[doc(hidden)]
    pub fn class_object_field(&self, id: u64, name: &str) -> Option<ObjectRef> {
        self.vba
            .class_instances
            .get(&id)
            .and_then(|instance| instance.object_fields.get(name))
            .cloned()
    }

    #[doc(hidden)]
    pub fn set_class_object_field(
        &mut self,
        id: u64,
        name: &str,
        value: ObjectRef,
    ) -> Result<(), String> {
        let field = self
            .class_field_def(id, name)
            .cloned()
            .ok_or_else(|| format!("Class member '{}' not found", name))?;
        self.enforce_access(id, name, field.access)?;
        if !self.is_object_type_name(field.type_name.as_deref()) {
            return Err(format!(
                "Scalar field '{}' cannot be assigned with Set",
                name
            ));
        }
        if let Some(type_name) = field.type_name.as_deref()
            && !self.object_ref_matches_type(&value, type_name)
        {
            return Err(format!("Object field '{}' requires '{}'", name, type_name));
        }
        self.vba
            .class_instances
            .get_mut(&id)
            .ok_or_else(|| OBJECT_NOT_SET.to_string())?
            .object_fields
            .insert(name.to_string(), value);
        Ok(())
    }

    /// `t = t & a & b` on a local or module-level text `t`: appends to the text it already
    /// holds, so a string built in a loop is not copied on every pass.
    /// Returns `false`, having evaluated nothing, for any other statement.
    #[doc(hidden)]
    pub fn append_to_variable(&mut self, var: &str, value: &Expr) -> Result<bool, String> {
        let mut first = value;
        let mut parts = 0;
        while let Expr::BinOp {
            op: VbaBinOp::Concat,
            lhs,
            ..
        } = first
        {
            first = lhs;
            parts += 1;
        }
        if parts == 0 || !matches!(first, Expr::Var(name) if name == var) {
            return Ok(false);
        }
        // The name resolves as it does for any assignment: a local first.
        // Inside a class instance the general path sorts out fields.
        let module_key = if self.variables.contains_key(var) {
            None
        } else if self.current_class_instance_id().is_none() {
            self.module_variable_key(var)
        } else {
            return Ok(false);
        };
        let slot = match &module_key {
            Some(key) => self.vba.module_variables.get(key),
            None => self.variables.get(var),
        };
        let Some(Variant::Str(text)) = slot else {
            return Ok(false);
        };
        if self.is_module_constant(var) {
            return Ok(false);
        }
        // Holding this clone makes any change to the variable while the
        // parts are evaluated move its text elsewhere.
        let before = text.clone();
        let mut tail = String::new();
        self.eval_concat_tail(value, parts, &mut tail)?;
        self.check_string_len(before.len().saturating_add(tail.len()))?;
        let slot = match &module_key {
            Some(key) => self.vba.module_variables.get_mut(key),
            None => self.variables.get_mut(var),
        };
        match slot {
            Some(Variant::Str(current))
                if current.as_ptr() == before.as_ptr() && current.len() == before.len() =>
            {
                drop(before);
                current.push_str(&tail);
            }
            // A short text, or one a called procedure changed: `&` uses the
            // value read first.
            _ => {
                let mut joined = before;
                joined.push_str(&tail);
                self.assign_scalar_variable(var, Variant::Str(joined))?;
            }
        }
        Ok(true)
    }

    /// Writes the last `parts` operands of a `&` chain to `tail`, left to right.
    fn eval_concat_tail(
        &mut self,
        expr: &Expr,
        parts: usize,
        tail: &mut String,
    ) -> Result<(), String> {
        let Expr::BinOp { lhs, rhs, .. } = expr else {
            return Ok(());
        };
        if parts > 1 {
            self.eval_concat_tail(lhs, parts - 1, tail)?;
        }
        match self.eval_expr(rhs)? {
            Variant::Null => {}
            part => {
                use std::fmt::Write;
                write!(tail, "{part}").expect("writing to a String");
            }
        }
        self.check_string_len(tail.len())
    }

    #[doc(hidden)]
    pub fn assign_scalar_variable(&mut self, name: &str, value: Variant) -> Result<(), String> {
        self.check_variant_budget(&value)?;
        if self.is_module_constant(name) {
            return Err(format!(
                "Cannot assign to constant '{}': constant is read-only",
                name
            ));
        }
        let mut value = value;
        if !self.vba.typed_locals.is_empty()
            && let Some(ty) = self.vba.typed_locals.get(name)
        {
            let ty = *ty;
            value = coerce_to_scalar_type(value, ty, self.vba.formula_locale)?;
            if self.vba.excel_compat {
                value = compat_scalar(value, ty)?;
            }
        }
        // Reassigning a local is the common case: reuse its key.
        if let Some(slot) = self.variables.get_mut(name) {
            *slot = value;
            return Ok(());
        }
        if let Some(key) = self.module_variable_key(name) {
            if let Some(ty) = self.vba.module_variable_types.get(&key) {
                value = coerce_to_scalar_type(value, *ty, self.vba.formula_locale)?;
            }
            self.vba.module_variables.insert(key, value);
            return Ok(());
        }
        if let Some(id) = self.current_class_instance_id()
            && self.class_declares_field(id, name)
        {
            return self.set_class_field(id, name, value);
        }
        self.variables.insert(name.to_string(), value);
        Ok(())
    }

    #[doc(hidden)]
    pub fn is_module_constant(&self, name: &str) -> bool {
        if self.vba.module_constants.is_empty() {
            return false;
        }
        let key = name.to_lowercase();
        self.vba.module_constants.keys().any(|(scope, constant)| {
            constant == &key
                && (scope.is_none() || scope.as_deref() == self.vba.current_module_scope.as_deref())
        })
    }

    #[doc(hidden)]
    pub fn module_variable_key(&self, name: &str) -> Option<(Option<String>, String)> {
        if self.vba.module_variables.is_empty() {
            return None;
        }
        let name = name.to_lowercase();
        let scoped = (
            self.vba
                .current_module_scope
                .as_deref()
                .map(str::to_lowercase),
            name.clone(),
        );
        if self.vba.module_variables.contains_key(&scoped) {
            return Some(scoped);
        }
        let global = (None, name.clone());
        if self.vba.module_variables.contains_key(&global) {
            return Some(global);
        }
        let public = (
            self.vba.public_module_variable_scopes.get(&name)?.clone(),
            name,
        );
        self.vba
            .module_variables
            .contains_key(&public)
            .then_some(public)
    }

    #[doc(hidden)]
    pub fn module_object_key(&self, name: &str) -> Option<(Option<String>, String)> {
        if self.vba.module_object_variables.is_empty() {
            return None;
        }
        let name = name.to_lowercase();
        let scoped = (
            self.vba
                .current_module_scope
                .as_deref()
                .map(str::to_lowercase),
            name.clone(),
        );
        if self.vba.module_object_variables.contains_key(&scoped) {
            return Some(scoped);
        }
        let global = (None, name.clone());
        if self.vba.module_object_variables.contains_key(&global) {
            return Some(global);
        }
        let public = (
            self.vba.public_module_variable_scopes.get(&name)?.clone(),
            name,
        );
        self.vba
            .module_object_variables
            .contains_key(&public)
            .then_some(public)
    }

    #[doc(hidden)]
    pub fn default_module_variable(type_name: Option<&str>) -> Variant {
        match type_name.unwrap_or("variant").to_lowercase().as_str() {
            "byte" | "integer" | "long" | "longlong" => Variant::Integer(0),
            "currency" => Variant::Currency(0),
            "single" | "double" | "decimal" => Variant::Float(0.0),
            "date" => Variant::Date(0),
            "boolean" => Variant::Boolean(false),
            "string" => Variant::Str(String::new().into()),
            _ => Variant::Empty,
        }
    }

    #[doc(hidden)]
    pub fn load_module_variables(&mut self, program: &Program) -> Result<(), String> {
        // Module-level variables are loaded before the normal procedure cache
        // is built. Register this module's UDTs first so a `Public p As
        // Point` variable is initialized as a record rather than Empty.
        for td in &program.type_defs {
            self.vba
                .type_defs
                .entry(td.name.clone())
                .or_insert_with(|| td.fields.clone());
            if let Some(module_name) = program.module_name.as_deref() {
                self.vba
                    .type_defs
                    .entry(format!("{}.{}", module_name.to_lowercase(), td.name))
                    .or_insert_with(|| td.fields.clone());
            }
        }
        let scope = program.module_name.as_ref().map(|name| name.to_lowercase());
        for variable in &program.module_variables {
            let key = (scope.clone(), variable.name.clone());
            if variable.access == AccessModifier::Public {
                self.vba
                    .public_module_variable_scopes
                    .entry(variable.name.to_lowercase())
                    .or_insert_with(|| scope.clone());
            }
            if self.vba.module_variables.contains_key(&key) {
                continue;
            }
            if !variable.is_array && self.is_object_type_name(variable.type_name.as_deref()) {
                if let Some(type_name) = variable.type_name.as_deref() {
                    self.vba
                        .module_object_types
                        .insert(key.clone(), type_name.to_string());
                }
                self.vba
                    .module_object_variables
                    .entry(key)
                    .or_insert(ObjectRef::Nothing);
                continue;
            }
            let value = if !variable.is_array {
                if let Some(fields) = variable
                    .type_name
                    .as_deref()
                    .and_then(|type_name| self.resolve_type_fields(type_name))
                {
                    make_record_default(
                        &fields,
                        &self.vba.type_defs,
                        program.module_name.as_deref(),
                    )
                } else {
                    Self::default_module_variable(variable.type_name.as_deref())
                }
            } else if variable.array_dims.is_empty() {
                Variant::VbaArray(Box::new(VbaArray {
                    bounds: vec![],
                    elements: vec![],
                }))
            } else {
                let bounds = self.eval_array_bounds(&variable.array_dims)?;
                let mut array = VbaArray::new_zeroed(bounds)?;
                if let Some(fields) = variable
                    .type_name
                    .as_deref()
                    .and_then(|type_name| self.resolve_type_fields(type_name))
                {
                    let default = make_record_default(
                        &fields,
                        &self.vba.type_defs,
                        program.module_name.as_deref(),
                    );
                    array.elements.fill(default);
                }
                Variant::VbaArray(Box::new(array))
            };
            self.check_variant_budget(&value)?;
            if !variable.is_array
                && let Some(ty) = variable.type_name.as_deref().and_then(scalar_type)
            {
                self.vba.module_variable_types.insert(key.clone(), ty);
            }
            self.vba.module_variables.insert(key, value);
        }
        Ok(())
    }

    #[doc(hidden)]
    pub fn load_module_constants(&mut self, program: &Program) -> Result<(), String> {
        let scope = program.module_name.as_ref().map(|name| name.to_lowercase());
        for constant in &program.module_constants {
            let value = self.eval_expr(&constant.value)?;
            let value = coerce_declared_argument(
                value,
                constant.type_name.as_deref(),
                self.vba.formula_locale,
            )?;
            self.check_variant_budget(&value)?;
            self.vba
                .module_constants
                .insert((scope.clone(), constant.name.clone()), value);
        }
        Ok(())
    }

    #[doc(hidden)]
    pub fn call_class_sub(
        &mut self,
        id: u64,
        method: &str,
        args: &[Variant],
    ) -> Result<(), String> {
        let instance = self
            .vba
            .class_instances
            .get(&id)
            .ok_or_else(|| OBJECT_NOT_SET.to_string())?;
        let definition = self
            .vba
            .class_defs
            .get(&instance.class_name)
            .ok_or_else(|| format!("Class '{}' is not registered", instance.class_name))?;
        let sub = definition
            .methods
            .get(method)
            .cloned()
            .ok_or_else(|| format!("Class method '{}' not found", method))?;
        if !matches!(method, "class_initialize" | "class_terminate") {
            self.enforce_access(id, method, sub.access)?;
        }
        if args.len() != sub.params.len() {
            return Err(format!(
                "'{}' expects {} argument(s), got {}",
                method,
                sub.params.len(),
                args.len()
            ));
        }
        self.vba.current_class_instances.push(id);
        let result = self.call_sub_def(&sub, args);
        self.vba.current_class_instances.pop();
        result
    }

    /// The value bound to an omitted `Optional` parameter: its declared
    /// default when it has one, otherwise the declared type's zero value
    /// (`Nothing` for an object type, Empty for Variant) as in real VBA.
    #[doc(hidden)]
    pub fn omitted_optional_arg(
        &mut self,
        default: Option<&Expr>,
        type_name: Option<&str>,
    ) -> Result<RuntimeArg, String> {
        match default {
            Some(default) => self.eval_runtime_arg(default, type_name),
            None if self.is_object_type_name(type_name) => {
                Ok(RuntimeArg::Object(ObjectRef::Nothing))
            }
            None => Ok(RuntimeArg::Scalar(Self::default_module_variable(type_name))),
        }
    }

    #[doc(hidden)]
    pub fn eval_runtime_arg(
        &mut self,
        expr: &Expr,
        type_name: Option<&str>,
    ) -> Result<RuntimeArg, String> {
        if self.is_object_type_name(type_name) {
            let reference =
                match expr {
                    Expr::Var(name) => self.resolve_object_name(name)?,
                    Expr::CollectionItem { target, index } => {
                        if let Some(id) = self.collection_target_class_id(target)? {
                            let static_type = self.collection_target_static_type(target);
                            return self
                                .call_property_get_object(
                                    id,
                                    "item",
                                    std::slice::from_ref(index.as_ref()),
                                    static_type.as_deref(),
                                )
                                .map(RuntimeArg::Object);
                        }
                        let id = self.collection_target_id(target)?;
                        let index = self.eval_expr(index)?;
                        self.collection_object_value(id, &index)?
                    }
                    Expr::FuncCall { name, args } if self.vba.object_arrays.contains_key(name) => {
                        self.object_array_item(name, args)?
                    }
                    Expr::FuncCall { name, args }
                        if self.vba.user_funcs.get(name).is_some_and(|f| {
                            self.is_object_type_name(f.return_type.as_deref())
                        }) =>
                    {
                        let function = self.vba.user_funcs[name].clone();
                        self.call_func_object_expr(&function, args)?
                    }
                    // `Range("A1")`, `Cells(1, 2)`, `ws.Range("A1:B2")` and the like.
                    _ => X::expr_to_object(self, expr).map_err(|_| {
                        "Object parameter requires an object variable or object item".to_string()
                    })?,
                };
            if let Some(type_name) = type_name
                && !self.object_ref_matches_type(&reference, type_name)
            {
                return Err(format!("Object argument requires '{}'", type_name));
            }
            Ok(RuntimeArg::Object(reference))
        } else {
            let value = self.eval_expr(expr)?;
            self.check_variant_budget(&value)?;
            Ok(RuntimeArg::Scalar(value))
        }
    }

    #[doc(hidden)]
    pub fn bind_runtime_args(
        &mut self,
        names: &[String],
        types: &[Option<String>],
        values: Vec<RuntimeArg>,
    ) {
        for (index, (name, value)) in names.iter().zip(values).enumerate() {
            match value {
                RuntimeArg::Scalar(value) => {
                    self.register_scalar_type(
                        name,
                        types.get(index).and_then(|t| t.as_deref()),
                        &value,
                    );
                    self.variables.insert(name.clone(), value);
                }
                RuntimeArg::Object(value) => {
                    self.vba.object_variables.insert(name.clone(), value);
                    if let Some(type_name) = types.get(index).and_then(Clone::clone) {
                        self.vba
                            .object_variable_types
                            .insert(name.clone(), type_name);
                    }
                }
            }
        }
    }

    /// Records the declared type of a parameter or return variable, so later
    /// assignments to it are converted. Array values keep their own type.
    #[doc(hidden)]
    pub fn register_scalar_type(&mut self, name: &str, type_name: Option<&str>, value: &Variant) {
        if !matches!(value, Variant::Array(_) | Variant::VbaArray(_))
            && let Some(ty) = type_name.and_then(scalar_type)
        {
            self.vba.typed_locals.insert(name.to_string(), ty);
        }
    }

    #[doc(hidden)]
    pub fn resolve_object_name(&self, name: &str) -> Result<ObjectRef, String> {
        if name == "me"
            && let Some(id) = self.current_class_instance_id()
        {
            return Ok(ObjectRef::Class(id));
        }
        if let Some(value) = self.vba.object_variables.get(name) {
            return Ok(value.clone());
        }
        if let Some(key) = self.module_object_key(name)
            && let Some(value) = self.vba.module_object_variables.get(&key)
        {
            return Ok(value.clone());
        }
        if let Some(id) = self.current_class_instance_id()
            && let Some(value) = self.class_object_field(id, name)
        {
            return Ok(value);
        }
        if let Some(reference) = X::selection_object(self, name) {
            return Ok(reference);
        }
        if let Some(key) = X::sheet_key_for_code_name(self, name) {
            return Ok(ObjectRef::Worksheet(key));
        }
        if let Some(reference) = self.host_global(name) {
            return Ok(reference);
        }
        // Same as `Set ws = ActiveSheet` / `Set wb = ThisWorkbook`, so the
        // built-in objects can be passed as arguments too.
        match name {
            "activesheet" => Ok(X::active_sheet_ref(self)),
            "thisworkbook" | "activeworkbook" => Ok(ObjectRef::Workbook),
            _ => Err(format!("Object variable '{}' is not set", name)),
        }
    }

    /// `TypeName` of an object-valued argument (`TypeName(ws)` is
    /// "Worksheet", not the type of its default value), or `None` for a
    /// scalar expression.
    #[doc(hidden)]
    pub fn object_type_name(&mut self, arg: &Expr) -> Result<Option<String>, String> {
        let reference = match arg {
            Expr::Var(name) => match self.object_variable_ref(name) {
                Some(reference) => reference,
                None => {
                    if self.variables.contains_key(name.as_str()) {
                        return Ok(None);
                    }
                    match name.as_str() {
                        "activesheet" => X::active_sheet_ref(self),
                        "thisworkbook" => ObjectRef::Workbook,
                        "activeworkbook" => X::active_workbook_ref(self),
                        "activecell" | "selection" => {
                            return Ok(Some("Range".to_string()));
                        }
                        _ => return Ok(None),
                    }
                }
            },
            // `Range("A1")` and `Range("A1").Value` share one AST node, so
            // a bare range literal keeps reporting its value's type.
            Expr::ObjectRead { member, args, .. } if member.is_empty() && args.is_empty() => {
                X::expr_to_object(self, arg)?
            }
            // `TypeName(r.Offset(1))`
            Expr::ObjectMethodCall {
                target: ObjectTarget::Variable(var),
                method,
                ..
            } if NAV_MEMBERS.contains(&method.as_str())
                && matches!(
                    self.object_variable_ref(var),
                    Some(ObjectRef::Range(_) | ObjectRef::Worksheet(_))
                ) =>
            {
                let name = if matches!(method.as_str(), "worksheet" | "parent") {
                    "Worksheet"
                } else {
                    "Range"
                };
                return Ok(Some(name.to_string()));
            }
            // `TypeName(holder.App)`, an object-valued class property
            Expr::RecordGet { var, field }
                if let Some(ObjectRef::Class(id)) = self.object_variable_ref(var)
                    && host_object::host_id(&ObjectRef::Class(id)).is_none()
                    && self
                        .class_property_for(id, field, PropertyKind::Get, None)
                        .is_ok_and(|(property, _)| {
                            self.is_object_type_name(property.return_type.as_deref())
                        }) =>
            {
                self.call_property_get_object(id, field, &[], None)?
            }
            _ if self.is_host_expr(arg) => match self.host_eval(arg)? {
                CollectionValue::Object(reference) => reference,
                CollectionValue::Scalar(_) => return Ok(None),
            },
            _ => return Ok(None),
        };
        Ok(Some(match reference {
            ObjectRef::Range(_) => "Range".to_string(),
            ObjectRef::Worksheet(_) => "Worksheet".to_string(),
            ObjectRef::Workbook | ObjectRef::HostWorkbook(_) => "Workbook".to_string(),
            ObjectRef::Table(table) => table_type_name(&table).to_string(),
            ObjectRef::Rule(rule) => rule_type_name(&rule).to_string(),
            ObjectRef::Sort(sort) => sort_type_name(&sort).to_string(),
            ObjectRef::Collection(_) => "Collection".to_string(),
            ObjectRef::Dictionary(_) => "Dictionary".to_string(),
            ObjectRef::Nothing => "Nothing".to_string(),
            reference @ ObjectRef::Class(_) if let Some(id) = host_object::host_id(&reference) => {
                self.host_type_name(id)
            }
            ObjectRef::Class(id) => self
                .vba
                .class_instances
                .get(&id)
                .map(|instance| {
                    self.vba
                        .class_display_names
                        .get(&instance.class_name)
                        .cloned()
                        .unwrap_or_else(|| instance.class_name.clone())
                })
                .unwrap_or_else(|| "Object".to_string()),
            #[allow(unreachable_patterns)]
            _ => "Object".to_string(),
        }))
    }

    #[doc(hidden)]
    pub fn object_variable_ref(&self, name: &str) -> Option<ObjectRef> {
        self.vba
            .object_variables
            .get(name)
            .cloned()
            .or_else(|| {
                self.module_object_key(name)
                    .and_then(|key| self.vba.module_object_variables.get(&key).cloned())
            })
            .or_else(|| {
                // A declared variable of the same name shadows a code name.
                if self.variables.contains_key(name) {
                    return None;
                }
                X::selection_object(self, name)
                    .or_else(|| X::sheet_key_for_code_name(self, name).map(ObjectRef::Worksheet))
                    .or_else(|| self.host_global(name))
            })
    }

    #[doc(hidden)]
    pub fn object_target_static_type(&self, target: &ObjectTarget) -> Option<String> {
        match target {
            ObjectTarget::Variable(name) => self
                .vba
                .object_variable_types
                .get(name)
                .cloned()
                .or_else(|| {
                    self.module_object_key(name)
                        .and_then(|key| self.vba.module_object_types.get(&key).cloned())
                })
                .or_else(|| {
                    self.current_class_instance_id()
                        .and_then(|id| self.class_field_def(id, name))
                        .and_then(|field| field.type_name.clone())
                }),
            ObjectTarget::CurrentWith => match self.vba.with_stack.last() {
                Some(WithValue::Class(_, static_type)) => static_type.clone(),
                _ => None,
            },
        }
    }

    #[doc(hidden)]
    pub fn interface_view(&self, id: u64, static_type: Option<&str>) -> Option<String> {
        let static_type = static_type?;
        if static_type == "object" {
            return None;
        }
        let instance = self.vba.class_instances.get(&id)?;
        if instance.class_name == static_type {
            return None;
        }
        self.vba
            .class_defs
            .get(&instance.class_name)?
            .implements
            .iter()
            .find(|name| name.as_str() == static_type)
            .cloned()
    }

    #[doc(hidden)]
    pub fn class_sub_for(
        &self,
        id: u64,
        name: &str,
        static_type: Option<&str>,
    ) -> Result<(SubDef, bool), String> {
        let instance = self
            .vba
            .class_instances
            .get(&id)
            .ok_or_else(|| OBJECT_NOT_SET.to_string())?;
        let definition = self
            .vba
            .class_defs
            .get(&instance.class_name)
            .ok_or_else(|| format!("Class '{}' is not registered", instance.class_name))?;
        if let Some(interface_name) = self.interface_view(id, static_type) {
            let interface = self
                .vba
                .class_defs
                .get(&interface_name)
                .ok_or_else(|| format!("Interface '{}' is not registered", interface_name))?;
            if !interface.methods.contains_key(name) {
                return Err(format!(
                    "Interface '{}' has no Sub '{}'",
                    interface_name, name
                ));
            }
            let prefixed = format!("{}_{}", interface_name, name);
            return definition
                .methods
                .get(&prefixed)
                .or_else(|| definition.methods.get(name))
                .cloned()
                .map(|member| (member, true))
                .ok_or_else(|| format!("Class method '{}.{}' not found", interface_name, name));
        }
        definition
            .methods
            .get(name)
            .cloned()
            .map(|member| (member, false))
            .ok_or_else(|| format!("Class method '{}' not found", name))
    }

    #[doc(hidden)]
    pub fn class_func_for(
        &self,
        id: u64,
        name: &str,
        static_type: Option<&str>,
    ) -> Result<(FuncDef, bool), String> {
        let instance = self
            .vba
            .class_instances
            .get(&id)
            .ok_or_else(|| OBJECT_NOT_SET.to_string())?;
        let definition = self
            .vba
            .class_defs
            .get(&instance.class_name)
            .ok_or_else(|| format!("Class '{}' is not registered", instance.class_name))?;
        if let Some(interface_name) = self.interface_view(id, static_type) {
            let interface = self
                .vba
                .class_defs
                .get(&interface_name)
                .ok_or_else(|| format!("Interface '{}' is not registered", interface_name))?;
            if !interface.functions.contains_key(name) {
                return Err(format!(
                    "Interface '{}' has no Function '{}'",
                    interface_name, name
                ));
            }
            let prefixed = format!("{}_{}", interface_name, name);
            return definition
                .functions
                .get(&prefixed)
                .or_else(|| definition.functions.get(name))
                .cloned()
                .map(|member| (member, true))
                .ok_or_else(|| format!("Class function '{}.{}' not found", interface_name, name));
        }
        definition
            .functions
            .get(name)
            .cloned()
            .map(|member| (member, false))
            .ok_or_else(|| format!("Class function '{}' not found", name))
    }

    #[doc(hidden)]
    pub fn class_property_for(
        &self,
        id: u64,
        name: &str,
        kind: PropertyKind,
        static_type: Option<&str>,
    ) -> Result<(PropertyDef, bool), String> {
        let instance = self
            .vba
            .class_instances
            .get(&id)
            .ok_or_else(|| OBJECT_NOT_SET.to_string())?;
        let definition = self
            .vba
            .class_defs
            .get(&instance.class_name)
            .ok_or_else(|| format!("Class '{}' is not registered", instance.class_name))?;
        if let Some(interface_name) = self.interface_view(id, static_type) {
            let interface = self
                .vba
                .class_defs
                .get(&interface_name)
                .ok_or_else(|| format!("Interface '{}' is not registered", interface_name))?;
            if !interface.properties.contains_key(&(name.to_string(), kind)) {
                return Err(format!(
                    "Interface '{}' has no Property '{}'",
                    interface_name, name
                ));
            }
            let prefixed = (format!("{}_{}", interface_name, name), kind);
            return definition
                .properties
                .get(&prefixed)
                .or_else(|| definition.properties.get(&(name.to_string(), kind)))
                .cloned()
                .map(|member| (member, true))
                .ok_or_else(|| format!("Class property '{}.{}' not found", interface_name, name));
        }
        definition
            .properties
            .get(&(name.to_string(), kind))
            .cloned()
            .map(|member| (member, false))
            .ok_or_else(|| format!("Property '{:?} {}' not found", kind, name))
    }
}

/// What Excel's typed variables hold that elixcee's 1.x defaults do not: a
/// Single has single precision, and a Date refuses text that is not a date.
fn compat_scalar(value: Variant, ty: ScalarType) -> Result<Variant, String> {
    match (ty, &value) {
        (ScalarType::Single, Variant::Float(f)) => Ok(Variant::Float(f64::from(*f as f32))),
        (ScalarType::Date, Variant::Str(text))
            if parse_vba_date_string(text).is_none() && text.trim().parse::<f64>().is_err() =>
        {
            Err("Type mismatch".into())
        }
        _ => Ok(value),
    }
}
