//! Class method and property calls.

use super::*;

impl<X: Backend> Engine<X> {
    #[doc(hidden)]
    pub fn call_class_sub_expr(
        &mut self,
        id: u64,
        method: &str,
        args: &[Expr],
        static_type: Option<&str>,
    ) -> Result<(), String> {
        let (sub, interface_dispatch) = self.class_sub_for(id, method, static_type)?;
        if !interface_dispatch && !matches!(method, "class_initialize" | "class_terminate") {
            self.enforce_access(id, method, sub.access)?;
        }
        self.run_class_sub_expr(id, sub, args)
    }

    /// `RaiseEvent`: calls `variable_event` in every object whose
    /// `WithEvents` variable holds this instance, oldest object first.
    #[doc(hidden)]
    pub fn raise_event(&mut self, name: &str, args: &[Expr]) -> Result<(), String> {
        let source = self
            .current_class_instance_id()
            .ok_or_else(|| "RaiseEvent is only valid in a class module".to_string())?;
        let class_name = &self
            .vba
            .class_instances
            .get(&source)
            .ok_or_else(|| OBJECT_NOT_SET.to_string())?
            .class_name;
        let declared = self
            .vba
            .class_defs
            .get(class_name)
            .and_then(|definition| definition.events.get(name))
            .ok_or_else(|| format!("Event '{name}' is not declared in '{class_name}'"))?;
        if declared.params.len() != args.len() {
            return Err(format!(
                "Event '{name}' expects {} argument(s), got {}",
                declared.params.len(),
                args.len()
            ));
        }
        let mut handlers: Vec<(u64, SubDef)> = Vec::new();
        for (&sink, instance) in &self.vba.class_instances {
            let Some(definition) = self.vba.class_defs.get(&instance.class_name) else {
                continue;
            };
            for (field, value) in &instance.object_fields {
                if *value == ObjectRef::Class(source)
                    && definition.fields.get(field).is_some_and(|f| f.with_events)
                    && let Some(sub) = definition.methods.get(&format!("{field}_{name}"))
                {
                    handlers.push((sink, sub.clone()));
                }
            }
        }
        handlers.sort_by(|a, b| (a.0, &a.1.name).cmp(&(b.0, &b.1.name)));
        for (sink, sub) in handlers {
            self.check_call_depth()?;
            self.run_class_sub_expr(sink, sub, args)?;
        }
        Ok(())
    }

    fn run_class_sub_expr(&mut self, id: u64, sub: SubDef, args: &[Expr]) -> Result<(), String> {
        let method = sub.name.clone();
        let method = method.as_str();
        // Optional, ParamArray and named arguments go through the module
        // binder, which knows those rules, with this instance as Me.
        let flexible = sub.param_modes.iter().any(|mode| {
            matches!(
                mode,
                ParamMode::OptionalByRef(_) | ParamMode::OptionalByVal(_) | ParamMode::ParamArray
            )
        }) || args.iter().any(|arg| matches!(arg, Expr::NamedArg { .. }));
        if flexible {
            self.vba.current_class_instances.push(id);
            let result = self.call_sub_def_exprs(&sub, args);
            self.vba.current_class_instances.pop();
            return result;
        }
        if args.len() != sub.params.len() {
            return Err(format!(
                "'{}' expects {} argument(s), got {}",
                method,
                sub.params.len(),
                args.len()
            ));
        }
        let mut values = Vec::with_capacity(args.len());
        let mut targets = Vec::with_capacity(args.len());
        let mut object_targets = Vec::with_capacity(args.len());
        for (index, expr) in args.iter().enumerate() {
            let type_name = sub.param_types.get(index).and_then(Option::as_deref);
            let mode = sub
                .param_modes
                .get(index)
                .cloned()
                .unwrap_or(ParamMode::DefaultByRef);
            let (target, object_target) = if self.is_object_type_name(type_name) {
                let object_target = match (&mode, expr) {
                    (ParamMode::ByRef | ParamMode::OptionalByRef(_), Expr::Var(name))
                    | (ParamMode::DefaultByRef, Expr::Var(name)) => Some(name.clone()),
                    (ParamMode::OptionalByRef(_), _) => None,
                    (ParamMode::ByRef, _) => {
                        return Err(format!(
                            "ByRef object argument {} of '{}' must be an object variable",
                            index + 1,
                            method
                        ));
                    }
                    _ => None,
                };
                (None, object_target)
            } else {
                let target = self.scalar_byref_target(&mode, expr, method, index + 1)?;
                (target, None)
            };
            values.push(self.eval_runtime_arg(expr, type_name)?);
            targets.push(target);
            object_targets.push(object_target);
        }
        let entered_frame = self.enter_local_frame();
        self.bind_runtime_args(&sub.params, &sub.param_types, values);
        self.vba.current_class_instances.push(id);
        self.vba.call_stack.push(CallFrame {
            procedure_name: sub.name.clone(),
            error_mode: ErrorMode::Disabled,
        });
        let previous_module_scope = self.vba.current_module_scope.clone();
        self.vba.current_module_scope = sub.module_name.clone();
        self.vba
            .byref_aliases
            .push(alias_map(&sub.params, &targets));
        self.vba
            .object_byref_aliases
            .push(alias_map(&sub.params, &object_targets));
        let result = self.exec_body(&sub.body, |flag| matches!(flag, ExitKind::Sub));
        self.vba.object_byref_aliases.pop();
        self.vba.byref_aliases.pop();
        self.vba.current_module_scope = previous_module_scope;
        self.vba.call_stack.pop();
        self.vba.current_class_instances.pop();
        let updated = self.param_values(&sub.params);
        let updated_objects = self.param_objects(&sub.params);
        self.leave_local_frame(entered_frame);
        self.write_back_scalars(&targets, updated, &sub.param_types)?;
        self.write_back_objects(&object_targets, updated_objects)?;
        result
    }

    #[doc(hidden)]
    pub fn call_class_func_expr(
        &mut self,
        id: u64,
        method: &str,
        args: &[Expr],
        static_type: Option<&str>,
    ) -> Result<Variant, String> {
        let (function, interface_dispatch) = self.class_func_for(id, method, static_type)?;
        if !interface_dispatch {
            self.enforce_access(id, method, function.access)?;
        }
        if self.is_object_type_name(function.return_type.as_deref()) {
            return Err(format!("Object Function '{}' requires Set", method));
        }
        let normalized_args = normalize_named_args(&function.params, &function.param_modes, args)
            .map_err(|message| format!("Function '{}': {message}", method))?;
        let args = &normalized_args[..];
        let sig = Signature::from(&function);
        if let Some(required) = sig.arity_mismatch(args.len()) {
            return Err(format!(
                "'{}' expects at least {} argument(s), got {}",
                method,
                required,
                args.len()
            ));
        }
        let BoundArgs {
            values,
            scalar_targets: targets,
            missing,
            ..
        } = self.bind_object_args(sig, args, Binder::ClassScalar(method))?;
        let entered_frame = self.enter_local_frame();
        self.bind_runtime_args(&function.params, &function.param_types, values);
        let return_name = function.name.clone();
        self.variables.insert(
            return_name.clone(),
            Self::default_module_variable(function.return_type.as_deref()),
        );
        self.vba.current_class_instances.push(id);
        self.vba.call_stack.push(CallFrame {
            procedure_name: return_name.clone(),
            error_mode: ErrorMode::Disabled,
        });
        self.vba
            .byref_aliases
            .push(alias_map(&function.params, &targets));
        self.vba.missing_parameter_frames.push(missing);
        let result = self.exec_body(&function.body, |flag| {
            matches!(flag, ExitKind::Function | ExitKind::Sub)
        });
        self.vba.missing_parameter_frames.pop();
        self.vba.byref_aliases.pop();
        self.vba.call_stack.pop();
        self.vba.current_class_instances.pop();
        let value = self
            .variables
            .remove(&return_name)
            .unwrap_or(Variant::Empty);
        let updated = self.param_values(&function.params);
        self.leave_local_frame(entered_frame);
        self.write_back_scalars(&targets, updated, &function.param_types)?;
        result.map(|_| value)
    }

    #[doc(hidden)]
    pub fn call_class_object_func_expr(
        &mut self,
        id: u64,
        method: &str,
        args: &[Expr],
        static_type: Option<&str>,
    ) -> Result<ObjectRef, String> {
        let (function, interface_dispatch) = self.class_func_for(id, method, static_type)?;
        if !interface_dispatch {
            self.enforce_access(id, method, function.access)?;
        }
        let return_type = function
            .return_type
            .as_deref()
            .filter(|type_name| self.is_object_type_name(Some(type_name)))
            .ok_or_else(|| format!("Class function '{}' does not return an object", method))?
            .to_string();
        let normalized_args = normalize_named_args(&function.params, &function.param_modes, args)
            .map_err(|message| format!("Function '{}': {message}", method))?;
        let args = &normalized_args[..];
        let sig = Signature::from(&function);
        if let Some(required) = sig.arity_mismatch(args.len()) {
            return Err(format!(
                "'{}' expects at least {} argument(s), got {}",
                method,
                required,
                args.len()
            ));
        }
        let BoundArgs {
            values,
            scalar_targets: targets,
            object_targets,
            missing,
        } = self.bind_object_args(sig, args, Binder::ClassObject(method))?;
        let entered_frame = self.enter_local_frame();
        self.bind_runtime_args(&function.params, &function.param_types, values);
        let return_name = function.name.clone();
        self.vba
            .object_variable_types
            .insert(return_name.clone(), return_type.clone());
        self.vba.current_class_instances.push(id);
        self.vba.call_stack.push(CallFrame {
            procedure_name: return_name.clone(),
            error_mode: ErrorMode::Disabled,
        });
        self.vba
            .byref_aliases
            .push(alias_map(&function.params, &targets));
        self.vba
            .object_byref_aliases
            .push(alias_map(&function.params, &object_targets));
        self.vba.missing_parameter_frames.push(missing);
        let result = self.exec_body(&function.body, |flag| {
            matches!(flag, ExitKind::Function | ExitKind::Sub)
        });
        self.vba.missing_parameter_frames.pop();
        self.vba.object_byref_aliases.pop();
        self.vba.byref_aliases.pop();
        self.vba.call_stack.pop();
        self.vba.current_class_instances.pop();
        let value = self
            .vba
            .object_variables
            .remove(&return_name)
            .unwrap_or(ObjectRef::Nothing);
        self.vba.object_variable_types.remove(&return_name);
        let updated_objects = self.param_objects(&function.params);
        let updated = self.param_values(&function.params);
        self.leave_local_frame(entered_frame);
        self.write_back_scalars(&targets, updated, &function.param_types)?;
        self.write_back_objects(&object_targets, updated_objects)?;
        result?;
        if !self.object_ref_matches_type(&value, &return_type) {
            return Err(format!(
                "Class function '{}' must return '{}'",
                method, return_type
            ));
        }
        Ok(value)
    }

    #[doc(hidden)]
    pub fn call_property_get_scalar(
        &mut self,
        id: u64,
        name: &str,
        args: &[Expr],
        static_type: Option<&str>,
    ) -> Result<Variant, String> {
        let (property, interface_dispatch) =
            self.class_property_for(id, name, PropertyKind::Get, static_type)?;
        if !interface_dispatch {
            self.enforce_access(id, name, property.access)?;
        }
        if self.is_object_type_name(property.return_type.as_deref()) {
            return Err(format!("Object Property Get '{}' requires Set", name));
        }
        let normalized_args =
            normalize_optional_args(&property.params, &property.param_modes, args)
                .map_err(|message| format!("Property Get '{}': {message}", name))?;
        let (values, targets, missing) = self.bind_property_args(
            "Property Get",
            name,
            Signature {
                name: &property.name,
                params: &property.params,
                types: &property.param_types,
                modes: &property.param_modes,
            },
            &normalized_args,
        )?;
        let entered_frame = self.enter_local_frame();
        self.bind_runtime_args(&property.params, &property.param_types, values);
        let return_name = property.name.clone();
        let old = self.variables.insert(
            return_name.clone(),
            Self::default_module_variable(property.return_type.as_deref()),
        );
        self.vba.current_class_instances.push(id);
        self.vba.call_stack.push(CallFrame {
            procedure_name: return_name.clone(),
            error_mode: ErrorMode::Disabled,
        });
        let previous_module_scope = self.vba.current_module_scope.clone();
        self.vba.current_module_scope = property.module_name.clone();
        self.vba
            .byref_aliases
            .push(alias_map(&property.params, &targets));
        self.vba.missing_parameter_frames.push(missing);
        let result = self.exec_body(&property.body, |flag| matches!(flag, ExitKind::Function));
        self.vba.missing_parameter_frames.pop();
        self.vba.byref_aliases.pop();
        self.vba.current_module_scope = previous_module_scope;
        self.vba.call_stack.pop();
        self.vba.current_class_instances.pop();
        let value = self
            .variables
            .remove(&return_name)
            .unwrap_or(Variant::Empty);
        if let Some(old) = old {
            self.variables.insert(return_name, old);
        }
        let updated = self.param_values(&property.params);
        self.leave_local_frame(entered_frame);
        self.write_back_scalars(&targets, updated, &property.param_types)?;
        result.map(|_| value)
    }

    #[doc(hidden)]
    pub fn call_property_get_object(
        &mut self,
        id: u64,
        name: &str,
        args: &[Expr],
        static_type: Option<&str>,
    ) -> Result<ObjectRef, String> {
        let (property, interface_dispatch) =
            self.class_property_for(id, name, PropertyKind::Get, static_type)?;
        if !interface_dispatch {
            self.enforce_access(id, name, property.access)?;
        }
        let return_type = property
            .return_type
            .as_deref()
            .filter(|type_name| self.is_object_type_name(Some(type_name)))
            .ok_or_else(|| format!("Property Get '{}' does not return an object", name))?
            .to_string();
        let normalized_args =
            normalize_optional_args(&property.params, &property.param_modes, args)
                .map_err(|message| format!("Property Get '{}': {message}", name))?;
        let (values, targets, missing) = self.bind_property_args(
            "Property Get",
            name,
            Signature {
                name: &property.name,
                params: &property.params,
                types: &property.param_types,
                modes: &property.param_modes,
            },
            &normalized_args,
        )?;
        let entered_frame = self.enter_local_frame();
        self.bind_runtime_args(&property.params, &property.param_types, values);
        let return_name = property.name.clone();
        self.vba
            .object_variable_types
            .insert(return_name.clone(), return_type.clone());
        self.vba.current_class_instances.push(id);
        self.vba.call_stack.push(CallFrame {
            procedure_name: return_name.clone(),
            error_mode: ErrorMode::Disabled,
        });
        let previous_module_scope = self.vba.current_module_scope.clone();
        self.vba.current_module_scope = property.module_name.clone();
        self.vba
            .byref_aliases
            .push(alias_map(&property.params, &targets));
        self.vba.missing_parameter_frames.push(missing);
        let result = self.exec_body(&property.body, |flag| matches!(flag, ExitKind::Function));
        self.vba.missing_parameter_frames.pop();
        self.vba.byref_aliases.pop();
        self.vba.current_module_scope = previous_module_scope;
        self.vba.call_stack.pop();
        self.vba.current_class_instances.pop();
        let value = self
            .vba
            .object_variables
            .remove(&return_name)
            .unwrap_or(ObjectRef::Nothing);
        self.vba.object_variable_types.remove(&return_name);
        let updated = self.param_values(&property.params);
        self.leave_local_frame(entered_frame);
        self.write_back_scalars(&targets, updated, &property.param_types)?;
        result?;
        if !self.object_ref_matches_type(&value, &return_type) {
            return Err(format!(
                "Property Get '{}' must return '{}'",
                name, return_type
            ));
        }
        Ok(value)
    }

    #[doc(hidden)]
    pub fn call_property_let(
        &mut self,
        id: u64,
        name: &str,
        args: &[Expr],
        value: Variant,
        value_target: Option<String>,
        static_type: Option<&str>,
    ) -> Result<(), String> {
        let (property, interface_dispatch) =
            self.class_property_for(id, name, PropertyKind::Let, static_type)?;
        if !interface_dispatch {
            self.enforce_access(id, name, property.access)?;
        }
        let value_index = property.params.len() - 1;
        let normalized_args = normalize_optional_args(
            &property.params[..value_index],
            &property.param_modes[..value_index],
            args,
        )
        .map_err(|message| format!("Property Let '{}': {message}", name))?;
        if self.is_object_type_name(property.param_types[value_index].as_deref()) {
            return Err(format!("Object property '{}' requires Property Set", name));
        }
        let (mut values, targets, missing) = self.bind_property_args(
            "Property Let",
            name,
            Signature {
                name: &property.name,
                params: &property.params,
                types: &property.param_types,
                modes: &property.param_modes,
            },
            &normalized_args,
        )?;
        values.push(RuntimeArg::Scalar(value));
        let entered_frame = self.enter_local_frame();
        self.bind_runtime_args(&property.params, &property.param_types, values);
        self.vba.current_class_instances.push(id);
        self.vba.call_stack.push(CallFrame {
            procedure_name: property.name.clone(),
            error_mode: ErrorMode::Disabled,
        });
        let previous_module_scope = self.vba.current_module_scope.clone();
        self.vba.current_module_scope = property.module_name.clone();
        self.vba
            .byref_aliases
            .push(alias_map(&property.params, &targets));
        self.vba.missing_parameter_frames.push(missing);
        let result = self.exec_body(&property.body, |flag| matches!(flag, ExitKind::Sub));
        self.vba.missing_parameter_frames.pop();
        self.vba.byref_aliases.pop();
        self.vba.current_module_scope = previous_module_scope;
        self.vba.call_stack.pop();
        self.vba.current_class_instances.pop();
        let updated = self.param_values(&property.params);
        self.leave_local_frame(entered_frame);
        let updated_value = updated.get(value_index).and_then(Option::clone);
        self.write_back_scalars(&targets, updated, &property.param_types)?;
        if let Some(target) = value_target
            && let Some(value) = updated_value
        {
            self.assign_declared_byref_target(
                &target,
                value,
                property
                    .param_types
                    .get(value_index)
                    .and_then(Option::as_deref),
            )?;
        }
        result
    }

    #[doc(hidden)]
    pub fn call_property_let_expr(
        &mut self,
        id: u64,
        name: &str,
        args: &[Expr],
        value_expr: &Expr,
        static_type: Option<&str>,
    ) -> Result<(), String> {
        let (property, _) = self.class_property_for(id, name, PropertyKind::Let, static_type)?;
        let value_index = property
            .params
            .len()
            .checked_sub(1)
            .ok_or_else(|| format!("Property Let '{}' has no value parameter", name))?;
        let mode = property
            .param_modes
            .get(value_index)
            .cloned()
            .unwrap_or(ParamMode::DefaultByRef);
        let value_target = self.property_byref_target(&mode, value_expr, name, value_index + 1)?;
        let value = self.eval_expr(value_expr)?;
        self.check_variant_budget(&value)?;
        self.call_property_let(id, name, args, value, value_target, static_type)
    }

    #[doc(hidden)]
    pub fn call_property_set(
        &mut self,
        id: u64,
        name: &str,
        args: &[Expr],
        value: ObjectRef,
        value_target: Option<String>,
        static_type: Option<&str>,
    ) -> Result<(), String> {
        let (property, interface_dispatch) =
            self.class_property_for(id, name, PropertyKind::Set, static_type)?;
        if !interface_dispatch {
            self.enforce_access(id, name, property.access)?;
        }
        let value_index = property.params.len() - 1;
        let normalized_args = normalize_optional_args(
            &property.params[..value_index],
            &property.param_modes[..value_index],
            args,
        )
        .map_err(|message| format!("Property Set '{}': {message}", name))?;
        if !self.is_object_type_name(property.param_types[value_index].as_deref()) {
            return Err(format!(
                "Property Set '{}' requires an object parameter",
                name
            ));
        }
        if let Some(type_name) = property.param_types[value_index].as_deref()
            && !self.object_ref_matches_type(&value, type_name)
        {
            return Err(format!("Property Set '{}' requires '{}'", name, type_name));
        }
        let (mut values, targets, missing) = self.bind_property_args(
            "Property Set",
            name,
            Signature {
                name: &property.name,
                params: &property.params,
                types: &property.param_types,
                modes: &property.param_modes,
            },
            &normalized_args,
        )?;
        values.push(RuntimeArg::Object(value));
        let entered_frame = self.enter_local_frame();
        self.bind_runtime_args(&property.params, &property.param_types, values);
        self.vba.current_class_instances.push(id);
        self.vba.call_stack.push(CallFrame {
            procedure_name: property.name.clone(),
            error_mode: ErrorMode::Disabled,
        });
        let previous_module_scope = self.vba.current_module_scope.clone();
        self.vba.current_module_scope = property.module_name.clone();
        self.vba
            .byref_aliases
            .push(alias_map(&property.params, &targets));
        self.vba.missing_parameter_frames.push(missing);
        let result = self.exec_body(&property.body, |flag| matches!(flag, ExitKind::Sub));
        self.vba.missing_parameter_frames.pop();
        self.vba.byref_aliases.pop();
        self.vba.current_module_scope = previous_module_scope;
        self.vba.call_stack.pop();
        self.vba.current_class_instances.pop();
        let updated = self.param_values(&property.params);
        let updated_object = self
            .vba
            .object_variables
            .get(&property.params[value_index])
            .cloned();
        self.leave_local_frame(entered_frame);
        self.write_back_scalars(&targets, updated, &property.param_types)?;
        if let Some(target) = value_target
            && let Some(value) = updated_object
        {
            self.assign_object_variable(target, value)?;
        }
        result
    }

    #[doc(hidden)]
    pub fn call_property_set_expr(
        &mut self,
        id: u64,
        name: &str,
        args: &[Expr],
        value_expr: &ObjectExpr,
        static_type: Option<&str>,
    ) -> Result<(), String> {
        let (property, _) = self.class_property_for(id, name, PropertyKind::Set, static_type)?;
        let value_index = property
            .params
            .len()
            .checked_sub(1)
            .ok_or_else(|| format!("Property Set '{}' has no value parameter", name))?;
        let mode = property
            .param_modes
            .get(value_index)
            .cloned()
            .unwrap_or(ParamMode::DefaultByRef);
        let value_target = match (&mode, value_expr) {
            (ParamMode::ByRef | ParamMode::OptionalByRef(_), ObjectExpr::Var(name))
            | (ParamMode::DefaultByRef, ObjectExpr::Var(name)) => Some(name.clone()),
            (ParamMode::OptionalByRef(_), _) => None,
            (ParamMode::ByRef, _) => {
                return Err(format!(
                    "ByRef argument {} of '{}' must be an object variable",
                    value_index + 1,
                    name
                ));
            }
            _ => None,
        };
        let value = X::eval_object_expr(self, value_expr)?;
        self.call_property_set(id, name, args, value, value_target, static_type)
    }

    #[doc(hidden)]
    pub fn validate_and_bind_implements(&mut self) -> Result<(), String> {
        let class_names: Vec<String> = self.vba.class_defs.keys().cloned().collect();
        for class_name in class_names {
            let implemented = self
                .vba
                .class_defs
                .get(&class_name)
                .map(|definition| definition.implements.clone())
                .unwrap_or_default();
            for interface_name in implemented {
                let interface = self
                    .vba
                    .class_defs
                    .get(&interface_name)
                    .cloned()
                    .ok_or_else(|| {
                        format!(
                            "Class '{}' Implements unknown interface '{}'",
                            class_name, interface_name
                        )
                    })?;
                let prefix = format!("{}_", interface_name);
                let target = self
                    .vba
                    .class_defs
                    .get(&class_name)
                    .expect("class name came from map")
                    .clone();
                for (name, required) in &interface.methods {
                    let candidate = target
                        .methods
                        .get(&format!("{}{}", prefix, name))
                        .or_else(|| target.methods.get(name))
                        .ok_or_else(|| {
                            format!(
                                "Class '{}' does not implement Sub '{}.{}'",
                                class_name, interface_name, name
                            )
                        })?;
                    if candidate.param_types != required.param_types {
                        return Err(format!(
                            "Class '{}' implementation of '{}.{}' has incompatible argument types",
                            class_name, interface_name, name
                        ));
                    }
                }
                for (name, required) in &interface.functions {
                    let candidate = target
                        .functions
                        .get(&format!("{}{}", prefix, name))
                        .or_else(|| target.functions.get(name))
                        .ok_or_else(|| {
                            format!(
                                "Class '{}' does not implement Function '{}.{}'",
                                class_name, interface_name, name
                            )
                        })?;
                    if candidate.param_types != required.param_types
                        || candidate.return_type != required.return_type
                    {
                        return Err(format!(
                            "Class '{}' implementation of '{}.{}' has an incompatible signature",
                            class_name, interface_name, name
                        ));
                    }
                }
                for ((name, kind), required) in &interface.properties {
                    let direct = (name.clone(), *kind);
                    let prefixed = (format!("{}{}", prefix, name), *kind);
                    let candidate = target
                        .properties
                        .get(&prefixed)
                        .or_else(|| target.properties.get(&direct))
                        .ok_or_else(|| {
                            format!(
                                "Class '{}' does not implement Property '{}.{}'",
                                class_name, interface_name, name
                            )
                        })?;
                    if candidate.param_types != required.param_types
                        || candidate.return_type != required.return_type
                    {
                        return Err(format!(
                            "Class '{}' implementation of '{}.{}' has an incompatible signature",
                            class_name, interface_name, name
                        ));
                    }
                }
            }
        }
        Ok(())
    }
}
