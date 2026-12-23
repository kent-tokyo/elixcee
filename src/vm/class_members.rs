//! Class method and property calls.

use super::*;

impl Vm {
    pub(super) fn call_class_sub_expr(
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
        // Optional, ParamArray and named arguments go through the module
        // binder, which knows those rules, with this instance as Me.
        let flexible = sub.param_modes.iter().any(|mode| {
            matches!(
                mode,
                ParamMode::OptionalByRef(_) | ParamMode::OptionalByVal(_) | ParamMode::ParamArray
            )
        }) || args.iter().any(|arg| matches!(arg, Expr::NamedArg { .. }));
        if flexible {
            self.current_class_instances.push(id);
            let result = self.call_sub_def_exprs(&sub, args);
            self.current_class_instances.pop();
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
        for (index, (name, value)) in sub.params.iter().zip(values).enumerate() {
            match value {
                RuntimeArg::Scalar(value) => {
                    self.variables.insert(name.clone(), value);
                }
                RuntimeArg::Object(value) => {
                    self.object_variables.insert(name.clone(), value);
                    if let Some(type_name) = sub.param_types[index].clone() {
                        self.object_variable_types.insert(name.clone(), type_name);
                    }
                }
            }
        }
        self.current_class_instances.push(id);
        self.call_stack.push(CallFrame {
            procedure_name: sub.name.clone(),
            error_mode: ErrorMode::Disabled,
        });
        let previous_module_scope = self.current_module_scope.clone();
        self.current_module_scope = sub.module_name.clone();
        self.byref_aliases.push(
            targets
                .iter()
                .enumerate()
                .filter_map(|(index, target)| {
                    target
                        .as_ref()
                        .map(|target| (sub.params[index].clone(), target.clone()))
                })
                .collect(),
        );
        self.object_byref_aliases.push(
            object_targets
                .iter()
                .enumerate()
                .filter_map(|(index, target)| {
                    target
                        .as_ref()
                        .map(|target| (sub.params[index].clone(), target.clone()))
                })
                .collect(),
        );
        let result = self.exec_body(&sub.body, |flag| matches!(flag, ExitKind::Sub));
        self.object_byref_aliases.pop();
        self.byref_aliases.pop();
        self.current_module_scope = previous_module_scope;
        self.call_stack.pop();
        self.current_class_instances.pop();
        let updated: Vec<Option<Variant>> = sub
            .params
            .iter()
            .map(|name| self.variables.get(name).cloned())
            .collect();
        let updated_objects: Vec<Option<ObjectRef>> = sub
            .params
            .iter()
            .map(|name| self.object_variables.get(name).cloned())
            .collect();
        self.leave_local_frame(entered_frame);
        for (index, target) in targets.iter().enumerate() {
            if let Some(target) = target
                && let Some(value) = updated.get(index).and_then(Option::clone)
            {
                self.assign_declared_byref_target(
                    target,
                    value,
                    sub.param_types.get(index).and_then(Option::as_deref),
                )?;
            }
        }
        for (index, target) in object_targets.iter().enumerate() {
            if let Some(target) = target
                && let Some(value) = updated_objects.get(index).and_then(Option::clone)
            {
                self.assign_object_variable(target.clone(), value)?;
            }
        }
        result
    }

    pub(super) fn call_class_func_expr(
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
        let args = normalized_args.as_slice();
        let has_param_array = function
            .param_modes
            .iter()
            .any(|mode| matches!(*mode, ParamMode::ParamArray));
        let required = function
            .param_modes
            .iter()
            .filter(|mode| {
                !matches!(
                    **mode,
                    ParamMode::OptionalByRef(_)
                        | ParamMode::OptionalByVal(_)
                        | ParamMode::ParamArray
                )
            })
            .count();
        if args.len() < required || (!has_param_array && args.len() > function.params.len()) {
            return Err(format!(
                "'{}' expects at least {} argument(s), got {}",
                method,
                required,
                args.len()
            ));
        }
        let mut targets = Vec::with_capacity(function.params.len());
        let mut values = Vec::with_capacity(function.params.len());
        let mut missing = HashSet::new();
        let mut arg_index = 0usize;
        for (index, mode) in function.param_modes.iter().enumerate() {
            if matches!(mode, ParamMode::ParamArray) {
                let rest = args[arg_index..]
                    .iter()
                    .map(|expr| self.eval_expr(expr))
                    .collect::<Result<Vec<_>, _>>()?;
                values.push(RuntimeArg::Scalar(Variant::Array(rest.into())));
                targets.push(None);
                arg_index = args.len();
                continue;
            }
            let Some(expr) = args.get(arg_index) else {
                let default = match mode {
                    ParamMode::OptionalByRef(default) | ParamMode::OptionalByVal(default) => {
                        Some(default.as_ref())
                    }
                    _ => None,
                }
                .ok_or_else(|| {
                    format!(
                        "Function '{}': missing argument '{}'",
                        method, function.params[index]
                    )
                })?;
                let type_name = function.param_types.get(index).and_then(Option::as_deref);
                values.push(self.omitted_optional_arg(default, type_name)?);
                targets.push(None);
                missing.insert(function.params[index].clone());
                continue;
            };
            if matches!(expr, Expr::OmittedArg) {
                let default = match mode {
                    ParamMode::OptionalByRef(default) | ParamMode::OptionalByVal(default) => {
                        Some(default.as_ref())
                    }
                    _ => None,
                }
                .ok_or_else(|| {
                    format!(
                        "Function '{}': missing argument '{}'",
                        method, function.params[index]
                    )
                })?;
                let type_name = function.param_types.get(index).and_then(Option::as_deref);
                values.push(self.omitted_optional_arg(default, type_name)?);
                targets.push(None);
                missing.insert(function.params[index].clone());
                arg_index += 1;
                continue;
            }
            let type_name = function.param_types.get(index).and_then(Option::as_deref);
            let target = if self.is_object_type_name(type_name) {
                None
            } else {
                match (mode, expr) {
                    (ParamMode::ByRef | ParamMode::OptionalByRef(_), Expr::Var(name))
                    | (ParamMode::DefaultByRef, Expr::Var(name)) => Some(name.clone()),
                    (
                        ParamMode::ByRef | ParamMode::OptionalByRef(_),
                        Expr::FuncCall { name, args },
                    )
                    | (ParamMode::DefaultByRef, Expr::FuncCall { name, args })
                        if self.is_array_variable(name) =>
                    {
                        Some(self.array_byref_target(name, args)?)
                    }
                    (ParamMode::OptionalByRef(_), _) => None,
                    (ParamMode::ByRef, _) => {
                        return Err(format!(
                            "ByRef argument {} of '{}' must be a scalar variable or array element",
                            index + 1,
                            method
                        ));
                    }
                    _ => None,
                }
            };
            targets.push(target);
            values.push(self.eval_runtime_arg(expr, type_name)?);
            arg_index += 1;
        }
        let entered_frame = self.enter_local_frame();
        for (index, (name, value)) in function.params.iter().zip(values).enumerate() {
            match value {
                RuntimeArg::Scalar(value) => {
                    self.variables.insert(name.clone(), value);
                }
                RuntimeArg::Object(value) => {
                    self.object_variables.insert(name.clone(), value);
                    if let Some(type_name) = function.param_types[index].clone() {
                        self.object_variable_types.insert(name.clone(), type_name);
                    }
                }
            }
        }
        let return_name = function.name.clone();
        self.variables.insert(
            return_name.clone(),
            Self::default_module_variable(function.return_type.as_deref()),
        );
        self.current_class_instances.push(id);
        self.call_stack.push(CallFrame {
            procedure_name: return_name.clone(),
            error_mode: ErrorMode::Disabled,
        });
        self.byref_aliases.push(
            targets
                .iter()
                .enumerate()
                .filter_map(|(index, target)| {
                    target
                        .as_ref()
                        .map(|target| (function.params[index].clone(), target.clone()))
                })
                .collect(),
        );
        self.missing_parameter_frames.push(missing);
        let result = self.exec_body(&function.body, |flag| {
            matches!(flag, ExitKind::Function | ExitKind::Sub)
        });
        self.missing_parameter_frames.pop();
        self.byref_aliases.pop();
        self.call_stack.pop();
        self.current_class_instances.pop();
        let value = self
            .variables
            .remove(&return_name)
            .unwrap_or(Variant::Empty);
        let updated: Vec<Option<Variant>> = function
            .params
            .iter()
            .map(|name| self.variables.get(name).cloned())
            .collect();
        self.leave_local_frame(entered_frame);
        for (index, target) in targets.iter().enumerate() {
            if let Some(target) = target
                && let Some(value) = updated.get(index).and_then(Option::clone)
            {
                self.assign_declared_byref_target(
                    target,
                    value,
                    function.param_types.get(index).and_then(Option::as_deref),
                )?;
            }
        }
        result.map(|_| value)
    }

    pub(super) fn call_class_object_func_expr(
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
        let args = normalized_args.as_slice();
        let has_param_array = function
            .param_modes
            .iter()
            .any(|mode| matches!(*mode, ParamMode::ParamArray));
        let required = function
            .param_modes
            .iter()
            .filter(|mode| {
                !matches!(
                    **mode,
                    ParamMode::OptionalByRef(_)
                        | ParamMode::OptionalByVal(_)
                        | ParamMode::ParamArray
                )
            })
            .count();
        if args.len() < required || (!has_param_array && args.len() > function.params.len()) {
            return Err(format!(
                "'{}' expects at least {} argument(s), got {}",
                method,
                required,
                args.len()
            ));
        }
        let mut targets = Vec::with_capacity(function.params.len());
        let mut object_targets = Vec::with_capacity(function.params.len());
        let mut values = Vec::with_capacity(function.params.len());
        let mut missing = HashSet::new();
        let mut arg_index = 0usize;
        for (index, mode) in function.param_modes.iter().enumerate() {
            if matches!(mode, ParamMode::ParamArray) {
                let rest = args[arg_index..]
                    .iter()
                    .map(|expr| self.eval_expr(expr))
                    .collect::<Result<Vec<_>, _>>()?;
                values.push(RuntimeArg::Scalar(Variant::Array(rest.into())));
                targets.push(None);
                object_targets.push(None);
                arg_index = args.len();
                continue;
            }
            let Some(expr) = args.get(arg_index) else {
                let default = match mode {
                    ParamMode::OptionalByRef(default) | ParamMode::OptionalByVal(default) => {
                        Some(default.as_ref())
                    }
                    _ => None,
                }
                .ok_or_else(|| {
                    format!(
                        "Function '{}': missing argument '{}'",
                        method, function.params[index]
                    )
                })?;
                let type_name = function.param_types.get(index).and_then(Option::as_deref);
                values.push(self.omitted_optional_arg(default, type_name)?);
                targets.push(None);
                object_targets.push(None);
                missing.insert(function.params[index].clone());
                continue;
            };
            if matches!(expr, Expr::OmittedArg) {
                let default = match mode {
                    ParamMode::OptionalByRef(default) | ParamMode::OptionalByVal(default) => {
                        Some(default.as_ref())
                    }
                    _ => None,
                }
                .ok_or_else(|| {
                    format!(
                        "Function '{}': missing argument '{}'",
                        method, function.params[index]
                    )
                })?;
                let type_name = function.param_types.get(index).and_then(Option::as_deref);
                values.push(self.omitted_optional_arg(default, type_name)?);
                targets.push(None);
                object_targets.push(None);
                missing.insert(function.params[index].clone());
                arg_index += 1;
                continue;
            }
            let type_name = function.param_types.get(index).and_then(Option::as_deref);
            let (target, object_target) = if self.is_object_type_name(type_name) {
                let object_target = match (mode, expr) {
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
                let target = match (mode, expr) {
                    (ParamMode::ByRef | ParamMode::OptionalByRef(_), Expr::Var(name))
                    | (ParamMode::DefaultByRef, Expr::Var(name)) => Some(name.clone()),
                    (
                        ParamMode::ByRef | ParamMode::OptionalByRef(_),
                        Expr::FuncCall { name, args },
                    )
                    | (ParamMode::DefaultByRef, Expr::FuncCall { name, args })
                        if self.is_array_variable(name) =>
                    {
                        Some(self.array_byref_target(name, args)?)
                    }
                    (ParamMode::OptionalByRef(_), _) => None,
                    (ParamMode::ByRef, _) => {
                        return Err(format!(
                            "ByRef argument {} of '{}' must be a scalar variable or array element",
                            index + 1,
                            method
                        ));
                    }
                    _ => None,
                };
                (target, None)
            };
            targets.push(target);
            object_targets.push(object_target);
            values.push(self.eval_runtime_arg(expr, type_name)?);
            arg_index += 1;
        }
        let entered_frame = self.enter_local_frame();
        for (index, (name, value)) in function.params.iter().zip(values).enumerate() {
            match value {
                RuntimeArg::Scalar(value) => {
                    self.variables.insert(name.clone(), value);
                }
                RuntimeArg::Object(value) => {
                    self.object_variables.insert(name.clone(), value);
                    if let Some(type_name) = function.param_types[index].clone() {
                        self.object_variable_types.insert(name.clone(), type_name);
                    }
                }
            }
        }
        let return_name = function.name.clone();
        self.object_variable_types
            .insert(return_name.clone(), return_type.clone());
        self.current_class_instances.push(id);
        self.call_stack.push(CallFrame {
            procedure_name: return_name.clone(),
            error_mode: ErrorMode::Disabled,
        });
        self.byref_aliases.push(
            targets
                .iter()
                .enumerate()
                .filter_map(|(index, target)| {
                    target
                        .as_ref()
                        .map(|target| (function.params[index].clone(), target.clone()))
                })
                .collect(),
        );
        self.object_byref_aliases.push(
            object_targets
                .iter()
                .enumerate()
                .filter_map(|(index, target)| {
                    target
                        .as_ref()
                        .map(|target| (function.params[index].clone(), target.clone()))
                })
                .collect(),
        );
        self.missing_parameter_frames.push(missing);
        let result = self.exec_body(&function.body, |flag| {
            matches!(flag, ExitKind::Function | ExitKind::Sub)
        });
        self.missing_parameter_frames.pop();
        self.object_byref_aliases.pop();
        self.byref_aliases.pop();
        self.call_stack.pop();
        self.current_class_instances.pop();
        let value = self
            .object_variables
            .remove(&return_name)
            .unwrap_or(ObjectRef::Nothing);
        self.object_variable_types.remove(&return_name);
        let updated_objects: Vec<Option<ObjectRef>> = function
            .params
            .iter()
            .map(|name| self.object_variables.get(name).cloned())
            .collect();
        let updated: Vec<Option<Variant>> = function
            .params
            .iter()
            .map(|name| self.variables.get(name).cloned())
            .collect();
        self.leave_local_frame(entered_frame);
        for (index, target) in targets.iter().enumerate() {
            if let Some(target) = target
                && let Some(value) = updated.get(index).and_then(Option::clone)
            {
                self.assign_declared_byref_target(
                    target,
                    value,
                    function.param_types.get(index).and_then(Option::as_deref),
                )?;
            }
        }
        for (index, target) in object_targets.iter().enumerate() {
            if let Some(target) = target
                && let Some(value) = updated_objects.get(index).and_then(Option::clone)
            {
                self.assign_object_variable(target.clone(), value)?;
            }
        }
        result?;
        if !self.object_ref_matches_type(&value, &return_type) {
            return Err(format!(
                "Class function '{}' must return '{}'",
                method, return_type
            ));
        }
        Ok(value)
    }

    pub(super) fn call_property_get_scalar(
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
        let mut values = Vec::with_capacity(normalized_args.len());
        let mut targets = Vec::with_capacity(normalized_args.len());
        let mut missing = HashSet::new();
        for (index, expr) in normalized_args.iter().enumerate() {
            let type_name = property.param_types.get(index).and_then(Option::as_deref);
            let mode = property
                .param_modes
                .get(index)
                .cloned()
                .unwrap_or(ParamMode::DefaultByRef);
            if matches!(expr, Expr::OmittedArg) {
                let default = match &mode {
                    ParamMode::OptionalByRef(default) | ParamMode::OptionalByVal(default) => {
                        Some(default.as_ref())
                    }
                    _ => None,
                }
                .ok_or_else(|| {
                    format!(
                        "Property Get '{}': missing argument '{}'",
                        name, property.params[index]
                    )
                })?;
                values.push(self.omitted_optional_arg(default, type_name)?);
                targets.push(None);
                missing.insert(property.params[index].clone());
                continue;
            }
            targets.push(if self.is_object_type_name(type_name) {
                None
            } else {
                self.property_byref_target(&mode, expr, name, index + 1)?
            });
            values.push(self.eval_runtime_arg(expr, type_name)?);
        }
        let entered_frame = self.enter_local_frame();
        self.bind_runtime_args(&property.params, &property.param_types, values);
        let return_name = property.name.clone();
        let old = self.variables.insert(
            return_name.clone(),
            Self::default_module_variable(property.return_type.as_deref()),
        );
        self.current_class_instances.push(id);
        self.call_stack.push(CallFrame {
            procedure_name: return_name.clone(),
            error_mode: ErrorMode::Disabled,
        });
        let previous_module_scope = self.current_module_scope.clone();
        self.current_module_scope = property.module_name.clone();
        self.byref_aliases.push(
            targets
                .iter()
                .enumerate()
                .filter_map(|(index, target)| {
                    target
                        .as_ref()
                        .map(|target| (property.params[index].clone(), target.clone()))
                })
                .collect(),
        );
        self.missing_parameter_frames.push(missing);
        let result = self.exec_body(&property.body, |flag| matches!(flag, ExitKind::Function));
        self.missing_parameter_frames.pop();
        self.byref_aliases.pop();
        self.current_module_scope = previous_module_scope;
        self.call_stack.pop();
        self.current_class_instances.pop();
        let value = self
            .variables
            .remove(&return_name)
            .unwrap_or(Variant::Empty);
        if let Some(old) = old {
            self.variables.insert(return_name, old);
        }
        let updated: Vec<Option<Variant>> = property
            .params
            .iter()
            .map(|param| self.variables.get(param).cloned())
            .collect();
        self.leave_local_frame(entered_frame);
        for (index, target) in targets.iter().enumerate() {
            if let Some(target) = target
                && let Some(value) = updated.get(index).and_then(Option::clone)
            {
                self.assign_declared_byref_target(
                    target,
                    value,
                    property.param_types.get(index).and_then(Option::as_deref),
                )?;
            }
        }
        result.map(|_| value)
    }

    pub(super) fn call_property_get_object(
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
        let mut missing = HashSet::new();
        let mut targets = Vec::with_capacity(normalized_args.len());
        let mut values = Vec::with_capacity(normalized_args.len());
        for (index, expr) in normalized_args.iter().enumerate() {
            let type_name = property.param_types.get(index).and_then(Option::as_deref);
            let mode = property
                .param_modes
                .get(index)
                .cloned()
                .unwrap_or(ParamMode::DefaultByRef);
            if matches!(expr, Expr::OmittedArg) {
                let default = match &mode {
                    ParamMode::OptionalByRef(default) | ParamMode::OptionalByVal(default) => {
                        Some(default.as_ref())
                    }
                    _ => None,
                }
                .ok_or_else(|| {
                    format!(
                        "Property Get '{}': missing argument '{}'",
                        name, property.params[index]
                    )
                })?;
                missing.insert(property.params[index].clone());
                targets.push(None);
                values.push(self.omitted_optional_arg(default, type_name)?);
                continue;
            }
            targets.push(if self.is_object_type_name(type_name) {
                None
            } else {
                self.property_byref_target(&mode, expr, name, index + 1)?
            });
            values.push(self.eval_runtime_arg(expr, type_name)?);
        }
        let entered_frame = self.enter_local_frame();
        self.bind_runtime_args(&property.params, &property.param_types, values);
        let return_name = property.name.clone();
        self.object_variable_types
            .insert(return_name.clone(), return_type.clone());
        self.current_class_instances.push(id);
        self.call_stack.push(CallFrame {
            procedure_name: return_name.clone(),
            error_mode: ErrorMode::Disabled,
        });
        let previous_module_scope = self.current_module_scope.clone();
        self.current_module_scope = property.module_name.clone();
        self.byref_aliases.push(
            targets
                .iter()
                .enumerate()
                .filter_map(|(index, target)| {
                    target
                        .as_ref()
                        .map(|target| (property.params[index].clone(), target.clone()))
                })
                .collect(),
        );
        self.missing_parameter_frames.push(missing);
        let result = self.exec_body(&property.body, |flag| matches!(flag, ExitKind::Function));
        self.missing_parameter_frames.pop();
        self.byref_aliases.pop();
        self.current_module_scope = previous_module_scope;
        self.call_stack.pop();
        self.current_class_instances.pop();
        let value = self
            .object_variables
            .remove(&return_name)
            .unwrap_or(ObjectRef::Nothing);
        self.object_variable_types.remove(&return_name);
        let updated: Vec<Option<Variant>> = property
            .params
            .iter()
            .map(|param| self.variables.get(param).cloned())
            .collect();
        self.leave_local_frame(entered_frame);
        for (index, target) in targets.iter().enumerate() {
            if let Some(target) = target
                && let Some(value) = updated.get(index).and_then(Option::clone)
            {
                self.assign_declared_byref_target(
                    target,
                    value,
                    property.param_types.get(index).and_then(Option::as_deref),
                )?;
            }
        }
        result?;
        if !self.object_ref_matches_type(&value, &return_type) {
            return Err(format!(
                "Property Get '{}' must return '{}'",
                name, return_type
            ));
        }
        Ok(value)
    }

    pub(super) fn call_property_let(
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
        let mut values = Vec::with_capacity(property.params.len());
        let mut targets = Vec::with_capacity(normalized_args.len());
        let mut missing = HashSet::new();
        for (index, expr) in normalized_args.iter().enumerate() {
            let type_name = property.param_types.get(index).and_then(Option::as_deref);
            let mode = property
                .param_modes
                .get(index)
                .cloned()
                .unwrap_or(ParamMode::DefaultByRef);
            if matches!(expr, Expr::OmittedArg) {
                let default = match &mode {
                    ParamMode::OptionalByRef(default) | ParamMode::OptionalByVal(default) => {
                        Some(default.as_ref())
                    }
                    _ => None,
                }
                .ok_or_else(|| {
                    format!(
                        "Property Let '{}': missing argument '{}'",
                        name, property.params[index]
                    )
                })?;
                values.push(self.omitted_optional_arg(default, type_name)?);
                targets.push(None);
                missing.insert(property.params[index].clone());
                continue;
            }
            targets.push(if self.is_object_type_name(type_name) {
                None
            } else {
                self.property_byref_target(&mode, expr, name, index + 1)?
            });
            values.push(self.eval_runtime_arg(expr, type_name)?);
        }
        values.push(RuntimeArg::Scalar(value));
        let entered_frame = self.enter_local_frame();
        self.bind_runtime_args(&property.params, &property.param_types, values);
        self.current_class_instances.push(id);
        self.call_stack.push(CallFrame {
            procedure_name: property.name.clone(),
            error_mode: ErrorMode::Disabled,
        });
        let previous_module_scope = self.current_module_scope.clone();
        self.current_module_scope = property.module_name.clone();
        self.byref_aliases.push(
            targets
                .iter()
                .enumerate()
                .filter_map(|(index, target)| {
                    target
                        .as_ref()
                        .map(|target| (property.params[index].clone(), target.clone()))
                })
                .collect(),
        );
        self.missing_parameter_frames.push(missing);
        let result = self.exec_body(&property.body, |flag| matches!(flag, ExitKind::Sub));
        self.missing_parameter_frames.pop();
        self.byref_aliases.pop();
        self.current_module_scope = previous_module_scope;
        self.call_stack.pop();
        self.current_class_instances.pop();
        let updated: Vec<Option<Variant>> = property
            .params
            .iter()
            .map(|param| self.variables.get(param).cloned())
            .collect();
        self.leave_local_frame(entered_frame);
        for (index, target) in targets.iter().enumerate() {
            if let Some(target) = target
                && let Some(value) = updated.get(index).and_then(Option::clone)
            {
                self.assign_declared_byref_target(
                    target,
                    value,
                    property.param_types.get(index).and_then(Option::as_deref),
                )?;
            }
        }
        if let Some(target) = value_target
            && let Some(value) = updated.get(value_index).and_then(Option::clone)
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

    pub(super) fn call_property_let_expr(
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

    pub(super) fn call_property_set(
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
        let mut values = Vec::with_capacity(property.params.len());
        let mut targets = Vec::with_capacity(normalized_args.len());
        let mut missing = HashSet::new();
        for (index, expr) in normalized_args.iter().enumerate() {
            let type_name = property.param_types.get(index).and_then(Option::as_deref);
            let mode = property
                .param_modes
                .get(index)
                .cloned()
                .unwrap_or(ParamMode::DefaultByRef);
            if matches!(expr, Expr::OmittedArg) {
                let default = match &mode {
                    ParamMode::OptionalByRef(default) | ParamMode::OptionalByVal(default) => {
                        Some(default.as_ref())
                    }
                    _ => None,
                }
                .ok_or_else(|| {
                    format!(
                        "Property Set '{}': missing argument '{}'",
                        name, property.params[index]
                    )
                })?;
                values.push(self.omitted_optional_arg(default, type_name)?);
                targets.push(None);
                missing.insert(property.params[index].clone());
                continue;
            }
            targets.push(if self.is_object_type_name(type_name) {
                None
            } else {
                self.property_byref_target(&mode, expr, name, index + 1)?
            });
            values.push(self.eval_runtime_arg(expr, type_name)?);
        }
        values.push(RuntimeArg::Object(value));
        let entered_frame = self.enter_local_frame();
        self.bind_runtime_args(&property.params, &property.param_types, values);
        self.current_class_instances.push(id);
        self.call_stack.push(CallFrame {
            procedure_name: property.name.clone(),
            error_mode: ErrorMode::Disabled,
        });
        let previous_module_scope = self.current_module_scope.clone();
        self.current_module_scope = property.module_name.clone();
        self.byref_aliases.push(
            targets
                .iter()
                .enumerate()
                .filter_map(|(index, target)| {
                    target
                        .as_ref()
                        .map(|target| (property.params[index].clone(), target.clone()))
                })
                .collect(),
        );
        self.missing_parameter_frames.push(missing);
        let result = self.exec_body(&property.body, |flag| matches!(flag, ExitKind::Sub));
        self.missing_parameter_frames.pop();
        self.byref_aliases.pop();
        self.current_module_scope = previous_module_scope;
        self.call_stack.pop();
        self.current_class_instances.pop();
        let updated: Vec<Option<Variant>> = property
            .params
            .iter()
            .map(|param| self.variables.get(param).cloned())
            .collect();
        let updated_object = self
            .object_variables
            .get(&property.params[value_index])
            .cloned();
        self.leave_local_frame(entered_frame);
        for (index, target) in targets.iter().enumerate() {
            if let Some(target) = target
                && let Some(value) = updated.get(index).and_then(Option::clone)
            {
                self.assign_declared_byref_target(
                    target,
                    value,
                    property.param_types.get(index).and_then(Option::as_deref),
                )?;
            }
        }
        if let Some(target) = value_target
            && let Some(value) = updated_object
        {
            self.assign_object_variable(target, value)?;
        }
        result
    }

    pub(super) fn call_property_set_expr(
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
        let value = self.eval_object_expr(value_expr)?;
        self.call_property_set(id, name, args, value, value_target, static_type)
    }

    pub(super) fn validate_and_bind_implements(&mut self) -> Result<(), String> {
        let class_names: Vec<String> = self.class_defs.keys().cloned().collect();
        for class_name in class_names {
            let implemented = self
                .class_defs
                .get(&class_name)
                .map(|definition| definition.implements.clone())
                .unwrap_or_default();
            for interface_name in implemented {
                let interface = self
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
