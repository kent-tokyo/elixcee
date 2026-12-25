//! ByRef binding and procedure calls.

use super::*;

impl Vm {
    pub(super) fn argument_failure(
        &mut self,
        procedure: &str,
        position: usize,
        parameter: Option<&str>,
        message: String,
    ) -> String {
        self.last_argument_failure = Some(ArgumentFailure {
            procedure: procedure.to_string(),
            parameter: parameter.map(str::to_string),
            position,
            message: message.clone(),
        });
        message
    }

    pub(super) fn coerce_call_argument(
        &mut self,
        procedure: &str,
        position: usize,
        parameter: Option<&str>,
        value: Variant,
        type_name: Option<&str>,
    ) -> Result<Variant, String> {
        coerce_declared_argument(value, type_name).map_err(|message| {
            self.argument_failure(
                procedure,
                position,
                parameter,
                format!("argument {} of '{}': {message}", position, procedure),
            )
        })
    }

    pub(super) fn is_array_variable(&self, name: &str) -> bool {
        matches!(
            self.variables.get(name),
            Some(Variant::Array(_) | Variant::VbaArray(_))
        ) || self
            .module_variable_key(name)
            .and_then(|key| self.module_variables.get(&key))
            .is_some_and(|value| matches!(value, Variant::Array(_) | Variant::VbaArray(_)))
    }

    pub(super) fn property_byref_target(
        &mut self,
        mode: &ParamMode,
        expr: &Expr,
        procedure: &str,
        position: usize,
    ) -> Result<Option<String>, String> {
        match (mode, expr) {
            (ParamMode::ByRef | ParamMode::OptionalByRef(_), Expr::Var(name))
            | (ParamMode::DefaultByRef, Expr::Var(name)) => Ok(Some(name.clone())),
            (ParamMode::ByRef | ParamMode::OptionalByRef(_), expr)
            | (ParamMode::DefaultByRef, expr)
                if matches!(
                    expr,
                    Expr::RecordGet { .. }
                        | Expr::RecordGetNested { .. }
                        | Expr::ArrayRecordGet { .. }
                ) =>
            {
                self.record_byref_target(expr)
            }
            (ParamMode::ByRef | ParamMode::OptionalByRef(_), Expr::FuncCall { name, args })
            | (ParamMode::DefaultByRef, Expr::FuncCall { name, args })
                if self.is_array_variable(name) =>
            {
                Ok(Some(self.array_byref_target(name, args)?))
            }
            (ParamMode::OptionalByRef(_), _) => Ok(None),
            (ParamMode::ByRef, _) => Err(format!(
                "ByRef argument {} of '{}' must be a scalar variable or array element",
                position, procedure
            )),
            _ => Ok(None),
        }
    }

    pub(super) fn scalar_byref_target(
        &mut self,
        mode: &ParamMode,
        expr: &Expr,
        procedure: &str,
        position: usize,
    ) -> Result<Option<String>, String> {
        match (mode, expr) {
            (ParamMode::ByRef | ParamMode::OptionalByRef(_), Expr::Var(name))
            | (ParamMode::DefaultByRef, Expr::Var(name)) => Ok(Some(name.clone())),
            (ParamMode::ByRef | ParamMode::OptionalByRef(_), expr)
            | (ParamMode::DefaultByRef, expr)
                if matches!(
                    expr,
                    Expr::RecordGet { .. }
                        | Expr::RecordGetNested { .. }
                        | Expr::ArrayRecordGet { .. }
                ) =>
            {
                self.record_byref_target(expr)
            }
            (ParamMode::ByRef | ParamMode::OptionalByRef(_), Expr::FuncCall { name, args })
            | (ParamMode::DefaultByRef, Expr::FuncCall { name, args })
                if self.is_array_variable(name) =>
            {
                Ok(Some(self.array_byref_target(name, args)?))
            }
            (ParamMode::OptionalByRef(_), _) => Ok(None),
            (ParamMode::ByRef, _) => Err(format!(
                "ByRef argument {} of '{}' must be a scalar variable, record field, or array element",
                position, procedure
            )),
            _ => Ok(None),
        }
    }

    /// Encodes an array-element lvalue for the existing statement-boundary
    /// alias layer.  Indices are evaluated once at the call site; the encoded
    /// target is never exposed as a user variable.
    pub(super) fn array_byref_target(
        &mut self,
        name: &str,
        args: &[Expr],
    ) -> Result<String, String> {
        let indices = self.eval_array_indices(args)?;
        let owner = if self
            .variables
            .get(name)
            .is_some_and(|value| matches!(value, Variant::Array(_) | Variant::VbaArray(_)))
        {
            format!("l:{name}")
        } else if let Some((scope, variable)) = self.module_variable_key(name) {
            format!("m:{}:{variable}", scope.unwrap_or_default())
        } else {
            return Err(format!("'{name}' is not an array"));
        };
        Ok(format!(
            "{BYREF_ARRAY_PREFIX}{owner}|{}",
            indices
                .iter()
                .map(i64::to_string)
                .collect::<Vec<_>>()
                .join(",")
        ))
    }

    pub(super) fn record_byref_target(&mut self, expr: &Expr) -> Result<Option<String>, String> {
        match expr {
            Expr::RecordGet { var, field } => {
                if let Some(ObjectRef::Class(id)) = self.object_variable_ref(var)
                    && self
                        .class_property_for(id, field, PropertyKind::Get, None)
                        .is_ok()
                {
                    return Ok(Some(format!("{BYREF_PROPERTY_PREFIX}{id}|{field}")));
                }
                if matches!(self.variables.get(var), Some(Variant::Record(_))) {
                    return Ok(Some(format!("{BYREF_RECORD_PREFIX}l:{var}|{field}")));
                }
                if let Some((scope, name)) = self.module_variable_key(var)
                    && matches!(
                        self.module_variables.get(&(scope.clone(), name.clone())),
                        Some(Variant::Record(_))
                    )
                {
                    return Ok(Some(format!(
                        "{BYREF_RECORD_PREFIX}m:{}:{name}|{field}",
                        scope.unwrap_or_default()
                    )));
                }
                Err(format!("'{var}' is not a record"))
            }
            Expr::RecordGetNested { var, fields } => {
                let path = fields.join(".");
                if matches!(self.variables.get(var), Some(Variant::Record(_))) {
                    return Ok(Some(format!("{BYREF_RECORD_PREFIX}l:{var}|{path}")));
                }
                if let Some((scope, name)) = self.module_variable_key(var)
                    && matches!(
                        self.module_variables.get(&(scope.clone(), name.clone())),
                        Some(Variant::Record(_))
                    )
                {
                    return Ok(Some(format!(
                        "{BYREF_RECORD_PREFIX}m:{}:{name}|{path}",
                        scope.unwrap_or_default()
                    )));
                }
                Err(format!("'{var}' is not a record"))
            }
            Expr::ArrayRecordGet {
                name,
                indices,
                field,
            } => {
                let is_record_array =
                    matches!(
                        self.variables.get(name),
                        Some(Variant::Array(values))
                            if values.iter().any(|value| matches!(value, Variant::Record(_)))
                    ) || matches!(self.variables.get(name), Some(Variant::VbaArray(_)));
                let module_owner = self.module_variable_key(name).and_then(|(scope, key)| {
                    (matches!(
                        self.module_variables.get(&(scope.clone(), key.clone())),
                        Some(Variant::Array(values))
                            if values.iter().any(|value| matches!(value, Variant::Record(_)))
                    ) || matches!(
                        self.module_variables.get(&(scope.clone(), key.clone())),
                        Some(Variant::VbaArray(array))
                            if array
                                .elements
                                .iter()
                                .any(|value| matches!(value, Variant::Record(_)))
                    ))
                    .then_some((scope, key))
                });
                if !is_record_array && module_owner.is_none() {
                    return Err(format!("'{name}' is not a record array"));
                }
                let indices = self.eval_array_indices(indices)?;
                let owner = if is_record_array {
                    format!("l:{name}")
                } else {
                    let (scope, key) = module_owner.expect("checked above");
                    format!("m:{}:{key}", scope.unwrap_or_default())
                };
                Ok(Some(format!(
                    "{BYREF_RECORD_ARRAY_PREFIX}{owner}|{}|{field}",
                    indices
                        .iter()
                        .map(i64::to_string)
                        .collect::<Vec<_>>()
                        .join(",")
                )))
            }
            _ => Ok(None),
        }
    }

    pub(super) fn record_byref_value(&self, target: &str) -> Option<Variant> {
        let payload = target.strip_prefix(BYREF_RECORD_PREFIX)?;
        let (owner, path) = payload.split_once('|')?;
        let mut value = if let Some(name) = owner.strip_prefix("l:") {
            self.variables.get(name)?
        } else {
            let owner = owner.strip_prefix("m:")?;
            let (scope, name) = owner.split_once(':')?;
            self.module_variables.get(&(
                Some(scope.to_string()).filter(|s| !s.is_empty()),
                name.to_string(),
            ))?
        };
        for field in path.split('.') {
            value = match value {
                Variant::Record(fields) => fields.get(field)?,
                _ => return None,
            };
        }
        Some(value.clone())
    }

    pub(super) fn record_array_byref_value(&self, target: &str) -> Option<Variant> {
        let payload = target.strip_prefix(BYREF_RECORD_ARRAY_PREFIX)?;
        let (owner_and_indices, field) = payload.rsplit_once('|')?;
        let (owner, indices) = owner_and_indices.split_once('|')?;
        let (is_local, scope, name) = if let Some(name) = owner.strip_prefix("l:") {
            (true, None, name)
        } else {
            let owner = owner.strip_prefix("m:")?;
            let (scope, name) = owner.split_once(':')?;
            (false, Some(scope), name)
        };
        let indices = indices
            .split(',')
            .map(str::parse::<i64>)
            .collect::<Result<Vec<_>, _>>()
            .ok()?;
        let values = if is_local {
            self.variables.get(name)?
        } else {
            self.module_variables.get(&(
                Some(scope.unwrap_or_default().to_string()).filter(|s| !s.is_empty()),
                name.to_string(),
            ))?
        };
        let value = match values {
            Variant::Array(values) => values.get(usize::try_from(*indices.first()?).ok()?)?,
            Variant::VbaArray(array) => array.get(&indices).ok()?,
            _ => return None,
        };
        match value {
            Variant::Record(fields) => fields.get(field).cloned(),
            _ => None,
        }
    }

    pub(super) fn parse_array_byref_target(
        target: &str,
    ) -> Option<(ByRefArrayOwner<'_>, Vec<i64>)> {
        let payload = target.strip_prefix(BYREF_ARRAY_PREFIX)?;
        let (owner, indices) = payload.rsplit_once('|')?;
        let indices = indices
            .split(',')
            .map(str::parse::<i64>)
            .collect::<Result<Vec<_>, _>>()
            .ok()?;
        let owner = if let Some(name) = owner.strip_prefix("l:") {
            ByRefArrayOwner::Local(name)
        } else {
            let module = owner.strip_prefix("m:")?;
            let (scope, name) = module.split_once(':')?;
            ByRefArrayOwner::Module((!scope.is_empty()).then_some(scope), name)
        };
        Some((owner, indices))
    }

    pub(super) fn byref_target_value(&mut self, target: &str) -> Option<Variant> {
        if let Some(payload) = target.strip_prefix(BYREF_PROPERTY_PREFIX) {
            let (id, property) = payload.split_once('|')?;
            let id = id.parse::<u64>().ok()?;
            return self.call_property_get_scalar(id, property, &[], None).ok();
        }
        if target.starts_with(BYREF_RECORD_PREFIX) {
            return self.record_byref_value(target);
        }
        if target.starts_with(BYREF_RECORD_ARRAY_PREFIX) {
            return self.record_array_byref_value(target);
        }
        let Some((owner, indices)) = Self::parse_array_byref_target(target) else {
            return self.variables.get(target).cloned();
        };
        let values = match owner {
            ByRefArrayOwner::Local(name) => self.variables.get(name),
            ByRefArrayOwner::Module(scope, name) => self
                .module_variables
                .get(&(scope.map(str::to_string), name.to_string())),
        };
        if let Some(Variant::Array(values)) = values {
            return indices
                .first()
                .and_then(|index| usize::try_from(*index).ok())
                .and_then(|index| values.get(index).cloned());
        }
        if let Some(Variant::VbaArray(array)) = values {
            return array.get(&indices).ok().cloned();
        }
        None
    }

    pub(super) fn assign_byref_target(
        &mut self,
        target: &str,
        value: Variant,
    ) -> Result<(), String> {
        if let Some(payload) = target.strip_prefix(BYREF_PROPERTY_PREFIX) {
            let (id, property) = payload
                .split_once('|')
                .ok_or_else(|| "invalid Property ByRef target".to_string())?;
            let id = id
                .parse::<u64>()
                .map_err(|_| "invalid Property ByRef target".to_string())?;
            return self.call_property_let(id, property, &[], value, None, None);
        }
        if target.starts_with(BYREF_RECORD_PREFIX) {
            let payload = target
                .strip_prefix(BYREF_RECORD_PREFIX)
                .ok_or_else(|| "invalid record ByRef target".to_string())?;
            let (owner, path) = payload
                .split_once('|')
                .ok_or_else(|| "invalid record ByRef target".to_string())?;
            let (is_local, scope, name) = if let Some(name) = owner.strip_prefix("l:") {
                (true, None, name.to_string())
            } else if let Some(owner) = owner.strip_prefix("m:") {
                let (scope, name) = owner
                    .split_once(':')
                    .ok_or_else(|| "invalid record ByRef owner".to_string())?;
                (false, Some(scope.to_string()), name.to_string())
            } else {
                return Err("unsupported record ByRef owner".to_string());
            };
            let key = (scope.clone().filter(|s| !s.is_empty()), name.clone());
            let record = if is_local {
                self.variables.get_mut(&name)
            } else {
                self.module_variables.get_mut(&key)
            }
            .ok_or_else(|| format!("'{name}' is not a record"))?;
            if !matches!(record, Variant::Record(_)) {
                return Err(format!("'{name}' is not a record"));
            }
            nested_set(
                record,
                &path.split('.').map(str::to_string).collect::<Vec<_>>(),
                value,
            );
            return Ok(());
        }
        if target.starts_with(BYREF_RECORD_ARRAY_PREFIX) {
            let payload = target
                .strip_prefix(BYREF_RECORD_ARRAY_PREFIX)
                .ok_or_else(|| "invalid record-array ByRef target".to_string())?;
            let (owner_and_indices, field) = payload
                .rsplit_once('|')
                .ok_or_else(|| "invalid record-array ByRef target".to_string())?;
            let (owner, indices) = owner_and_indices
                .split_once('|')
                .ok_or_else(|| "invalid record-array ByRef target".to_string())?;
            let (is_local, scope, name) = if let Some(name) = owner.strip_prefix("l:") {
                (true, None, name.to_string())
            } else if let Some(owner) = owner.strip_prefix("m:") {
                let (scope, name) = owner
                    .split_once(':')
                    .ok_or_else(|| "invalid record-array ByRef owner".to_string())?;
                (false, Some(scope.to_string()), name.to_string())
            } else {
                return Err("unsupported record-array ByRef owner".to_string());
            };
            let key = (scope.clone().filter(|s| !s.is_empty()), name.clone());
            let indices = indices
                .split(',')
                .map(str::parse::<i64>)
                .collect::<Result<Vec<_>, _>>()
                .map_err(|_| "invalid record-array ByRef index".to_string())?;
            let array = if is_local {
                self.variables.get_mut(&name)
            } else {
                self.module_variables.get_mut(&key)
            }
            .ok_or_else(|| format!("'{name}' is not a record array"))?;
            let record = match array {
                Variant::Array(values) => values
                    .get_mut(
                        usize::try_from(*indices.first().ok_or("missing index")?)
                            .map_err(|_| "Subscript out of range")?,
                    )
                    .ok_or_else(|| "Subscript out of range".to_string())?,
                Variant::VbaArray(array) => {
                    let index = array
                        .linear_index(&indices)
                        .map_err(|_| "Subscript out of range".to_string())?;
                    array
                        .elements
                        .get_mut(index)
                        .ok_or_else(|| "Subscript out of range".to_string())?
                }
                _ => return Err(format!("'{name}' is not a record array")),
            };
            let Variant::Record(fields) = record else {
                return Err("record-array element is not a record".to_string());
            };
            fields.insert(field.to_string(), value);
            return Ok(());
        }
        let Some((owner, indices)) = Self::parse_array_byref_target(target) else {
            return self.assign_scalar_variable(target, value);
        };
        self.charge_retained(&value)?;
        let (name, is_local) = match owner {
            ByRefArrayOwner::Local(name) => (name, true),
            ByRefArrayOwner::Module(_, name) => (name, false),
        };
        if is_local {
            let Some(existing) = self.variables.get_mut(name) else {
                return Err(format!("'{name}' is not an array"));
            };
            match existing {
                Variant::Array(values) => {
                    let index = indices
                        .first()
                        .and_then(|index| usize::try_from(*index).ok())
                        .ok_or_else(|| "Subscript out of range".to_string())?;
                    let slot = values
                        .get_mut(index)
                        .ok_or_else(|| "Subscript out of range".to_string())?;
                    *slot = value;
                    return Ok(());
                }
                Variant::VbaArray(array) => {
                    let index = array.linear_index(&indices)?;
                    array.elements[index] = value;
                    return Ok(());
                }
                _ => {}
            }
        }
        let ByRefArrayOwner::Module(scope, name) = owner else {
            return Err(format!("'{name}' is not an array"));
        };
        let key = (scope.map(str::to_string), name.to_string());
        match self.module_variables.get_mut(&key) {
            Some(Variant::Array(values)) => {
                let index = indices
                    .first()
                    .and_then(|index| usize::try_from(*index).ok())
                    .ok_or_else(|| "Subscript out of range".to_string())?;
                let slot = values
                    .get_mut(index)
                    .ok_or_else(|| "Subscript out of range".to_string())?;
                *slot = value;
                Ok(())
            }
            Some(Variant::VbaArray(array)) => {
                let index = array.linear_index(&indices)?;
                array.elements[index] = value;
                Ok(())
            }
            _ => Err(format!("'{name}' is not an array")),
        }
    }

    pub(super) fn assign_declared_byref_target(
        &mut self,
        target: &str,
        value: Variant,
        type_name: Option<&str>,
    ) -> Result<(), String> {
        let value = coerce_declared_argument(value, type_name)?;
        self.assign_byref_target(target, value)
    }

    /// The ByRef parameters whose target can change while the callee runs
    /// without going through the parameter: a module variable, a field or
    /// element, or one passed twice. Every statement copies those both
    /// ways. A local of the caller passed once is out of the callee's reach,
    /// so it is only written back on return.
    pub(super) fn shared_byref_targets(
        &self,
        params: &[String],
        targets: &[Option<String>],
    ) -> HashMap<String, String> {
        let caller = self.suspended_frames.last();
        params
            .iter()
            .zip(targets)
            .filter_map(|(param, target)| {
                let target = target.as_ref()?;
                let private = caller.is_some_and(|frame| frame.variables.contains_key(target))
                    && targets.iter().flatten().filter(|&t| t == target).count() == 1;
                (!private).then(|| (param.clone(), target.clone()))
            })
            .collect()
    }

    pub(super) fn call_sub_def(&mut self, sub: &SubDef, args: &[Variant]) -> Result<(), String> {
        self.call_sub_def_with_bindings(
            sub,
            args.to_vec(),
            &vec![None; sub.params.len()],
            &HashSet::new(),
        )
    }

    /// Calls a user Sub from expression arguments while retaining the
    /// caller's scalar lvalues for the ByRef write-back path. This is kept
    /// separate from the legacy value-only entry used by events and hand-built
    /// VM calls until functions, properties, arrays, and object references all
    /// share the same binder.
    pub(super) fn call_sub_def_exprs(&mut self, sub: &SubDef, args: &[Expr]) -> Result<(), String> {
        if sub
            .param_types
            .iter()
            .flatten()
            .any(|type_name| self.is_object_type_name(Some(type_name)))
        {
            return self.call_sub_def_exprs_with_objects(sub, args);
        }
        let normalized_args = normalize_named_args(&sub.params, &sub.param_modes, args)
            .map_err(|message| self.argument_failure(&sub.name, 0, None, message))?;
        let args = &normalized_args[..];
        let has_param_array = sub
            .param_modes
            .iter()
            .any(|mode| matches!(*mode, ParamMode::ParamArray));
        let required = sub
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
        if args.len() < required || (!has_param_array && args.len() > sub.params.len()) {
            return Err(self.argument_failure(
                &sub.name,
                0,
                None,
                format!(
                    "'{}' expects {} argument(s), got {}",
                    sub.name,
                    required,
                    args.len()
                ),
            ));
        }
        let mut values = Vec::with_capacity(args.len());
        let mut targets = Vec::with_capacity(args.len());
        let mut missing = HashSet::new();
        let mut arg_index = 0;
        for (index, mode) in sub.param_modes.iter().enumerate() {
            if matches!(mode, ParamMode::ParamArray) {
                let rest = args[arg_index..]
                    .iter()
                    .map(|expr| self.eval_expr(expr))
                    .collect::<Result<Vec<_>, _>>()?;
                values.push(Variant::Array(rest.into()));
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
                    self.argument_failure(
                        &sub.name,
                        index + 1,
                        sub.params.get(index).map(String::as_str),
                        format!("missing required argument {} of '{}'", index + 1, sub.name),
                    )
                })?;
                let value = match default {
                    Some(default) => self.eval_expr(default)?,
                    None => Self::default_module_variable(
                        sub.param_types.get(index).and_then(Option::as_deref),
                    ),
                };
                values.push(self.coerce_call_argument(
                    &sub.name,
                    index + 1,
                    sub.params.get(index).map(String::as_str),
                    value,
                    sub.param_types.get(index).and_then(Option::as_deref),
                )?);
                targets.push(None);
                missing.insert(sub.params[index].clone());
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
                    self.argument_failure(
                        &sub.name,
                        index + 1,
                        sub.params.get(index).map(String::as_str),
                        format!("missing required argument {} of '{}'", index + 1, sub.name),
                    )
                })?;
                let value = match default {
                    Some(default) => self.eval_expr(default)?,
                    None => Self::default_module_variable(
                        sub.param_types.get(index).and_then(Option::as_deref),
                    ),
                };
                values.push(self.coerce_call_argument(
                    &sub.name,
                    index + 1,
                    sub.params.get(index).map(String::as_str),
                    value,
                    sub.param_types.get(index).and_then(Option::as_deref),
                )?);
                targets.push(None);
                missing.insert(sub.params[index].clone());
                arg_index += 1;
                continue;
            }
            let mode = sub
                .param_modes
                .get(index)
                .cloned()
                .unwrap_or(ParamMode::DefaultByRef);
            let target = self
                .scalar_byref_target(&mode, expr, &sub.name, index + 1)
                .map_err(|message| {
                    self.argument_failure(
                        &sub.name,
                        index + 1,
                        sub.params.get(index).map(String::as_str),
                        message,
                    )
                })?;
            let value = self.eval_expr(expr)?;
            values.push(self.coerce_call_argument(
                &sub.name,
                index + 1,
                sub.params.get(index).map(String::as_str),
                value,
                sub.param_types.get(index).and_then(Option::as_deref),
            )?);
            targets.push(target);
            arg_index += 1;
        }
        self.call_sub_def_with_bindings(sub, values, &targets, &missing)
    }

    /// Object-aware binder for ordinary (standard-module) Subs.  The legacy
    /// value-only path above remains for scalar-only calls, while this path
    /// keeps object references out of `Variant` and mirrors class-method
    /// binding: object ByRef arguments alias the caller's object slot and a
    /// replacement such as `Set value = New Child` is written back by
    /// identity after the callee returns.
    pub(super) fn call_sub_def_exprs_with_objects(
        &mut self,
        sub: &SubDef,
        args: &[Expr],
    ) -> Result<(), String> {
        self.check_call_depth()?;
        let normalized_args = normalize_named_args(&sub.params, &sub.param_modes, args)
            .map_err(|message| self.argument_failure(&sub.name, 0, None, message))?;
        let args = &normalized_args[..];
        let has_param_array = sub
            .param_modes
            .iter()
            .any(|mode| matches!(*mode, ParamMode::ParamArray));
        let required = sub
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
        if args.len() < required || (!has_param_array && args.len() > sub.params.len()) {
            return Err(self.argument_failure(
                &sub.name,
                0,
                None,
                format!(
                    "'{}' expects at least {} argument(s), got {}",
                    sub.name,
                    required,
                    args.len()
                ),
            ));
        }

        let mut values = Vec::with_capacity(sub.params.len());
        let mut scalar_targets = Vec::with_capacity(sub.params.len());
        let mut object_targets = Vec::with_capacity(sub.params.len());
        let mut missing = HashSet::new();
        let mut arg_index = 0usize;
        for (index, mode) in sub.param_modes.iter().enumerate() {
            if matches!(mode, ParamMode::ParamArray) {
                let rest = args[arg_index..]
                    .iter()
                    .map(|expr| self.eval_expr(expr))
                    .collect::<Result<Vec<_>, _>>()?;
                values.push(RuntimeArg::Scalar(Variant::Array(rest.into())));
                scalar_targets.push(None);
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
                    self.argument_failure(
                        &sub.name,
                        index + 1,
                        sub.params.get(index).map(String::as_str),
                        format!("missing required argument {} of '{}'", index + 1, sub.name),
                    )
                })?;
                let type_name = sub.param_types.get(index).and_then(Option::as_deref);
                values.push(self.omitted_optional_arg(default, type_name)?);
                scalar_targets.push(None);
                object_targets.push(None);
                missing.insert(sub.params[index].clone());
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
                    self.argument_failure(
                        &sub.name,
                        index + 1,
                        sub.params.get(index).map(String::as_str),
                        format!("missing required argument {} of '{}'", index + 1, sub.name),
                    )
                })?;
                let type_name = sub.param_types.get(index).and_then(Option::as_deref);
                values.push(self.omitted_optional_arg(default, type_name)?);
                scalar_targets.push(None);
                object_targets.push(None);
                missing.insert(sub.params[index].clone());
                arg_index += 1;
                continue;
            }

            let type_name = sub.param_types.get(index).and_then(Option::as_deref);
            let (scalar_target, object_target) = if self.is_object_type_name(type_name) {
                let target = match (mode, expr) {
                    (ParamMode::ByRef | ParamMode::OptionalByRef(_), Expr::Var(name))
                    | (ParamMode::DefaultByRef, Expr::Var(name)) => Some(name.clone()),
                    (ParamMode::OptionalByRef(_), _) => None,
                    (ParamMode::ByRef, _) => {
                        return Err(self.argument_failure(
                            &sub.name,
                            index + 1,
                            sub.params.get(index).map(String::as_str),
                            format!(
                                "ByRef object argument {} of '{}' must be an object variable",
                                index + 1,
                                sub.name
                            ),
                        ));
                    }
                    _ => None,
                };
                (None, target)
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
                        return Err(self.argument_failure(
                            &sub.name,
                            index + 1,
                            sub.params.get(index).map(String::as_str),
                            format!(
                                "ByRef argument {} of '{}' must be a scalar variable or array element",
                                index + 1,
                                sub.name
                            ),
                        ));
                    }
                    _ => None,
                };
                (target, None)
            };
            values.push(self.eval_runtime_arg(expr, type_name)?);
            scalar_targets.push(scalar_target);
            object_targets.push(object_target);
            arg_index += 1;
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

        let previous_module_scope = self.current_module_scope.clone();
        let previous_option_compare = self.option_compare;
        self.current_module_scope = sub.module_name.clone();
        if let Some(module) = sub.module_name.as_deref()
            && let Some(mode) = self.option_compare_by_module.get(&module.to_lowercase())
        {
            self.option_compare = *mode;
        }
        self.call_stack.push(CallFrame {
            procedure_name: sub.name.clone(),
            error_mode: ErrorMode::Disabled,
        });
        if self.tracing() {
            self.record_trace("entry", None, format!("Sub {}", sub.name));
        }
        self.byref_aliases
            .push(self.shared_byref_targets(&sub.params, &scalar_targets));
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
        self.missing_parameter_frames.push(missing);
        let result = self.exec_body(&sub.body, |flag| matches!(flag, ExitKind::Sub));
        self.missing_parameter_frames.pop();
        self.object_byref_aliases.pop();
        self.byref_aliases.pop();
        if self.tracing() {
            self.record_trace(
                if result.is_ok() { "exit" } else { "failure" },
                self.current_span,
                format!("Sub {}", sub.name),
            );
        }
        self.call_stack.pop();
        self.current_module_scope = previous_module_scope;
        self.option_compare = previous_option_compare;

        let updated_scalar: Vec<Option<Variant>> = sub
            .params
            .iter()
            .map(|name| self.variables.get(name).cloned())
            .collect();
        let updated_object: Vec<Option<ObjectRef>> = sub
            .params
            .iter()
            .map(|name| self.object_variables.get(name).cloned())
            .collect();
        self.leave_local_frame(entered_frame);
        for (index, target) in scalar_targets.iter().enumerate() {
            if let Some(target) = target
                && let Some(value) = updated_scalar.get(index).and_then(Option::clone)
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
                && let Some(value) = updated_object.get(index).and_then(Option::clone)
            {
                self.assign_object_variable(target.clone(), value)?;
            }
        }
        result
    }

    pub(super) fn call_sub_def_with_bindings(
        &mut self,
        sub: &SubDef,
        args: Vec<Variant>,
        byref_targets: &[Option<String>],
        missing: &HashSet<String>,
    ) -> Result<(), String> {
        self.check_call_depth()?;
        for value in &args {
            self.check_variant_budget(value)?;
        }
        let entered_frame = self.enter_local_frame();
        for (p, v) in sub.params.iter().zip(args) {
            self.variables.insert(p.clone(), v);
        }
        // A fresh frame per call — real VBA's `On Error` scope is the
        // procedure, not the call site, so this callee starts with no
        // active handler regardless of what the caller's own frame has set
        // (see `exec_body`'s doc comment). Popped before propagating any
        // error, so the caller's own frame is what a failure that escapes
        // this call is actually checked against.
        self.call_stack.push(CallFrame {
            procedure_name: sub.name.clone(),
            error_mode: ErrorMode::Disabled,
        });
        if self.tracing() {
            self.record_trace("entry", None, format!("Sub {}", sub.name));
        }
        let previous_module_scope = self.current_module_scope.clone();
        let previous_option_compare = self.option_compare;
        self.current_module_scope = sub.module_name.clone();
        if let Some(module) = sub.module_name.as_deref()
            && let Some(mode) = self.option_compare_by_module.get(&module.to_lowercase())
        {
            self.option_compare = *mode;
        }
        self.missing_parameter_frames.push(missing.clone());
        self.byref_aliases
            .push(self.shared_byref_targets(&sub.params, byref_targets));
        self.active_static_names.push(Vec::new());
        let result = self.exec_body(&sub.body, |f| matches!(f, ExitKind::Sub));
        if self.tracing() {
            self.record_trace(
                if result.is_ok() { "exit" } else { "failure" },
                self.current_span,
                format!("Sub {}", sub.name),
            );
        }
        let static_names = self.active_static_names.pop().unwrap_or_default();
        for name in static_names {
            if let Some(value) = self.variables.get(&name).cloned() {
                self.static_variables
                    .insert((sub.name.clone(), name), value);
            }
        }
        self.missing_parameter_frames.pop();
        self.byref_aliases.pop();
        self.current_module_scope = previous_module_scope;
        self.option_compare = previous_option_compare;
        self.call_stack.pop();
        // The frame is dropped next, so the values are moved out of it.
        let mut updated: Vec<Option<Variant>> = sub
            .params
            .iter()
            .enumerate()
            .map(|(index, name)| {
                byref_targets.get(index)?.as_ref()?;
                self.variables.remove(name)
            })
            .collect();
        self.leave_local_frame(entered_frame);
        for (index, target) in byref_targets.iter().enumerate() {
            if let Some(target) = target
                && let Some(value) = updated.get_mut(index).and_then(Option::take)
            {
                self.assign_declared_byref_target(
                    target,
                    value,
                    sub.param_types.get(index).and_then(Option::as_deref),
                )?;
            }
        }
        result
    }

    pub(super) fn call_func_object_expr(
        &mut self,
        func: &FuncDef,
        args: &[Expr],
    ) -> Result<ObjectRef, String> {
        self.check_call_depth()?;
        let return_type = func
            .return_type
            .as_deref()
            .filter(|type_name| self.is_object_type_name(Some(type_name)))
            .ok_or_else(|| format!("Function '{}' does not return an object", func.name))?
            .to_string();
        let normalized_args = normalize_named_args(&func.params, &func.param_modes, args)
            .map_err(|message| self.argument_failure(&func.name, 0, None, message))?;
        let args = &normalized_args[..];
        let has_param_array = func
            .param_modes
            .iter()
            .any(|mode| matches!(*mode, ParamMode::ParamArray));
        let required = func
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
        if args.len() < required || (!has_param_array && args.len() > func.params.len()) {
            return Err(self.argument_failure(
                &func.name,
                0,
                None,
                format!(
                    "'{}' expects at least {} argument(s), got {}",
                    func.name,
                    required,
                    args.len()
                ),
            ));
        }
        let mut values = Vec::with_capacity(func.params.len());
        let mut scalar_targets = Vec::with_capacity(func.params.len());
        let mut object_targets = Vec::with_capacity(func.params.len());
        let mut missing = HashSet::new();
        let mut arg_index = 0usize;
        for (index, mode) in func.param_modes.iter().enumerate() {
            if matches!(mode, ParamMode::ParamArray) {
                let rest = args[arg_index..]
                    .iter()
                    .map(|expr| self.eval_expr(expr))
                    .collect::<Result<Vec<_>, _>>()?;
                values.push(RuntimeArg::Scalar(Variant::Array(rest.into())));
                scalar_targets.push(None);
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
                    self.argument_failure(
                        &func.name,
                        index + 1,
                        func.params.get(index).map(String::as_str),
                        format!("missing required argument {} of '{}'", index + 1, func.name),
                    )
                })?;
                let type_name = func.param_types.get(index).and_then(Option::as_deref);
                values.push(self.omitted_optional_arg(default, type_name)?);
                scalar_targets.push(None);
                object_targets.push(None);
                missing.insert(func.params[index].clone());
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
                    self.argument_failure(
                        &func.name,
                        index + 1,
                        func.params.get(index).map(String::as_str),
                        format!("missing required argument {} of '{}'", index + 1, func.name),
                    )
                })?;
                let type_name = func.param_types.get(index).and_then(Option::as_deref);
                values.push(self.omitted_optional_arg(default, type_name)?);
                scalar_targets.push(None);
                object_targets.push(None);
                missing.insert(func.params[index].clone());
                arg_index += 1;
                continue;
            }
            let type_name = func.param_types.get(index).and_then(Option::as_deref);
            let (scalar_target, object_target) = if self.is_object_type_name(type_name) {
                let target = match (mode, expr) {
                    (ParamMode::ByRef | ParamMode::OptionalByRef(_), Expr::Var(name))
                    | (ParamMode::DefaultByRef, Expr::Var(name)) => Some(name.clone()),
                    (ParamMode::OptionalByRef(_), _) => None,
                    (ParamMode::ByRef, _) => {
                        return Err(self.argument_failure(
                            &func.name,
                            index + 1,
                            func.params.get(index).map(String::as_str),
                            format!(
                                "ByRef object argument {} of '{}' must be an object variable",
                                index + 1,
                                func.name
                            ),
                        ));
                    }
                    _ => None,
                };
                (None, target)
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
                        return Err(self.argument_failure(
                            &func.name,
                            index + 1,
                            func.params.get(index).map(String::as_str),
                            format!(
                                "ByRef argument {} of '{}' must be a scalar variable or array element",
                                index + 1,
                                func.name
                            ),
                        ));
                    }
                    _ => None,
                };
                (target, None)
            };
            values.push(self.eval_runtime_arg(expr, type_name)?);
            scalar_targets.push(scalar_target);
            object_targets.push(object_target);
            arg_index += 1;
        }

        let entered_frame = self.enter_local_frame();
        for (index, (name, value)) in func.params.iter().zip(values).enumerate() {
            match value {
                RuntimeArg::Scalar(value) => {
                    self.variables.insert(name.clone(), value);
                }
                RuntimeArg::Object(value) => {
                    self.object_variables.insert(name.clone(), value);
                    if let Some(type_name) = func.param_types[index].clone() {
                        self.object_variable_types.insert(name.clone(), type_name);
                    }
                }
            }
        }
        let return_name = func.name.clone();
        self.object_variable_types
            .insert(return_name.clone(), return_type);
        let previous_module_scope = self.current_module_scope.clone();
        let previous_option_compare = self.option_compare;
        self.current_module_scope = func.module_name.clone();
        if let Some(module) = func.module_name.as_deref()
            && let Some(mode) = self.option_compare_by_module.get(&module.to_lowercase())
        {
            self.option_compare = *mode;
        }
        self.call_stack.push(CallFrame {
            procedure_name: return_name.clone(),
            error_mode: ErrorMode::Disabled,
        });
        if self.tracing() {
            self.record_trace("entry", None, format!("Function {}", func.name));
        }
        self.byref_aliases
            .push(self.shared_byref_targets(&func.params, &scalar_targets));
        self.object_byref_aliases.push(
            object_targets
                .iter()
                .enumerate()
                .filter_map(|(index, target)| {
                    target
                        .as_ref()
                        .map(|target| (func.params[index].clone(), target.clone()))
                })
                .collect(),
        );
        self.missing_parameter_frames.push(missing);
        let result = self.exec_body(&func.body, |flag| {
            matches!(flag, ExitKind::Function | ExitKind::Sub)
        });
        self.missing_parameter_frames.pop();
        self.object_byref_aliases.pop();
        self.byref_aliases.pop();
        if self.tracing() {
            self.record_trace(
                if result.is_ok() { "exit" } else { "failure" },
                self.current_span,
                format!("Function {}", func.name),
            );
        }
        self.call_stack.pop();
        self.current_module_scope = previous_module_scope;
        self.option_compare = previous_option_compare;

        let return_value = self
            .object_variables
            .remove(&return_name)
            .unwrap_or(ObjectRef::Nothing);
        let updated_scalar: Vec<Option<Variant>> = func
            .params
            .iter()
            .map(|name| self.variables.get(name).cloned())
            .collect();
        let updated_object: Vec<Option<ObjectRef>> = func
            .params
            .iter()
            .map(|name| self.object_variables.get(name).cloned())
            .collect();
        self.leave_local_frame(entered_frame);
        for (index, target) in scalar_targets.iter().enumerate() {
            if let Some(target) = target
                && let Some(value) = updated_scalar.get(index).and_then(Option::clone)
            {
                self.assign_declared_byref_target(
                    target,
                    value,
                    func.param_types.get(index).and_then(Option::as_deref),
                )?;
            }
        }
        for (index, target) in object_targets.iter().enumerate() {
            if let Some(target) = target
                && let Some(value) = updated_object.get(index).and_then(Option::clone)
            {
                self.assign_object_variable(target.clone(), value)?;
            }
        }
        result.map(|()| return_value)
    }

    pub(super) fn call_func_def_exprs(
        &mut self,
        func: &FuncDef,
        args: &[Expr],
    ) -> Result<Variant, String> {
        if func
            .param_types
            .iter()
            .flatten()
            .any(|type_name| self.is_object_type_name(Some(type_name)))
        {
            return self.call_func_def_exprs_with_objects(func, args);
        }
        let normalized_args = normalize_named_args(&func.params, &func.param_modes, args)
            .map_err(|message| self.argument_failure(&func.name, 0, None, message))?;
        let args = &normalized_args[..];
        let has_param_array = func
            .param_modes
            .iter()
            .any(|mode| matches!(*mode, ParamMode::ParamArray));
        let required = func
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
        if args.len() < required || (!has_param_array && args.len() > func.params.len()) {
            return Err(self.argument_failure(
                &func.name,
                0,
                None,
                format!(
                    "'{}' expects {} argument(s), got {}",
                    func.name,
                    required,
                    args.len()
                ),
            ));
        }
        let mut values = Vec::with_capacity(args.len());
        let mut targets = Vec::with_capacity(args.len());
        let mut missing = HashSet::new();
        let mut arg_index = 0;
        for (index, mode) in func.param_modes.iter().enumerate() {
            if matches!(mode, ParamMode::ParamArray) {
                let rest = args[arg_index..]
                    .iter()
                    .map(|expr| self.eval_expr(expr))
                    .collect::<Result<Vec<_>, _>>()?;
                values.push(Variant::Array(rest.into()));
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
                    self.argument_failure(
                        &func.name,
                        index + 1,
                        func.params.get(index).map(String::as_str),
                        format!("missing required argument {} of '{}'", index + 1, func.name),
                    )
                })?;
                let value = match default {
                    Some(default) => self.eval_expr(default)?,
                    None => Self::default_module_variable(
                        func.param_types.get(index).and_then(Option::as_deref),
                    ),
                };
                values.push(self.coerce_call_argument(
                    &func.name,
                    index + 1,
                    func.params.get(index).map(String::as_str),
                    value,
                    func.param_types.get(index).and_then(Option::as_deref),
                )?);
                targets.push(None);
                missing.insert(func.params[index].clone());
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
                    self.argument_failure(
                        &func.name,
                        index + 1,
                        func.params.get(index).map(String::as_str),
                        format!("missing required argument {} of '{}'", index + 1, func.name),
                    )
                })?;
                let value = match default {
                    Some(default) => self.eval_expr(default)?,
                    None => Self::default_module_variable(
                        func.param_types.get(index).and_then(Option::as_deref),
                    ),
                };
                values.push(self.coerce_call_argument(
                    &func.name,
                    index + 1,
                    func.params.get(index).map(String::as_str),
                    value,
                    func.param_types.get(index).and_then(Option::as_deref),
                )?);
                targets.push(None);
                missing.insert(func.params[index].clone());
                arg_index += 1;
                continue;
            }
            let mode = func
                .param_modes
                .get(index)
                .cloned()
                .unwrap_or(ParamMode::DefaultByRef);
            let target = self
                .scalar_byref_target(&mode, expr, &func.name, index + 1)
                .map_err(|message| {
                    self.argument_failure(
                        &func.name,
                        index + 1,
                        func.params.get(index).map(String::as_str),
                        message,
                    )
                })?;
            let value = self.eval_expr(expr)?;
            values.push(self.coerce_call_argument(
                &func.name,
                index + 1,
                func.params.get(index).map(String::as_str),
                value,
                func.param_types.get(index).and_then(Option::as_deref),
            )?);
            targets.push(target);
            arg_index += 1;
        }
        self.call_func_def_with_bindings(func, values, &targets, &missing)
    }

    /// Variant-returning Function counterpart to
    /// `call_sub_def_exprs_with_objects`. Object parameters must be kept in
    /// `object_variables`; treating them as ordinary Variants makes a
    /// standard-module Function fail before its body can inspect or mutate an
    /// object. The return slot remains scalar here. Object-returning Functions
    /// are intentionally handled by the separate `Set`/`ObjectExpr` path.
    pub(super) fn call_func_def_exprs_with_objects(
        &mut self,
        func: &FuncDef,
        args: &[Expr],
    ) -> Result<Variant, String> {
        self.check_call_depth()?;
        let normalized_args = normalize_named_args(&func.params, &func.param_modes, args)
            .map_err(|message| self.argument_failure(&func.name, 0, None, message))?;
        let args = &normalized_args[..];
        let has_param_array = func
            .param_modes
            .iter()
            .any(|mode| matches!(*mode, ParamMode::ParamArray));
        let required = func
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
        if args.len() < required || (!has_param_array && args.len() > func.params.len()) {
            return Err(self.argument_failure(
                &func.name,
                0,
                None,
                format!(
                    "'{}' expects at least {} argument(s), got {}",
                    func.name,
                    required,
                    args.len()
                ),
            ));
        }

        let mut values = Vec::with_capacity(func.params.len());
        let mut scalar_targets = Vec::with_capacity(func.params.len());
        let mut object_targets = Vec::with_capacity(func.params.len());
        let mut missing = HashSet::new();
        let mut arg_index = 0usize;
        for (index, mode) in func.param_modes.iter().enumerate() {
            if matches!(mode, ParamMode::ParamArray) {
                let rest = args[arg_index..]
                    .iter()
                    .map(|expr| self.eval_expr(expr))
                    .collect::<Result<Vec<_>, _>>()?;
                values.push(RuntimeArg::Scalar(Variant::Array(rest.into())));
                scalar_targets.push(None);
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
                    self.argument_failure(
                        &func.name,
                        index + 1,
                        func.params.get(index).map(String::as_str),
                        format!("missing required argument {} of '{}'", index + 1, func.name),
                    )
                })?;
                let type_name = func.param_types.get(index).and_then(Option::as_deref);
                values.push(self.omitted_optional_arg(default, type_name)?);
                scalar_targets.push(None);
                object_targets.push(None);
                missing.insert(func.params[index].clone());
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
                    self.argument_failure(
                        &func.name,
                        index + 1,
                        func.params.get(index).map(String::as_str),
                        format!("missing required argument {} of '{}'", index + 1, func.name),
                    )
                })?;
                let type_name = func.param_types.get(index).and_then(Option::as_deref);
                values.push(self.omitted_optional_arg(default, type_name)?);
                scalar_targets.push(None);
                object_targets.push(None);
                missing.insert(func.params[index].clone());
                arg_index += 1;
                continue;
            }

            let type_name = func.param_types.get(index).and_then(Option::as_deref);
            let (scalar_target, object_target) = if self.is_object_type_name(type_name) {
                let target = match (mode, expr) {
                    (ParamMode::ByRef | ParamMode::OptionalByRef(_), Expr::Var(name))
                    | (ParamMode::DefaultByRef, Expr::Var(name)) => Some(name.clone()),
                    (ParamMode::OptionalByRef(_), _) => None,
                    (ParamMode::ByRef, _) => {
                        return Err(self.argument_failure(
                            &func.name,
                            index + 1,
                            func.params.get(index).map(String::as_str),
                            format!(
                                "ByRef object argument {} of '{}' must be an object variable",
                                index + 1,
                                func.name
                            ),
                        ));
                    }
                    _ => None,
                };
                (None, target)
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
                        return Err(self.argument_failure(
                            &func.name,
                            index + 1,
                            func.params.get(index).map(String::as_str),
                            format!(
                                "ByRef argument {} of '{}' must be a scalar variable or array element",
                                index + 1,
                                func.name
                            ),
                        ));
                    }
                    _ => None,
                };
                (target, None)
            };
            values.push(self.eval_runtime_arg(expr, type_name)?);
            scalar_targets.push(scalar_target);
            object_targets.push(object_target);
            arg_index += 1;
        }

        let entered_frame = self.enter_local_frame();
        for (index, (name, value)) in func.params.iter().zip(values).enumerate() {
            match value {
                RuntimeArg::Scalar(value) => {
                    self.variables.insert(name.clone(), value);
                }
                RuntimeArg::Object(value) => {
                    self.object_variables.insert(name.clone(), value);
                    if let Some(type_name) = func.param_types[index].clone() {
                        self.object_variable_types.insert(name.clone(), type_name);
                    }
                }
            }
        }
        let return_name = func.name.clone();
        // the return value starts as its type's default, so the body can
        // read it before assigning (`F = F + x`) and an unassigned Long is 0
        self.variables.insert(
            return_name.clone(),
            Self::default_module_variable(func.return_type.as_deref()),
        );
        let previous_module_scope = self.current_module_scope.clone();
        let previous_option_compare = self.option_compare;
        self.current_module_scope = func.module_name.clone();
        if let Some(module) = func.module_name.as_deref()
            && let Some(mode) = self.option_compare_by_module.get(&module.to_lowercase())
        {
            self.option_compare = *mode;
        }
        self.call_stack.push(CallFrame {
            procedure_name: return_name.clone(),
            error_mode: ErrorMode::Disabled,
        });
        if self.tracing() {
            self.record_trace("entry", None, format!("Function {}", func.name));
        }
        self.byref_aliases
            .push(self.shared_byref_targets(&func.params, &scalar_targets));
        self.object_byref_aliases.push(
            object_targets
                .iter()
                .enumerate()
                .filter_map(|(index, target)| {
                    target
                        .as_ref()
                        .map(|target| (func.params[index].clone(), target.clone()))
                })
                .collect(),
        );
        self.missing_parameter_frames.push(missing);
        let result = self.exec_body(&func.body, |flag| {
            matches!(flag, ExitKind::Function | ExitKind::Sub)
        });
        self.missing_parameter_frames.pop();
        self.object_byref_aliases.pop();
        self.byref_aliases.pop();
        if self.tracing() {
            self.record_trace(
                if result.is_ok() { "exit" } else { "failure" },
                self.current_span,
                format!("Function {}", func.name),
            );
        }
        self.call_stack.pop();
        self.current_module_scope = previous_module_scope;
        self.option_compare = previous_option_compare;

        let return_value = self
            .variables
            .remove(&return_name)
            .unwrap_or(Variant::Empty);
        let updated_scalar: Vec<Option<Variant>> = func
            .params
            .iter()
            .map(|name| self.variables.get(name).cloned())
            .collect();
        let updated_object: Vec<Option<ObjectRef>> = func
            .params
            .iter()
            .map(|name| self.object_variables.get(name).cloned())
            .collect();
        self.leave_local_frame(entered_frame);
        for (index, target) in scalar_targets.iter().enumerate() {
            if let Some(target) = target
                && let Some(value) = updated_scalar.get(index).and_then(Option::clone)
            {
                self.assign_declared_byref_target(
                    target,
                    value,
                    func.param_types.get(index).and_then(Option::as_deref),
                )?;
            }
        }
        for (index, target) in object_targets.iter().enumerate() {
            if let Some(target) = target
                && let Some(value) = updated_object.get(index).and_then(Option::clone)
            {
                self.assign_object_variable(target.clone(), value)?;
            }
        }
        result.map(|()| return_value)
    }

    pub(super) fn call_func_def_with_bindings(
        &mut self,
        func: &FuncDef,
        args: Vec<Variant>,
        byref_targets: &[Option<String>],
        missing: &HashSet<String>,
    ) -> Result<Variant, String> {
        self.check_call_depth()?;
        for value in &args {
            self.check_variant_budget(value)?;
        }
        let entered_frame = self.enter_local_frame();
        for (p, v) in func.params.iter().zip(args) {
            self.variables.insert(p.clone(), v);
        }
        let ret_name = func.name.clone();
        self.variables.insert(
            ret_name.clone(),
            Self::default_module_variable(func.return_type.as_deref()),
        );
        self.call_stack.push(CallFrame {
            procedure_name: func.name.clone(),
            error_mode: ErrorMode::Disabled,
        });
        if self.tracing() {
            self.record_trace("entry", None, format!("Function {}", func.name));
        }
        let previous_module_scope = self.current_module_scope.clone();
        let previous_option_compare = self.option_compare;
        self.current_module_scope = func.module_name.clone();
        if let Some(module) = func.module_name.as_deref()
            && let Some(mode) = self.option_compare_by_module.get(&module.to_lowercase())
        {
            self.option_compare = *mode;
        }
        self.missing_parameter_frames.push(missing.clone());
        self.byref_aliases
            .push(self.shared_byref_targets(&func.params, byref_targets));
        self.active_static_names.push(Vec::new());
        let result = self.exec_body(&func.body, |f| {
            matches!(f, ExitKind::Function | ExitKind::Sub)
        });
        if self.tracing() {
            self.record_trace(
                if result.is_ok() { "exit" } else { "failure" },
                self.current_span,
                format!("Function {}", func.name),
            );
        }
        let static_names = self.active_static_names.pop().unwrap_or_default();
        for name in static_names {
            if let Some(value) = self.variables.get(&name).cloned() {
                self.static_variables
                    .insert((func.name.clone(), name), value);
            }
        }
        self.missing_parameter_frames.pop();
        self.byref_aliases.pop();
        self.current_module_scope = previous_module_scope;
        self.option_compare = previous_option_compare;
        self.call_stack.pop();
        let ret_val = self.variables.remove(&ret_name).unwrap_or(Variant::Empty);
        // The frame is dropped next, so the values are moved out of it.
        let mut updated: Vec<Option<Variant>> = func
            .params
            .iter()
            .enumerate()
            .map(|(index, name)| {
                byref_targets.get(index)?.as_ref()?;
                self.variables.remove(name)
            })
            .collect();
        self.leave_local_frame(entered_frame);
        for (index, target) in byref_targets.iter().enumerate() {
            if let Some(target) = target
                && let Some(value) = updated.get_mut(index).and_then(Option::take)
            {
                self.assign_declared_byref_target(
                    target,
                    value,
                    func.param_types.get(index).and_then(Option::as_deref),
                )?;
            }
        }
        result.map(|()| ret_val)
    }

    /// Execute a body slice with label-jump support (for GoTo and On Error GoTo).
    /// The existing per-statement `exec_stmt` error catch (resume_next) is preserved.
    pub(super) fn exec_body<F>(&mut self, stmts: &[SpannedStmt], is_exit: F) -> Result<(), String>
    where
        F: Fn(&ExitKind) -> bool,
    {
        let mut i = 0;
        while i < stmts.len() {
            // Handle pending unconditional GoTo
            if let Some(label) = self.pending_goto.take() {
                match stmts
                    .iter()
                    .position(|s| matches!(&s.stmt, Stmt::Label(l) if l == &label))
                {
                    Some(pos) => {
                        i = pos;
                        continue;
                    }
                    None => return Err(format!("GoTo: label '{}' not found", label)),
                }
            }

            if let Some(ref f) = self.exit_flag {
                if is_exit(f) {
                    self.exit_flag = None;
                    break;
                }
                break; // other exit kinds bubble up
            }

            let result = self.exec_stmt(&stmts[i]); // per-stmt catch preserves resume_next behavior
            match result {
                Ok(()) => {}
                Err(e) => {
                    // On Error GoTo: jump to handler label — skipped in
                    // strict-resolution mode (`diagnose`) so the first
                    // failure always propagates instead of being redirected
                    // to a handler that would mask it. Reads/consumes only
                    // the *current* frame's mode (the procedure whose body
                    // this `stmts` slice belongs to) — a callee's own frame
                    // never sees or resolves labels that only exist in a
                    // caller's body; see `call_sub_def`/`call_func_def`.
                    // A `fail_on_unsupported` stop is a host policy, not a
                    // VBA error, so no handler may swallow it.
                    if !self.strict_resolution
                        && !e.starts_with(UNSUPPORTED_PREFIX)
                        && let Some(ErrorMode::GoTo(label)) = self.current_error_mode()
                    {
                        self.set_current_error_mode(ErrorMode::Disabled);
                        self.record_error(&e);
                        match stmts
                            .iter()
                            .position(|s| matches!(&s.stmt, Stmt::Label(l) if l == &label))
                        {
                            Some(pos) => {
                                i = pos;
                                continue;
                            }
                            None => {
                                return Err(format!("On Error GoTo: label '{}' not found", label));
                            }
                        }
                    }
                    return Err(e);
                }
            }
            i += 1;
        }
        Ok(())
    }

    /// The innermost (currently-executing) call frame's `ErrorMode` — the
    /// procedure this statement is actually running inside, not any
    /// caller's. `None` only if called with an empty `call_stack`, which
    /// shouldn't happen while any statement is executing (`call_sub_def`/
    /// `call_func_def` always push a frame first).
    pub(super) fn current_error_mode(&self) -> Option<ErrorMode> {
        self.call_stack.last().map(|f| f.error_mode.clone())
    }

    pub(super) fn set_current_error_mode(&mut self, mode: ErrorMode) {
        if let Some(frame) = self.call_stack.last_mut() {
            frame.error_mode = mode;
        }
    }

    pub(super) fn sync_object_byref_aliases_from_targets(&mut self) {
        if self
            .object_byref_aliases
            .last()
            .is_none_or(HashMap::is_empty)
        {
            return;
        }
        let aliases: Vec<(String, String)> = self
            .object_byref_aliases
            .last()
            .into_iter()
            .flat_map(|frame| {
                frame
                    .iter()
                    .map(|(parameter, target)| (parameter.clone(), target.clone()))
            })
            .collect();
        let values: Vec<(String, Option<ObjectRef>)> = self.with_caller_frame(|vm| {
            aliases
                .into_iter()
                .map(|(parameter, target)| {
                    let value = vm.object_variable_ref(&target);
                    (parameter, value)
                })
                .collect()
        });
        for (parameter, value) in values {
            if let Some(value) = value {
                self.object_variables.insert(parameter, value);
            }
        }
    }

    pub(super) fn reconcile_object_byref_aliases(
        &mut self,
        before: &HashMap<String, ObjectRef>,
    ) -> Result<(), String> {
        let aliases: Vec<(String, String)> = self
            .object_byref_aliases
            .last()
            .into_iter()
            .flat_map(|frame| {
                frame
                    .iter()
                    .map(|(parameter, target)| (parameter.clone(), target.clone()))
            })
            .collect();
        let mut writes = Vec::new();
        for (parameter, target) in aliases {
            let Some(value) = self.object_variables.get(&parameter).cloned() else {
                continue;
            };
            if before.get(&parameter) != Some(&value) {
                writes.push((target, value));
            }
        }
        self.with_caller_frame(|vm| {
            for (target, value) in writes {
                vm.assign_object_variable(target, value)?;
            }
            Ok::<(), String>(())
        })?;
        self.sync_object_byref_aliases_from_targets();
        Ok(())
    }

    pub(super) fn sync_byref_aliases_from_targets(&mut self) {
        if self.byref_aliases.last().is_none_or(HashMap::is_empty) {
            return;
        }
        let aliases: Vec<(String, String)> = self
            .byref_aliases
            .last()
            .into_iter()
            .flat_map(|frame| {
                frame
                    .iter()
                    .map(|(parameter, target)| (parameter.clone(), target.clone()))
            })
            .collect();
        let values: Vec<(String, Option<Variant>)> = self.with_caller_frame(|vm| {
            aliases
                .into_iter()
                .map(|(parameter, target)| {
                    let value = vm.byref_target_value(&target);
                    (parameter, value)
                })
                .collect()
        });
        for (parameter, value) in values {
            if let Some(value) = value {
                self.variables.insert(parameter, value);
            }
        }
    }

    pub(super) fn reconcile_byref_aliases(
        &mut self,
        before: &HashMap<String, Variant>,
    ) -> Result<(), String> {
        let aliases: Vec<(String, String)> = self
            .byref_aliases
            .last()
            .into_iter()
            .flat_map(|frame| {
                frame
                    .iter()
                    .map(|(parameter, target)| (parameter.clone(), target.clone()))
            })
            .collect();
        let mut writes = Vec::new();
        for (parameter, target) in aliases {
            let Some(value) = self.variables.get(&parameter).cloned() else {
                continue;
            };
            if before.get(&parameter) != Some(&value) {
                writes.push((target, value));
            }
        }
        self.with_caller_frame(|vm| {
            for (target, value) in writes {
                vm.assign_byref_target(&target, value)?;
            }
            Ok::<(), String>(())
        })?;
        self.sync_byref_aliases_from_targets();
        Ok(())
    }

    pub(super) fn static_decl_names(declaration: &Stmt) -> Vec<String> {
        match declaration {
            Stmt::DimBare { var }
            | Stmt::DimArray { name: var, .. }
            | Stmt::DimRecord { var, .. }
            | Stmt::DimObjectNew { var, .. }
            | Stmt::DimArrayRecord { name: var, .. } => vec![var.clone()],
            Stmt::DimMulti(declarations) => declarations
                .iter()
                .flat_map(Self::static_decl_names)
                .collect(),
            _ => Vec::new(),
        }
    }

    pub(super) fn register_static_declaration(&mut self, declaration: &Stmt) -> Result<(), String> {
        let names = Self::static_decl_names(declaration);
        let procedure = self
            .call_stack
            .last()
            .map(|frame| frame.procedure_name.clone())
            .unwrap_or_default();
        let mut needs_initialization = false;
        for name in &names {
            let key = (procedure.clone(), name.clone());
            if let Some(value) = self.static_variables.get(&key).cloned() {
                self.variables.insert(name.clone(), value);
            } else {
                self.variables.remove(name);
                needs_initialization = true;
            }
        }
        if needs_initialization {
            self.exec_stmt_inner(declaration)?;
            for name in &names {
                let key = (procedure.clone(), name.clone());
                let value = self.variables.get(name).cloned().unwrap_or(Variant::Empty);
                self.static_variables.entry(key).or_insert(value);
            }
        }
        if let Some(frame) = self.active_static_names.last_mut() {
            for name in names {
                if !frame.contains(&name) {
                    frame.push(name);
                }
            }
        }
        Ok(())
    }
}
