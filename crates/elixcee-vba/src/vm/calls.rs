//! ByRef binding and procedure calls.

use super::*;

/// Values, ByRef targets and omitted parameters of a value-only call.
type ScalarArgs = (Vec<Variant>, Vec<Option<String>>, HashSet<String>);
/// The body's result, then a Function's scalar or object return value.
type BodyOutcome = (Result<(), String>, Option<Variant>, Option<ObjectRef>);

#[derive(Clone, Copy)]
enum ProcedureKind<'a> {
    Sub,
    Function(Option<&'a str>),
    ObjectFunction(&'a str),
}

impl ProcedureKind<'_> {
    fn label(self) -> &'static str {
        match self {
            ProcedureKind::Sub => "Sub",
            _ => "Function",
        }
    }

    fn exits_on(self, flag: &ExitKind) -> bool {
        match self {
            ProcedureKind::Sub => matches!(flag, ExitKind::Sub),
            _ => matches!(flag, ExitKind::Function | ExitKind::Sub),
        }
    }
}

impl<X: Backend> Engine<X> {
    /// Evaluates positional/named arguments against `names` (the member's
    /// parameter names in order). `None` marks an omitted argument.
    #[doc(hidden)]
    pub fn chain_args(
        &mut self,
        args: &[Expr],
        names: &[&str],
        what: &str,
    ) -> Result<Vec<Option<Variant>>, String> {
        let mut out = vec![None; names.len()];
        let mut position = 0;
        for arg in args {
            match arg {
                Expr::NamedArg { name, value } => {
                    let index = names
                        .iter()
                        .position(|candidate| candidate == name)
                        .ok_or_else(|| format!("{}: unknown argument '{}'", what, name))?;
                    out[index] = Some(self.eval_expr(value)?);
                }
                Expr::OmittedArg => position += 1,
                other => {
                    if position >= names.len() {
                        return Err(format!("{}: too many arguments", what));
                    }
                    out[position] = Some(self.eval_expr(other)?);
                    position += 1;
                }
            }
        }
        Ok(out)
    }

    /// `Application.Run "Macro", args...`: calls a Sub or Function by name.
    /// A `Module1.` or `'Book.xlsm'!` prefix on the name is ignored.
    #[doc(hidden)]
    pub fn application_run(&mut self, args: &[Expr]) -> Result<Variant, String> {
        let (target, rest) = args
            .split_first()
            .ok_or_else(|| "Application.Run requires a macro name".to_string())?;
        let target = vba_to_str(&self.eval_expr(target)?);
        let name = target
            .rsplit('!')
            .next()
            .unwrap_or(&target)
            .rsplit('.')
            .next()
            .unwrap_or(&target)
            .trim()
            .to_lowercase();
        if name.is_empty() {
            return Err("Application.Run requires a macro name".to_string());
        }
        if self.vba.user_funcs.contains_key(&name) {
            return self.eval_expr(&Expr::FuncCall {
                name,
                args: rest.to_vec(),
            });
        }
        self.exec_stmt_inner(&Stmt::CallSub {
            name,
            args: rest.to_vec(),
        })?;
        Ok(Variant::Empty)
    }

    #[doc(hidden)]
    pub fn argument_failure(
        &mut self,
        procedure: &str,
        position: usize,
        parameter: Option<&str>,
        message: String,
    ) -> String {
        self.vba.last_argument_failure = Some(ArgumentFailure {
            procedure: procedure.to_string(),
            parameter: parameter.map(str::to_string),
            position,
            message: message.clone(),
        });
        message
    }

    #[doc(hidden)]
    pub fn coerce_call_argument(
        &mut self,
        procedure: &str,
        position: usize,
        parameter: Option<&str>,
        value: Variant,
        type_name: Option<&str>,
    ) -> Result<Variant, String> {
        coerce_declared_argument(value, type_name, self.vba.formula_locale).map_err(|message| {
            self.argument_failure(
                procedure,
                position,
                parameter,
                format!("argument {} of '{}': {message}", position, procedure),
            )
        })
    }

    #[doc(hidden)]
    pub fn is_array_variable(&self, name: &str) -> bool {
        matches!(
            self.variables.get(name),
            Some(Variant::Array(_) | Variant::VbaArray(_))
        ) || self
            .module_variable_key(name)
            .and_then(|key| self.vba.module_variables.get(&key))
            .is_some_and(|value| matches!(value, Variant::Array(_) | Variant::VbaArray(_)))
    }

    #[doc(hidden)]
    pub fn property_byref_target(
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
                        | Expr::RecordPathGet { .. }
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
            // `Bump (x)`: the parentheses make it a value, even for ByRef.
            (ParamMode::ByRef, Expr::FuncCall { name, .. }) if name == "__byval" => Ok(None),
            (ParamMode::ByRef, _) => Err(format!(
                "ByRef argument {} of '{}' must be a scalar variable or array element",
                position, procedure
            )),
            _ => Ok(None),
        }
    }

    #[doc(hidden)]
    pub fn scalar_byref_target(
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
                        | Expr::RecordPathGet { .. }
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
            // `Bump (x)`: the parentheses make it a value, even for ByRef.
            (ParamMode::ByRef, Expr::FuncCall { name, .. }) if name == "__byval" => Ok(None),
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
    #[doc(hidden)]
    pub fn array_byref_target(&mut self, name: &str, args: &[Expr]) -> Result<String, String> {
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

    #[doc(hidden)]
    pub fn record_byref_target(&mut self, expr: &Expr) -> Result<Option<String>, String> {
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
                        self.vba
                            .module_variables
                            .get(&(scope.clone(), name.clone())),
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
                        self.vba
                            .module_variables
                            .get(&(scope.clone(), name.clone())),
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
            Expr::RecordPathGet { var, path } => {
                Ok(Some(self.record_path_byref_target(var, path)?))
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
                        self.vba.module_variables.get(&(scope.clone(), key.clone())),
                        Some(Variant::Array(values))
                            if values.iter().any(|value| matches!(value, Variant::Record(_)))
                    ) || matches!(
                        self.vba.module_variables.get(&(scope.clone(), key.clone())),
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

    #[doc(hidden)]
    pub fn record_byref_value(&self, target: &str) -> Option<Variant> {
        let payload = target.strip_prefix(BYREF_RECORD_PREFIX)?;
        let (owner, path) = payload.split_once('|')?;
        let mut value = if let Some(name) = owner.strip_prefix("l:") {
            self.variables.get(name)?
        } else {
            let owner = owner.strip_prefix("m:")?;
            let (scope, name) = owner.split_once(':')?;
            self.vba.module_variables.get(&(
                Some(scope.to_string()).filter(|s| !s.is_empty()),
                name.to_string(),
            ))?
        };
        value = record_path::walk(value, &record_path::decode(path)).ok()?;
        Some(value.clone())
    }

    #[doc(hidden)]
    pub fn record_array_byref_value(&self, target: &str) -> Option<Variant> {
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
            self.vba.module_variables.get(&(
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

    #[doc(hidden)]
    pub fn parse_array_byref_target(target: &str) -> Option<(ByRefArrayOwner<'_>, Vec<i64>)> {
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

    #[doc(hidden)]
    pub fn byref_target_value(&mut self, target: &str) -> Option<Variant> {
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
                .vba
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

    #[doc(hidden)]
    pub fn assign_byref_target(&mut self, target: &str, value: Variant) -> Result<(), String> {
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
                self.vba.module_variables.get_mut(&key)
            }
            .ok_or_else(|| format!("'{name}' is not a record"))?;
            return record_path::store(record, &record_path::decode(path), value);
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
                self.vba.module_variables.get_mut(&key)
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
        match self.vba.module_variables.get_mut(&key) {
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

    #[doc(hidden)]
    pub fn assign_declared_byref_target(
        &mut self,
        target: &str,
        value: Variant,
        type_name: Option<&str>,
    ) -> Result<(), String> {
        let value = coerce_declared_argument(value, type_name, self.vba.formula_locale)?;
        self.assign_byref_target(target, value)
    }

    /// The ByRef parameters whose target can change while the callee runs
    /// without going through the parameter: a module variable, a field or
    /// element, or one passed twice. Every statement copies those both
    /// ways. A local of the caller passed once is out of the callee's reach,
    /// so it is only written back on return.
    #[doc(hidden)]
    pub fn shared_byref_targets(
        &self,
        params: &[String],
        targets: &[Option<String>],
    ) -> HashMap<String, String> {
        let caller = self.vba.suspended_frames.last();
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

    /// Calls a Sub with values that have no caller variables to write back.
    #[doc(hidden)]
    pub fn call_sub_with_values(
        &mut self,
        sub: &SubDef,
        values: Vec<RuntimeArg>,
    ) -> Result<(), String> {
        if values.len() != sub.params.len() {
            return Err(format!(
                "'{}' takes {} argument(s), got {}",
                sub.name,
                sub.params.len(),
                values.len()
            ));
        }
        let bound = BoundArgs {
            scalar_targets: vec![None; values.len()],
            object_targets: vec![None; values.len()],
            missing: HashSet::new(),
            values,
        };
        self.run_object_bound(
            sub.into(),
            &sub.module_name,
            &sub.body,
            bound,
            ProcedureKind::Sub,
        )?
        .0
    }

    /// Calls a Function with values the host holds; returns its result.
    #[doc(hidden)]
    pub fn call_func_with_values(
        &mut self,
        func: &FuncDef,
        values: Vec<RuntimeArg>,
    ) -> Result<Variant, String> {
        if values.len() != func.params.len() {
            return Err(format!(
                "'{}' takes {} argument(s), got {}",
                func.name,
                func.params.len(),
                values.len()
            ));
        }
        let bound = BoundArgs {
            scalar_targets: vec![None; values.len()],
            object_targets: vec![None; values.len()],
            missing: HashSet::new(),
            values,
        };
        let (result, value, _) = self.run_object_bound(
            func.into(),
            &func.module_name,
            &func.body,
            bound,
            ProcedureKind::Function(func.return_type.as_deref()),
        )?;
        result.map(|()| value.unwrap_or(Variant::Empty))
    }

    #[doc(hidden)]
    pub fn call_sub_def(&mut self, sub: &SubDef, args: &[Variant]) -> Result<(), String> {
        self.call_sub_def_with_bindings(
            sub,
            args.to_vec(),
            &vec![None; sub.params.len()],
            &HashSet::new(),
        )
    }

    /// Evaluates the call-site arguments of a procedure with no object
    /// parameters and runs it through the value binder.
    fn bind_scalar_args(
        &mut self,
        sig: Signature<'_>,
        args: &[Expr],
    ) -> Result<ScalarArgs, String> {
        let normalized_args = normalize_named_args(sig.params, sig.modes, args)
            .map_err(|message| self.argument_failure(sig.name, 0, None, message))?;
        let args = &normalized_args[..];
        if let Some(required) = sig.arity_mismatch(args.len()) {
            return Err(self.argument_failure(
                sig.name,
                0,
                None,
                format!(
                    "'{}' expects {} argument(s), got {}",
                    sig.name,
                    required,
                    args.len()
                ),
            ));
        }
        let mut values = Vec::with_capacity(args.len());
        let mut targets = Vec::with_capacity(args.len());
        let mut missing = HashSet::new();
        let mut arg_index = 0;
        for (index, mode) in sig.modes.iter().enumerate() {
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
            let param = sig.params.get(index).map(String::as_str);
            let type_name = sig.types.get(index).and_then(Option::as_deref);
            let supplied = args.get(arg_index);
            if supplied.is_some() {
                arg_index += 1;
            }
            let (value, target) = match supplied.filter(|e| !matches!(e, Expr::OmittedArg)) {
                None => {
                    let Some(default) = optional_default(mode) else {
                        return Err(self.missing_argument(sig, index));
                    };
                    let value = match default {
                        Some(default) => self.eval_expr(default)?,
                        None => Self::default_module_variable(type_name),
                    };
                    missing.insert(sig.params[index].clone());
                    (value, None)
                }
                Some(expr) => {
                    let target = self
                        .scalar_byref_target(mode, expr, sig.name, index + 1)
                        .map_err(|message| {
                            self.argument_failure(sig.name, index + 1, param, message)
                        })?;
                    (self.eval_expr(expr)?, target)
                }
            };
            values.push(self.coerce_call_argument(sig.name, index + 1, param, value, type_name)?);
            targets.push(target);
        }
        Ok((values, targets, missing))
    }

    /// The object-aware counterpart of `bind_scalar_args`.
    fn bind_module_object_args(
        &mut self,
        sig: Signature<'_>,
        args: &[Expr],
    ) -> Result<BoundArgs, String> {
        let normalized_args = normalize_named_args(sig.params, sig.modes, args)
            .map_err(|message| self.argument_failure(sig.name, 0, None, message))?;
        let args = &normalized_args[..];
        if let Some(required) = sig.arity_mismatch(args.len()) {
            return Err(self.argument_failure(
                sig.name,
                0,
                None,
                format!(
                    "'{}' expects at least {} argument(s), got {}",
                    sig.name,
                    required,
                    args.len()
                ),
            ));
        }
        self.bind_object_args(sig, args, Binder::Module)
    }

    /// Runs a module procedure whose arguments are already bound in an
    /// object-aware way, then writes the ByRef arguments back. The outer
    /// `Err` is a write-back failure; the inner result is the body's.
    fn run_object_bound(
        &mut self,
        sig: Signature<'_>,
        module_name: &Option<String>,
        body: &[SpannedStmt],
        bound: BoundArgs,
        kind: ProcedureKind<'_>,
    ) -> Result<BodyOutcome, String> {
        let BoundArgs {
            values,
            scalar_targets,
            object_targets,
            missing,
        } = bound;
        let entered_frame = self.enter_local_frame();
        self.bind_runtime_args(sig.params, sig.types, values);
        let return_name = sig.name.to_string();
        match kind {
            ProcedureKind::Sub => {}
            // the return value starts as its type's default, so the body can
            // read it before assigning (`F = F + x`) and an unassigned Long is 0
            ProcedureKind::Function(return_type) => {
                let initial = Self::default_module_variable(return_type);
                self.register_scalar_type(&return_name, return_type, &initial);
                self.variables.insert(return_name.clone(), initial);
            }
            ProcedureKind::ObjectFunction(return_type) => {
                self.vba
                    .object_variable_types
                    .insert(return_name.clone(), return_type.to_string());
            }
        }
        let previous_scope = self.enter_module_scope(module_name);
        self.vba.call_stack.push(CallFrame {
            procedure_name: return_name.clone(),
            error_mode: ErrorMode::Disabled,
        });
        if self.tracing() {
            self.record_trace("entry", None, format!("{} {}", kind.label(), sig.name));
        }
        self.vba
            .byref_aliases
            .push(self.shared_byref_targets(sig.params, &scalar_targets));
        self.vba
            .object_byref_aliases
            .push(alias_map(sig.params, &object_targets));
        self.vba.missing_parameter_frames.push(missing);
        let result = self.exec_body(body, |flag| kind.exits_on(flag));
        self.vba.missing_parameter_frames.pop();
        self.vba.object_byref_aliases.pop();
        self.vba.byref_aliases.pop();
        if self.tracing() {
            self.record_trace(
                if result.is_ok() { "exit" } else { "failure" },
                self.vba.current_span,
                format!("{} {}", kind.label(), sig.name),
            );
        }
        self.vba.call_stack.pop();
        self.leave_module_scope(previous_scope);

        let mut return_value = None;
        let mut return_object = None;
        match kind {
            ProcedureKind::Sub => {}
            ProcedureKind::Function(_) => return_value = self.variables.remove(&return_name),
            ProcedureKind::ObjectFunction(_) => {
                return_object = self.vba.object_variables.remove(&return_name)
            }
        }
        let updated_scalar = self.param_values(sig.params);
        let updated_object = self.param_objects(sig.params);
        self.leave_local_frame(entered_frame);
        self.write_back_scalars(&scalar_targets, updated_scalar, sig.types)?;
        self.write_back_objects(&object_targets, updated_object)?;
        Ok((result, return_value, return_object))
    }

    /// Runs a module procedure with value arguments; returns a Function's
    /// result.
    #[allow(clippy::too_many_arguments)]
    fn run_value_bound(
        &mut self,
        sig: Signature<'_>,
        module_name: &Option<String>,
        body: &[SpannedStmt],
        args: Vec<Variant>,
        byref_targets: &[Option<String>],
        missing: &HashSet<String>,
        kind: ProcedureKind<'_>,
    ) -> Result<Option<Variant>, String> {
        self.check_call_depth()?;
        for value in &args {
            self.check_variant_budget(value)?;
        }
        let entered_frame = self.enter_local_frame();
        for (index, (p, v)) in sig.params.iter().zip(args).enumerate() {
            self.register_scalar_type(p, sig.types.get(index).and_then(|t| t.as_deref()), &v);
            self.variables.insert(p.clone(), v);
        }
        if let ProcedureKind::Function(return_type) = kind {
            let initial = Self::default_module_variable(return_type);
            self.register_scalar_type(sig.name, return_type, &initial);
            self.variables.insert(sig.name.to_string(), initial);
        }
        // A fresh frame per call — real VBA's `On Error` scope is the
        // procedure, not the call site, so this callee starts with no
        // active handler regardless of what the caller's own frame has set
        // (see `exec_body`'s doc comment). Popped before propagating any
        // error, so the caller's own frame is what a failure that escapes
        // this call is actually checked against.
        self.vba.call_stack.push(CallFrame {
            procedure_name: sig.name.to_string(),
            error_mode: ErrorMode::Disabled,
        });
        if self.tracing() {
            self.record_trace("entry", None, format!("{} {}", kind.label(), sig.name));
        }
        let previous_scope = self.enter_module_scope(module_name);
        self.vba.missing_parameter_frames.push(missing.clone());
        self.vba
            .byref_aliases
            .push(self.shared_byref_targets(sig.params, byref_targets));
        self.vba.active_static_names.push(Vec::new());
        let result = self.exec_body(body, |flag| kind.exits_on(flag));
        if self.tracing() {
            self.record_trace(
                if result.is_ok() { "exit" } else { "failure" },
                self.vba.current_span,
                format!("{} {}", kind.label(), sig.name),
            );
        }
        let static_names = self.vba.active_static_names.pop().unwrap_or_default();
        for name in static_names {
            if let Some(value) = self.variables.get(&name).cloned() {
                self.vba
                    .static_variables
                    .insert((sig.name.to_string(), name), value);
            }
        }
        self.vba.missing_parameter_frames.pop();
        self.vba.byref_aliases.pop();
        self.leave_module_scope(previous_scope);
        self.vba.call_stack.pop();
        let return_value = match kind {
            ProcedureKind::Function(_) => self.variables.remove(sig.name),
            _ => None,
        };
        // The frame is dropped next, so the values are moved out of it.
        let updated: Vec<Option<Variant>> = sig
            .params
            .iter()
            .enumerate()
            .map(|(index, name)| {
                byref_targets.get(index)?.as_ref()?;
                self.variables.remove(name)
            })
            .collect();
        self.leave_local_frame(entered_frame);
        self.write_back_scalars(byref_targets, updated, sig.types)?;
        result.map(|()| return_value)
    }

    /// Calls a user Sub from expression arguments while retaining the
    /// caller's scalar lvalues for the ByRef write-back path. This is kept
    /// separate from the legacy value-only entry used by events and hand-built
    /// VM calls until functions, properties, arrays, and object references all
    /// share the same binder.
    #[doc(hidden)]
    pub fn call_sub_def_exprs(&mut self, sub: &SubDef, args: &[Expr]) -> Result<(), String> {
        if sub
            .param_types
            .iter()
            .flatten()
            .any(|type_name| self.is_object_type_name(Some(type_name)))
            || args.iter().any(|arg| self.is_host_expr(arg))
        {
            return self.call_sub_def_exprs_with_objects(sub, args);
        }
        let (values, targets, missing) = self.bind_scalar_args(sub.into(), args)?;
        self.call_sub_def_with_bindings(sub, values, &targets, &missing)
    }

    /// Object-aware binder for ordinary (standard-module) Subs.  The legacy
    /// value-only path above remains for scalar-only calls, while this path
    /// keeps object references out of `Variant` and mirrors class-method
    /// binding: object ByRef arguments alias the caller's object slot and a
    /// replacement such as `Set value = New Child` is written back by
    /// identity after the callee returns.
    #[doc(hidden)]
    pub fn call_sub_def_exprs_with_objects(
        &mut self,
        sub: &SubDef,
        args: &[Expr],
    ) -> Result<(), String> {
        self.check_call_depth()?;
        let bound = self.bind_module_object_args(sub.into(), args)?;
        let (result, ..) = self.run_object_bound(
            sub.into(),
            &sub.module_name,
            &sub.body,
            bound,
            ProcedureKind::Sub,
        )?;
        result
    }

    #[doc(hidden)]
    pub fn call_sub_def_with_bindings(
        &mut self,
        sub: &SubDef,
        args: Vec<Variant>,
        byref_targets: &[Option<String>],
        missing: &HashSet<String>,
    ) -> Result<(), String> {
        self.run_value_bound(
            sub.into(),
            &sub.module_name,
            &sub.body,
            args,
            byref_targets,
            missing,
            ProcedureKind::Sub,
        )
        .map(drop)
    }

    #[doc(hidden)]
    pub fn call_func_object_expr(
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
        let bound = self.bind_module_object_args(func.into(), args)?;
        let (result, _, object) = self.run_object_bound(
            func.into(),
            &func.module_name,
            &func.body,
            bound,
            ProcedureKind::ObjectFunction(&return_type),
        )?;
        result.map(|()| object.unwrap_or(ObjectRef::Nothing))
    }

    #[doc(hidden)]
    pub fn call_func_def_exprs(
        &mut self,
        func: &FuncDef,
        args: &[Expr],
    ) -> Result<Variant, String> {
        if func
            .param_types
            .iter()
            .flatten()
            .any(|type_name| self.is_object_type_name(Some(type_name)))
            || args.iter().any(|arg| self.is_host_expr(arg))
        {
            return self.call_func_def_exprs_with_objects(func, args);
        }
        let (values, targets, missing) = self.bind_scalar_args(func.into(), args)?;
        self.call_func_def_with_bindings(func, values, &targets, &missing)
    }

    /// Variant-returning Function counterpart to
    /// `call_sub_def_exprs_with_objects`. Object parameters must be kept in
    /// `object_variables`; treating them as ordinary Variants makes a
    /// standard-module Function fail before its body can inspect or mutate an
    /// object. The return slot remains scalar here. Object-returning Functions
    /// are intentionally handled by the separate `Set`/`ObjectExpr` path.
    #[doc(hidden)]
    pub fn call_func_def_exprs_with_objects(
        &mut self,
        func: &FuncDef,
        args: &[Expr],
    ) -> Result<Variant, String> {
        self.check_call_depth()?;
        let bound = self.bind_module_object_args(func.into(), args)?;
        let (result, value, _) = self.run_object_bound(
            func.into(),
            &func.module_name,
            &func.body,
            bound,
            ProcedureKind::Function(func.return_type.as_deref()),
        )?;
        result.map(|()| value.unwrap_or(Variant::Empty))
    }

    #[doc(hidden)]
    pub fn call_func_def_with_bindings(
        &mut self,
        func: &FuncDef,
        args: Vec<Variant>,
        byref_targets: &[Option<String>],
        missing: &HashSet<String>,
    ) -> Result<Variant, String> {
        self.run_value_bound(
            func.into(),
            &func.module_name,
            &func.body,
            args,
            byref_targets,
            missing,
            ProcedureKind::Function(func.return_type.as_deref()),
        )
        .map(|value| value.unwrap_or(Variant::Empty))
    }

    /// Execute a body slice with label-jump support (for GoTo and On Error GoTo).
    /// The existing per-statement `exec_stmt` error catch (resume_next) is preserved.
    #[doc(hidden)]
    pub fn exec_body<F>(&mut self, stmts: &[SpannedStmt], is_exit: F) -> Result<(), String>
    where
        F: Fn(&ExitKind) -> bool,
    {
        let mut i = 0;
        let mut resume_site = None;
        while i < stmts.len() {
            // Handle pending unconditional GoTo
            if let Some(label) = self.vba.pending_goto.take() {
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

            let outer = self.vba.resume_handler.take();
            self.vba.resume_handler = self.resume_handler_for(stmts, i, &is_exit);
            let result = self.exec_stmt(&stmts[i]); // per-stmt catch preserves resume_next behavior
            self.vba.resume_handler = outer;
            match result {
                Ok(()) => {
                    if matches!(self.exit_flag, Some(ExitKind::Resume { .. })) {
                        let Some(ExitKind::Resume { next, label }) = self.exit_flag.take() else {
                            unreachable!("checked resume signal");
                        };
                        let (failed, handler) = resume_site.take().ok_or("Resume without error")?;
                        i = match label {
                            Some(label) => stmts
                                .iter()
                                .position(|s| matches!(&s.stmt, Stmt::Label(l) if l == &label))
                                .ok_or_else(|| format!("Resume: label '{}' not found", label))?,
                            None => failed + usize::from(next),
                        };
                        self.set_current_error_mode(ErrorMode::GoTo(handler));
                        self.clear_vba_error();
                        continue;
                    }
                }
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
                                resume_site = Some((i, label));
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

    fn resume_handler_for<F>(
        &self,
        stmts: &[SpannedStmt],
        index: usize,
        is_exit: &F,
    ) -> Option<ResumeHandler>
    where
        F: Fn(&ExitKind) -> bool,
    {
        if !matches!(
            stmts[index].stmt,
            Stmt::For { .. }
                | Stmt::ForEach { .. }
                | Stmt::DoLoop { .. }
                | Stmt::If { .. }
                | Stmt::SelectCase { .. }
                | Stmt::With { .. }
                | Stmt::WithSheet { .. }
        ) {
            return None;
        }
        let Some(ErrorMode::GoTo(label)) = self.current_error_mode() else {
            return None;
        };
        let start = stmts
            .iter()
            .position(|s| matches!(&s.stmt, Stmt::Label(l) if l == &label))?;
        let tail = &stmts[start..];
        let resumes = tail
            .iter()
            .any(|s| matches!(s.stmt, Stmt::Resume { label: None, .. }));
        let jumps = tail
            .iter()
            .any(|s| matches!(s.stmt, Stmt::GoTo(_) | Stmt::Resume { label: Some(_), .. }));
        if !resumes || jumps {
            return None;
        }
        Some(ResumeHandler {
            depth: self.vba.call_stack.len(),
            label,
            body: tail.into(),
            exit: if is_exit(&ExitKind::Function) {
                ExitKind::Function
            } else {
                ExitKind::Sub
            },
        })
    }

    /// Runs the statements of a block. A `GoTo` to one of the block's labels
    /// continues there; any other jump or an `Exit` stops the block and is
    /// left for the enclosing one.
    #[doc(hidden)]
    pub fn exec_block(&mut self, body: &[SpannedStmt]) -> Result<(), String> {
        let mut i = 0;
        while i < body.len() {
            self.exec_nested(&body[i])?;
            i += 1;
            if self.exit_flag.is_some() {
                break;
            }
            if let Some(label) = &self.vba.pending_goto {
                let target = body
                    .iter()
                    .position(|s| matches!(&s.stmt, Stmt::Label(l) if l == label));
                let Some(target) = target else {
                    break;
                };
                self.vba.pending_goto = None;
                self.check_deadline()?;
                i = target;
            }
        }
        Ok(())
    }

    /// Runs one statement of a block, handling its error on the spot when the
    /// procedure's handler resumes.
    #[doc(hidden)]
    pub fn exec_nested(&mut self, stmt: &SpannedStmt) -> Result<(), String> {
        let mut error = match self.exec_stmt(stmt) {
            Ok(()) => return Ok(()),
            Err(error) => error,
        };
        loop {
            let Some(handler) = self.vba.resume_handler.clone() else {
                return Err(error);
            };
            if self.strict_resolution
                || error.starts_with(UNSUPPORTED_PREFIX)
                || handler.depth != self.vba.call_stack.len()
                || !matches!(self.current_error_mode(), Some(ErrorMode::GoTo(l)) if l == handler.label)
            {
                return Err(error);
            }
            self.set_current_error_mode(ErrorMode::Disabled);
            self.record_error(&error);
            for statement in handler.body.iter() {
                self.exec_stmt(statement)?;
                if self.exit_flag.is_some() {
                    break;
                }
            }
            match self.exit_flag {
                Some(ExitKind::Resume { next, .. }) => {
                    self.exit_flag = None;
                    self.set_current_error_mode(ErrorMode::GoTo(handler.label.clone()));
                    self.clear_vba_error();
                    if next {
                        return Ok(());
                    }
                    match self.exec_stmt(stmt) {
                        Ok(()) => return Ok(()),
                        Err(again) => error = again,
                    }
                }
                // `Exit Sub` and the like leave the procedure.
                Some(_) => return Ok(()),
                None => {
                    self.exit_flag = Some(handler.exit);
                    return Ok(());
                }
            }
        }
    }

    /// The innermost (currently-executing) call frame's `ErrorMode` — the
    /// procedure this statement is actually running inside, not any
    /// caller's. `None` only if called with an empty `call_stack`, which
    /// shouldn't happen while any statement is executing (`call_sub_def`/
    /// `call_func_def` always push a frame first).
    #[doc(hidden)]
    pub fn current_error_mode(&self) -> Option<ErrorMode> {
        self.vba.call_stack.last().map(|f| f.error_mode.clone())
    }

    #[doc(hidden)]
    pub fn set_current_error_mode(&mut self, mode: ErrorMode) {
        if let Some(frame) = self.vba.call_stack.last_mut() {
            frame.error_mode = mode;
        }
    }

    #[doc(hidden)]
    pub fn sync_object_byref_aliases_from_targets(&mut self) {
        if self
            .vba
            .object_byref_aliases
            .last()
            .is_none_or(HashMap::is_empty)
        {
            return;
        }
        let aliases: Vec<(String, String)> = self
            .vba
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
                self.vba.object_variables.insert(parameter, value);
            }
        }
    }

    #[doc(hidden)]
    pub fn reconcile_object_byref_aliases(
        &mut self,
        before: &HashMap<String, ObjectRef>,
    ) -> Result<(), String> {
        let aliases: Vec<(String, String)> = self
            .vba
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
            let Some(value) = self.vba.object_variables.get(&parameter).cloned() else {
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

    #[doc(hidden)]
    pub fn sync_byref_aliases_from_targets(&mut self) {
        if self.vba.byref_aliases.last().is_none_or(HashMap::is_empty) {
            return;
        }
        let aliases: Vec<(String, String)> = self
            .vba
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

    #[doc(hidden)]
    pub fn reconcile_byref_aliases(
        &mut self,
        before: &HashMap<String, Variant>,
    ) -> Result<(), String> {
        let aliases: Vec<(String, String)> = self
            .vba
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

    #[doc(hidden)]
    pub fn static_decl_names(declaration: &Stmt) -> Vec<String> {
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

    fn register_static_types(&mut self, declaration: &Stmt) {
        match declaration {
            Stmt::DimRecord { var, type_name } => {
                if let Some(ty) = scalar_type(type_name) {
                    self.vba.typed_locals.insert(var.clone(), ty);
                }
            }
            Stmt::DimMulti(declarations) => {
                for declaration in declarations {
                    self.register_static_types(declaration);
                }
            }
            _ => {}
        }
    }

    #[doc(hidden)]
    pub fn register_static_declaration(&mut self, declaration: &Stmt) -> Result<(), String> {
        let names = Self::static_decl_names(declaration);
        let procedure = self
            .vba
            .call_stack
            .last()
            .map(|frame| frame.procedure_name.clone())
            .unwrap_or_default();
        let mut needs_initialization = false;
        for name in &names {
            let key = (procedure.clone(), name.clone());
            if let Some(value) = self.vba.static_variables.get(&key).cloned() {
                self.variables.insert(name.clone(), value);
            } else {
                self.variables.remove(name);
                needs_initialization = true;
            }
        }
        if !needs_initialization {
            self.register_static_types(declaration);
        }
        if needs_initialization {
            self.exec_stmt_inner(declaration)?;
            for name in &names {
                let key = (procedure.clone(), name.clone());
                let value = self.variables.get(name).cloned().unwrap_or(Variant::Empty);
                self.vba.static_variables.entry(key).or_insert(value);
            }
        }
        if let Some(frame) = self.vba.active_static_names.last_mut() {
            for name in names {
                if !frame.contains(&name) {
                    frame.push(name);
                }
            }
        }
        Ok(())
    }
}
