//! Argument binding, procedure entry and ByRef write-back shared by module
//! procedures, class methods and properties.

use super::*;

/// The parts of a `SubDef`/`FuncDef` that argument binding reads.
#[derive(Clone, Copy)]
#[doc(hidden)]
pub struct Signature<'a> {
    pub name: &'a str,
    pub params: &'a [String],
    pub types: &'a [Option<String>],
    pub modes: &'a [ParamMode],
}

impl<'a> From<&'a SubDef> for Signature<'a> {
    fn from(sub: &'a SubDef) -> Self {
        Signature {
            name: &sub.name,
            params: &sub.params,
            types: &sub.param_types,
            modes: &sub.param_modes,
        }
    }
}

impl<'a> From<&'a FuncDef> for Signature<'a> {
    fn from(func: &'a FuncDef) -> Self {
        Signature {
            name: &func.name,
            params: &func.params,
            types: &func.param_types,
            modes: &func.param_modes,
        }
    }
}

impl<'a> Signature<'a> {
    fn type_name(&self, index: usize) -> Option<&'a str> {
        self.types.get(index).and_then(Option::as_deref)
    }

    fn param(&self, index: usize) -> Option<&'a str> {
        self.params.get(index).map(String::as_str)
    }

    /// The number of required arguments, when `count` arguments don't fit.
    #[doc(hidden)]
    pub fn arity_mismatch(&self, count: usize) -> Option<usize> {
        let has_param_array = self
            .modes
            .iter()
            .any(|mode| matches!(*mode, ParamMode::ParamArray));
        let required = self
            .modes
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
        (count < required || (!has_param_array && count > self.params.len())).then_some(required)
    }
}

/// The default of an `Optional` parameter; `None` for a required one.
/// Whether a declared parameter type can never hold an object.
fn is_scalar_type_name(name: &str) -> bool {
    matches!(
        name,
        "boolean"
            | "byte"
            | "integer"
            | "long"
            | "longlong"
            | "single"
            | "double"
            | "currency"
            | "date"
            | "string"
    )
}

#[doc(hidden)]
pub fn optional_default(mode: &ParamMode) -> Option<Option<&Expr>> {
    match mode {
        ParamMode::OptionalByRef(default) | ParamMode::OptionalByVal(default) => {
            Some(default.as_ref())
        }
        _ => None,
    }
}

/// Which caller the shared binder is working for: they differ in how failures
/// are reported and in whether object arguments are written back.
#[derive(Clone, Copy)]
#[doc(hidden)]
pub enum Binder<'a> {
    /// A standard-module procedure; failures are recorded for diagnostics.
    Module,
    /// A class Function, named as the call spells it.
    ClassScalar(&'a str),
    /// A class Function returning an object.
    ClassObject(&'a str),
}

#[doc(hidden)]
pub struct BoundArgs {
    pub values: Vec<RuntimeArg>,
    pub scalar_targets: Vec<Option<String>>,
    pub object_targets: Vec<Option<String>>,
    pub missing: HashSet<String>,
}

impl<X: Backend> Engine<X> {
    #[doc(hidden)]
    pub fn missing_argument(&mut self, sig: Signature<'_>, index: usize) -> String {
        self.argument_failure(
            sig.name,
            index + 1,
            sig.param(index),
            format!("missing required argument {} of '{}'", index + 1, sig.name),
        )
    }

    /// Evaluates the call-site arguments of a procedure whose parameters may
    /// hold object references.
    #[doc(hidden)]
    pub fn bind_object_args(
        &mut self,
        sig: Signature<'_>,
        args: &[Expr],
        binder: Binder<'_>,
    ) -> Result<BoundArgs, String> {
        let count = sig.params.len();
        let mut values = Vec::with_capacity(count);
        let mut scalar_targets = Vec::with_capacity(count);
        let mut object_targets = Vec::with_capacity(count);
        let mut missing = HashSet::new();
        let mut arg_index = 0usize;
        for (index, mode) in sig.modes.iter().enumerate() {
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
            let type_name = sig.type_name(index);
            let supplied = args.get(arg_index);
            if supplied.is_some() {
                arg_index += 1;
            }
            let Some(expr) = supplied.filter(|expr| !matches!(expr, Expr::OmittedArg)) else {
                let Some(default) = optional_default(mode) else {
                    return Err(match binder {
                        Binder::Module => self.missing_argument(sig, index),
                        Binder::ClassScalar(method) | Binder::ClassObject(method) => format!(
                            "Function '{}': missing argument '{}'",
                            method, sig.params[index]
                        ),
                    });
                };
                values.push(self.omitted_optional_arg(default, type_name)?);
                scalar_targets.push(None);
                object_targets.push(None);
                missing.insert(sig.params[index].clone());
                continue;
            };
            // A host object goes to any parameter that isn't a scalar type,
            // including an untyped one.
            if self.is_host_expr(expr) {
                let value = match self.host_eval(expr)? {
                    CollectionValue::Object(reference) => {
                        if type_name.is_some_and(is_scalar_type_name) {
                            return Err("Type mismatch".to_string());
                        }
                        RuntimeArg::Object(reference)
                    }
                    CollectionValue::Scalar(value) => RuntimeArg::Scalar(value),
                };
                let by_ref = !matches!(mode, ParamMode::ByVal | ParamMode::OptionalByVal(_));
                object_targets.push(match expr {
                    Expr::Var(name) if by_ref => Some(name.clone()),
                    _ => None,
                });
                values.push(value);
                scalar_targets.push(None);
                continue;
            }
            let (scalar_target, object_target) = if self.is_object_type_name(type_name) {
                let target = match (mode, expr) {
                    _ if matches!(binder, Binder::ClassScalar(_)) => None,
                    (ParamMode::ByRef | ParamMode::OptionalByRef(_), Expr::Var(name))
                    | (ParamMode::DefaultByRef, Expr::Var(name)) => Some(name.clone()),
                    (ParamMode::OptionalByRef(_), _) => None,
                    (ParamMode::ByRef, _) => {
                        return Err(self.byref_failure(
                            sig,
                            index,
                            binder,
                            "ByRef object argument",
                            "an object variable",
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
                        return Err(self.byref_failure(
                            sig,
                            index,
                            binder,
                            "ByRef argument",
                            "a scalar variable or array element",
                        ));
                    }
                    _ => None,
                };
                (target, None)
            };
            values.push(self.eval_runtime_arg(expr, type_name)?);
            scalar_targets.push(scalar_target);
            object_targets.push(object_target);
        }
        Ok(BoundArgs {
            values,
            scalar_targets,
            object_targets,
            missing,
        })
    }

    fn byref_failure(
        &mut self,
        sig: Signature<'_>,
        index: usize,
        binder: Binder<'_>,
        what: &str,
        needed: &str,
    ) -> String {
        let name = match binder {
            Binder::Module => sig.name,
            Binder::ClassScalar(method) | Binder::ClassObject(method) => method,
        };
        let message = format!("{what} {} of '{name}' must be {needed}", index + 1);
        match binder {
            Binder::Module => self.argument_failure(name, index + 1, sig.param(index), message),
            _ => message,
        }
    }

    /// Binds the arguments of a Property procedure, which is positional and
    /// reports failures under `label` ("Property Get", ...).
    #[allow(clippy::type_complexity)]
    #[doc(hidden)]
    pub fn bind_property_args(
        &mut self,
        label: &str,
        name: &str,
        sig: Signature<'_>,
        args: &[Expr],
    ) -> Result<(Vec<RuntimeArg>, Vec<Option<String>>, HashSet<String>), String> {
        let mut values = Vec::with_capacity(sig.params.len());
        let mut targets = Vec::with_capacity(args.len());
        let mut missing = HashSet::new();
        for (index, expr) in args.iter().enumerate() {
            let type_name = sig.type_name(index);
            let mode = sig.modes.get(index).unwrap_or(&ParamMode::DefaultByRef);
            if matches!(expr, Expr::OmittedArg) {
                let default = optional_default(mode).ok_or_else(|| {
                    format!("{label} '{name}': missing argument '{}'", sig.params[index])
                })?;
                values.push(self.omitted_optional_arg(default, type_name)?);
                targets.push(None);
                missing.insert(sig.params[index].clone());
                continue;
            }
            targets.push(if self.is_object_type_name(type_name) {
                None
            } else {
                self.property_byref_target(mode, expr, name, index + 1)?
            });
            values.push(self.eval_runtime_arg(expr, type_name)?);
        }
        Ok((values, targets, missing))
    }

    /// Switches to the callee's module, returning what
    /// [`Vm::leave_module_scope`] needs to switch back.
    #[doc(hidden)]
    pub fn enter_module_scope(
        &mut self,
        module_name: &Option<String>,
    ) -> (Option<String>, OptionCompare) {
        let previous = (
            self.vba.current_module_scope.clone(),
            self.vba.option_compare,
        );
        self.vba.current_module_scope = module_name.clone();
        if let Some(module) = module_name.as_deref()
            && let Some(mode) = self
                .vba
                .option_compare_by_module
                .get(&module.to_lowercase())
        {
            self.vba.option_compare = self.vba.effective_compare(*mode);
        }
        previous
    }

    #[doc(hidden)]
    pub fn leave_module_scope(&mut self, previous: (Option<String>, OptionCompare)) {
        (self.vba.current_module_scope, self.vba.option_compare) = previous;
    }

    #[doc(hidden)]
    pub fn param_values(&self, params: &[String]) -> Vec<Option<Variant>> {
        params
            .iter()
            .map(|name| self.variables.get(name).cloned())
            .collect()
    }

    #[doc(hidden)]
    pub fn param_objects(&self, params: &[String]) -> Vec<Option<ObjectRef>> {
        params
            .iter()
            .map(|name| self.vba.object_variables.get(name).cloned())
            .collect()
    }

    /// Stores the parameters' final values into the caller's ByRef targets.
    #[doc(hidden)]
    pub fn write_back_scalars(
        &mut self,
        targets: &[Option<String>],
        mut updated: Vec<Option<Variant>>,
        types: &[Option<String>],
    ) -> Result<(), String> {
        for (index, target) in targets.iter().enumerate() {
            if let Some(target) = target
                && let Some(value) = updated.get_mut(index).and_then(Option::take)
            {
                self.assign_declared_byref_target(
                    target,
                    value,
                    types.get(index).and_then(Option::as_deref),
                )?;
            }
        }
        Ok(())
    }

    #[doc(hidden)]
    pub fn write_back_objects(
        &mut self,
        targets: &[Option<String>],
        mut updated: Vec<Option<ObjectRef>>,
    ) -> Result<(), String> {
        for (index, target) in targets.iter().enumerate() {
            if let Some(target) = target
                && let Some(value) = updated.get_mut(index).and_then(Option::take)
            {
                self.assign_object_variable(target.clone(), value)?;
            }
        }
        Ok(())
    }
}

/// Parameter-to-caller-target alias map for the statement-boundary sync.
#[doc(hidden)]
pub fn alias_map(params: &[String], targets: &[Option<String>]) -> HashMap<String, String> {
    targets
        .iter()
        .enumerate()
        .filter_map(|(index, target)| {
            target
                .as_ref()
                .map(|target| (params[index].clone(), target.clone()))
        })
        .collect()
}
