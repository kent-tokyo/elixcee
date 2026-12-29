//! Objects supplied by a host application other than the built-in workbook
//! model (for example a diagramming application). Experimental; public with
//! the `host` cargo feature (`elixcee::vm::host`).
//!
//! Host objects travel through the VM as `ObjectRef::Class(id)` with
//! `HOST_BIT` set, so object variables, `Set`, `With`, `For Each`,
//! `Collection` and argument passing work without a new `ObjectRef` variant.

use super::*;

/// Marks a class-instance id as an object owned by the host.
const HOST_BIT: u64 = 1 << 63;

/// A value crossing the host boundary.
#[derive(Debug, Clone)]
#[non_exhaustive]
pub enum HostValue {
    /// An ordinary VBA value.
    Value(Variant),
    /// A host object, by the id the host chose for it.
    Object(u64),
}

/// A failure reported by the host.
#[derive(Debug, Clone, PartialEq)]
#[non_exhaustive]
pub struct HostError {
    /// The value of `Err.Number`, when the host has one to report.
    pub number: Option<i64>,
    /// The value of `Err.Description`.
    pub message: String,
}

impl HostError {
    /// An error with an explicit `Err.Number`, such as 438 or 91.
    pub fn new(number: i64, message: impl Into<String>) -> Self {
        Self {
            number: Some(number),
            message: message.into(),
        }
    }
}

impl From<String> for HostError {
    fn from(message: String) -> Self {
        Self {
            number: None,
            message,
        }
    }
}

impl From<&str> for HostError {
    fn from(message: &str) -> Self {
        message.to_string().into()
    }
}

/// What a host application implements.
///
/// Object ids are chosen by the host and must be below `1 << 63`. Names
/// arrive lowercased. Methods added later will have default bodies.
pub trait VbaHost: Send {
    /// A global object such as `Application` or `ThisDocument`.
    fn global(&mut self, name: &str) -> Option<u64>;

    /// A named constant such as `visSectionObject`.
    fn constant(&mut self, name: &str) -> Option<Variant> {
        let _ = name;
        None
    }

    /// A property read or a method call; VBA syntax does not tell them apart.
    /// The default member of a collection arrives as `item`.
    fn get(
        &mut self,
        object: u64,
        member: &str,
        args: &[HostValue],
    ) -> Result<HostValue, HostError>;

    /// A property write.
    fn set(
        &mut self,
        object: u64,
        member: &str,
        args: &[HostValue],
        value: HostValue,
    ) -> Result<(), HostError> {
        let _ = (object, args, value);
        Err(HostError::new(438, format!("'{member}' can't be set")))
    }

    /// The elements `For Each` visits.
    fn items(&mut self, object: u64) -> Result<Vec<HostValue>, HostError> {
        let _ = object;
        Err(HostError::new(438, "Object is not a collection"))
    }

    /// What `TypeName` returns, also matched against declared types.
    fn type_name(&mut self, object: u64) -> String {
        let _ = object;
        "Object".to_string()
    }
}

#[doc(hidden)]
pub type SharedHost = Arc<Mutex<Box<dyn VbaHost>>>;

fn host_object(id: u64) -> Result<ObjectRef, String> {
    if id & HOST_BIT != 0 {
        return Err("Host object ids must be below 1 << 63".to_string());
    }
    Ok(ObjectRef::Class(id | HOST_BIT))
}

/// The host id behind `reference`, if it is a host object.
#[doc(hidden)]
pub fn host_id(reference: &ObjectRef) -> Option<u64> {
    match reference {
        ObjectRef::Class(id) if id & HOST_BIT != 0 => Some(id & !HOST_BIT),
        _ => None,
    }
}

impl<X: Backend> Engine<X> {
    /// Makes `host`'s objects visible to macros. Clones of this `Vm` share
    /// the host. Parse the macro with `parser::parse_for_host`.
    #[cfg(feature = "host")]
    pub fn set_host(&mut self, host: Box<dyn VbaHost>) {
        self.vba.host = Some(Arc::new(Mutex::new(host)));
    }

    /// Runs the Sub `name` with host values as its arguments, for events the
    /// host raises. Returns `false` when there is no such Sub or events are
    /// disabled. Like `run_sub`, each call starts with fresh module state.
    #[cfg(feature = "host")]
    pub fn run_host_sub(
        &mut self,
        program: &Program,
        name: &str,
        args: &[HostValue],
    ) -> Result<bool, String> {
        let lower = name.to_lowercase();
        if !self.enable_events || !program.subs.iter().any(|sub| sub.name == lower) {
            return Ok(false);
        }
        let args = args
            .iter()
            .map(|arg| {
                Ok(match arg {
                    HostValue::Value(value) => RuntimeArg::Scalar(value.clone()),
                    HostValue::Object(id) => RuntimeArg::Object(host_object(*id)?),
                })
            })
            .collect::<Result<Vec<_>, String>>()?;
        self.run_entry(program, name, args).map(|()| true)
    }

    fn with_host<T>(&self, f: impl FnOnce(&mut dyn VbaHost) -> T) -> Result<T, String> {
        let host = self.vba.host.as_ref().ok_or("No host application")?;
        let mut guard = host.lock().map_err(|_| "Host application failed")?;
        Ok(f(guard.as_mut()))
    }

    #[doc(hidden)]
    pub fn host_global(&self, name: &str) -> Option<ObjectRef> {
        self.vba.host.as_ref()?;
        let id = self.with_host(|host| host.global(name)).ok()??;
        host_object(id).ok()
    }

    #[doc(hidden)]
    pub fn host_constant(&self, name: &str) -> Option<Variant> {
        self.vba.host.as_ref()?;
        self.with_host(|host| host.constant(name)).ok()?
    }

    /// Turns a host failure into a VM error, keeping its `Err.Number`.
    fn host_error(&mut self, error: HostError) -> String {
        if let Some(number) = error.number {
            self.vba.pending_raised_error = Some(RaisedError {
                number,
                description: error.message.clone(),
                source: String::new(),
                help_file: String::new(),
                help_context: 0,
            });
        }
        error.message
    }

    /// The host object held by the variable or global `name`.
    #[doc(hidden)]
    pub fn host_variable(&self, name: &str) -> Option<u64> {
        self.vba.host.as_ref()?;
        host_id(&self.object_variable_ref(name)?)
    }

    fn host_args(&mut self, args: &[Expr]) -> Result<Vec<HostValue>, String> {
        args.iter()
            .map(|arg| {
                if let Expr::Var(name) = arg
                    && let Some(id) = self.host_variable(name)
                {
                    return Ok(HostValue::Object(id));
                }
                Ok(HostValue::Value(self.eval_expr(arg)?))
            })
            .collect()
    }

    fn host_invoke(&mut self, id: u64, member: &str, args: &[Expr]) -> Result<HostValue, String> {
        let args = self.host_args(args)?;
        self.with_host(|host| host.get(id, member, &args))?
            .map_err(|error| self.host_error(error))
    }

    /// `member` of a host object, used as a value.
    #[doc(hidden)]
    pub fn host_value(&mut self, id: u64, member: &str, args: &[Expr]) -> Result<Variant, String> {
        match self.host_invoke(id, member, args)? {
            HostValue::Value(value) => {
                self.check_variant_budget(&value)?;
                Ok(value)
            }
            HostValue::Object(_) => Err(format!("'{member}' is an object; use Set")),
        }
    }

    /// `member` of a host object, used as an object.
    #[doc(hidden)]
    pub fn host_nav(&mut self, id: u64, member: &str, args: &[Expr]) -> Result<ObjectRef, String> {
        match self.host_invoke(id, member, args)? {
            HostValue::Object(next) => host_object(next),
            HostValue::Value(_) => Err(format!("'{member}' is not an object")),
        }
    }

    /// The object `shapes(1)` names, for a host collection variable.
    #[doc(hidden)]
    pub fn host_element(&mut self, name: &str, indices: &[Expr]) -> Result<Option<u64>, String> {
        let Some(id) = self.host_variable(name) else {
            return Ok(None);
        };
        match self.host_invoke(id, "item", indices)? {
            HostValue::Object(element) => Ok(Some(element)),
            HostValue::Value(_) => Err(format!("'{name}' has no object at that index")),
        }
    }

    /// `member args` in statement position.
    #[doc(hidden)]
    pub fn host_call(&mut self, id: u64, member: &str, args: &[Expr]) -> Result<(), String> {
        self.host_invoke(id, member, args).map(drop)
    }

    /// The object every member of `path` but the last leads to.
    fn host_walk<'a>(&mut self, id: u64, path: &'a [String]) -> Result<(u64, &'a str), String> {
        let (last, parents) = path.split_last().ok_or("Empty member name")?;
        let mut id = id;
        for member in parents {
            id = match self.host_invoke(id, member, &[])? {
                HostValue::Object(next) => next,
                HostValue::Value(_) => return Err(format!("'{member}' is not an object")),
            };
        }
        Ok((id, last))
    }

    #[doc(hidden)]
    pub fn host_path_value(&mut self, id: u64, path: &[String]) -> Result<Variant, String> {
        let (id, member) = self.host_walk(id, path)?;
        self.host_value(id, member, &[])
    }

    #[doc(hidden)]
    pub fn host_path_set(
        &mut self,
        id: u64,
        path: &[String],
        value: HostValue,
    ) -> Result<(), String> {
        let (id, member) = self.host_walk(id, path)?;
        self.with_host(|host| host.set(id, member, &[], value))?
            .map_err(|error| self.host_error(error))
    }

    #[doc(hidden)]
    pub fn host_set(
        &mut self,
        id: u64,
        member: &str,
        args: &[Expr],
        value: HostValue,
    ) -> Result<(), String> {
        let args = self.host_args(args)?;
        self.with_host(|host| host.set(id, member, &args, value))?
            .map_err(|error| self.host_error(error))
    }

    #[doc(hidden)]
    pub fn host_items(&mut self, id: u64) -> Result<Vec<CollectionValue>, String> {
        let items = self
            .with_host(|host| host.items(id))?
            .map_err(|error| self.host_error(error))?;
        self.check_collection_capacity(items.len())?;
        items
            .into_iter()
            .map(|item| self.host_collection_value(item))
            .collect()
    }

    fn host_collection_value(&self, value: HostValue) -> Result<CollectionValue, String> {
        Ok(match value {
            HostValue::Value(value) => CollectionValue::Scalar(value),
            HostValue::Object(id) => CollectionValue::Object(host_object(id)?),
        })
    }

    /// Whether evaluating `expr` asks the host: a host object variable, or a
    /// member reached from one.
    #[doc(hidden)]
    pub fn is_host_expr(&self, expr: &Expr) -> bool {
        if self.vba.host.is_none() {
            return false;
        }
        match expr {
            Expr::Var(name) => {
                !self.variables.contains_key(name) && self.host_variable(name).is_some()
            }
            Expr::RecordGet { var, .. } | Expr::RecordGetNested { var, .. } => {
                self.host_variable(var).is_some()
            }
            Expr::ObjectMethodCall {
                target: ObjectTarget::Variable(name),
                ..
            } => self.host_variable(name).is_some(),
            Expr::ArrayRecordGet { name, .. } => self.host_variable(name).is_some(),
            Expr::FuncCall { name, .. } => {
                !self.vba.user_funcs.contains_key(name) && self.host_variable(name).is_some()
            }
            Expr::ObjectRead { .. } => self.host_chain(expr).is_some(),
            _ => false,
        }
    }

    /// Evaluates an expression for which `is_host_expr` holds, keeping an
    /// object result as an object.
    #[doc(hidden)]
    pub fn host_eval(&mut self, expr: &Expr) -> Result<CollectionValue, String> {
        let value = match expr {
            Expr::Var(name) => HostValue::Object(self.host_variable(name).ok_or(OBJECT_NOT_SET)?),
            Expr::RecordGet { var, field } => {
                let id = self.host_variable(var).ok_or(OBJECT_NOT_SET)?;
                self.host_invoke(id, field, &[])?
            }
            Expr::RecordGetNested { var, fields } => {
                let id = self.host_variable(var).ok_or(OBJECT_NOT_SET)?;
                let (id, member) = self.host_walk(id, fields)?;
                self.host_invoke(id, member, &[])?
            }
            Expr::ObjectMethodCall {
                target: ObjectTarget::Variable(name),
                method,
                args,
            } => {
                let id = self.host_variable(name).ok_or(OBJECT_NOT_SET)?;
                self.host_invoke(id, method, args)?
            }
            Expr::ArrayRecordGet {
                name,
                indices,
                field,
            } => {
                let id = self.host_element(name, indices)?.ok_or(OBJECT_NOT_SET)?;
                self.host_invoke(id, field, &[])?
            }
            Expr::FuncCall { name, args } => {
                let id = self.host_variable(name).ok_or(OBJECT_NOT_SET)?;
                self.host_invoke(id, "item", args)?
            }
            Expr::ObjectRead {
                object,
                member,
                args,
            } => {
                let object = X::eval_object_expr(self, object)?;
                let id = host_id(&object).ok_or(OBJECT_NOT_SET)?;
                self.host_invoke(id, member, args)?
            }
            _ => return Err("Not a host expression".to_string()),
        };
        self.host_collection_value(value)
    }

    #[doc(hidden)]
    pub fn host_type_name(&self, id: u64) -> String {
        self.with_host(|host| host.type_name(id))
            .unwrap_or_else(|_| "Object".to_string())
    }

    /// `expr` as an object chain, when it reads a member of a host object
    /// (`pg.Shapes`, `app.ActivePage.Shapes`), so `For Each` can walk it.
    #[doc(hidden)]
    pub fn host_chain(&self, expr: &Expr) -> Option<ObjectExpr> {
        self.vba.host.as_ref()?;
        let chain = match expr {
            Expr::RecordGet { var, field } => ObjectExpr::Nav {
                base: Box::new(ObjectExpr::Var(var.clone())),
                member: field.clone(),
                args: Vec::new(),
            },
            Expr::ObjectRead {
                object,
                member,
                args,
            } if !member.is_empty() => ObjectExpr::Nav {
                base: object.clone(),
                member: member.clone(),
                args: args.clone(),
            },
            _ => return None,
        };
        let mut root = &chain;
        loop {
            match root {
                ObjectExpr::Nav { base, .. } => root = base,
                ObjectExpr::MethodCall {
                    target: ObjectTarget::Variable(name),
                    ..
                }
                | ObjectExpr::Var(name) => {
                    self.host_variable(name)?;
                    return Some(chain);
                }
                _ => return None,
            }
        }
    }
}
