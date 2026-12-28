//! Prototype: objects supplied by a host application other than the built-in
//! workbook model (for example a diagramming application).
//!
//! Host objects travel through the VM as `ObjectRef::Class(id)` with
//! `HOST_BIT` set, so object variables, `Set`, `With`, `For Each`,
//! `Collection` and `ByRef` work without a new public `ObjectRef` variant.
//! Crate-private: not part of the public API.

use super::*;

/// Marks a class-instance id as an object owned by the host.
const HOST_BIT: u64 = 1 << 63;

/// A value crossing the host boundary.
#[derive(Debug, Clone)]
pub(crate) enum HostValue {
    Value(Variant),
    Object(u64),
}

/// What a host must implement. Object ids are chosen by the host and must
/// stay below `1 << 63`. Member names arrive lowercased.
pub(crate) trait VbaHost: Send {
    /// A global object such as `Application` or `ActivePage`.
    fn global(&mut self, name: &str) -> Option<u64>;
    /// A property read or a method call; VBA syntax does not tell them apart.
    fn get(&mut self, object: u64, member: &str, args: &[HostValue]) -> Result<HostValue, String>;
    fn set(
        &mut self,
        object: u64,
        member: &str,
        args: &[HostValue],
        value: HostValue,
    ) -> Result<(), String>;
    /// The elements `For Each` visits.
    fn items(&mut self, object: u64) -> Result<Vec<HostValue>, String>;
    fn type_name(&mut self, object: u64) -> String;
}

pub(super) type SharedHost = Arc<Mutex<Box<dyn VbaHost>>>;

fn host_object(id: u64) -> ObjectRef {
    ObjectRef::Class(id | HOST_BIT)
}

/// The host id behind `reference`, if it is a host object.
pub(super) fn host_id(reference: &ObjectRef) -> Option<u64> {
    match reference {
        ObjectRef::Class(id) if id & HOST_BIT != 0 => Some(id & !HOST_BIT),
        _ => None,
    }
}

impl Vm {
    /// Makes `host`'s objects visible to macros. Clones of this `Vm` share it.
    #[cfg_attr(not(test), allow(dead_code))]
    pub(crate) fn set_host(&mut self, host: Box<dyn VbaHost>) {
        self.host = Some(Arc::new(Mutex::new(host)));
    }

    fn with_host<T>(&self, f: impl FnOnce(&mut dyn VbaHost) -> T) -> Result<T, String> {
        let host = self.host.as_ref().ok_or("No host application")?;
        let mut guard = host.lock().map_err(|_| "Host application failed")?;
        Ok(f(guard.as_mut()))
    }

    pub(super) fn host_global(&self, name: &str) -> Option<ObjectRef> {
        self.host.as_ref()?;
        let id = self.with_host(|host| host.global(name)).ok()??;
        Some(host_object(id))
    }

    /// The host object held by the variable or global `name`.
    pub(super) fn host_variable(&self, name: &str) -> Option<u64> {
        self.host.as_ref()?;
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
    }

    /// `member` of a host object, used as a value.
    pub(super) fn host_value(
        &mut self,
        id: u64,
        member: &str,
        args: &[Expr],
    ) -> Result<Variant, String> {
        match self.host_invoke(id, member, args)? {
            HostValue::Value(value) => {
                self.check_variant_budget(&value)?;
                Ok(value)
            }
            HostValue::Object(_) => Err(format!("'{member}' is an object; use Set")),
        }
    }

    /// `member` of a host object, used as an object.
    pub(super) fn host_nav(
        &mut self,
        id: u64,
        member: &str,
        args: &[Expr],
    ) -> Result<ObjectRef, String> {
        match self.host_invoke(id, member, args)? {
            HostValue::Object(next) => Ok(host_object(next)),
            HostValue::Value(_) => Err(format!("'{member}' is not an object")),
        }
    }

    /// `member args` in statement position.
    pub(super) fn host_call(&mut self, id: u64, member: &str, args: &[Expr]) -> Result<(), String> {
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

    pub(super) fn host_path_value(&mut self, id: u64, path: &[String]) -> Result<Variant, String> {
        let (id, member) = self.host_walk(id, path)?;
        self.host_value(id, member, &[])
    }

    pub(super) fn host_path_set(
        &mut self,
        id: u64,
        path: &[String],
        value: HostValue,
    ) -> Result<(), String> {
        let (id, member) = self.host_walk(id, path)?;
        self.with_host(|host| host.set(id, member, &[], value))?
    }

    pub(super) fn host_set(
        &mut self,
        id: u64,
        member: &str,
        args: &[Expr],
        value: HostValue,
    ) -> Result<(), String> {
        let args = self.host_args(args)?;
        self.with_host(|host| host.set(id, member, &args, value))?
    }

    pub(super) fn host_items(&mut self, id: u64) -> Result<Vec<CollectionValue>, String> {
        let items = self.with_host(|host| host.items(id))??;
        self.check_collection_capacity(items.len())?;
        Ok(items
            .into_iter()
            .map(|item| match item {
                HostValue::Value(value) => CollectionValue::Scalar(value),
                HostValue::Object(id) => CollectionValue::Object(host_object(id)),
            })
            .collect())
    }

    pub(super) fn host_type_name(&self, id: u64) -> String {
        self.with_host(|host| host.type_name(id))
            .unwrap_or_else(|_| "Object".to_string())
    }

    /// `expr` as an object chain, when it reads a member of a host object
    /// (`pg.Shapes`, `app.ActivePage.Shapes`), so `For Each` can walk it.
    pub(super) fn host_chain(&self, expr: &Expr) -> Option<ObjectExpr> {
        self.host.as_ref()?;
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
