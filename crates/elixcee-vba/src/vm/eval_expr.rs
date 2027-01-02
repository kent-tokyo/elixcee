//! Expression evaluation.

use super::*;

impl<X: Backend> Engine<X> {
    pub fn eval_expr(&mut self, expr: &Expr) -> Result<Variant, String> {
        // Literals, locals and operators are handled here, in a small stack
        // frame; everything else is in `eval_other_expr`.
        match expr {
            Expr::Integer(n) => Ok(Variant::Integer(*n)),
            Expr::Float(f) => Ok(Variant::Float(*f)),
            Expr::Var(name) => match self.variables.get(name) {
                Some(v) => Ok(v.clone()),
                None => self.eval_other_expr(expr),
            },
            Expr::BinOp { op, lhs, rhs } => {
                let mut l = self.eval_expr(lhs)?;
                let mut r = self.eval_expr(rhs)?;
                if self.vba.excel_compat && matches!(op, VbaBinOp::Mul) {
                    // `Currency * Double` is a Double.
                    match (&l, &r) {
                        (Variant::Currency(c), Variant::Float(_)) => {
                            l = Variant::Float(elixcee_types::currency_to_f64(*c));
                        }
                        (Variant::Float(_), Variant::Currency(c)) => {
                            r = Variant::Float(elixcee_types::currency_to_f64(*c));
                        }
                        _ => {}
                    }
                }
                // `&` (and `+` on two strings) refuses before concatenating.
                if let (Variant::Str(a), Variant::Str(b)) = (&l, &r)
                    && matches!(op, VbaBinOp::Concat | VbaBinOp::Add)
                {
                    self.check_string_len(a.len().saturating_add(b.len()))?;
                }
                eval_binop_with_compare(op, l, r, self.vba.option_compare)
            }
            _ => self.eval_other_expr(expr),
        }
    }

    #[inline(never)]
    fn eval_other_expr(&mut self, expr: &Expr) -> Result<Variant, String> {
        match expr {
            Expr::Integer(n) => Ok(Variant::Integer(*n)),
            Expr::Float(f) => Ok(Variant::Float(*f)),
            Expr::Str(s) => Ok(Variant::Str(s.clone().into())),
            Expr::Bool(b) => Ok(Variant::Boolean(*b)),
            Expr::ErrNumber => Ok(Variant::Integer(self.vba.err_number)),
            Expr::ErrDescription => Ok(Variant::Str(self.vba.err_description.clone().into())),
            Expr::ErrSource => Ok(Variant::Str(self.vba.err_source.clone().into())),
            Expr::ErrHelpFile => Ok(Variant::Str(self.vba.err_help_file.clone().into())),
            Expr::ErrHelpContext => Ok(Variant::Integer(self.vba.err_help_context)),
            Expr::Var(name) => {
                if let Some(v) = self.variables.get(name) {
                    return Ok(v.clone());
                }
                if let Some(key) = self.module_variable_key(name)
                    && let Some(v) = self.vba.module_variables.get(&key)
                {
                    return Ok(v.clone());
                }
                if let Some(v) = self
                    .vba
                    .module_constants
                    .get(&(
                        self.vba
                            .current_module_scope
                            .as_deref()
                            .map(str::to_lowercase),
                        name.clone(),
                    ))
                    .or_else(|| self.vba.module_constants.get(&(None, name.clone())))
                {
                    return Ok(v.clone());
                }
                if let Some(ObjectRef::Range(range)) = self.object_variable_ref(name).as_ref() {
                    return X::read_range_ref_value(self, range);
                }
                if let Some(id) = self.current_class_instance_id()
                    && self.class_declares_field(id, name)
                {
                    return Ok(self.class_field(id, name).unwrap_or(Variant::Empty));
                }
                if let Some(value) = self.host_constant(name) {
                    return Ok(value);
                }
                Ok(match name.as_str() {
                    // VB string constants
                    "vbcrlf" => Variant::Str("\r\n".into()),
                    "vblf" => Variant::Str("\n".into()),
                    "vbcr" => Variant::Str("\r".into()),
                    "vbtab" => Variant::Str("\t".into()),
                    "vbnullstring" => Variant::Str(String::new().into()),
                    "vbnullchar" => Variant::Str("\0".into()),
                    "vbobjecterror" => Variant::Integer(-2_147_221_504),
                    // Compare modes
                    "vbbinarycompare" => Variant::Integer(0),
                    "vbtextcompare" => Variant::Integer(1),
                    "vbmethod" => Variant::Integer(1),
                    "vbget" => Variant::Integer(2),
                    "vblet" => Variant::Integer(4),
                    "vbset" => Variant::Integer(8),
                    "vbdatabasecompare" => Variant::Integer(2),
                    // StrConv
                    "vbuppercase" => Variant::Integer(1),
                    "vblowercase" => Variant::Integer(2),
                    "vbpropercase" => Variant::Integer(3),
                    "vbwide" => Variant::Integer(4),
                    "vbnarrow" => Variant::Integer(8),
                    "vbkatakana" => Variant::Integer(16),
                    "vbhiragana" => Variant::Integer(32),
                    "vbunicode" => Variant::Integer(64),
                    "vbfromunicode" => Variant::Integer(128),
                    // Days of the week
                    "vbusesystemdayofweek" => Variant::Integer(0),
                    "vbsunday" => Variant::Integer(1),
                    "vbmonday" => Variant::Integer(2),
                    "vbtuesday" => Variant::Integer(3),
                    "vbwednesday" => Variant::Integer(4),
                    "vbthursday" => Variant::Integer(5),
                    "vbfriday" => Variant::Integer(6),
                    "vbsaturday" => Variant::Integer(7),
                    // VB boolean constants (in addition to True/False literals)
                    // Dir/GetAttr file attributes
                    "vbnormal" => Variant::Integer(0),
                    "vbreadonly" => Variant::Integer(1),
                    "vbhidden" => Variant::Integer(2),
                    "vbsystem" => Variant::Integer(4),
                    "vbvolume" => Variant::Integer(8),
                    "vbdirectory" => Variant::Integer(16),
                    "vbarchive" => Variant::Integer(32),
                    // Color constants (BGR, as in VBA)
                    "vbblack" => Variant::Integer(0),
                    "vbred" => Variant::Integer(255),
                    "vbgreen" => Variant::Integer(65280),
                    "vbyellow" => Variant::Integer(65535),
                    "vbblue" => Variant::Integer(16711680),
                    "vbmagenta" => Variant::Integer(16711935),
                    "vbcyan" => Variant::Integer(16776960),
                    "vbwhite" => Variant::Integer(16777215),
                    "vbtrue" => Variant::Boolean(true),
                    "vbfalse" => Variant::Boolean(false),
                    // VB MsgBox return values
                    "vbok" => Variant::Integer(1),
                    "vbcancel" => Variant::Integer(2),
                    "vbyes" => Variant::Integer(6),
                    "vbno" => Variant::Integer(7),
                    "vbabort" => Variant::Integer(3),
                    "vbretry" => Variant::Integer(4),
                    "vbignore" => Variant::Integer(5),
                    // VB MsgBox buttons and icons
                    "vbokonly" | "vbdefaultbutton1" | "vbapplicationmodal" => Variant::Integer(0),
                    "vbokcancel" => Variant::Integer(1),
                    "vbabortretryignore" => Variant::Integer(2),
                    "vbyesnocancel" => Variant::Integer(3),
                    "vbyesno" => Variant::Integer(4),
                    "vbretrycancel" => Variant::Integer(5),
                    "vbcritical" => Variant::Integer(16),
                    "vbquestion" => Variant::Integer(32),
                    "vbexclamation" => Variant::Integer(48),
                    "vbinformation" => Variant::Integer(64),
                    "vbdefaultbutton2" => Variant::Integer(256),
                    "vbdefaultbutton3" => Variant::Integer(512),
                    "vbsystemmodal" => Variant::Integer(4096),
                    // `Null` is its own value, not Empty: "no valid data"
                    // versus "uninitialized". Folding the two together (as
                    // this line used to) made every documented Null rule
                    // unobservable. `Nothing` stays Empty — it's the null
                    // *object* reference, and object state lives in
                    // `object_variables`, not in a `Variant` (see
                    // `Expr::IsNothing`).
                    "null" => return Ok(Variant::Null),
                    "empty" | "nothing" => return Ok(Variant::Empty),
                    // Real VBA allows omitting `()` on these three zero-arg
                    // functions (`Date`, not just `Date()`) — every other
                    // `eval_vba_func` entry needs at least one argument, so
                    // this doesn't generalize to "any unrecognized bare
                    // identifier might be a function call" (that would risk
                    // masking a genuine variable-name typo as a function
                    // call instead of the clearer "Undefined variable").
                    "date" | "now" | "time" | "timer" | "dir" | "rnd" | "freefile" => {
                        return self.eval_vba_func(name, &[]);
                    }
                    _ => match X::excel_constant(name) {
                        Some(value) => value,
                        // Without `Option Explicit`, Excel reads a variable
                        // nobody assigned as Empty.
                        None if self.vba.excel_compat && !self.vba.option_explicit => {
                            Variant::Empty
                        }
                        None => return Err(format!("Undefined variable: '{}'", name)),
                    },
                })
            }
            Expr::NamedArg { name, .. } => Err(format!(
                "named argument '{}' is only valid in a procedure call",
                name
            )),
            Expr::OmittedArg => Err("omitted argument is only valid in a procedure call".into()),
            Expr::UnaryMinus(inner) => match self.eval_expr(inner)? {
                Variant::Integer(n) => Ok(Variant::Integer(-n)),
                Variant::Float(f) => Ok(Variant::Float(-f)),
                Variant::Currency(value) => value
                    .checked_neg()
                    .map(Variant::Currency)
                    .ok_or_else(|| "Overflow".to_string()),
                // Same documented rule as binary `-`: "If one or both
                // expressions are Null expressions, result is Null."
                Variant::Null => Ok(Variant::Null),
                other => Err(format!("Unary minus on non-numeric: {}", other)),
            },
            Expr::UnaryNot(inner) => {
                // Mirrors And/Or/Xor's own logical-vs-bitwise split (see
                // `eval_binop`): a genuine Boolean gets logical negation: a
                // numeric operand gets a real bitwise complement (`Not 5` is
                // `-6`, not `False`) — VBA's own distinction, not a
                // truthy/falsy coercion.
                let v = self.eval_expr(inner)?;
                match v {
                    Variant::Boolean(b) => Ok(Variant::Boolean(!b)),
                    // Documented on the Not operator page: `Not Null` is
                    // Null — the third row of its own truth table.
                    Variant::Null => Ok(Variant::Null),
                    other => Ok(Variant::Integer(!to_i64_bitwise(&other)?)),
                }
            }
            Expr::BinOp { .. } => unreachable!("handled by eval_expr"),
            Expr::CellRead { .. }
            | Expr::RangeRead { .. }
            | Expr::RangeOffsetRead { .. }
            | Expr::SheetCellRead { .. }
            | Expr::SheetRangeRead { .. }
            | Expr::WorkbookQualifiedSheet { .. }
            | Expr::ActiveSheetRef
            | Expr::ObjectVarSheet(_)
            | Expr::CellsFind { .. }
            | Expr::RowsCount
            | Expr::ColsCount
            | Expr::CellsEndProp { .. } => X::eval_excel_expr(self, expr),
            Expr::ObjectRead {
                object,
                member,
                args,
            } => X::eval_object_read(self, object, member, args),
            Expr::WithRangeAddrs { addrs, expr } => {
                let values = self.eval_range_addrs(addrs)?;
                let mut expr = expr.as_ref().clone();
                expr.fill_range_addrs(&values);
                self.eval_expr(&expr)
            }
            Expr::FuncCall { name, args } => {
                // A host collection's default member: `shapes(1)`.
                if self.vba.host.is_some()
                    && !self.vba.user_funcs.contains_key(name)
                    && let Some(id) = self.host_variable(name)
                {
                    return self.host_value(id, "item", args);
                }
                if name == "__typeof"
                    && let [object, Expr::Str(type_name)] = args.as_slice()
                {
                    return self.type_of(object, type_name);
                }
                if name == "callbyname" && !self.vba.user_funcs.contains_key(name) {
                    return self.call_by_name(args);
                }
                if (name.starts_with("__") || name.starts_with("wsf_") || name.starts_with("app_"))
                    && let Some(value) = X::eval_excel_call(self, name, args)?
                {
                    return Ok(value);
                }
                if name == "__r1c1" {
                    let [formula] = args.as_slice() else {
                        return Err("FormulaR1C1 needs one value".to_string());
                    };
                    let text = vba_to_str(&self.eval_expr(formula)?);
                    return Ok(Variant::Str(format!("{R1C1_MARK}{text}").into()));
                }
                if name == "__byval" {
                    let [value] = args.as_slice() else {
                        return Err("A parenthesized argument needs one value".to_string());
                    };
                    return self.eval_expr(value);
                }
                if name == "__is_nothing" {
                    let [object] = args.as_slice() else {
                        return Err("Is Nothing needs one object".to_string());
                    };
                    return Ok(Variant::Boolean(matches!(
                        X::expr_to_object(self, object)?,
                        ObjectRef::Nothing
                    )));
                }
                if name == "__is_same" {
                    let [lhs, rhs] = args.as_slice() else {
                        return Err("Is needs two objects".to_string());
                    };
                    let lhs = X::expr_to_object(self, lhs)?;
                    let rhs = X::expr_to_object(self, rhs)?;
                    return Ok(Variant::Boolean(lhs == rhs));
                }
                // Looked up once: each lookup hashes the name several times.
                let object = self.object_variable_ref(name.as_str());
                if let Some(ObjectRef::Range(range)) = &object {
                    let item = self.range_default_item(range, args)?;
                    return X::read_range_ref_value(self, &item);
                }
                // Collection's default member: `items(1)` is the same as
                // `items.Item(1)`. Object variables take precedence over a
                // same-named user Function or scalar array.
                if let Some(ObjectRef::Collection(id)) = object {
                    if args.len() != 1 {
                        return Err(format!(
                            "Collection '{}' Item requires exactly one index or key",
                            name
                        ));
                    }
                    let index = self.eval_expr(&args[0])?;
                    return self.collection_scalar_value(id, &index);
                }
                if let Some(ObjectRef::Dictionary(id)) = object {
                    if args.len() != 1 {
                        return Err(format!(
                            "Dictionary '{}' Item requires exactly one key",
                            name
                        ));
                    }
                    let key = self.eval_expr(&args[0])?;
                    return self.dictionary_scalar_value(id, &key);
                }
                if let Some(id) = self.current_class_instance_id()
                    && self
                        .vba
                        .class_instances
                        .get(&id)
                        .and_then(|instance| self.vba.class_defs.get(&instance.class_name))
                        .is_some_and(|definition| definition.functions.contains_key(name))
                {
                    return self.call_class_func_expr(id, name, args, None);
                }
                // User-defined functions take priority over built-ins
                if let Some(func) = self.vba.user_funcs.get(name).cloned() {
                    return self.call_func_def_exprs(&func, args);
                }
                // Array subscript access on a plain (Range-value-read /
                // formula-array-result / record-array) `Variant::Array` —
                // always 0-based, unchanged from before this round (a real
                // `Dim`-declared array is `Variant::VbaArray`, below).
                if matches!(self.variables.get(name.as_str()), Some(Variant::Array(_))) {
                    let vba_idx = to_f64(
                        &self.eval_expr(
                            args.first()
                                .ok_or_else(|| format!("Array '{}' requires index", name))?,
                        )?,
                    )? as i64;
                    let lower = 0;
                    let internal = vba_idx - lower;
                    let (found, len) = match self.variables.get(name.as_str()) {
                        Some(Variant::Array(arr)) => {
                            let v = if internal >= 0 {
                                arr.get(internal as usize).cloned()
                            } else {
                                None
                            };
                            (v, arr.len())
                        }
                        _ => return Err(format!("'{}' is not an array", name)),
                    };
                    return match found {
                        Some(v) => Ok(v),
                        None => Err(self.array_oob_error(name, vba_idx, lower, len)),
                    };
                }
                // Array subscript access on a real (possibly multi-dim)
                // VBA-declared array: arr(i, j, ...).
                if matches!(
                    self.variables.get(name.as_str()),
                    Some(Variant::VbaArray(_))
                ) {
                    let idx = self.eval_array_indices(args)?;
                    let bounds = match self.variables.get(name.as_str()) {
                        Some(Variant::VbaArray(arr)) => arr.bounds.clone(),
                        _ => return Err(format!("'{}' is not an array", name)),
                    };
                    return match VbaArray::linear_index_for(&bounds, &idx) {
                        Ok(i) => match self.variables.get(name.as_str()) {
                            Some(Variant::VbaArray(arr)) => Ok(arr.elements[i].clone()),
                            _ => Err(format!("'{}' is not an array", name)),
                        },
                        Err(_) => Err(self.vba_array_oob_error_for(name, &idx, &bounds)),
                    };
                }
                if let Some(key) = self.module_variable_key(name) {
                    let idx = self.eval_array_indices(args)?;
                    let bounds = match self.vba.module_variables.get(&key) {
                        Some(Variant::VbaArray(arr)) => arr.bounds.clone(),
                        _ => return Err(format!("'{}' is not an array", name)),
                    };
                    return match VbaArray::linear_index_for(&bounds, &idx) {
                        Ok(i) => match self.vba.module_variables.get(&key) {
                            Some(Variant::VbaArray(arr)) => Ok(arr.elements[i].clone()),
                            _ => Err(format!("'{}' is not an array", name)),
                        },
                        Err(_) => Err(self.vba_array_oob_error_for(name, &idx, &bounds)),
                    };
                }
                self.eval_vba_func(name, args)
            }
            // A bare `.member` read — e.g. the right-hand side of
            // `.Value = .Value + 1`. Resolved against the innermost active
            // With target, at whatever depth in the AST it appears.
            Expr::WithDot(fields) => match self.current_with()? {
                WithValue::Object(reference) => match host_object::host_id(&reference) {
                    Some(id) => self.host_path_value(id, fields),
                    None => X::object_member_value(self, reference, &fields.join("."), &[]),
                },
                value @ (WithValue::Range(_) | WithValue::Format(..) | WithValue::Sheet(_)) => {
                    X::excel_with_member(self, value, fields)
                }
                WithValue::Record(var) => {
                    let mut cur = self.variables.get(&var).cloned().unwrap_or(Variant::Empty);
                    for f in fields {
                        cur = match cur {
                            Variant::Record(m) => m.get(f).cloned().unwrap_or(Variant::Empty),
                            _ => Variant::Empty,
                        };
                    }
                    Ok(cur)
                }
                WithValue::Collection(id) => {
                    if fields.as_slice() == ["count"] {
                        let len = self
                            .vba
                            .collections
                            .get(&id)
                            .ok_or_else(|| OBJECT_NOT_SET.to_string())?
                            .items
                            .len();
                        Ok(Variant::Integer(len as i64))
                    } else {
                        Ok(Variant::Empty)
                    }
                }
                WithValue::Dictionary(id) => {
                    if fields.as_slice() == ["count"] {
                        let len = self
                            .vba
                            .dictionaries
                            .get(&id)
                            .ok_or_else(|| OBJECT_NOT_SET.to_string())?
                            .entries
                            .len();
                        Ok(Variant::Integer(len as i64))
                    } else {
                        Ok(Variant::Empty)
                    }
                }
                WithValue::Class(id, static_type) => {
                    let field = fields
                        .first()
                        .ok_or_else(|| "Class member name is empty".to_string())?;
                    if self
                        .class_property_for(id, field, PropertyKind::Get, static_type.as_deref())
                        .is_ok()
                    {
                        return self.call_property_get_scalar(
                            id,
                            field,
                            &[],
                            static_type.as_deref(),
                        );
                    }
                    let field_def = self
                        .class_field_def(id, field)
                        .cloned()
                        .ok_or_else(|| format!("Class member '{}' not found", field))?;
                    self.enforce_access(id, field, field_def.access)?;
                    self.class_field(id, field)
                        .ok_or_else(|| format!("Class member '{}' not found", field))
                }
                WithValue::Unmodeled => Ok(Variant::Empty),
            },
            Expr::IsNothing(name) => {
                // True for a declared-but-unset object variable and for one
                // explicitly `Set` to Nothing — real VBA can't tell those
                // apart either. A name absent from `object_variables`
                // entirely is reported as Nothing too: in real VBA a
                // non-object operand here is a compile-time type error, and
                // "no live object reference" is the closest true answer
                // elixcee can give without inventing a type error the rest
                // of the VM has no way to raise.
                let value = self.object_variable_ref(name).or_else(|| {
                    self.current_class_instance_id()
                        .and_then(|id| self.class_object_field(id, name))
                });
                Ok(Variant::Boolean(!matches!(
                    value,
                    Some(ObjectRef::Range(_))
                        | Some(ObjectRef::Collection(_))
                        | Some(ObjectRef::Dictionary(_))
                        | Some(ObjectRef::Class(_))
                        | Some(ObjectRef::Worksheet(_))
                        | Some(ObjectRef::Workbook)
                )))
            }
            Expr::CollectionItem { target, index } => {
                if let CollectionTarget::Variable(name) = target
                    && let Some(id) = self.host_variable(name)
                {
                    return self.host_value(id, "item", std::slice::from_ref(index.as_ref()));
                }
                if let Some(range) = self.collection_target_range_ref(target)? {
                    let item =
                        self.range_default_item(&range, std::slice::from_ref(index.as_ref()))?;
                    return X::read_range_ref_value(self, &item);
                }
                if let Some(id) = self.collection_target_class_id(target)? {
                    let static_type = self.collection_target_static_type(target);
                    return self.call_property_get_scalar(
                        id,
                        "item",
                        std::slice::from_ref(index.as_ref()),
                        static_type.as_deref(),
                    );
                }
                if let Some(id) = self.dictionary_target_id(target)? {
                    let index = self.eval_expr(index)?;
                    return self.dictionary_scalar_value(id, &index);
                }
                let id = self.collection_target_id(target)?;
                let index = self.eval_expr(index)?;
                self.collection_scalar_value(id, &index)
            }
            Expr::ObjectMethodCall {
                target,
                method,
                args,
            } => {
                // `q.inner(1)`: an array field of a Type variable.
                if let ObjectTarget::Variable(var) = target
                    && self.record_array_field(var, method).is_some()
                {
                    let indices = self.eval_array_indices(args)?;
                    let array = self.record_array_field(var, method).expect("checked above");
                    return array.get(&indices).cloned();
                }
                let reference = self.object_target_ref(target)?;
                if let Some(id) = reference.as_ref().and_then(host_object::host_id) {
                    return self.host_value(id, method, args);
                }
                if let Some(ObjectRef::Dictionary(id)) = reference.as_ref() {
                    return match method.as_str() {
                        "exists" if args.len() == 1 => {
                            let key = self.eval_expr(&args[0])?;
                            let dictionary = self
                                .vba
                                .dictionaries
                                .get(id)
                                .ok_or_else(|| OBJECT_NOT_SET.to_string())?;
                            let key = Self::dictionary_key(key, dictionary.compare_mode)?;
                            Ok(Variant::Boolean(dictionary.position(&key).is_some()))
                        }
                        "removeall" if args.is_empty() => {
                            self.vba
                                .dictionaries
                                .get_mut(id)
                                .ok_or_else(|| OBJECT_NOT_SET.to_string())?
                                .clear();
                            Ok(Variant::Empty)
                        }
                        _ => Err(format!("Dictionary method '{}' is not implemented", method)),
                    };
                }
                if let Some(ObjectRef::Range(range)) = reference.as_ref()
                    && matches!(method.as_str(), "item" | "cells")
                {
                    let item = self.range_default_item(range, args)?;
                    return X::read_range_ref_value(self, &item);
                }
                if let Some(object @ (ObjectRef::Range(_) | ObjectRef::Worksheet(_))) = reference {
                    return X::object_member_value(self, object, method, args);
                }
                let Some(ObjectRef::Class(id)) = reference else {
                    return Err(format!(
                        "Object method '{}' requires a class-module instance",
                        method
                    ));
                };
                let static_type = self.object_target_static_type(target);
                if self
                    .class_func_for(id, method, static_type.as_deref())
                    .is_ok()
                {
                    self.call_class_func_expr(id, method, args, static_type.as_deref())
                } else {
                    self.call_property_get_scalar(id, method, args, static_type.as_deref())
                }
            }
            Expr::RecordGet { var, field } => {
                // `x = <var>.Value` where `var` is a `Set`-assigned object
                // variable (Milestone B7c) — see `Stmt::RecordSet`'s
                // matching write-side comment for why this is safe to
                // disambiguate purely by which namespace holds `var`.
                // Looked up once: each lookup hashes the name several times.
                let object = self.object_variable_ref(var);
                if matches!(object, Some(ObjectRef::Nothing)) {
                    return Err(OBJECT_NOT_SET.to_string());
                }
                if let Some(id) = object.as_ref().and_then(host_object::host_id) {
                    return self.host_value(id, field, &[]);
                }
                let class_id = if var == "me" {
                    self.current_class_instance_id()
                } else {
                    match object.as_ref() {
                        Some(ObjectRef::Class(id)) => Some(*id),
                        _ => None,
                    }
                };
                if let Some(id) = class_id {
                    let static_type = if var == "me" {
                        None
                    } else {
                        self.vba
                            .object_variable_types
                            .get(var)
                            .cloned()
                            .or_else(|| {
                                self.module_object_key(var)
                                    .and_then(|key| self.vba.module_object_types.get(&key).cloned())
                            })
                    };
                    if self
                        .class_property_for(id, field, PropertyKind::Get, static_type.as_deref())
                        .is_ok()
                    {
                        return self.call_property_get_scalar(
                            id,
                            field,
                            &[],
                            static_type.as_deref(),
                        );
                    }
                    let field_def = self
                        .class_field_def(id, field)
                        .cloned()
                        .ok_or_else(|| format!("Class member '{}' not found", field))?;
                    self.enforce_access(id, field, field_def.access)?;
                    return self
                        .class_field(id, field)
                        .ok_or_else(|| format!("Class member '{}' not found", field));
                }
                if let Some(value) = X::excel_variable_read(self, object.as_ref(), var, field) {
                    return value;
                }
                if let Some(ObjectRef::Collection(id)) = object.clone() {
                    return if field == "count" {
                        let len = self
                            .vba
                            .collections
                            .get(&id)
                            .ok_or_else(|| OBJECT_NOT_SET.to_string())?
                            .items
                            .len();
                        Ok(Variant::Integer(len as i64))
                    } else {
                        Ok(Variant::Empty)
                    };
                }
                if let Some(ObjectRef::Dictionary(id)) = object.clone() {
                    return match field.as_str() {
                        "count" => Ok(Variant::Integer(
                            self.vba
                                .dictionaries
                                .get(&id)
                                .ok_or(OBJECT_NOT_SET)?
                                .entries
                                .len() as i64,
                        )),
                        "comparemode" => Ok(Variant::Integer(
                            self.vba
                                .dictionaries
                                .get(&id)
                                .ok_or(OBJECT_NOT_SET)?
                                .compare_mode,
                        )),
                        "keys" | "items" => self.dictionary_property(id, field),
                        _ => Ok(Variant::Empty),
                    };
                }
                if let Some(Variant::Record(m)) = self.variables.get(var) {
                    return Ok(m.get(field).cloned().unwrap_or(Variant::Empty));
                }
                if let Some(key) = self.module_variable_key(var)
                    && let Some(Variant::Record(m)) = self.vba.module_variables.get(&key)
                {
                    return Ok(m.get(field).cloned().unwrap_or(Variant::Empty));
                }
                Ok(Variant::Empty)
            }
            Expr::RecordGetNested { var, fields } => {
                // `x = <var>.Areas.Count` (Milestone B7c item 3) — same
                // object-variable disambiguation as above.
                self.require_live_object(var)?;
                if let Some(id) = self.host_variable(var) {
                    return self.host_path_value(id, fields);
                }
                if let Some(value) = X::excel_variable_read_nested(self, var, fields) {
                    return value;
                }
                let mut cur = self
                    .variables
                    .get(var)
                    .cloned()
                    .or_else(|| {
                        self.module_variable_key(var)
                            .and_then(|key| self.vba.module_variables.get(&key).cloned())
                    })
                    .unwrap_or(Variant::Empty);
                for f in fields {
                    cur = match cur {
                        Variant::Record(m) => m.get(f).cloned().unwrap_or(Variant::Empty),
                        _ => Variant::Empty,
                    };
                }
                Ok(cur)
            }
            Expr::ElementAt { base, indices } => {
                // `c(1)(1)`: the item of a Collection that is itself one.
                let value = if let Expr::FuncCall { name, .. } = base.as_ref()
                    && matches!(
                        self.object_variable_ref(name),
                        Some(ObjectRef::Collection(_))
                    ) {
                    match self.eval_collection_value(base)? {
                        CollectionValue::Object(ObjectRef::Collection(id)) => {
                            let [index] = indices.as_slice() else {
                                return Err(
                                    "Collection Item requires exactly one index or key".into()
                                );
                            };
                            let index = self.eval_expr(index)?;
                            return self.collection_scalar_value(id, &index);
                        }
                        CollectionValue::Object(_) => {
                            return Err("Object required Set assignment".into());
                        }
                        CollectionValue::Scalar(value) => value,
                    }
                } else {
                    self.eval_expr(base)?
                };
                let indices = self.eval_array_indices(indices)?;
                match &value {
                    Variant::VbaArray(array) => array
                        .get(&indices)
                        .cloned()
                        .map_err(|_| "Subscript out of range".to_string()),
                    Variant::Array(values) => indices
                        .first()
                        .and_then(|&i| usize::try_from(i).ok())
                        .and_then(|i| values.get(i).cloned())
                        .ok_or_else(|| "Subscript out of range".to_string()),
                    _ => Err("Type mismatch: not an array".to_string()),
                }
            }
            Expr::RecordPathGet { var, path } => {
                let steps = self.resolve_path(path)?;
                self.record_path_get(var, &steps)
            }
            Expr::ArrayRecordGet {
                name,
                indices,
                field,
            } => {
                if let Some(id) = self.host_element(name, indices)? {
                    return self.host_value(id, field, &[]);
                }
                // `c(1).Name`: a member of an object held by a Collection.
                if let Some(ObjectRef::Collection(id)) = self.object_variable_ref(name)
                    && let [index] = indices.as_slice()
                {
                    let index = self.eval_expr(index)?;
                    return match self.collection_object_value(id, &index)? {
                        ObjectRef::Class(id) => self.class_member_value(id, field),
                        object => X::object_member_value(self, object, field, &[]),
                    };
                }
                let first = indices.first().ok_or_else(|| {
                    format!(
                        "'{name}().{field}' is not supported: assign the result to a variable first"
                    )
                })?;
                let idx = to_f64(&self.eval_expr(first)?)? as usize;
                let values = self.variables.get(name).or_else(|| {
                    self.module_variable_key(name)
                        .and_then(|key| self.vba.module_variables.get(&key))
                });
                let (found, len) = match values {
                    Some(Variant::Array(arr)) => (arr.get(idx).cloned(), arr.len()),
                    Some(Variant::VbaArray(arr)) => {
                        let found = arr.get(&[idx as i64]).ok().cloned();
                        (found, arr.elements.len())
                    }
                    _ => return Err(format!("'{}' is not an array", name)),
                };
                match found {
                    Some(Variant::Record(m)) => Ok(m.get(field).cloned().unwrap_or(Variant::Empty)),
                    Some(other) => Ok(other),
                    None => Err(self.array_oob_error(name, idx as i64, 0, len)),
                }
            }
        }
    }

    /// Reads a class instance's property, function or field by name.
    #[doc(hidden)]
    pub fn class_member_value(&mut self, id: u64, name: &str) -> Result<Variant, String> {
        if self
            .class_property_for(id, name, PropertyKind::Get, None)
            .is_ok()
        {
            return self.call_property_get_scalar(id, name, &[], None);
        }
        if self.class_func_for(id, name, None).is_ok() {
            return self.call_class_func_expr(id, name, &[], None);
        }
        let def = self
            .class_field_def(id, name)
            .cloned()
            .ok_or_else(|| format!("Class member '{name}' not found"))?;
        self.enforce_access(id, name, def.access)?;
        self.class_field(id, name)
            .ok_or_else(|| format!("Class member '{name}' not found"))
    }
}
