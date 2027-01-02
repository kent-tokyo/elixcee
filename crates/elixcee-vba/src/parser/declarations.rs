//! Module, type, procedure and parameter declarations.

use super::*;

impl Parser {
    pub(super) fn parse_program(&mut self) -> Result<Program, String> {
        self.skip_nl();
        let mut subs = vec![];
        let mut funcs = vec![];
        let mut properties = vec![];
        let mut events = vec![];
        let mut type_defs = vec![];
        let mut module_diagnostics: Vec<(String, SourceSpan)> = vec![];
        let mut module_name: Option<String> = None;
        self.collect_record_names();
        let mut option_base: i64 = 0;
        let mut option_explicit = false;
        let mut option_compare = OptionCompare::Legacy;
        let mut is_class_module = false;
        let mut class_fields = Vec::new();
        let mut module_variables = Vec::new();
        let mut module_constants = Vec::new();
        let mut implements = Vec::new();
        while *self.peek() != Tok::Eof {
            let mut access = AccessModifier::Public;
            // Header emitted by VBA when a class module is exported. The
            // following BEGIN/END metadata block contains designer flags,
            // not executable VBA, and is skipped as one unit.
            if self.is_ident("version") && self.is_ident_at(2, "class") {
                is_class_module = true;
                self.skip_to_eol();
                continue;
            }
            if is_class_module && self.is_ident("begin") {
                self.skip_to_eol();
                while *self.peek() != Tok::Eof && !self.is_ident("end") {
                    self.skip_to_eol();
                }
                if self.is_ident("end") {
                    self.skip_to_eol();
                }
                continue;
            }
            // Module-level Option declarations → no-op, except `Option
            // Base <n>` (real VBA only allows a bare 0 or 1 literal here),
            // which sets the default lower bound for array declarators
            // that don't give an explicit `lo To hi`.
            if self.is_ident("option") {
                if self.is_ident_at(1, "base") {
                    self.advance(); // option
                    self.advance(); // base
                    if let Tok::Int(n) = self.peek().clone() {
                        self.advance();
                        option_base = n;
                    }
                } else if self.is_ident_at(1, "explicit") {
                    option_explicit = true;
                } else if self.is_ident_at(1, "compare") {
                    if self.is_ident_at(2, "binary") {
                        option_compare = OptionCompare::Binary;
                    } else if self.is_ident_at(2, "text") {
                        option_compare = OptionCompare::Text;
                    }
                }
                self.skip_to_eol();
                continue;
            }
            // `Attribute VB_Name = "..."` names the module, as real VBA
            // does — captured for multi-module CLI use. Every other
            // Attribute line is still a no-op, same as before.
            if self.is_ident("attribute") {
                if self.is_ident_at(1, "vb_name") && *self.peek_at(2) == Tok::Eq {
                    self.advance(); // attribute
                    self.advance(); // vb_name
                    self.advance(); // =
                    if let Ok(name) = self.consume_str() {
                        module_name = Some(name);
                    }
                }
                self.skip_to_eol();
                continue;
            }
            // Access/scope modifiers before Sub, Function, or Type
            // `Global` is the legacy spelling of `Public` (module variables
            // and constants), still common in older workbooks.
            if self.is_ident("public")
                || self.is_ident("global")
                || self.is_ident("private")
                || self.is_ident("friend")
                || self.is_ident("static")
            {
                access = if self.is_ident("private") {
                    AccessModifier::Private
                } else if self.is_ident("friend") {
                    AccessModifier::Friend
                } else {
                    AccessModifier::Public
                };
                self.advance();
                if self.is_ident("const") {
                    module_constants.push(self.parse_module_const(access)?);
                    continue;
                }
                if !self.is_ident("sub")
                    && !self.is_ident("function")
                    && !self.is_ident("property")
                    && !self.is_ident("type")
                    && !self.is_ident("enum")
                    && !self.is_ident("event")
                {
                    // A plain `Public x As Long`/`Static y` etc.
                    // is a harmless no-op (no separate module scope exists;
                    // `Vm::variables` is one flat namespace) — same as
                    // plain `Dim` inside a Sub, left unflagged.
                    // A class module's `Private value As Long` / `Public
                    // value As Variant` is instance state. We collect names
                    // for every module because a `.cls` path can mark the
                    // Program only after parsing; standard modules simply
                    // never consume this list.
                    self.parse_module_fields(
                        if is_class_module {
                            &mut class_fields
                        } else {
                            &mut module_variables
                        },
                        access,
                    )?;
                    continue;
                }
            }
            if self.is_ident("sub") {
                subs.push(self.parse_sub(access)?);
            } else if self.is_ident("function") {
                funcs.push(self.parse_func(access)?);
            } else if self.is_ident("property") {
                properties.push(self.parse_property(access)?);
            } else if self.is_ident("event") && matches!(self.peek_at(1), Tok::Ident(_)) {
                events.push(self.parse_event(access)?);
            } else if self.is_ident("type") {
                type_defs.push(self.parse_type_def()?);
            } else if self.is_ident("enum") {
                self.parse_enum(access, &mut module_constants)?;
            } else if self.is_ident("implements") {
                self.advance();
                implements.push(self.consume_ident()?);
                self.skip_to_eol();
            } else if *self.peek() == Tok::Newline {
                self.advance();
            } else if self.is_ident("const") {
                module_constants.push(self.parse_module_const(AccessModifier::Public)?);
            } else if self.is_ident("dim") {
                self.advance();
                self.parse_module_fields(
                    if is_class_module {
                        &mut class_fields
                    } else {
                        &mut module_variables
                    },
                    AccessModifier::Private,
                )?;
            } else {
                // Unknown module-level line → genuinely unrecognized construct.
                let start = self.peek_span().start;
                let reason = if let Tok::Ident(name) = self.peek().clone() {
                    format!(
                        "Module-level statement starting with '{}' is not recognized and was skipped",
                        name
                    )
                } else {
                    "Module-level statement is not recognized and was skipped".to_string()
                };
                self.skip_to_eol();
                let end = self.peek_span().start;
                module_diagnostics.push((reason, SourceSpan { start, end }));
            }
        }
        resolve_constant_bounds(&mut type_defs, &module_constants);
        Ok(Program {
            subs,
            funcs,
            properties,
            events,
            type_defs,
            is_class_module,
            class_fields,
            module_variables,
            module_constants,
            implements,
            module_diagnostics,
            module_name,
            option_base,
            option_explicit,
            option_compare,
        })
    }

    /// Fills `record_names` before anything is parsed, so a `Type` may be
    /// declared after the code that uses it.
    fn collect_record_names(&mut self) {
        let word = |tok: Option<&Tok>| match tok {
            Some(Tok::Ident(name)) => Some(name.to_ascii_lowercase()),
            _ => None,
        };
        let types: std::collections::HashSet<String> = (0..self.tokens.len())
            .filter(|&i| word(self.tokens.get(i)).is_some_and(|w| w == "type"))
            .filter_map(|i| word(self.tokens.get(i + 1)))
            .collect();
        if types.is_empty() {
            return;
        }
        for i in 1..self.tokens.len() {
            let declared = word(self.tokens.get(i)).is_some_and(|w| w == "as")
                && word(self.tokens.get(i + 1)).is_some_and(|t| types.contains(&t));
            if !declared {
                continue;
            }
            // Step back over `name` or `name(bounds)`.
            let mut at = i - 1;
            if self.tokens[at] == Tok::RParen {
                let mut depth = 0;
                while at > 0 {
                    match self.tokens[at] {
                        Tok::RParen => depth += 1,
                        Tok::LParen => depth -= 1,
                        _ => {}
                    }
                    if depth == 0 {
                        break;
                    }
                    at -= 1;
                }
                at = at.saturating_sub(1);
            }
            if let Some(name) = word(self.tokens.get(at)) {
                self.record_names.insert(name);
            }
        }
    }

    /// True when `name` holds a record of this module.
    pub(super) fn is_record_name(&self, name: &str) -> bool {
        self.record_names.contains(&name.to_ascii_lowercase())
    }

    /// `Enum Name ... End Enum`: each member is a constant, one more than the
    /// member before it unless it says otherwise.
    fn parse_enum(
        &mut self,
        access: AccessModifier,
        constants: &mut Vec<ConstDef>,
    ) -> Result<(), String> {
        self.skip_to_eol();
        let mut previous: Option<String> = None;
        while *self.peek() != Tok::Eof {
            if *self.peek() == Tok::Newline {
                self.advance();
                continue;
            }
            if self.is_ident("end") && self.is_ident_at(1, "enum") {
                self.skip_to_eol();
                return Ok(());
            }
            let name = self.consume_ident()?.to_lowercase();
            let value = if *self.peek() == Tok::Eq {
                self.advance();
                self.parse_expr()?
            } else if let Some(previous) = previous.take() {
                Expr::BinOp {
                    op: VbaBinOp::Add,
                    lhs: Box::new(Expr::Var(previous)),
                    rhs: Box::new(Expr::Integer(1)),
                }
            } else {
                Expr::Integer(0)
            };
            self.skip_to_eol();
            previous = Some(name.clone());
            constants.push(ConstDef {
                name,
                type_name: None,
                value,
                access,
            });
        }
        Err("Enum without End Enum".to_string())
    }

    pub(super) fn parse_module_const(
        &mut self,
        access: AccessModifier,
    ) -> Result<ConstDef, String> {
        self.expect_ident("const")?;
        let name = self.consume_ident()?.to_lowercase();
        let type_name = if self.is_ident("as") {
            self.advance();
            Some(self.consume_qualified_type_name()?)
        } else {
            None
        };
        self.expect_tok(Tok::Eq)?;
        let value = self.parse_expr()?;
        self.skip_to_eol();
        Ok(ConstDef {
            name,
            type_name,
            value,
            access,
        })
    }

    /// Collect comma-separated module/class field declarations while
    /// deliberately ignoring their static VBA types.
    pub(super) fn parse_module_fields(
        &mut self,
        fields: &mut Vec<ClassFieldDef>,
        access: AccessModifier,
    ) -> Result<(), String> {
        loop {
            let with_events =
                self.is_ident("withevents") && matches!(self.peek_at(1), Tok::Ident(_));
            if with_events {
                self.advance();
            }
            let Tok::Ident(name) = self.peek().clone() else {
                self.skip_to_eol();
                return Ok(());
            };
            self.advance();
            let mut array_dims = Vec::new();
            let mut is_array = false;
            if *self.peek() == Tok::LParen {
                is_array = true;
                self.advance();
                if *self.peek() != Tok::RParen {
                    array_dims.push(self.parse_array_dim()?);
                    while *self.peek() == Tok::Comma {
                        self.advance();
                        array_dims.push(self.parse_array_dim()?);
                    }
                }
                self.expect_tok(Tok::RParen)?;
            }
            let mut type_name = None;
            while !matches!(self.peek(), Tok::Comma | Tok::Newline | Tok::Eof) {
                if self.is_ident("as") {
                    self.advance();
                    if with_events && self.is_ident("new") {
                        return Err("WithEvents can't be declared As New".to_string());
                    }
                    if matches!(self.peek(), Tok::Ident(_)) {
                        type_name = Some(self.consume_qualified_type_name()?);
                    }
                } else {
                    self.advance();
                }
            }
            if with_events && (is_array || type_name.is_none()) {
                return Err("WithEvents needs a single variable with an object type".to_string());
            }
            fields.push(ClassFieldDef {
                with_events,
                name,
                type_name,
                access,
                array_dims,
                is_array,
            });
            if *self.peek() != Tok::Comma {
                self.skip_to_eol();
                return Ok(());
            }
            self.advance();
        }
    }

    pub(super) fn parse_event(&mut self, access: AccessModifier) -> Result<EventDef, String> {
        self.expect_ident("event")?;
        let name = self.consume_ident()?;
        let (mut params, mut param_types, mut param_modes) = Default::default();
        if *self.peek() == Tok::LParen {
            self.advance();
            (params, param_types, param_modes) = self.parse_params()?;
            self.expect_tok(Tok::RParen)?;
        }
        self.eat_stmt_end()?;
        self.skip_nl();
        Ok(EventDef {
            name,
            params,
            param_types,
            param_modes,
            access,
        })
    }

    /// Parse a `Type Name ... End Type` block.
    pub(super) fn parse_type_def(&mut self) -> Result<TypeDef, String> {
        let start = self.peek_span().start;
        self.expect_ident("type")?;
        let name = self.consume_ident()?.to_lowercase();
        self.eat_stmt_end()?;
        let mut fields = vec![];
        loop {
            self.skip_nl();
            if self.is_end_kw("type") || *self.peek() == Tok::Eof {
                break;
            }
            // Each line: FieldName As TypeName  (or blank/comment)
            if let Tok::Ident(_) = self.peek().clone() {
                let field_name = self.consume_ident()?.to_lowercase();
                let bounds = self.parse_type_field_bounds();
                let mut vba_type = if self.is_ident("as") {
                    self.advance();
                    self.consume_qualified_type_name()?
                } else {
                    "variant".into()
                };
                // A fixed-size array field is recorded as `long[0:2]`.
                if let Some(bounds) = bounds {
                    vba_type = format!("{vba_type}[{bounds}]");
                }
                fields.push((field_name, vba_type));
            }
            self.skip_to_eol();
        }
        self.consume_end_kw("type")?;
        let end = self.peek_span().start;
        self.skip_nl();
        Ok(TypeDef {
            name,
            fields,
            span: SourceSpan { start, end },
        })
    }

    /// The `(2)` or `(1 To 3, 0 To 1)` after a Type field's name, as
    /// `0:2` or `1:3,0:1`; a bound may be the name of a `Const`. `None` (and
    /// nothing consumed) for anything else.
    fn parse_type_field_bounds(&mut self) -> Option<String> {
        if *self.peek() != Tok::LParen {
            return None;
        }
        let start = self.pos;
        self.advance();
        let mut bounds = Vec::new();
        loop {
            let mut upper = self.parse_type_field_bound();
            let mut lower = Some("0".to_string());
            if self.is_ident("to") {
                self.advance();
                lower = upper;
                upper = self.parse_type_field_bound();
            }
            let (Some(lower), Some(upper)) = (lower, upper) else {
                break;
            };
            bounds.push(format!("{lower}:{upper}"));
            match self.peek() {
                Tok::Comma => self.advance(),
                Tok::RParen => {
                    self.advance();
                    return Some(bounds.join(","));
                }
                _ => break,
            };
        }
        self.pos = start;
        None
    }

    fn parse_type_field_bound(&mut self) -> Option<String> {
        let negative = *self.peek() == Tok::Minus;
        if negative {
            self.advance();
        }
        let bound = match self.peek().clone() {
            Tok::Int(n) => (if negative { -n } else { n }).to_string(),
            Tok::Ident(name) if !negative && !name.eq_ignore_ascii_case("to") => {
                name.to_lowercase()
            }
            _ => return None,
        };
        self.advance();
        Some(bound)
    }

    /// Consume a case-insensitive VBA type name, including a module-qualified
    /// form such as `Types.Point`. Keeping the dot inside the type token is
    /// important: it lets the VM resolve qualified UDTs without confusing
    /// them with member access in expressions.
    pub(super) fn consume_qualified_type_name(&mut self) -> Result<String, String> {
        let mut name = self.consume_ident()?.to_lowercase();
        if *self.peek() == Tok::Dot {
            self.advance();
            let member = self.consume_ident()?.to_lowercase();
            name.push('.');
            name.push_str(&member);
        }
        Ok(name)
    }

    pub(super) fn parse_sub(&mut self, access: AccessModifier) -> Result<SubDef, String> {
        self.expect_ident("sub")?;
        let name = self.consume_ident()?;
        self.expect_tok(Tok::LParen)?;
        let (params, param_types, param_modes) = self.parse_params()?;
        self.expect_tok(Tok::RParen)?;
        self.eat_stmt_end()?;
        let body = self.parse_stmts(|p| p.is_end_kw("sub"))?;
        self.consume_end_kw("sub")?;
        self.skip_nl();
        Ok(SubDef {
            name,
            module_name: None,
            params,
            param_types,
            param_modes,
            access,
            body,
        })
    }

    pub(super) fn parse_func(&mut self, access: AccessModifier) -> Result<FuncDef, String> {
        self.expect_ident("function")?;
        let name = self.consume_ident()?;
        self.expect_tok(Tok::LParen)?;
        let (params, param_types, param_modes) = self.parse_params()?;
        self.expect_tok(Tok::RParen)?;
        // Optional return-type annotation: `Function f(...) As Integer`.
        // Not enforced anywhere (elixcee is dynamically typed at runtime,
        // same as every parameter's own `As <Type>` — see `parse_params`),
        // just consumed so it doesn't trip `eat_stmt_end()` below. Previously
        // unhandled entirely: `Function f(x As Integer) As Integer` failed
        // with "expected newline, got Ident(\"as\")" right here.
        let return_type = if self.is_ident("as") {
            self.advance();
            Some(self.consume_qualified_type_name()?)
        } else {
            None
        };
        self.eat_stmt_end()?;
        let body = self.parse_stmts(|p| p.is_end_kw("function"))?;
        self.consume_end_kw("function")?;
        self.skip_nl();
        Ok(FuncDef {
            name,
            module_name: None,
            params,
            param_types,
            param_modes,
            return_type,
            access,
            body,
        })
    }

    pub(super) fn parse_property(&mut self, access: AccessModifier) -> Result<PropertyDef, String> {
        self.expect_ident("property")?;
        let kind = if self.is_ident("get") {
            self.advance();
            PropertyKind::Get
        } else if self.is_ident("let") {
            self.advance();
            PropertyKind::Let
        } else if self.is_ident("set") {
            self.advance();
            PropertyKind::Set
        } else {
            return Err("expected Get, Let, or Set after Property".to_string());
        };
        let name = self.consume_ident()?;
        self.expect_tok(Tok::LParen)?;
        let (params, param_types, param_modes) = self.parse_params()?;
        self.expect_tok(Tok::RParen)?;
        let return_type = if self.is_ident("as") {
            self.advance();
            Some(self.consume_qualified_type_name()?)
        } else {
            None
        };
        self.eat_stmt_end()?;
        let body = self.parse_stmts(|p| p.is_end_kw("property"))?;
        self.consume_end_kw("property")?;
        self.skip_nl();
        Ok(PropertyDef {
            name,
            module_name: None,
            kind,
            params,
            param_types,
            param_modes,
            return_type,
            access,
            body,
        })
    }

    pub(super) fn parse_params(&mut self) -> Result<ParsedParams, String> {
        let mut params = vec![];
        let mut param_types = vec![];
        let mut param_modes = vec![];
        while !matches!(self.peek(), Tok::RParen | Tok::Eof) {
            // VBA writes `Optional ByVal x`; `ByVal Optional x` is accepted too
            let optional_first = if self.is_ident("optional") {
                self.advance();
                true
            } else {
                false
            };
            let mode = if self.is_ident("byval") {
                self.advance();
                ParamMode::ByVal
            } else if self.is_ident("byref") {
                self.advance();
                ParamMode::ByRef
            } else {
                // VBA defaults to ByRef when no modifier is written.
                ParamMode::DefaultByRef
            };
            let optional = if self.is_ident("optional") {
                self.advance();
                true
            } else {
                optional_first
            };
            let param_array = if self.is_ident("paramarray") {
                self.advance();
                true
            } else {
                false
            };
            let name = self.consume_ident()?;
            params.push(name);
            if param_array {
                self.expect_tok(Tok::LParen)?;
                self.expect_tok(Tok::RParen)?;
            }
            // `arr() As Long`: an array parameter. The element type is not
            // checked; the array is passed like any other variable.
            let array_param =
                !param_array && *self.peek() == Tok::LParen && *self.peek_at(1) == Tok::RParen;
            if array_param {
                self.advance();
                self.advance();
            }
            // optional: As <type>
            let type_name = if self.is_ident("as") {
                self.advance();
                let declared = self.consume_qualified_type_name()?;
                (!array_param).then_some(declared)
            } else {
                None
            };
            param_types.push(type_name);
            let default = if optional && *self.peek() == Tok::Eq {
                self.advance();
                Some(self.parse_expr()?)
            } else {
                None
            };
            let mode = if param_array {
                ParamMode::ParamArray
            } else if optional {
                match mode {
                    ParamMode::ByVal => ParamMode::OptionalByVal(default),
                    _ => ParamMode::OptionalByRef(default),
                }
            } else {
                mode
            };
            param_modes.push(mode);
            if *self.peek() == Tok::Comma {
                self.advance();
            }
        }
        Ok((params, param_types, param_modes))
    }

    // ── Statement dispatch ─────────────────────────────────────────────────────
}

/// Replaces `Const` names in the array bounds of `Type` fields with their
/// values. A field whose bound is not a known integer constant loses its
/// bounds.
fn resolve_constant_bounds(type_defs: &mut [TypeDef], constants: &[ConstDef]) {
    let value = |bound: &str| {
        bound.parse::<i64>().ok().or_else(|| {
            let constant = constants.iter().find(|c| c.name == bound)?;
            match constant.value {
                Expr::Integer(n) => Some(n),
                _ => None,
            }
        })
    };
    for (_, vba_type) in type_defs.iter_mut().flat_map(|t| &mut t.fields) {
        let Some((base, bounds)) = vba_type.split_once('[') else {
            continue;
        };
        let resolved: Option<Vec<String>> = bounds
            .trim_end_matches(']')
            .split(',')
            .map(|dim| {
                let (lower, upper) = dim.split_once(':')?;
                Some(format!("{}:{}", value(lower)?, value(upper)?))
            })
            .collect();
        *vba_type = match resolved {
            Some(dims) => format!("{base}[{}]", dims.join(",")),
            None => base.to_string(),
        };
    }
}
