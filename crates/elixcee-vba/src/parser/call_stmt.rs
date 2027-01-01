//! Identifier-led statements and calls.

use super::*;

impl Parser {
    // ident-starting: assignment, array_write, call_stmt (without Call keyword)
    pub(super) fn parse_ident_stmt(&mut self) -> Result<Stmt, String> {
        let name = self.consume_ident()?;
        // Label: "ErrHandler:". The `:` is deliberately NOT consumed here —
        // `eat_stmt_end` takes it as the statement terminator, which is what
        // makes real VBA's `label1: a = 1` (a label and a statement on one
        // line) parse as two statements rather than a parse error.
        if *self.peek() == Tok::Colon {
            return Ok(Stmt::Label(name));
        }
        if *self.peek() == Tok::LParen {
            self.advance(); // (
            let mut args: Vec<Expr> = vec![];
            if *self.peek() != Tok::RParen {
                args.push(self.parse_expr()?);
                while *self.peek() == Tok::Comma {
                    self.advance();
                    args.push(self.parse_expr()?);
                }
            }
            self.expect_tok(Tok::RParen)?;
            if *self.peek() == Tok::Eq {
                // array write: name(indices...) = value
                self.advance();
                let value = self.parse_expr()?;
                let indices: Vec<Expr> = args;
                Ok(Stmt::ArrayWrite {
                    name,
                    indices,
                    value,
                })
            } else if *self.peek() == Tok::Dot && matches!(self.peek_at(1), Tok::Ident(_)) {
                // arr(i).Field = val
                self.advance(); // consume '.'
                let field = self.consume_ident()?.to_lowercase();
                if self.is_record_name(&name) && self.is_path_tail() {
                    let path = vec![
                        PathStep::Index(args.clone()),
                        PathStep::Field(field.clone()),
                    ];
                    if let Some(stmt) = self.parse_record_path_set(&name, path)? {
                        return Ok(stmt);
                    }
                }
                if *self.peek() == Tok::Eq {
                    self.advance();
                    let value = self.parse_expr()?;
                    Ok(Stmt::ArrayRecordSet {
                        name,
                        indices: args,
                        field,
                        value,
                    })
                } else {
                    // Leave the trailing newline for the caller's own
                    // `eat_stmt_end()` (the ident-statement dispatch fallback) —
                    // see the identical note on the EntireRow fallback above.
                    self.skip_to_stmt_end();
                    Ok(Stmt::Unsupported {
                        reason: format!(
                            "'{}(...).{}' read without assignment has no effect",
                            name, field
                        ),
                    })
                }
            } else {
                // `Bump (x)` without `Call`: the parentheses belong to the
                // argument, which is then passed by value.
                let args = match args.as_slice() {
                    [Expr::Var(_)] => vec![Expr::FuncCall {
                        name: "__byval".to_string(),
                        args,
                    }],
                    _ => args,
                };
                Ok(Stmt::CallSub { name, args })
            }
        } else if *self.peek() == Tok::Eq {
            self.advance();
            let value = self.parse_expr()?;
            Ok(Stmt::Assignment { var: name, value })
        } else if *self.peek() == Tok::Dot
            && (self.is_ident_at(1, "add") || self.is_ident_at(1, "remove"))
        {
            self.advance(); // '.'
            let method = self.consume_ident()?;
            self.parse_collection_method_stmt(CollectionTarget::Variable(name), &method)
        } else if *self.peek() == Tok::Dot && self.is_ident_at(1, "copy") {
            // <var>.Copy [Destination:=Range(addr)] — the object-variable
            // sibling of `Range("addr").Copy` (see `parse_range_stmt`'s
            // "copy" arm, same `Destination:=` grammar). Checked ahead of
            // the generic `.field`/`.field = value` branch below so `.Copy`
            // never gets swallowed into a bogus `RecordSet`/`Unsupported`.
            self.advance(); // '.'
            self.advance(); // 'copy'
            // `ws.Copy Before:=Worksheets(1)`: a Worksheet variable.
            if (self.is_ident("before") || self.is_ident("after"))
                && *self.peek_at(1) == Tok::ColonEq
            {
                let args = self.parse_method_call_args()?;
                return Ok(Stmt::ObjectMethodCall {
                    target: ObjectTarget::Variable(name),
                    method: "copy".to_string(),
                    args,
                });
            }
            // `r.Copy Range("D1")`, `r.Copy Destination:=Cells(1, 4)`,
            // `r.Copy ws.Range("A1")`: any other destination is an ordinary
            // argument list, run by the Range object's own `Copy`.
            let literal_destination = self.is_ident("destination")
                && *self.peek_at(1) == Tok::ColonEq
                && self.is_ident_at(2, "range")
                && *self.peek_at(3) == Tok::LParen;
            if !self.is_stmt_end() && !literal_destination {
                let args = self.parse_method_call_args()?;
                return Ok(Stmt::ObjectMethodCall {
                    target: ObjectTarget::Variable(name),
                    method: "copy".to_string(),
                    args,
                });
            }
            let dst = if self.is_ident("destination") {
                self.advance();
                self.expect_tok(Tok::ColonEq)?;
                self.expect_ident("range")?;
                self.expect_tok(Tok::LParen)?;
                let d = self.consume_range_addr()?;
                self.expect_tok(Tok::RParen)?;
                Some(d)
            } else {
                None
            };
            Ok(Stmt::RangeObjectCopy { var: name, dst })
        } else if *self.peek() == Tok::Dot
            && (self.is_ident_at(1, "range") || self.is_ident_at(1, "cells"))
            && *self.peek_at(2) == Tok::LParen
        {
            // <var>.Range(addr).Value/Formula = val / <var>.Cells(r,c).Value
            // = val (Phase 2C item 7) — the object-variable sibling of
            // `Sheets(...).Range(...)`/`.Cells(...)` (see
            // `parse_sheet_property_write`), for a `<var>` a `Set var =
            // ActiveSheet` assigned a Worksheet reference to.
            // `Expr::ObjectVarSheet` resolves against `Vm::object_variables`
            // at *runtime* — the parser can't know `<var>`'s type here, same
            // situation the `.Copy` branch above already accepts. Checked
            // ahead of the generic `.field = value` branch below (guarded
            // on an immediate `(` so a genuine UDT field literally named
            // "range"/"cells" — vanishingly unlikely, but same caution
            // `WithRecord`'s own `s != "range" && s != "cells"` guard
            // takes) still falls through there instead).
            self.parse_sheet_property_write(Expr::ObjectVarSheet(name))
        } else if *self.peek() == Tok::Dot
            && (self.is_ident_at(1, "worksheets") || self.is_ident_at(1, "sheets"))
            && *self.peek_at(2) == Tok::LParen
        {
            // <var>.Worksheets(...)/.Sheets(...) (Phase 2C item 8) — the
            // object-variable sibling of `ThisWorkbook.Worksheets(...)`/
            // `ActiveWorkbook.Worksheets(...)` (see `parse_stmt`'s
            // "thisworkbook"|"activeworkbook" arm), for a `<var>` a `Set
            // var = ThisWorkbook` assigned a Workbook reference to. elixcee
            // only ever has one workbook loaded, so — same as those two
            // keywords — this just skips the qualifier and re-enters the
            // plain `Worksheets(...)/Sheets(...)` grammar; nothing here (or
            // in the VM — see `ObjectRef::Workbook`) checks that `<var>`
            // actually holds a Workbook reference. Guarded on an immediate
            // `(` — same reason as the `.Range(`/`.Cells(` branch above —
            // so a paren-less `wb.Worksheets.Count` (a real, if unmodeled,
            // VBA read) or a UDT field literally named "worksheets"/"sheets"
            // still falls through to the generic path below instead of a
            // hard `expected LParen` error.
            self.advance(); // '.'
            self.pending_workbook = Some(Expr::Var(name));
            let stmt = self.parse_sheets_stmt();
            self.pending_workbook = None;
            stmt
        } else if *self.peek() == Tok::Dot {
            // p.field = val  /  p.a.b = val  /  p.method (noop)
            self.advance(); // consume first '.'
            let field = self.consume_ident()?.to_lowercase();
            if matches!(
                field.as_str(),
                "activate" | "select" | "removeall" | "clear" | "clearcontents"
            ) && self.is_stmt_end()
            {
                return Ok(Stmt::ObjectMethodCall {
                    target: ObjectTarget::Variable(name),
                    method: field,
                    args: Vec::new(),
                });
            }
            if *self.peek() != Tok::Eq && *self.peek() != Tok::Dot && !self.is_stmt_end() {
                let args = self.parse_method_call_args()?;
                if *self.peek() == Tok::Eq {
                    self.advance();
                    let value = self.parse_expr()?;
                    return Ok(Stmt::ObjectPropertyLet {
                        target: ObjectTarget::Variable(name),
                        member: field,
                        args,
                        value,
                    });
                }
                if *self.peek() == Tok::Dot && self.is_record_name(&name) {
                    let path = vec![
                        PathStep::Field(field.to_lowercase()),
                        PathStep::Index(args.clone()),
                    ];
                    if let Some(stmt) = self.parse_record_path_set(&name, path)? {
                        return Ok(stmt);
                    }
                }
                return Ok(Stmt::ObjectMethodCall {
                    target: ObjectTarget::Variable(name),
                    method: field,
                    args,
                });
            }
            let mut fields = vec![field];
            // Collect additional .field segments (nested access)
            while *self.peek() == Tok::Dot && matches!(self.peek_at(1), Tok::Ident(_)) {
                self.advance(); // consume '.'
                fields.push(self.consume_ident()?.to_lowercase());
            }
            if fields.len() > 1 && self.is_record_name(&name) && *self.peek() == Tok::LParen {
                let path = fields.iter().cloned().map(PathStep::Field).collect();
                if let Some(stmt) = self.parse_record_path_set(&name, path)? {
                    return Ok(stmt);
                }
            }
            if *self.peek() == Tok::Eq {
                self.advance();
                let value = self.parse_expr()?;
                if fields.len() == 1 {
                    Ok(Stmt::RecordSet {
                        var: name,
                        field: fields.remove(0),
                        value,
                    })
                } else {
                    Ok(Stmt::RecordSetNested {
                        var: name,
                        fields,
                        value,
                    })
                }
            } else if fields.len() == 1 && self.is_stmt_end() {
                // `obj.Method` with no arguments and no parentheses: a call,
                // the same as `obj.Method()` (a class Sub runs; built-in
                // objects report an unmodeled method as they do for `()`).
                Ok(Stmt::ObjectMethodCall {
                    target: ObjectTarget::Variable(name),
                    method: fields.remove(0),
                    args: Vec::new(),
                })
            } else {
                // p.a.b / property access without assignment — skip to
                // EOL (noop). Leave the trailing newline for the caller's
                // own `eat_stmt_end()` — see the identical note above.
                self.skip_to_stmt_end();
                Ok(Stmt::Unsupported {
                    reason: format!(
                        "'{}.{}' read without assignment has no effect",
                        name,
                        fields.join(".")
                    ),
                })
            }
        } else {
            // `Name [arg, ...]` — a procedure call without `Call`. Whether
            // `Name` is a user procedure is only known once every module is
            // loaded, so the VM and `check` decide; an unknown name keeps
            // the old skip-and-report behavior (`bare_statement_reason`).
            let start = self.pos;
            if let Ok(args) = self.parse_bare_call_args()
                && self.is_stmt_end()
            {
                return Ok(Stmt::BareCall { name, args });
            }
            self.pos = start;
            self.skip_to_stmt_end();
            Ok(Stmt::Unsupported {
                reason: bare_statement_reason(&name),
            })
        }
    }

    /// Parse the data-only subset of VBA's built-in Collection methods.
    /// Both the idiomatic statement form (`c.Add value, key`) and a
    /// parenthesized form are accepted. `Add` keeps all four VBA argument
    /// slots so keyed insertion and Before/After positioning do not need a
    /// later AST break.
    pub(super) fn parse_collection_method_stmt(
        &mut self,
        target: CollectionTarget,
        method: &str,
    ) -> Result<Stmt, String> {
        let parenthesized = if *self.peek() == Tok::LParen {
            self.advance();
            true
        } else {
            false
        };

        if method == "remove" {
            if self.is_ident("index") && *self.peek_at(1) == Tok::ColonEq {
                self.advance();
                self.advance();
            }
            let index = self.parse_expr()?;
            if parenthesized {
                self.expect_tok(Tok::RParen)?;
            }
            return Ok(Stmt::CollectionRemove { target, index });
        }

        let mut slots: [Option<Expr>; 4] = [None, None, None, None];
        let mut positional = 0usize;
        while !(parenthesized && *self.peek() == Tok::RParen) && !self.is_stmt_end() {
            if *self.peek() == Tok::Comma {
                positional = positional.saturating_add(1);
                self.advance();
                continue;
            }

            let named_slot =
                if matches!(self.peek(), Tok::Ident(_)) && *self.peek_at(1) == Tok::ColonEq {
                    let name = self.consume_ident()?;
                    self.advance(); // ':='
                    Some(match name.as_str() {
                        "item" => 0,
                        "key" => 1,
                        "before" => 2,
                        "after" => 3,
                        _ => return Err(format!("Collection.Add: unknown argument '{name}'")),
                    })
                } else {
                    None
                };
            let slot = named_slot.unwrap_or(positional);
            if slot >= slots.len() {
                return Err("Collection.Add: too many arguments".to_string());
            }
            if slots[slot].is_some() {
                return Err("Collection.Add: duplicate argument".to_string());
            }
            slots[slot] = Some(self.parse_expr()?);

            if *self.peek() == Tok::Comma {
                self.advance();
                positional = positional.saturating_add(1);
            } else {
                break;
            }
        }
        if parenthesized {
            self.expect_tok(Tok::RParen)?;
        }
        let [item, key, before, after] = slots;
        let item = item.ok_or_else(|| "Collection.Add requires an item".to_string())?;
        Ok(Stmt::CollectionAdd {
            target,
            item,
            key,
            before,
            after,
        })
    }

    // ── Expression parser ──────────────────────────────────────────────────────

    pub(super) fn parse_arg_list(&mut self) -> Result<Vec<Expr>, String> {
        let mut args = vec![];
        if *self.peek() == Tok::RParen {
            return Ok(args);
        }
        args.push(self.parse_call_arg_or_omitted(|tok| *tok == Tok::RParen)?);
        while *self.peek() == Tok::Comma {
            self.advance();
            args.push(self.parse_call_arg_or_omitted(|tok| *tok == Tok::RParen)?);
        }
        Ok(args)
    }

    /// One argument slot of a call. An empty slot between commas (`F(1, ,
    /// 3)`) or before the closing token (`F(1, )`) is an omitted Optional
    /// argument, bound by the callee exactly like a named-call omission.
    pub(super) fn parse_call_arg_or_omitted(
        &mut self,
        closes: impl Fn(&Tok) -> bool,
    ) -> Result<Expr, String> {
        if *self.peek() == Tok::Comma || closes(self.peek()) {
            return Ok(Expr::OmittedArg);
        }
        self.parse_call_arg()
    }

    /// Arguments of a procedure call written without `Call` or parentheses
    /// (`Fill 5, , "x"`), up to the end of the statement.
    pub(super) fn parse_bare_call_args(&mut self) -> Result<Vec<Expr>, String> {
        let mut args = Vec::new();
        if self.is_stmt_end() {
            return Ok(args);
        }
        let ends = |tok: &Tok| matches!(tok, Tok::Newline | Tok::Eof | Tok::Colon);
        args.push(self.parse_call_arg_or_omitted(ends)?);
        while *self.peek() == Tok::Comma {
            self.advance();
            args.push(self.parse_call_arg_or_omitted(ends)?);
        }
        Ok(args)
    }

    pub(super) fn parse_call_arg(&mut self) -> Result<Expr, String> {
        if matches!(self.peek(), Tok::Ident(_)) && *self.peek_at(1) == Tok::ColonEq {
            let name = self.consume_ident()?;
            self.advance();
            return Ok(Expr::NamedArg {
                name,
                value: Box::new(self.parse_expr()?),
            });
        }
        self.parse_expr()
    }

    pub(super) fn parse_debug_print(&mut self) -> Result<Stmt, String> {
        let mut values = Vec::new();
        while !self.is_stmt_end() {
            values.push(self.parse_expr()?);
            if *self.peek() == Tok::Comma {
                self.advance();
                continue;
            }
            break;
        }
        Ok(Stmt::DebugPrint { values })
    }

    /// `var<path> = value`. `None`, with nothing consumed, when the path is
    /// not followed by `=`.
    fn parse_record_path_set(
        &mut self,
        var: &str,
        path: Vec<PathStep>,
    ) -> Result<Option<Stmt>, String> {
        let start = self.pos;
        let path = self.parse_record_path(path)?;
        if *self.peek() != Tok::Eq {
            self.pos = start;
            return Ok(None);
        }
        self.advance();
        let value = self.parse_expr()?;
        Ok(Some(Stmt::RecordPathSet {
            var: var.to_string(),
            path,
            value,
        }))
    }
}
