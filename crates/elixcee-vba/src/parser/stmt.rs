//! Statement dispatch, Exit/On Error/Dim/Set.

use super::*;

impl Parser {
    pub(super) fn parse_stmt(&mut self) -> Result<Option<Stmt>, String> {
        if *self.peek() == Tok::Dot && self.at_host_chain() {
            let s = self.parse_host_stmt()?;
            self.eat_stmt_end()?;
            return Ok(Some(s));
        }
        // The tok at this point is not a Newline (caller skips those)
        match self.peek() {
            Tok::Eof | Tok::Newline => return Ok(None),
            Tok::Ident(_) => {}
            // A bare `.member` statement inside a With body. Handled here,
            // in the general statement dispatch, so it is valid wherever a
            // statement is — including inside an `If`/`For`/`Do`/`Select
            // Case` nested in the body, which the old With-body-only
            // special case never reached.
            Tok::Dot => {
                let s = self.parse_with_dot_stmt()?;
                self.eat_stmt_end()?;
                return Ok(Some(s));
            }
            _ => {
                return Err(format!(
                    "unexpected token starting statement: {:?}",
                    self.peek()
                ));
            }
        }

        // A bare `name = ...` is always a plain assignment, even when `name`
        // collides with a block-construct keyword below (e.g. `do = 0`,
        // `select = 1`) — no VBA statement keyword's grammar puts `=`
        // immediately after itself, so this check must run before any
        // keyword dispatch, block-construct or not (moving the block-
        // construct checks ahead of this by mistake, during the refactor
        // that added `parse_simple_stmt_no_eol`, broke exactly this case —
        // caught by `prop_vba_assignment_parses` before it shipped).
        if *self.peek_at(1) == Tok::Eq {
            let s = self.parse_ident_stmt()?;
            self.eat_stmt_end()?;
            return Ok(Some(s));
        }

        // `Attribute Macro1.VB_ProcData.VB_Invoke_Func = "q\n14"` and
        // `Attribute Macro1.VB_Description = "..."` sit inside recorded macros
        // in every exported module. They are metadata, not code.
        if self.is_ident("attribute") && matches!(self.peek_at(1), Tok::Ident(_)) {
            self.skip_to_eol();
            return Ok(None);
        }

        // Block constructs self-manage their own terminator (End X / Next /
        // Loop / Wend, each already followed by `skip_nl()`) — they don't
        // go through `parse_simple_stmt_no_eol`/`eat_stmt_end()` at all, and
        // (being blocks, not single statements) don't belong inside a
        // single-line `If`'s Then/Else branch either.
        if self.is_ident("do") {
            return Ok(Some(self.parse_do_loop()?));
        }
        if self.is_ident("select") {
            return Ok(Some(self.parse_select_case()?));
        }
        if self.is_ident("with") {
            return Ok(Some(self.parse_with()?));
        }
        if self.is_ident("for") && self.is_ident_at(1, "each") {
            return Ok(Some(self.parse_for_each()?));
        }
        if self.is_ident("for") {
            return Ok(Some(self.parse_for()?));
        }
        if self.is_ident("if") {
            return Ok(Some(self.parse_if()?));
        }
        if self.is_ident("while") {
            return Ok(Some(self.parse_while_wend()?));
        }

        let s = self.parse_simple_stmt_or_chain()?;
        self.eat_stmt_end()?;
        Ok(Some(s))
    }

    /// Parses one "simple" statement — every statement `parse_stmt` handles
    /// except the block constructs above (Do/Select/With/For/If/While,
    /// which self-manage their own terminator and don't make sense inside
    /// a single-line `If`'s Then/Else branch anyway) — WITHOUT consuming
    /// the trailing newline/terminator. Shared by `parse_stmt` (which calls
    /// `eat_stmt_end()` right after) and `parse_single_line_if_branch` (which
    /// checks for `Else`/newline itself instead) — extracted specifically
    /// so a single-line `If`'s branches get the *same* statement coverage
    /// block-form VBA already has. Before this, `parse_single_line_if_branch`
    /// only recognized identifier-led statements via `parse_ident_stmt`, so
    /// `If cond Then Range("A1").Value = 1` mis-parsed as an array write to
    /// a variable literally named "range" (`parse_ident_stmt`'s own
    /// `name(args) = value` branch) instead of a Range statement — found by
    /// `compat/vba-semantics/` on this exact case, not by source audit.
    pub(super) fn parse_simple_stmt_no_eol(&mut self) -> Result<Stmt, String> {
        let first = match self.peek() {
            Tok::Ident(s) => s.clone(),
            _ => {
                return Err(format!(
                    "unexpected token starting statement: {:?}",
                    self.peek()
                ));
            }
        };

        // A bare `name = ...` is always a plain assignment, even when `name`
        // collides with one of the statement keywords below (e.g. `do = 0`,
        // `select = 1`) — no VBA statement keyword's grammar puts `=`
        // immediately after itself (Dim/Const/For/etc. all require a name or
        // expression there instead), so this check is safe and general
        // rather than needing a per-keyword lookahead guard (the `"on" if
        // ...`-style fix below only disambiguates `On Error` specifically).
        if *self.peek_at(1) == Tok::Eq {
            return self.parse_ident_stmt();
        }
        if self.at_host_chain() {
            return self.parse_host_stmt();
        }

        match first.as_str() {
            "exit" => self.parse_exit(),
            "raiseevent" if matches!(self.peek_at(1), Tok::Ident(_)) => self.parse_raise_event(),
            "on" if self.is_ident_at(1, "error") => self.parse_on_error(),
            "goto" => {
                self.advance();
                let label = self.consume_ident()?;
                Ok(Stmt::GoTo(label))
            }
            "resume" => {
                self.advance();
                let next = if self.is_ident("next") {
                    self.advance();
                    true
                } else {
                    false
                };
                let label = match self.peek() {
                    Tok::Ident(label) if !next && label != "else" => Some(self.consume_ident()?),
                    Tok::Int(0) if !next => {
                        self.advance();
                        None
                    }
                    _ => None,
                };
                Ok(Stmt::Resume { next, label })
            }
            "set" => self.parse_set(),
            "dim" => self.parse_dim(),
            "redim" => self.parse_redim(),
            "erase" => self.parse_erase(),
            "const" => self.parse_const(),
            "msgbox" => self.parse_msgbox(),
            "call" => self.parse_call_stmt(),
            "range" => self.parse_range_stmt(),
            "cells" => self.parse_cell_write_stmt(),
            "rows" => self.parse_rows_cols_stmt("rows", Axis::Row),
            "columns" => self.parse_rows_cols_stmt("columns", Axis::Column),
            "application" => self.parse_application_stmt(),
            "worksheetfunction" => self.parse_wsf_call_stmt(None),
            "worksheets" | "sheets" => self.parse_sheets_stmt(),
            "workbooks" => self.parse_workbook_qualified_stmt(),
            // `ActiveSheet.Range(...)`/`.Cells(...)`/`.Delete`/... (Milestone
            // B7c item 6) — same suffix grammar as `Worksheets(...)`, just
            // rooted at `Expr::ActiveSheetRef` instead of a parenthesized key.
            "activesheet" => {
                self.advance();
                self.parse_sheet_property_write(Expr::ActiveSheetRef)
            }
            // `ThisWorkbook.Worksheets(...)` / `ActiveWorkbook.Worksheets(...)`
            // (Milestone B7c item 6) — elixcee only ever has one workbook
            // loaded (see `Expr::WorkbookQualifiedSheet`'s doc), so these
            // are just the bare `Worksheets(...)`/`Sheets(...)` form with an
            // always-true qualifier: skip it and re-enter the same parse.
            "thisworkbook" | "activeworkbook"
                if self.is_ident_at(2, "worksheets") || self.is_ident_at(2, "sheets") =>
            {
                let qualifier = self.consume_ident()?; // 'thisworkbook' | 'activeworkbook'
                self.expect_tok(Tok::Dot)?;
                self.pending_workbook = Some(Expr::Var(qualifier));
                let stmt = self.parse_sheets_stmt();
                self.pending_workbook = None;
                stmt
            }
            // `ThisWorkbook.Activate`, `ActiveWorkbook.Close SaveChanges:=False`
            "thisworkbook" | "activeworkbook"
                if *self.peek_at(1) == Tok::Dot
                    && (self.is_ident_at(2, "close") || self.is_ident_at(2, "activate")) =>
            {
                let qualifier = self.consume_ident()?;
                self.advance(); // '.'
                let method = self.consume_ident()?;
                let args = self.parse_method_call_args()?;
                Ok(Stmt::WorkbookMethod {
                    workbook: ObjectExpr::Var(qualifier),
                    method,
                    args,
                })
            }
            // A bare `Calculate` is `Application.Calculate`.
            "calculate" if matches!(self.peek_at(1), Tok::Newline | Tok::Colon | Tok::Eof) => {
                self.advance();
                Ok(Stmt::Assignment {
                    var: "_".into(),
                    value: Expr::FuncCall {
                        name: "__application_calculate".to_string(),
                        args: Vec::new(),
                    },
                })
            }
            // Access/scope modifiers before Dim/Const inside a sub
            "public" | "private" | "static" | "friend" => {
                let is_static = first == "static";
                self.advance(); // consume modifier
                if self.is_ident("dim") {
                    let declaration = self.parse_dim()?;
                    if is_static {
                        Ok(Stmt::StaticDecl {
                            declaration: Box::new(declaration),
                        })
                    } else {
                        Ok(declaration)
                    }
                } else if is_static {
                    let mut decls = vec![self.parse_dim_declarator()?];
                    while *self.peek() == Tok::Comma {
                        self.advance();
                        decls.push(self.parse_dim_declarator()?);
                    }
                    let declaration = if decls.len() == 1 {
                        decls.remove(0)
                    } else {
                        Stmt::DimMulti(decls)
                    };
                    Ok(Stmt::StaticDecl {
                        declaration: Box::new(declaration),
                    })
                } else if self.is_ident("const") {
                    self.parse_const()
                } else {
                    self.skip_to_stmt_end();
                    Ok(Stmt::Dim)
                }
            }
            // Debug.Print is observable through the VM diagnostic sink;
            // Debug.Assert is retained so the host can choose an explicit
            // ignore-or-error policy without GUI interaction.
            "debug" => {
                self.advance();
                self.expect_tok(Tok::Dot)?;
                if self.is_ident("print") {
                    self.advance();
                    self.parse_debug_print()
                } else if self.is_ident("assert") {
                    self.advance();
                    Ok(Stmt::DebugAssert {
                        condition: self.parse_expr()?,
                    })
                } else {
                    self.skip_to_stmt_end();
                    Ok(Stmt::Unsupported {
                        reason: "unknown Debug member".to_string(),
                    })
                }
            }
            // `Err.Clear` / `Err.Raise ...` — guarded on the exact member
            // name (same precedent as the `thisworkbook`/`activeworkbook`
            // arms above), so a genuine user variable named `err` with an
            // unrelated UDT field (`err.code = 1`) still parses as ordinary
            // assignment/field access, untouched.
            "err" if self.is_ident_at(2, "clear") || self.is_ident_at(2, "raise") => {
                self.parse_err_stmt()
            }
            _ => self.parse_ident_stmt(),
        }
    }

    /// `RaiseEvent Name` or `RaiseEvent Name(a, b)`.
    pub(super) fn parse_raise_event(&mut self) -> Result<Stmt, String> {
        self.expect_ident("raiseevent")?;
        let name = self.consume_ident()?;
        let mut args = Vec::new();
        if *self.peek() == Tok::LParen {
            self.advance();
            args = self.parse_arg_list()?;
            self.expect_tok(Tok::RParen)?;
        }
        Ok(Stmt::RaiseEvent { name, args })
    }

    // ── Control flow ───────────────────────────────────────────────────────────

    pub(super) fn parse_exit(&mut self) -> Result<Stmt, String> {
        self.expect_ident("exit")?;
        match self.consume_ident()?.as_str() {
            "for" => Ok(Stmt::ExitFor),
            "do" => Ok(Stmt::ExitDo),
            "sub" => Ok(Stmt::ExitSub),
            "function" => Ok(Stmt::ExitFunction),
            other => Err(format!("unknown exit target: {}", other)),
        }
    }

    pub(super) fn parse_on_error(&mut self) -> Result<Stmt, String> {
        self.expect_ident("on")?;
        self.expect_ident("error")?;
        if self.is_ident("resume") {
            self.advance();
            self.expect_ident("next")?;
            Ok(Stmt::OnError { resume_next: true })
        } else if self.is_ident("goto") {
            self.advance();
            match self.peek().clone() {
                Tok::Int(0) => {
                    self.advance();
                    Ok(Stmt::OnError { resume_next: false })
                }
                Tok::Ident(_) => {
                    let label = self.consume_ident()?;
                    Ok(Stmt::OnErrorGoTo(label))
                }
                _ => {
                    self.advance();
                    Ok(Stmt::OnError { resume_next: false })
                }
            }
        } else {
            Err(format!("unexpected On Error action: {:?}", self.peek()))
        }
    }

    /// `Err.Clear` / `Err.Raise Number[, Source][, Description][, HelpFile]
    /// [, HelpContext]`. Real VBA's positional slots are (Number, Source,
    /// Description, HelpFile, HelpContext); any of the four after Number
    /// may be skipped with a bare comma (`Err.Raise 513, , "custom text"`
    /// — the idiomatic form for "no custom Source"), so this can't just
    /// split on commas positionally without risking reading a supplied
    /// Description as Source.
    pub(super) fn parse_err_stmt(&mut self) -> Result<Stmt, String> {
        self.expect_ident("err")?;
        self.expect_tok(Tok::Dot)?;
        if self.is_ident("clear") {
            self.advance();
            return Ok(Stmt::ErrClear);
        }
        self.expect_ident("raise")?;
        let number = self.parse_expr()?;
        // Source, Description, HelpFile, HelpContext, in that fixed order —
        // each slot only advances past its own leading comma, so a bare
        // comma correctly skips exactly one slot.
        let mut rest: [Option<Expr>; 4] = [None, None, None, None];
        for slot in rest.iter_mut() {
            if *self.peek() != Tok::Comma {
                break;
            }
            self.advance();
            if *self.peek() != Tok::Comma && !self.is_stmt_end() {
                *slot = Some(self.parse_expr()?);
            }
        }
        let [source, description, help_file, help_context] = rest;
        Ok(Stmt::ErrRaise {
            number,
            source,
            description,
            help_file,
            help_context,
        })
    }

    pub(super) fn is_stmt_end(&self) -> bool {
        matches!(self.peek(), Tok::Newline | Tok::Eof | Tok::Colon)
    }

    // ── Simple statements ──────────────────────────────────────────────────────

    /// Known VBA built-in type names that do NOT correspond to a user-defined type.
    pub(super) fn is_vba_builtin_type(name: &str) -> bool {
        matches!(
            name,
            "integer"
                | "long"
                | "longlong"
                | "single"
                | "double"
                | "currency"
                | "boolean"
                | "string"
                | "date"
                | "object"
                | "variant"
                | "byte"
                | "decimal"
        )
    }

    /// The `As <type>` just consumed, lowercased.
    fn previous_ident(&self) -> Option<String> {
        match self.tokens.get(self.pos.checked_sub(2)?..self.pos)? {
            [Tok::Ident(keyword), Tok::Ident(name)] if keyword.eq_ignore_ascii_case("as") => {
                Some(name.to_ascii_lowercase())
            }
            _ => None,
        }
    }

    /// `Dim <decl> [, <decl> ...]` — each declarator is parsed by
    /// `parse_dim_declarator`; a single declarator returns exactly what it
    /// used to (no `DimMulti` wrapper, so existing single-declarator tests
    /// stay byte-for-byte unchanged), two or more wrap into `DimMulti`.
    pub(super) fn parse_dim(&mut self) -> Result<Stmt, String> {
        self.expect_ident("dim")?;
        let mut decls = Vec::new();
        loop {
            match self.parse_dim_declarator()? {
                Stmt::DimMulti(parts) => decls.extend(parts),
                decl => decls.push(decl),
            }
            if *self.peek() != Tok::Comma {
                break;
            }
            self.advance();
        }
        if decls.len() == 1 {
            Ok(decls.pop().unwrap())
        } else {
            Ok(Stmt::DimMulti(decls))
        }
    }

    /// One `Dim`/`Public`/`Private`/`Static` declarator: `name [(sizes)] [As
    /// TypeName]`. Consumes exactly the declarator's own tokens — trailing
    /// `, nextDecl` is left for the caller's comma loop, and the terminating
    /// newline is left for the statement dispatcher's `eat_stmt_end()`.
    pub(super) fn parse_dim_declarator(&mut self) -> Result<Stmt, String> {
        // dim_array_decl: ident (
        if matches!(self.peek(), Tok::Ident(_)) && *self.peek_at(1) == Tok::LParen {
            let name = self.consume_ident()?;
            self.advance(); // (
            // `Dim arr()` — empty parens, a dynamic array sized later by
            // `ReDim` — has no dimensions to parse at all.
            let mut sizes = Vec::new();
            if *self.peek() != Tok::RParen {
                sizes.push(self.parse_array_dim()?);
                while *self.peek() == Tok::Comma {
                    self.advance();
                    sizes.push(self.parse_array_dim()?);
                }
            }
            self.expect_tok(Tok::RParen)?;
            if self.is_ident("as") {
                self.advance();
                let type_name = self.consume_qualified_type_name()?;
                if type_name == "object" || !Self::is_vba_builtin_type(&type_name) {
                    return Ok(Stmt::DimArrayRecord {
                        name,
                        sizes,
                        type_name,
                    });
                }
            }
            let type_name = self.previous_ident();
            if let Some(type_name) = type_name.filter(|t| {
                matches!(
                    t.as_str(),
                    "byte"
                        | "integer"
                        | "long"
                        | "longlong"
                        | "single"
                        | "double"
                        | "currency"
                        | "boolean"
                        | "string"
                )
            }) {
                return Ok(Stmt::DimMulti(vec![
                    Stmt::DimArray {
                        name: name.clone(),
                        sizes,
                    },
                    Stmt::ArrayElementType { name, type_name },
                ]));
            }
            Ok(Stmt::DimArray { name, sizes })
        } else if matches!(self.peek(), Tok::Ident(_)) {
            // Dim varName [As TypeName]
            let var = self.consume_ident()?;
            if self.is_ident("as") {
                self.advance();
                let instantiate = if self.is_ident("new") {
                    self.advance();
                    true
                } else {
                    false
                };
                let type_name = self.consume_qualified_type_name()?;
                if instantiate && type_name == "collection" {
                    return Ok(Stmt::DimObjectNew {
                        var,
                        type_name,
                        value: ObjectExpr::NewCollection,
                    });
                }
                if instantiate && type_name == "scripting.dictionary" {
                    return Ok(Stmt::DimObjectNew {
                        var,
                        type_name: "scripting.dictionary".to_string(),
                        value: ObjectExpr::NewDictionary,
                    });
                }
                if instantiate {
                    return Ok(Stmt::DimObjectNew {
                        var,
                        value: ObjectExpr::NewClass(type_name.clone()),
                        type_name,
                    });
                }
                // Keep declarations whose type affects runtime assignment.
                // `As String * 10` stays untyped: fixed-length strings are
                // not modeled.
                let typed = !matches!(type_name.as_str(), "variant" | "date" | "decimal")
                    && *self.peek() != Tok::Star;
                if typed {
                    return Ok(Stmt::DimRecord { var, type_name });
                }
            }
            // Built-in type or bare Dim → no-op. Consume any trailing
            // per-declarator syntax this grammar doesn't model (e.g. `As
            // String * 10`'s fixed-length-string suffix) up to the next
            // declarator-separating comma, so it reaches the outer comma
            // loop instead of hard-failing at `eat_stmt_end()` — the
            // single-declarator form had this same tolerance (bounded by
            // EOL instead of comma) before the comma loop existed.
            while !matches!(
                self.peek(),
                Tok::Comma | Tok::Newline | Tok::Eof | Tok::Colon
            ) {
                self.advance();
            }
            Ok(Stmt::DimBare { var })
        } else {
            // Not even an identifier here (malformed `Dim`) — same
            // permissive no-op the pre-comma-loop parser gave any
            // unparseable `Dim` line, just bounded by comma now so a
            // trailing `, nextDecl` still reaches the outer loop.
            while !matches!(
                self.peek(),
                Tok::Comma | Tok::Newline | Tok::Eof | Tok::Colon
            ) {
                self.advance();
            }
            Ok(Stmt::Dim)
        }
    }

    /// One dimension inside a `Dim`/`ReDim` size list: a bare upper-bound
    /// expression (`5`), or an explicit `lo To hi` pair (`2 To 8`).
    pub(super) fn parse_array_dim(&mut self) -> Result<ArrayDim, String> {
        let first = self.parse_expr()?;
        if self.is_ident("to") {
            self.advance();
            let upper = self.parse_expr()?;
            Ok(ArrayDim {
                lower: Some(first),
                upper,
            })
        } else {
            Ok(ArrayDim {
                lower: None,
                upper: first,
            })
        }
    }

    // ── Object references (Milestone B7c) ──────────────────────────────────────

    /// `Set <var> = <rhs>` — dispatched from `parse_stmt` like `Dim`/`Const`.
    /// If `<rhs>` isn't a shape `parse_object_expr` recognizes (e.g. `Set d =
    /// CreateObject(...)`, `Set rng = Nothing`, `Set ws = ActiveWorkbook.
    /// Sheets(1)`), the whole statement degrades to `Stmt::Unsupported`
    /// rather than a hard parse error — same precedent as `Stmt::Dim`/the
    /// generic `.Method` no-op in `parse_ident_stmt`: an otherwise-working
    /// macro that happens to use an unmodeled `Set` target should still run.
    pub(super) fn parse_set(&mut self) -> Result<Stmt, String> {
        self.expect_ident("set")?;
        let current_with_member = if *self.peek() == Tok::Dot {
            self.advance();
            Some(self.consume_ident()?)
        } else {
            None
        };
        let var = if current_with_member.is_none() {
            self.consume_ident()?
        } else {
            String::new()
        };
        if let Some(member) = current_with_member {
            let args = if *self.peek() == Tok::LParen {
                self.advance();
                let args = self.parse_arg_list()?;
                self.expect_tok(Tok::RParen)?;
                args
            } else {
                Vec::new()
            };
            self.expect_tok(Tok::Eq)?;
            let value = self
                .parse_object_expr()?
                .ok_or_else(|| "Property Set requires an object expression".to_string())?;
            return Ok(Stmt::SetObjectMember {
                target: ObjectTarget::CurrentWith,
                member,
                args,
                value,
            });
        }
        if *self.peek() == Tok::LParen {
            self.advance();
            let args = self.parse_arg_list()?;
            self.expect_tok(Tok::RParen)?;
            self.expect_tok(Tok::Eq)?;
            let value = self
                .parse_object_expr()?
                .ok_or_else(|| "object-array Set requires an object expression".to_string())?;
            return Ok(Stmt::SetObjectArray {
                name: var,
                indices: args,
                value,
            });
        }
        if *self.peek() == Tok::Dot {
            self.advance();
            let member = self.consume_ident()?;
            let args = if *self.peek() == Tok::LParen {
                self.advance();
                let args = self.parse_arg_list()?;
                self.expect_tok(Tok::RParen)?;
                args
            } else {
                Vec::new()
            };
            self.expect_tok(Tok::Eq)?;
            let value = self
                .parse_object_expr()?
                .ok_or_else(|| "Property Set requires an object expression".to_string())?;
            return Ok(Stmt::SetObjectMember {
                target: ObjectTarget::Variable(var),
                member,
                args,
                value,
            });
        }
        self.expect_tok(Tok::Eq)?;
        if self.at_host_chain() || (*self.peek() == Tok::Dot && self.host_chain_members().is_some())
        {
            return Ok(Stmt::Set {
                var,
                value: self.parse_host_object()?,
            });
        }
        let rhs_name = match self.peek() {
            Tok::Ident(name) => name.clone(),
            _ => "<expression>".to_string(),
        };
        match self.parse_object_expr()? {
            Some(value) => Ok(Stmt::Set { var, value }),
            None => {
                // NOT `skip_to_eol()` — that also consumes the trailing
                // newline, and `parse_stmt`'s "set" dispatch arm already
                // calls `eat_stmt_end()` after this returns (same double-
                // consumption pitfall `parse_ident_stmt`'s "bare ident"
                // no-op branch avoids the same way).
                self.skip_to_stmt_end();
                Ok(Stmt::Unsupported {
                    reason: format!(
                        "'Set {} = {} ...' targets an unmodeled object expression and was skipped",
                        var, rhs_name
                    ),
                })
            }
        }
    }
}
