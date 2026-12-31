//! `With` blocks.

use super::*;

impl Parser {
    /// `With <target> ... End With`. The target is captured as an
    /// unevaluated `WithTarget` and resolved **once at runtime**, on block
    /// entry — this used to be a parse-time rewrite that substituted a
    /// literal `Range("...")` address or a bare UDT variable name into every
    /// statement of the body, which is why a computed target (`With
    /// Cells(r, c)`) couldn't be expressed at all.
    ///
    /// `With Sheets("name")`/`Worksheets("name")` keeps its own
    /// `Stmt::WithSheet` variant: that path was already runtime-resolved
    /// (the VM swaps `active_sheet` around the body), and it also pushes the
    /// sheet onto the runtime With stack so bare `.member` statements
    /// resolve against it.
    pub(super) fn parse_with(&mut self) -> Result<Stmt, String> {
        self.expect_ident("with")?;
        // A nested `With` hides an outer `With WorksheetFunction`.
        let outer = std::mem::take(&mut self.with_worksheet_function);
        let stmt = self.parse_with_target();
        self.with_worksheet_function = outer;
        stmt
    }

    fn parse_with_target(&mut self) -> Result<Stmt, String> {
        // `With WorksheetFunction`, `With Application.WorksheetFunction`.
        let head = usize::from(self.is_ident("application") && *self.peek_at(1) == Tok::Dot) * 2;
        if self.is_ident_at(head, "worksheetfunction")
            && matches!(self.peek_at(head + 1), Tok::Newline | Tok::Colon)
        {
            for _ in 0..=head {
                self.advance();
            }
            self.with_worksheet_function = true;
            return self.finish_with(WithTarget::Unmodeled);
        }

        // `With .CellsU("Width")`, `With pg.Shapes(1)` in a host application.
        if self
            .host_chain_members()
            .is_some_and(|(members, application)| {
                members >= 2 || (members == 1 && (application || *self.peek() == Tok::Dot))
            })
        {
            let object = self.parse_host_object()?;
            return self.finish_with(WithTarget::Object(object));
        }

        // ── <range>.Font / <range>.Interior ───────────────────────────────────
        if let Some(stmt) = self.try_parse_with_format()? {
            return Ok(stmt);
        }

        // ── Sheets/Worksheets("name") ─────────────────────────────────────────
        if self.is_ident("sheets") || self.is_ident("worksheets") {
            // `With Worksheets("x").Range("A1:B2")` / `.Cells(r, c)`: an
            // object on that sheet, not the sheet itself.
            let start = self.pos;
            let slots = self.range_addr_slots.len();
            if let Ok(Some(obj)) = self.parse_object_expr()
                && self.is_stmt_end()
                && !matches!(&obj, ObjectExpr::MethodCall { method, .. }
                    if method == "worksheets" || method == "sheets")
            {
                return self.finish_with(WithTarget::Object(obj));
            }
            self.pos = start;
            self.range_addr_slots.truncate(slots);
            self.pending_workbook = None;
        }
        if (self.is_ident("sheets") || self.is_ident("worksheets"))
            && !self.with_header_continues_after_sheet()
        {
            self.advance();
            if *self.peek() == Tok::LParen {
                self.advance();
                // A literal name, or a computed key (`With Worksheets(i)`)
                // left as a slot for the VM to resolve on block entry.
                let name = if matches!(self.peek(), Tok::Str(_)) && *self.peek_at(1) == Tok::RParen
                {
                    self.consume_str()?.to_lowercase()
                } else {
                    let key = self.parse_expr()?;
                    let index = self.range_addr_slots.len();
                    self.range_addr_slots.push(key);
                    range_addr_slot(index)
                };
                self.expect_tok(Tok::RParen)?;
                self.eat_stmt_end()?;
                let body = self.parse_with_body()?;
                self.consume_end_kw("with")?;
                self.skip_nl();
                return Ok(Stmt::WithSheet {
                    sheet_name: name,
                    body,
                });
            }
            self.skip_to_eol();
            let body = self.parse_with_body()?;
            self.consume_end_kw("with")?;
            self.skip_nl();
            return Ok(Stmt::With {
                target: WithTarget::Unmodeled,
                body,
            });
        }

        // ── Cells(row, col) — a computed single-cell target ──────────────────
        if self.is_ident("cells") && *self.peek_at(1) == Tok::LParen {
            self.advance(); // 'cells'
            self.advance(); // '('
            let row = self.parse_expr()?;
            self.expect_tok(Tok::Comma)?;
            let col = self.parse_expr()?;
            self.expect_tok(Tok::RParen)?;
            return self.finish_with(WithTarget::Cells(row, col));
        }

        // ── Any object expression: Range("addr"), Union(...), <var>.Areas(n) ──
        if self.is_ident("range") || self.is_ident("union") {
            if let Some(obj) = self.parse_object_expr()? {
                return self.finish_with(WithTarget::Object(obj));
            }
            // Unrecognized shape — fall through to the no-op body below,
            // same leniency `parse_set` gives an unmodeled object target.
            self.skip_to_eol();
            let body = self.parse_with_body()?;
            self.consume_end_kw("with")?;
            self.skip_nl();
            return Ok(Stmt::With {
                target: WithTarget::Unmodeled,
                body,
            });
        }

        // ── With <collection>.Item(...) / <collection>(...) ────────────────
        // Collection object items can themselves be With targets without an
        // intermediate Set variable. Runtime evaluation still validates that
        // the selected item is an object.
        if ((*self.peek() == Tok::Dot
            && self.is_ident_at(1, "item")
            && *self.peek_at(2) == Tok::LParen)
            || (matches!(self.peek(), Tok::Ident(_))
                && (*self.peek_at(1) == Tok::LParen
                    || (*self.peek_at(1) == Tok::Dot
                        && self.is_ident_at(2, "item")
                        && *self.peek_at(3) == Tok::LParen))))
            && let Some(obj) = self.parse_object_expr()?
        {
            return self.finish_with(WithTarget::Object(obj));
        }

        // ── With <identifier> ────────────────────────────────────────────────
        // A Set-assigned Range/Worksheet object variable OR a UDT variable.
        // The parser can't tell which; the VM resolves it (see
        // `WithTarget::Var`). A trailing `.something` (e.g.
        // `With ws.Range("A1:B2")`) isn't modeled — skip to the no-op body
        // rather than mis-parsing it as a bare variable target.
        if matches!(self.peek(), Tok::Ident(_))
            && matches!(self.peek_at(1), Tok::Newline | Tok::Eof | Tok::Colon)
        {
            let var = self.consume_ident()?.to_lowercase();
            return self.finish_with(WithTarget::Var(var));
        }

        // ── With <object expression>: `ws.Range("A1:B2")`,
        // `wb.Worksheets("Data")`, `ThisWorkbook.Worksheets(1)` ───────────────
        if matches!(self.peek(), Tok::Ident(_)) && *self.peek_at(1) == Tok::Dot {
            let start = self.pos;
            let slots = self.range_addr_slots.len();
            if let Ok(Some(obj)) = self.parse_object_expr()
                && self.is_stmt_end()
            {
                return self.finish_with(WithTarget::Object(obj));
            }
            self.pos = start;
            self.range_addr_slots.truncate(slots);
            self.pending_workbook = None;
        }

        // ── Generic / Application etc. — no-op body ───────────────────────────
        self.skip_to_eol();
        let body = self.parse_with_body()?;
        self.consume_end_kw("with")?;
        self.skip_nl();
        Ok(Stmt::With {
            target: WithTarget::Unmodeled,
            body,
        })
    }

    /// `With Worksheets(...)` followed by `.Sort` (or another member): the
    /// header is an object expression, not the sheet itself.
    pub(super) fn with_header_continues_after_sheet(&self) -> bool {
        if *self.peek_at(1) != Tok::LParen {
            return false;
        }
        let mut depth = 0usize;
        let mut i = self.pos + 1;
        while let Some(tok) = self.tokens.get(i) {
            match tok {
                Tok::LParen => depth += 1,
                Tok::RParen => {
                    depth -= 1;
                    if depth == 0 {
                        return matches!(self.tokens.get(i + 1), Some(Tok::Dot))
                            && matches!(self.tokens.get(i + 2), Some(Tok::Ident(m)) if m == "sort");
                    }
                }
                Tok::Newline | Tok::Eof => return false,
                _ => {}
            }
            i += 1;
        }
        false
    }

    /// `With <object>.Font` / `With <object>.Interior` (the header must end
    /// there). Restores the position and returns `None` otherwise.
    pub(super) fn try_parse_with_format(&mut self) -> Result<Option<Stmt>, String> {
        let start = self.pos;
        let mut end = start;
        while !matches!(
            self.tokens.get(end),
            None | Some(Tok::Newline | Tok::Eof | Tok::Colon)
        ) {
            end += 1;
        }
        let group = match (end >= start + 3).then(|| (&self.tokens[end - 2], &self.tokens[end - 1]))
        {
            Some((Tok::Dot, Tok::Ident(name))) if name == "font" || name == "interior" => {
                name.clone()
            }
            _ => return Ok(None),
        };
        // `With r.Font` on an object variable.
        if end == start + 3
            && let Tok::Ident(name) = self.tokens[start].clone()
        {
            self.pos = end;
            return Ok(Some(self.finish_with(WithTarget::Format {
                object: ObjectExpr::Var(name.to_lowercase()),
                group,
            })?));
        }
        let slots = self.range_addr_slots.len();
        let parsed = self.parse_object_expr();
        match parsed {
            Ok(Some(object)) if self.pos == end - 2 => {
                self.pos = end;
                Ok(Some(
                    self.finish_with(WithTarget::Format { object, group })?,
                ))
            }
            _ => {
                self.pos = start;
                self.range_addr_slots.truncate(slots);
                Ok(None)
            }
        }
    }

    /// Shared tail of every recognized `With` target: eat the header's
    /// terminator, parse the body, consume `End With`.
    pub(super) fn finish_with(&mut self, target: WithTarget) -> Result<Stmt, String> {
        self.eat_stmt_end()?;
        let body = self.parse_with_body()?;
        self.consume_end_kw("with")?;
        self.skip_nl();
        Ok(Stmt::With { target, body })
    }

    /// A With body is an ordinary statement list — `parse_stmt` recognizes a
    /// leading `.` on its own now, so nothing here special-cases it and a
    /// bare `.member` works at any nesting depth inside the body.
    pub(super) fn parse_with_body(&mut self) -> Result<Vec<SpannedStmt>, String> {
        self.parse_stmts(|p| p.is_end_kw("with"))
    }

    /// One statement beginning with a bare `.` — `.Value = 1`,
    /// `.Cells(r, c).Value = v`, `.Range("A1").Formula = f`, `.a.b = 2`, or
    /// a read-only `.Method` with no assignment (a no-op). Reached from
    /// `parse_stmt`, so it is valid wherever a statement is, including
    /// inside an `If`/`For`/`Do`/`Select Case` nested in a With body — the
    /// gap the old parse-time rewrite had.
    pub(super) fn parse_with_dot_stmt(&mut self) -> Result<Stmt, String> {
        // `.Borders(xlEdgeBottom).Weight = xlMedium`, `.PageSetup.Zoom =
        // False`: a sub-object of the With target, then its member.
        if matches!(self.peek_at(1), Tok::Ident(head) if WITH_OBJECT_HEADS.contains(&head.as_str()))
        {
            let start = self.pos;
            let slots = self.range_addr_slots.len();
            if let Ok(Some(stmt)) = self.parse_object_chain_stmt()
                && self.is_stmt_end()
            {
                return Ok(stmt);
            }
            self.pos = start;
            self.range_addr_slots.truncate(slots);
        }
        self.advance(); // consume '.'
        let head = match self.peek() {
            Tok::Ident(s) => s.clone(),
            _ => {
                self.skip_to_stmt_end();
                return Ok(Stmt::Unsupported {
                    reason: "With-block dotted statement is not recognized and was skipped"
                        .to_string(),
                });
            }
        };

        // `.SortFields.Clear` / `.SortFields.Add Key:=...` inside `With ws.Sort`.
        if head == "sortfields" && *self.peek_at(1) == Tok::Dot {
            let start = self.pos;
            let slots = self.range_addr_slots.len();
            self.pos = start - 1; // back to the leading '.'
            if let Ok(Some(stmt)) = self.parse_object_chain_stmt()
                && self.is_stmt_end()
            {
                return Ok(stmt);
            }
            self.pos = start;
            self.range_addr_slots.truncate(slots);
        }

        if head == "add" || head == "remove" {
            let start = self.pos;
            self.advance(); // method name
            let slots = self.range_addr_slots.len();
            match self.parse_collection_method_stmt(CollectionTarget::CurrentWith, &head) {
                Ok(stmt) => return Ok(stmt),
                // `.Add Type:=xlValidateList, Formula1:="a,b"` inside `With
                // r.Validation`: not Collection.Add's arguments.
                Err(_) if head == "add" => {
                    self.pos = start + 1;
                    self.range_addr_slots.truncate(slots);
                    let args = self.parse_method_call_args()?;
                    return Ok(Stmt::ObjectMethodCall {
                        target: ObjectTarget::CurrentWith,
                        method: head,
                        args,
                    });
                }
                Err(err) => return Err(err),
            }
        }

        // `.Cells(r, c)...` / `.Range("addr")...` — a qualified member of the
        // With target, not a field of it. Guarded on an immediate `(` so a
        // genuine UDT field literally named "cells"/"range" still parses as
        // a field (the same caution `parse_ident_stmt` already takes).
        if (head == "cells" || head == "range") && *self.peek_at(1) == Tok::LParen {
            self.advance(); // head
            self.advance(); // '('
            let member = if head == "cells" {
                let row = self.parse_expr()?;
                self.expect_tok(Tok::Comma)?;
                let col = self.parse_expr()?;
                self.expect_tok(Tok::RParen)?;
                let fields = self.parse_dot_field_chain()?;
                WithMember::Cells {
                    row: Box::new(row),
                    col: Box::new(col),
                    fields,
                }
            } else {
                let addr = self.consume_range_addr()?;
                self.expect_tok(Tok::RParen)?;
                let fields = self.parse_dot_field_chain()?;
                WithMember::Range { addr, fields }
            };
            return self.finish_with_dot(member, &head);
        }

        if *self.peek_at(1) != Tok::Eq
            && *self.peek_at(1) != Tok::Dot
            && !matches!(self.peek_at(1), Tok::Newline | Tok::Eof | Tok::Colon)
        {
            self.advance(); // method name
            let args = self.parse_method_call_args()?;
            // `.Offset(1, 0).Value = v`: hold the range in a hidden variable,
            // so that `v` still reads against the outer With target.
            if matches!(head.as_str(), "offset" | "resize") && *self.peek() == Tok::Dot {
                let mut fields = self.parse_dot_field_chain()?;
                if fields.len() == 1 && *self.peek() == Tok::Eq {
                    self.advance();
                    let value = self.parse_expr()?;
                    let var = "__with_ref".to_string();
                    return Ok(Stmt::DimMulti(vec![
                        Stmt::Set {
                            var: var.clone(),
                            value: ObjectExpr::MethodCall {
                                target: ObjectTarget::CurrentWith,
                                method: head,
                                args,
                            },
                        },
                        Stmt::RecordSet {
                            var,
                            field: canonical_member_path(&fields.remove(0)),
                            value,
                        },
                    ]));
                }
                self.skip_to_stmt_end();
                return Ok(Stmt::Unsupported {
                    reason: format!("With-block '.{head}(...)' member chain is not supported"),
                });
            }
            if *self.peek() == Tok::Eq {
                self.advance();
                let value = self.parse_expr()?;
                return Ok(Stmt::ObjectPropertyLet {
                    target: ObjectTarget::CurrentWith,
                    member: head,
                    args,
                    value,
                });
            }
            return Ok(Stmt::ObjectMethodCall {
                target: ObjectTarget::CurrentWith,
                method: head,
                args,
            });
        }

        let mut fields = vec![self.consume_ident()?.to_lowercase()];
        while *self.peek() == Tok::Dot && matches!(self.peek_at(1), Tok::Ident(_)) {
            self.advance(); // '.'
            fields.push(self.consume_ident()?.to_lowercase());
        }
        if fields.len() == 1 {
            fields[0] = canonical_member_path(&fields[0]);
        }
        // `.Delete`, `.ClearContents`: a method of the With target. Other
        // bare members stay reported as unsupported.
        if fields.len() == 1
            && self.is_stmt_end()
            && matches!(
                fields[0].as_str(),
                "delete" | "clear" | "clearcontents" | "apply"
            )
        {
            return Ok(Stmt::ObjectMethodCall {
                target: ObjectTarget::CurrentWith,
                method: fields.pop().expect("one field"),
                args: Vec::new(),
            });
        }
        // `.Merge`, `.Merge True`, `.Merge Across:=True`, `.UnMerge`.
        if fields.len() == 1
            && matches!(fields[0].as_str(), "merge" | "unmerge")
            && *self.peek() != Tok::Eq
        {
            let args = self.parse_bare_call_args()?;
            return Ok(Stmt::ObjectMethodCall {
                target: ObjectTarget::CurrentWith,
                method: fields.pop().expect("one field"),
                args,
            });
        }
        let described = fields.join(".");
        self.finish_with_dot(WithMember::Fields(fields), &described)
    }

    /// Zero or more `.field` segments after a `.Cells(...)`/`.Range(...)`
    /// qualifier — `.Cells(1, 1).Value` yields `["value"]`.
    pub(super) fn parse_dot_field_chain(&mut self) -> Result<Vec<String>, String> {
        let mut fields = vec![];
        while *self.peek() == Tok::Dot && matches!(self.peek_at(1), Tok::Ident(_)) {
            self.advance(); // '.'
            fields.push(self.consume_ident()?.to_lowercase());
        }
        Ok(fields)
    }

    /// Requires the `= <expr>` that turns a bare `.member` into a statement.
    /// Without one it's a property/method *read*, which has no effect —
    /// degraded to `Stmt::Unsupported` rather than a parse error, the same
    /// no-op-on-unmodeled-construct precedent used everywhere else here.
    pub(super) fn finish_with_dot(
        &mut self,
        member: WithMember,
        described: &str,
    ) -> Result<Stmt, String> {
        if *self.peek() == Tok::Eq {
            self.advance();
            let value = self.parse_expr()?;
            return Ok(Stmt::WithDot { member, value });
        }
        self.skip_to_stmt_end();
        Ok(Stmt::Unsupported {
            reason: format!(
                "With-block '.{}' read without assignment has no effect",
                described
            ),
        })
    }
}
