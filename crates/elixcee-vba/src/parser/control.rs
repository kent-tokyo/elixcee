//! Loops and conditionals.

use super::*;

impl Parser {
    pub(super) fn parse_for(&mut self) -> Result<Stmt, String> {
        self.expect_ident("for")?;
        let var = self.consume_ident()?;
        self.expect_tok(Tok::Eq)?;
        let from = self.parse_expr()?;
        self.expect_ident("to")?;
        let to = self.parse_expr()?;
        let step = if self.is_ident("step") {
            self.advance();
            Some(self.parse_expr()?)
        } else {
            None
        };
        self.eat_stmt_end()?;
        let body = self.parse_stmts(|p| p.is_ident("next"))?;
        self.expect_ident("next")?;
        if matches!(self.peek(), Tok::Ident(_)) {
            self.advance();
        } // optional loop var
        self.skip_nl();
        Ok(Stmt::For {
            var,
            from,
            to,
            step,
            body,
        })
    }

    pub(super) fn parse_for_each(&mut self) -> Result<Stmt, String> {
        self.expect_ident("for")?;
        self.expect_ident("each")?;
        let var = self.consume_ident()?;
        self.expect_ident("in")?;
        let source = self.parse_for_each_source()?;
        self.eat_stmt_end()?;
        let body = self.parse_stmts(|p| p.is_ident("next"))?;
        self.expect_ident("next")?;
        if matches!(self.peek(), Tok::Ident(_)) {
            self.advance();
        }
        self.skip_nl();
        Ok(Stmt::ForEach { var, source, body })
    }

    /// At `Worksheets`/`Sheets` (or `ThisWorkbook.Worksheets`, ...) used as
    /// a whole collection, ending the `For Each` header.
    pub(super) fn is_worksheets_collection(&self) -> bool {
        let at = if matches!(self.peek(), Tok::Ident(_)) && *self.peek_at(1) == Tok::Dot {
            2
        } else {
            0
        };
        (self.is_ident_at(at, "worksheets") || self.is_ident_at(at, "sheets"))
            && matches!(self.peek_at(at + 1), Tok::Newline | Tok::Eof | Tok::Colon)
    }

    pub(super) fn parse_for_each_source(&mut self) -> Result<ForEachSource, String> {
        if self.at_host_chain() {
            return Ok(ForEachSource::Expr(self.parse_expr()?));
        }
        // `For Each s In .Shapes`
        if *self.peek() == Tok::Dot && self.host_chain_members().is_some() {
            return Ok(ForEachSource::Expr(Expr::ObjectRead {
                object: Box::new(self.parse_host_object()?),
                member: String::new(),
                args: Vec::new(),
            }));
        }
        if self.is_ident("range") {
            let start = self.pos;
            let slots = self.range_addr_slots.len();
            self.advance();
            self.expect_tok(Tok::LParen)?;
            let addr = self.consume_range_addr()?.to_uppercase();
            self.expect_tok(Tok::RParen)?;
            if self.is_stmt_end() {
                return Ok(ForEachSource::Range(addr));
            }
            // `For Each c In Range("A1").Resize(n)`: an object expression.
            self.pos = start;
            self.range_addr_slots.truncate(slots);
            Ok(ForEachSource::Expr(self.parse_expr()?))
        } else if self.is_worksheets_collection() {
            let qualifier = if *self.peek_at(1) == Tok::Dot {
                let name = self.consume_ident()?;
                self.advance(); // '.'
                Some(name)
            } else {
                None
            };
            self.advance(); // 'worksheets' | 'sheets'
            Ok(match qualifier {
                Some(name) => ForEachSource::WorkbookWorksheets(name),
                None => ForEachSource::Worksheets,
            })
        } else if !matches!(self.peek(), Tok::Ident(_)) {
            Ok(ForEachSource::Expr(self.parse_expr()?))
        } else {
            let name = self.consume_ident()?;
            if *self.peek() == Tok::Dot
                && (self.is_ident_at(1, "keys") || self.is_ident_at(1, "items"))
            {
                let member_is_items = self.is_ident_at(1, "items");
                self.advance();
                self.advance();
                Ok(if member_is_items {
                    ForEachSource::DictionaryItems(name)
                } else {
                    ForEachSource::DictionaryKeys(name)
                })
            } else if self.is_stmt_end() {
                Ok(ForEachSource::ObjectVar(name))
            } else if *self.peek() == Tok::Dot
                && TABLE_NAV_MEMBERS
                    .iter()
                    .any(|member| self.is_ident_at(1, member))
            {
                // `For Each lr In lo.ListRows`: an object expression.
                self.pos -= 1;
                let (expr, addrs) = self.with_addr_slots(Self::parse_object_chain_expr)?;
                let expr = expr.ok_or_else(|| "expected a table collection".to_string())?;
                Ok(ForEachSource::Expr(if addrs.is_empty() {
                    expr
                } else {
                    Expr::WithRangeAddrs {
                        addrs,
                        expr: Box::new(expr),
                    }
                }))
            } else {
                // `For Each x In Array(1, 2)` / `In Split(s, ",")` / `In
                // arr(i)`: any other source is an expression evaluated once
                // to an array before the loop starts.
                self.pos -= 1;
                Ok(ForEachSource::Expr(self.parse_expr()?))
            }
        }
    }

    pub(super) fn parse_if(&mut self) -> Result<Stmt, String> {
        self.expect_ident("if")?;
        let condition = self.parse_expr()?;
        self.expect_ident("then")?;
        // `Tok::Colon` counts as end-of-header, not the start of a
        // single-line branch: `If x Then:` ... `End If` is the block form
        // with an empty statement after `Then`, not a one-liner.
        if !matches!(self.peek(), Tok::Newline | Tok::Eof | Tok::Colon) {
            return self.parse_single_line_if(condition);
        }
        self.eat_stmt_end()?;
        let then_body =
            self.parse_stmts(|p| p.is_elseif() || p.is_ident("else") || p.is_end_kw("if"))?;
        let else_body = if self.is_elseif() {
            self.parse_elseif_rung()?
        } else if self.is_ident("else") {
            self.advance(); // "else"
            self.eat_stmt_end()?;
            self.parse_stmts(|p| p.is_end_kw("if"))?
        } else {
            vec![]
        };
        self.consume_end_kw("if")?;
        self.skip_nl();
        Ok(Stmt::If {
            condition,
            then_body,
            else_body,
        })
    }

    /// `If cond Then stmt [Else stmt]` all on one line, no `End If` — real
    /// VBA grammar only allows a single optional `Else` here, never
    /// `ElseIf`. Entered once `parse_if` sees a non-newline token right
    /// after `Then`.
    pub(super) fn parse_single_line_if(&mut self, condition: Expr) -> Result<Stmt, String> {
        let stmt = self.parse_single_line_if_body(condition)?;
        self.eat_stmt_end()?;
        Ok(stmt)
    }

    /// The branches of a single-line `If`, leaving the end of the line. A
    /// nested `If` takes the rest of the line, including an `Else`.
    fn parse_single_line_if_body(&mut self, condition: Expr) -> Result<Stmt, String> {
        let then_body = self.parse_single_line_if_branch_list()?;
        let else_body = if self.is_ident("else") {
            self.advance();
            self.parse_single_line_if_branch_list()?
        } else {
            vec![]
        };
        Ok(Stmt::If {
            condition,
            then_body,
            else_body,
        })
    }

    /// One single-line-`If` branch: a `:`-separated *list* of statements, not
    /// just one. Microsoft's own If...Then...Else reference documents
    /// `statements` as "One or more statements separated by colons; executed
    /// if condition is True", with the worked example
    /// `If A > 10 Then A = A + 1 : B = B + A : C = C + B`. The same applies
    /// to `elsestatements` after `Else` — a single-line `If` ends only at
    /// end-of-line, so `If x Then a = 1 Else b = 2: c = 3` puts *both*
    /// `b = 2` and `c = 3` in the Else branch.
    pub(super) fn parse_single_line_if_branch_list(&mut self) -> Result<Vec<SpannedStmt>, String> {
        let mut out = vec![self.parse_single_line_if_branch()?];
        while *self.peek() == Tok::Colon {
            while *self.peek() == Tok::Colon {
                self.advance();
            }
            if matches!(self.peek(), Tok::Newline | Tok::Eof) || self.is_ident("else") {
                break;
            }
            out.push(self.parse_single_line_if_branch()?);
        }
        Ok(out)
    }

    /// One inline statement for a single-line `If`/`Else` branch — reuses
    /// `parse_simple_stmt_no_eol`, the exact same dispatch block-form VBA's
    /// `parse_stmt` uses for everything except the block constructs (which
    /// don't make sense on a single line anyway), so a single-line `If`'s
    /// branches get full coverage: assignment, `Exit`/`GoTo`, `Set`/`Dim`,
    /// `Range`/`Cells`/`Application`/`Worksheets`/... — not just the
    /// identifier-led subset this used to be limited to. (That subset used
    /// to be this function's entire coverage, which silently mis-parsed
    /// `If cond Then Range("A1").Value = 1` as an array write to a variable
    /// literally named "range" — found by `compat/vba-semantics/`, not by
    /// source audit.) Anything still unrecognized (a token that isn't even
    /// an identifier) degrades to `Stmt::Unsupported` rather than a hard
    /// parse error, same precedent as `parse_set`'s unmodeled-target
    /// fallback.
    pub(super) fn parse_single_line_if_branch(&mut self) -> Result<SpannedStmt, String> {
        let start = self.peek_span().start;
        let (stmt, range_addrs) =
            self.nested(|p| p.with_addr_slots(Self::parse_single_line_if_stmt))?;
        let end = self.peek_span().start;
        Ok(SpannedStmt {
            stmt,
            span: SourceSpan { start, end },
            range_addrs,
        })
    }

    /// The statement of one single-line `If` branch, without its span.
    pub(super) fn parse_single_line_if_stmt(&mut self) -> Result<Stmt, String> {
        let stmt = if self.is_ident("if") {
            self.advance();
            let condition = self.parse_expr()?;
            self.expect_ident("then")?;
            self.parse_single_line_if_body(condition)?
        } else if matches!(self.peek(), Tok::Ident(_)) {
            self.parse_simple_stmt_or_chain()?
        } else if *self.peek() == Tok::Dot {
            // A bare `.member` branch, e.g. `With Range("A1"): If x Then .Value = 1`.
            // parse_stmt gained an equivalent Tok::Dot arm when the runtime With stack
            // replaced the old With-body-only special case (see parse_stmt's own comment),
            // but this single-line-If path checked only Tok::Ident and never got the same
            // update -- so `.Value = .Value + 1` inside a single-line If's Then/Else branch
            // silently degraded to Stmt::Unsupported (no error, but the assignment never
            // ran). Found by manual testing while integrating the With-stack work, not by
            // either subagent's own test suite.
            self.parse_with_dot_stmt()?
        } else {
            while !matches!(self.peek(), Tok::Newline | Tok::Eof | Tok::Colon)
                && !self.is_ident("else")
            {
                self.advance();
            }
            Stmt::Unsupported {
                reason: "single-line 'If ... Then ...' branch isn't a recognized statement shape"
                    .to_string(),
            }
        };
        Ok(stmt)
    }

    fn parse_elseif_rung(&mut self) -> Result<Vec<SpannedStmt>, String> {
        if self.elseifs >= MAX_VBA_ELSEIFS {
            return Err(self.fail_too_complex(format!(
                "VBA If block has more than {MAX_VBA_ELSEIFS} ElseIf branches"
            )));
        }
        self.elseifs += 1;
        let result = self.parse_elseif_chain();
        self.elseifs -= 1;
        result
    }

    pub(super) fn parse_elseif_chain(&mut self) -> Result<Vec<SpannedStmt>, String> {
        let start = self.peek_span().start;
        self.consume_elseif();
        let condition = self.parse_expr()?;
        self.expect_ident("then")?;
        self.eat_stmt_end()?;
        let then_body =
            self.parse_stmts(|p| p.is_elseif() || p.is_ident("else") || p.is_end_kw("if"))?;
        let else_body = if self.is_elseif() {
            self.parse_elseif_rung()?
        } else if self.is_ident("else") {
            self.advance();
            self.eat_stmt_end()?;
            self.parse_stmts(|p| p.is_end_kw("if"))?
        } else {
            vec![]
        };
        let end = self.peek_span().start;
        let stmt = Stmt::If {
            condition,
            then_body,
            else_body,
        };
        Ok(vec![SpannedStmt {
            stmt,
            span: SourceSpan { start, end },
            range_addrs: Vec::new(),
        }])
    }

    pub(super) fn parse_do_loop(&mut self) -> Result<Stmt, String> {
        self.expect_ident("do")?;
        let pre_cond = if self.is_ident("while") || self.is_ident("until") {
            Some(self.parse_do_cond()?)
        } else {
            None
        };
        self.eat_stmt_end()?;
        let body = self.parse_stmts(|p| p.is_ident("loop"))?;
        self.expect_ident("loop")?;
        let post_cond = if self.is_ident("while") || self.is_ident("until") {
            Some(self.parse_do_cond()?)
        } else {
            None
        };
        self.skip_nl();
        Ok(Stmt::DoLoop {
            pre_cond,
            post_cond,
            body,
        })
    }

    pub(super) fn parse_do_cond(&mut self) -> Result<(bool, Expr), String> {
        let is_until = self.is_ident("until");
        self.advance(); // while or until
        let expr = self.parse_expr()?;
        Ok((is_until, expr))
    }

    pub(super) fn parse_while_wend(&mut self) -> Result<Stmt, String> {
        self.expect_ident("while")?;
        let condition = self.parse_expr()?;
        self.eat_stmt_end()?;
        let body = self.parse_stmts(|p| p.is_ident("wend"))?;
        self.expect_ident("wend")?;
        self.skip_nl();
        Ok(Stmt::DoLoop {
            pre_cond: Some((false, condition)),
            post_cond: None,
            body,
        })
    }

    pub(super) fn parse_select_case(&mut self) -> Result<Stmt, String> {
        self.expect_ident("select")?;
        self.expect_ident("case")?;
        let expr = self.parse_expr()?;
        self.eat_stmt_end()?;
        self.skip_nl();
        let mut cases = vec![];
        let mut else_body = vec![];
        loop {
            if self.is_end_kw("select") || *self.peek() == Tok::Eof {
                break;
            }
            if !self.is_ident("case") {
                return Err(format!(
                    "expected 'Case' in Select Case, got {:?}",
                    self.peek()
                ));
            }
            self.advance(); // "case"
            if self.is_ident("else") {
                self.advance(); // "else"
                self.eat_stmt_end()?;
                else_body = self.parse_stmts(|p| p.is_ident("case") || p.is_end_kw("select"))?;
            } else {
                let matches = self.parse_case_match_list()?;
                self.eat_stmt_end()?;
                let body = self.parse_stmts(|p| p.is_ident("case") || p.is_end_kw("select"))?;
                cases.push((matches, body));
            }
        }
        self.consume_end_kw("select")?;
        self.skip_nl();
        Ok(Stmt::SelectCase {
            expr,
            cases,
            else_body,
        })
    }

    pub(super) fn parse_case_match_list(&mut self) -> Result<Vec<CaseMatch>, String> {
        let mut matches = vec![];
        matches.push(self.parse_case_match()?);
        while *self.peek() == Tok::Comma {
            self.advance();
            matches.push(self.parse_case_match()?);
        }
        Ok(matches)
    }

    pub(super) fn parse_case_match(&mut self) -> Result<CaseMatch, String> {
        if self.is_ident("is") {
            self.advance();
            let op = self.parse_cmp_op()?;
            let expr = self.parse_expr()?;
            Ok(CaseMatch::IsOp(op, expr))
        } else {
            let lhs = self.parse_expr()?;
            if self.is_ident("to") {
                self.advance();
                let rhs = self.parse_expr()?;
                Ok(CaseMatch::Range(lhs, rhs))
            } else {
                Ok(CaseMatch::Value(lhs))
            }
        }
    }

    pub(super) fn parse_cmp_op(&mut self) -> Result<VbaBinOp, String> {
        let op = match self.peek() {
            Tok::Eq => VbaBinOp::Eq,
            Tok::Ne => VbaBinOp::Ne,
            Tok::Lt => VbaBinOp::Lt,
            Tok::Le => VbaBinOp::Le,
            Tok::Gt => VbaBinOp::Gt,
            Tok::Ge => VbaBinOp::Ge,
            t => return Err(format!("expected comparison operator, got {:?}", t)),
        };
        self.advance();
        Ok(op)
    }
}
