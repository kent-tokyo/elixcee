//! Expression precedence chain.

use super::*;

impl Parser {
    // Precedence climbing, lowest (outermost/loosest-binding) to highest
    // (innermost/tightest-binding), matching real VBA's documented operator
    // precedence exactly:
    //   Xor < Or < And < Not < comparison < & < (+ -) < Mod < \ < (* /)
    //   < unary - < ^
    // Every tier below is a thin left-associative "climb one level, loop on
    // same-tier operators" wrapper, same shape as the pre-existing
    // parse_comparison/parse_additive/parse_term this replaces — Xor/Or/And
    // are just three more copies of that shape at looser precedence, and
    // Mod/\ two more copies slotted between (+ -) and (* /).
    pub(super) fn parse_expr(&mut self) -> Result<Expr, String> {
        self.nested(Self::parse_imp)
    }

    // `a Imp b` is `(Not a) Or b` and `a Eqv b` is `Not (a Xor b)`, Null
    // included, so neither needs an operator of its own.
    pub(super) fn parse_imp(&mut self) -> Result<Expr, String> {
        let mut lhs = self.parse_eqv()?;
        while self.is_ident("imp") {
            self.advance();
            self.count_operator()?;
            let rhs = self.parse_eqv()?;
            lhs = Expr::BinOp {
                op: VbaBinOp::Or,
                lhs: Box::new(Expr::UnaryNot(Box::new(lhs))),
                rhs: Box::new(rhs),
            };
        }
        Ok(lhs)
    }

    pub(super) fn parse_eqv(&mut self) -> Result<Expr, String> {
        let mut lhs = self.parse_xor()?;
        while self.is_ident("eqv") {
            self.advance();
            self.count_operator()?;
            let rhs = self.parse_xor()?;
            lhs = Expr::UnaryNot(Box::new(Expr::BinOp {
                op: VbaBinOp::Xor,
                lhs: Box::new(lhs),
                rhs: Box::new(rhs),
            }));
        }
        Ok(lhs)
    }

    pub(super) fn parse_xor(&mut self) -> Result<Expr, String> {
        let mut lhs = self.parse_or()?;
        while self.is_ident("xor") {
            self.advance();
            self.count_operator()?;
            let rhs = self.parse_or()?;
            lhs = Expr::BinOp {
                op: VbaBinOp::Xor,
                lhs: Box::new(lhs),
                rhs: Box::new(rhs),
            };
        }
        Ok(lhs)
    }

    pub(super) fn parse_or(&mut self) -> Result<Expr, String> {
        let mut lhs = self.parse_and()?;
        while self.is_ident("or") {
            self.advance();
            self.count_operator()?;
            let rhs = self.parse_and()?;
            lhs = Expr::BinOp {
                op: VbaBinOp::Or,
                lhs: Box::new(lhs),
                rhs: Box::new(rhs),
            };
        }
        Ok(lhs)
    }

    pub(super) fn parse_and(&mut self) -> Result<Expr, String> {
        let mut lhs = self.parse_not_level()?;
        while self.is_ident("and") {
            self.advance();
            self.count_operator()?;
            let rhs = self.parse_not_level()?;
            lhs = Expr::BinOp {
                op: VbaBinOp::And,
                lhs: Box::new(lhs),
                rhs: Box::new(rhs),
            };
        }
        Ok(lhs)
    }

    // `Not` is a prefix operator, not an infix one — real VBA has no `a Not
    // b` form — but it sits in the middle of the precedence table (looser
    // than comparison, tighter than And/Or/Xor), so `Not a And b` must parse
    // as `(Not a) And b`, and `Not a = b` as `Not (a = b)`. Recurses into
    // itself (not straight to parse_comparison) so a stacked `Not Not x`
    // still parses, same allowance the pre-existing unary-minus chain makes
    // for `- -x`.
    pub(super) fn parse_not_level(&mut self) -> Result<Expr, String> {
        if self.is_ident("not") {
            self.advance();
            Ok(Expr::UnaryNot(Box::new(
                self.nested(Self::parse_not_level)?,
            )))
        } else {
            self.parse_comparison()
        }
    }

    pub(super) fn parse_comparison(&mut self) -> Result<Expr, String> {
        let mut lhs = self.parse_concat()?;
        // `<var> Is Nothing` — an object-identity comparison, at the same
        // precedence tier as the value comparisons below (Microsoft's own
        // comparison-operators reference lists `result = object1 Is object2`
        // alongside them). A general `a Is b` is handled below; `Case Is > 5` never reaches here (parse_case_match consumes its own
        // `Is` before ever calling parse_expr).
        if self.is_ident("is")
            && self.is_ident_at(1, "nothing")
            && let Expr::Var(name) = &lhs
        {
            let name = name.clone();
            self.advance(); // 'is'
            self.advance(); // 'nothing'
            lhs = Expr::IsNothing(name);
        }
        // `Intersect(a, b) Is Nothing`, `r.Find("x") Is Nothing`: any object
        // expression.
        if self.is_ident("is")
            && self.is_ident_at(1, "nothing")
            && matches!(
                &lhs,
                Expr::ObjectRead { member, .. } if member.is_empty()
            )
            || matches!(&lhs, Expr::WithRangeAddrs { expr, .. }
                if matches!(expr.as_ref(), Expr::ObjectRead { member, .. } if member.is_empty()))
        {
            self.advance(); // 'is'
            self.advance(); // 'nothing'
            lhs = Expr::FuncCall {
                name: "__is_nothing".to_string(),
                args: vec![lhs],
            };
        }
        // `a Is b`: object identity between two object expressions
        if self.is_ident("is") && !self.is_ident_at(1, "nothing") {
            self.advance(); // 'is'
            let rhs = self.parse_concat()?;
            lhs = Expr::FuncCall {
                name: "__is_same".to_string(),
                args: vec![lhs, rhs],
            };
        }
        loop {
            let op = match self.peek() {
                Tok::Eq => VbaBinOp::Eq,
                Tok::Ne => VbaBinOp::Ne,
                Tok::Lt => VbaBinOp::Lt,
                Tok::Le => VbaBinOp::Le,
                Tok::Gt => VbaBinOp::Gt,
                Tok::Ge => VbaBinOp::Ge,
                Tok::Ident(name) if name == "like" => VbaBinOp::Like,
                _ => break,
            };
            self.advance();
            self.count_operator()?;
            let rhs = self.parse_concat()?;
            lhs = Expr::BinOp {
                op,
                lhs: Box::new(lhs),
                rhs: Box::new(rhs),
            };
        }
        Ok(lhs)
    }

    // `&` (string concat) binds tighter than comparison but looser than
    // `+`/`-` — e.g. `"x" & 1 + 2` is `"x" & (1 + 2)` = "x3", not `("x" & 1)
    // + 2`. Previously folded into the same tier as `+`/`-` (equal
    // precedence, left-to-right); split out here to match real VBA.
    pub(super) fn parse_concat(&mut self) -> Result<Expr, String> {
        let mut lhs = self.parse_additive()?;
        while *self.peek() == Tok::Amp {
            self.advance();
            self.count_operator()?;
            let rhs = self.parse_additive()?;
            lhs = Expr::BinOp {
                op: VbaBinOp::Concat,
                lhs: Box::new(lhs),
                rhs: Box::new(rhs),
            };
        }
        Ok(lhs)
    }

    pub(super) fn parse_additive(&mut self) -> Result<Expr, String> {
        let mut lhs = self.parse_modop()?;
        loop {
            let op = match self.peek() {
                Tok::Plus => VbaBinOp::Add,
                Tok::Minus => VbaBinOp::Sub,
                _ => break,
            };
            self.advance();
            self.count_operator()?;
            let rhs = self.parse_modop()?;
            lhs = Expr::BinOp {
                op,
                lhs: Box::new(lhs),
                rhs: Box::new(rhs),
            };
        }
        Ok(lhs)
    }

    pub(super) fn parse_modop(&mut self) -> Result<Expr, String> {
        let mut lhs = self.parse_intdiv()?;
        while self.is_ident("mod") {
            self.advance();
            self.count_operator()?;
            let rhs = self.parse_intdiv()?;
            lhs = Expr::BinOp {
                op: VbaBinOp::Mod,
                lhs: Box::new(lhs),
                rhs: Box::new(rhs),
            };
        }
        Ok(lhs)
    }

    pub(super) fn parse_intdiv(&mut self) -> Result<Expr, String> {
        let mut lhs = self.parse_term()?;
        while *self.peek() == Tok::Backslash {
            self.advance();
            self.count_operator()?;
            let rhs = self.parse_term()?;
            lhs = Expr::BinOp {
                op: VbaBinOp::IntDiv,
                lhs: Box::new(lhs),
                rhs: Box::new(rhs),
            };
        }
        Ok(lhs)
    }

    pub(super) fn parse_term(&mut self) -> Result<Expr, String> {
        let mut lhs = self.parse_unary()?;
        loop {
            let op = match self.peek() {
                Tok::Star => VbaBinOp::Mul,
                Tok::Slash => VbaBinOp::Div,
                _ => break,
            };
            self.advance();
            self.count_operator()?;
            let rhs = self.parse_unary()?;
            lhs = Expr::BinOp {
                op,
                lhs: Box::new(lhs),
                rhs: Box::new(rhs),
            };
        }
        Ok(lhs)
    }

    // Unary minus binds looser than `^` overall (`-2 ^ 2` is `-(2 ^ 2)` =
    // -4) but a `^`'s immediate right-hand operand may still start with its
    // own unary minus (`2 ^ -2` is 2 ^ (-2)) — see `parse_pow_operand`.
    // Recurses into itself so a stacked `- -x` still parses, matching the
    // pre-existing single-level behavior's intent but now allowing repeats.
    pub(super) fn parse_unary(&mut self) -> Result<Expr, String> {
        if *self.peek() == Tok::Minus {
            self.advance();
            Ok(Expr::UnaryMinus(Box::new(self.nested(Self::parse_unary)?)))
        } else {
            self.parse_pow()
        }
    }

    // Exponentiation — highest precedence. Left-associative (`2 ^ 3 ^ 2` is
    // `(2 ^ 3) ^ 2` = 64), matching real VBA's documented left-to-right
    // evaluation rather than the right-associative convention some other
    // languages use for `^`/`**`.
    pub(super) fn parse_pow(&mut self) -> Result<Expr, String> {
        let mut lhs = self.parse_pow_operand()?;
        while *self.peek() == Tok::Caret {
            self.advance();
            self.count_operator()?;
            let rhs = self.parse_pow_operand()?;
            lhs = Expr::BinOp {
                op: VbaBinOp::Pow,
                lhs: Box::new(lhs),
                rhs: Box::new(rhs),
            };
        }
        Ok(lhs)
    }

    // A `^` operand, allowing one tightly-bound leading unary minus so `2 ^
    // -2` parses as `2 ^ (-2)` — without this, `-2` on the right of `^`
    // would have nowhere to bind, since plain unary minus sits at a looser
    // tier than `^` (see `parse_unary`).
    pub(super) fn parse_pow_operand(&mut self) -> Result<Expr, String> {
        if *self.peek() == Tok::Minus {
            self.advance();
            Ok(Expr::UnaryMinus(Box::new(
                self.nested(Self::parse_pow_operand)?,
            )))
        } else {
            self.parse_primary()
        }
    }

    /// `<object expression>[.<property>[(args)]]` as a read, or `None`
    /// when the tokens don't start an object expression.
    pub(super) fn parse_object_chain_expr(&mut self) -> Result<Option<Expr>, String> {
        // Only one workbook is ever loaded.
        if self.is_ident("workbooks")
            && *self.peek_at(1) == Tok::Dot
            && self.is_ident_at(2, "count")
        {
            self.pos += 3;
            return Ok(Some(Expr::FuncCall {
                name: "__workbooks_count".to_string(),
                args: Vec::new(),
            }));
        }
        let Some(object) = self.parse_object_expr()? else {
            return Ok(None);
        };
        if *self.peek() != Tok::Dot {
            return Ok(match object {
                ObjectExpr::Nav { .. }
                | ObjectExpr::Intersect(_)
                | ObjectExpr::Union(_)
                | ObjectExpr::MethodCall { .. } => Some(Expr::ObjectRead {
                    object: Box::new(object),
                    member: String::new(),
                    args: Vec::new(),
                }),
                _ => None,
            });
        }
        self.advance();
        let mut member = self.consume_ident()?;
        let args = if *self.peek() == Tok::LParen {
            self.advance();
            let args = self.parse_arg_list()?;
            self.expect_tok(Tok::RParen)?;
            args
        } else {
            Vec::new()
        };
        // `.Font.Bold`, `.Interior.Color`
        if matches!(member.as_str(), "font" | "interior")
            && args.is_empty()
            && *self.peek() == Tok::Dot
            && matches!(self.peek_at(1), Tok::Ident(_))
        {
            self.advance();
            member = format!("{}.{}", member, self.consume_ident()?);
        }
        // `.Areas.Count`
        if member == "areas"
            && args.is_empty()
            && *self.peek() == Tok::Dot
            && self.is_ident_at(1, "count")
        {
            self.pos += 2;
            member = "areas.count".to_string();
        }
        Ok(Some(Expr::ObjectRead {
            object: Box::new(object),
            member,
            args,
        }))
    }

    /// `<object expression>.<path> = value` or `<object expression>.<path>
    /// args`, or `None` when the tokens don't start an object expression.
    pub(super) fn parse_object_chain_stmt(&mut self) -> Result<Option<Stmt>, String> {
        // `ActiveWindow.SelectedSheets.PrintOut`: no window object here.
        if self.is_ident("activewindow") {
            return Ok(None);
        }
        let Some(object) = self.parse_object_expr()? else {
            return Ok(None);
        };
        if *self.peek() != Tok::Dot {
            // `ws.Range("A1:C9").AutoFilter Field:=1, ...`: `AutoFilter` is a
            // navigation member only when something follows it.
            if let ObjectExpr::Nav { base, member, args } = &object
                && member == "autofilter"
                && args.is_empty()
            {
                let base = (**base).clone();
                let args = self.parse_bare_call_args()?;
                return Ok(Some(Stmt::ObjectMethod {
                    object: base,
                    method: "autofilter".to_string(),
                    args,
                }));
            }
            // `lo.ListRows.Add` / `ws.ListObjects.Add(...)` as a statement.
            if let ObjectExpr::Nav { base, member, args } = &object
                && member.starts_with("add")
                && self.is_stmt_end()
            {
                return Ok(Some(Stmt::ObjectMethod {
                    object: (**base).clone(),
                    method: member.clone(),
                    args: args.clone(),
                }));
            }
            return Ok(None);
        }
        let mut path = Vec::new();
        while *self.peek() == Tok::Dot {
            self.advance();
            path.push(self.consume_ident()?);
        }
        let path = canonical_member_path(&path.join("."));
        if *self.peek() == Tok::Eq {
            self.advance();
            let value = self.parse_expr()?;
            if !CHAIN_PROPERTIES.contains(&path.as_str())
                && !crate::names::FORMAT_PROPERTIES.contains(&path.as_str())
                && !crate::names::PAGE_SETUP_PROPERTIES.contains(&path.as_str())
            {
                return Ok(Some(Stmt::Unsupported {
                    reason: format!("Range property/method '{}' is not implemented", path),
                }));
            }
            return Ok(Some(Stmt::ObjectPropertySet {
                object,
                property: path,
                value,
            }));
        }
        let args = self.parse_bare_call_args()?;
        if !CHAIN_METHODS.contains(&path.as_str()) {
            return Ok(Some(Stmt::Unsupported {
                reason: format!("Range property/method '{}' is not implemented", path),
            }));
        }
        Ok(Some(Stmt::ObjectMethod {
            object,
            method: path,
            args,
        }))
    }

    /// `parse_simple_stmt_no_eol`, retried as an object-chain statement
    /// when the dedicated grammar fails or stops before the statement ends.
    pub(super) fn parse_simple_stmt_or_chain(&mut self) -> Result<Stmt, String> {
        let start = self.pos;
        let slots = self.range_addr_slots.len();
        let first = self.parse_simple_stmt_no_eol();
        let after_first = self.pos;
        // A host chain has one grammar; don't retry it as a Range chain.
        self.pos = start;
        let host_chain = self.at_host_chain();
        self.pos = after_first;
        if host_chain {
            return first;
        }
        let retry = match &first {
            Err(_) | Ok(Stmt::Unsupported { .. }) => true,
            Ok(_) => !self.is_stmt_end() && !self.is_ident("else"),
        };
        if retry && matches!(self.tokens.get(start), Some(Tok::Ident(_))) {
            let after = self.pos;
            let first_slots = self.range_addr_slots.split_off(slots);
            self.pos = start;
            if let Ok(Some(stmt)) = self.parse_object_chain_stmt()
                && (self.is_stmt_end() || self.is_ident("else"))
                // An unsupported chain is no better than the first parse.
                && !(matches!(stmt, Stmt::Unsupported { .. }) && first.is_ok())
            {
                return Ok(stmt);
            }
            self.range_addr_slots.truncate(slots);
            self.range_addr_slots.extend(first_slots);
            self.pos = after;
        }
        first
    }

    pub(super) fn parse_primary(&mut self) -> Result<Expr, String> {
        let start = self.pos;
        if (self.is_ident("intersect") || self.is_ident("union")) && *self.peek_at(1) == Tok::LParen
        {
            let (expr, addrs) = self.with_addr_slots(Self::parse_object_chain_expr)?;
            let expr = expr.ok_or_else(|| "expected Range arguments".to_string())?;
            return Ok(if addrs.is_empty() {
                expr
            } else {
                Expr::WithRangeAddrs {
                    addrs,
                    expr: Box::new(expr),
                }
            });
        }
        // `lo.ListRows.Count`, `lo.DataBodyRange.Address`: a table chain is
        // always an object expression.
        if matches!(self.peek(), Tok::Ident(_))
            && *self.peek_at(1) == Tok::Dot
            && (TABLE_NAV_MEMBERS
                .iter()
                .any(|member| self.is_ident_at(2, member))
                // `lo.Range.Address`, `lr.Range.Value`
                || (self.is_ident_at(2, "range") && *self.peek_at(3) == Tok::Dot))
        {
            if let Ok((Some(expr), addrs)) = self.with_addr_slots(Self::parse_object_chain_expr)
                && *self.peek() != Tok::Dot
            {
                return Ok(if addrs.is_empty() {
                    expr
                } else {
                    Expr::WithRangeAddrs {
                        addrs,
                        expr: Box::new(expr),
                    }
                });
            }
            self.pos = start;
        }
        let first = self.with_addr_slots(Self::parse_primary_unwrapped);
        // A chain the dedicated grammar doesn't cover (`Range("A1").Offset(1,
        // 0).Address`, `ws.Cells(r, 1).End(xlUp).Row`): parse it again as an
        // object expression followed by one property.
        let retry = match &first {
            Err(_) => true,
            Ok(_) => *self.peek() == Tok::Dot,
        };
        if retry && matches!(self.tokens.get(start), Some(Tok::Ident(_) | Tok::Dot)) {
            let after = self.pos;
            self.pos = start;
            if let Ok((Some(expr), addrs)) = self.with_addr_slots(Self::parse_object_chain_expr)
                && *self.peek() != Tok::Dot
            {
                return Ok(if addrs.is_empty() {
                    expr
                } else {
                    Expr::WithRangeAddrs {
                        addrs,
                        expr: Box::new(expr),
                    }
                });
            }
            self.pos = after;
        }
        let (expr, addrs) = first?;
        Ok(if addrs.is_empty() {
            expr
        } else {
            Expr::WithRangeAddrs {
                addrs,
                expr: Box::new(expr),
            }
        })
    }

    pub(super) fn parse_primary_unwrapped(&mut self) -> Result<Expr, String> {
        match self.peek().clone() {
            Tok::LParen => {
                self.advance();
                // Full expression grammar, not just parse_comparison — a
                // parenthesized sub-expression can contain And/Or/Xor/Not
                // too (e.g. `(a And b) Or c`).
                let e = self.parse_expr()?;
                self.expect_tok(Tok::RParen)?;
                Ok(e)
            }
            Tok::Int(n) => {
                self.advance();
                Ok(Expr::Integer(n))
            }
            Tok::Float(f) => {
                self.advance();
                Ok(Expr::Float(f))
            }
            Tok::Str(s) => {
                self.advance();
                Ok(Expr::Str(s))
            }
            Tok::DateLit(s) => {
                self.advance();
                Ok(Expr::FuncCall {
                    name: "cdate".to_string(),
                    args: vec![Expr::Str(s)],
                })
            }
            Tok::Ident(_) | Tok::Dot if self.at_host_chain() => {
                let (object, member, args) = self.parse_host_chain()?;
                Ok(Expr::ObjectRead {
                    object: Box::new(object),
                    member,
                    args,
                })
            }
            Tok::Ident(ref s)
                if s == "typeof" && matches!(self.peek_at(1), Tok::Ident(_) | Tok::Dot) =>
            {
                self.advance();
                let object = self.parse_concat()?;
                self.expect_ident("is")?;
                let type_name = self.consume_qualified_type_name()?;
                Ok(Expr::FuncCall {
                    name: "__typeof".to_string(),
                    args: vec![object, Expr::Str(type_name)],
                })
            }
            Tok::Ident(ref s) if s == "addressof" && matches!(self.peek_at(1), Tok::Ident(_)) => {
                Err("AddressOf is not supported".to_string())
            }
            Tok::Ident(ref s) => {
                let s = s.clone();
                match s.as_str() {
                    "true" => {
                        self.advance();
                        Ok(Expr::Bool(true))
                    }
                    "false" => {
                        self.advance();
                        Ok(Expr::Bool(false))
                    }
                    "rows" => self.parse_rows_cols_count("rows", Expr::RowsCount),
                    "columns" => self.parse_rows_cols_count("columns", Expr::ColsCount),
                    "cells" => self.parse_cells_expr(),
                    "range" => self.parse_range_expr(),
                    "worksheets" | "sheets"
                        if *self.peek_at(1) == Tok::Dot && self.is_ident_at(2, "count") =>
                    {
                        self.advance();
                        self.advance();
                        self.advance();
                        Ok(Expr::FuncCall {
                            name: "__worksheets_count".to_string(),
                            args: Vec::new(),
                        })
                    }
                    "worksheets" | "sheets" => self.parse_sheet_cell_read(),
                    "workbooks" => self.parse_workbook_qualified_read(),
                    // `s.Init Application`: the host's application object itself.
                    "application" if self.host_mode && *self.peek_at(1) != Tok::Dot => {
                        self.parse_ident_expr()
                    }
                    "application" => self.parse_application_wsf_expr(),
                    "worksheetfunction" => self.parse_wsf_expr(),
                    // `ActiveSheet.Range(...)`/`.Cells(...)` (Milestone B7c
                    // item 6). Only when followed by `.` — a bare
                    // `ActiveSheet` (e.g. an unmodeled `Set ws =
                    // ActiveSheet`) falls through to `parse_ident_expr`
                    // like any other unrecognized bare identifier.
                    "activesheet"
                        if *self.peek_at(1) == Tok::Dot
                            && (self.is_ident_at(2, "name")
                                || self.is_ident_at(2, "index")
                                || self.is_ident_at(2, "visible")) =>
                    {
                        self.advance();
                        self.advance();
                        let property = self.consume_ident()?;
                        Ok(Expr::FuncCall {
                            name: format!("__worksheet_{}", property),
                            args: vec![Expr::ActiveSheetRef],
                        })
                    }
                    "activesheet" if *self.peek_at(1) == Tok::Dot => {
                        self.advance();
                        self.parse_sheet_property_read(Expr::ActiveSheetRef)
                    }
                    "thisworkbook" | "activeworkbook"
                        if *self.peek_at(1) == Tok::Dot && self.is_ident_at(2, "name") =>
                    {
                        let active = self.is_ident("activeworkbook");
                        self.advance();
                        self.advance();
                        self.advance();
                        Ok(Expr::FuncCall {
                            name: if active {
                                "__active_workbook_name"
                            } else {
                                "__workbook_name"
                            }
                            .to_string(),
                            args: Vec::new(),
                        })
                    }
                    "thisworkbook" | "activeworkbook"
                        if *self.peek_at(1) == Tok::Dot
                            && (self.is_ident_at(2, "worksheets")
                                || self.is_ident_at(2, "sheets"))
                            && *self.peek_at(3) == Tok::Dot
                            && self.is_ident_at(4, "count") =>
                    {
                        for _ in 0..5 {
                            self.advance();
                        }
                        Ok(Expr::FuncCall {
                            name: "__worksheets_count".to_string(),
                            args: Vec::new(),
                        })
                    }
                    // `ThisWorkbook.Worksheets(...)` / `ActiveWorkbook.
                    // Worksheets(...)` (Milestone B7c item 6) — see the
                    // matching statement-dispatch arm in `parse_stmt`.
                    "thisworkbook" | "activeworkbook"
                        if self.is_ident_at(2, "worksheets") || self.is_ident_at(2, "sheets") =>
                    {
                        let qualifier = self.consume_ident()?;
                        self.expect_tok(Tok::Dot)?;
                        self.pending_workbook = Some(Expr::Var(qualifier));
                        let read = self.parse_sheet_cell_read();
                        self.pending_workbook = None;
                        read
                    }
                    // `Err.Number` / `Err.Description` / `Err.Source` /
                    // `Err.HelpFile` / `Err.HelpContext` — guarded on the
                    // exact member name, same precedent as the
                    // `thisworkbook`/`activeworkbook` arm above, so a
                    // genuine user variable named `err` with an unrelated
                    // UDT field (`x = err.code`) still parses as ordinary
                    // field access.
                    "err"
                        if self.is_ident_at(2, "number")
                            || self.is_ident_at(2, "description")
                            || self.is_ident_at(2, "source")
                            || self.is_ident_at(2, "helpfile")
                            || self.is_ident_at(2, "helpcontext") =>
                    {
                        self.advance();
                        self.expect_tok(Tok::Dot)?;
                        if self.is_ident("number") {
                            self.advance();
                            Ok(Expr::ErrNumber)
                        } else if self.is_ident("description") {
                            self.advance();
                            Ok(Expr::ErrDescription)
                        } else if self.is_ident("source") {
                            self.advance();
                            Ok(Expr::ErrSource)
                        } else if self.is_ident("helpfile") {
                            self.advance();
                            Ok(Expr::ErrHelpFile)
                        } else {
                            self.expect_ident("helpcontext")?;
                            Ok(Expr::ErrHelpContext)
                        }
                    }
                    _ => self.parse_ident_expr(),
                }
            }
            // ── A bare `.member` read inside a With body ──────────────────────
            // e.g. the right-hand side of `.Value = .Value + 1`. Resolved
            // against the innermost active With target at runtime, so this
            // needs no parser state and works at any nesting depth.
            Tok::Dot => {
                self.advance(); // consume '.'
                if self.with_worksheet_function {
                    let name = self.consume_ident()?;
                    let args = if *self.peek() == Tok::LParen {
                        self.advance();
                        let args = self.parse_arg_list()?;
                        self.expect_tok(Tok::RParen)?;
                        args
                    } else {
                        Vec::new()
                    };
                    return Ok(Expr::FuncCall {
                        name: format!("wsf_{name}"),
                        args,
                    });
                }
                if self.is_ident("item") && *self.peek_at(1) == Tok::LParen {
                    self.advance(); // 'item'
                    self.advance(); // '('
                    let index = self.parse_expr()?;
                    self.expect_tok(Tok::RParen)?;
                    return Ok(Expr::CollectionItem {
                        target: CollectionTarget::CurrentWith,
                        index: Box::new(index),
                    });
                }
                if matches!(self.peek(), Tok::Ident(_)) && *self.peek_at(1) == Tok::LParen {
                    let method = self.consume_ident()?;
                    self.advance(); // '('
                    let args = self.parse_arg_list()?;
                    self.expect_tok(Tok::RParen)?;
                    return Ok(Expr::ObjectMethodCall {
                        target: ObjectTarget::CurrentWith,
                        method,
                        args,
                    });
                }
                let mut fields = vec![self.consume_ident()?.to_lowercase()];
                while *self.peek() == Tok::Dot && matches!(self.peek_at(1), Tok::Ident(_)) {
                    self.advance(); // consume '.'
                    fields.push(self.consume_ident()?.to_lowercase());
                }
                Ok(Expr::WithDot(fields))
            }
            t => Err(format!("unexpected token in expression: {:?}", t)),
        }
    }
}
