//! Range and cell statements.

use super::*;

impl Parser {
    /// `Erase <name>` — real VBA's comma-separated `Erase a, b` form isn't
    /// parsed (no case needs it).
    pub(super) fn parse_erase(&mut self) -> Result<Stmt, String> {
        self.expect_ident("erase")?;
        let name = self.consume_ident()?;
        Ok(Stmt::Erase { name })
    }

    pub(super) fn parse_redim(&mut self) -> Result<Stmt, String> {
        self.expect_ident("redim")?;
        let preserve = if self.is_ident("preserve") {
            self.advance();
            true
        } else {
            false
        };
        let name = self.consume_ident()?;
        self.expect_tok(Tok::LParen)?;
        let mut sizes = vec![self.parse_array_dim()?];
        while *self.peek() == Tok::Comma {
            self.advance();
            sizes.push(self.parse_array_dim()?);
        }
        self.expect_tok(Tok::RParen)?;
        if self.is_ident("as") {
            self.advance();
            self.consume_ident()?;
        }
        Ok(Stmt::ReDim {
            name,
            sizes,
            preserve,
        })
    }

    pub(super) fn parse_const(&mut self) -> Result<Stmt, String> {
        self.expect_ident("const")?;
        let var = self.consume_ident()?;
        if self.is_ident("as") {
            self.advance();
            self.consume_ident()?;
        }
        self.expect_tok(Tok::Eq)?;
        let value = self.parse_expr()?;
        Ok(Stmt::Assignment { var, value })
    }

    pub(super) fn parse_msgbox(&mut self) -> Result<Stmt, String> {
        self.expect_ident("msgbox")?;
        let message = self.parse_expr()?;
        // optional extra args (title, buttons) — ignore
        while *self.peek() == Tok::Comma {
            self.advance();
            self.parse_expr()?;
        }
        Ok(Stmt::MsgBox { message })
    }

    pub(super) fn parse_call_stmt(&mut self) -> Result<Stmt, String> {
        self.expect_ident("call")?;
        let name = self.consume_ident()?;
        if *self.peek() == Tok::Dot {
            self.advance();
            let method = self.consume_ident()?;
            if method == "add" || method == "remove" {
                return self
                    .parse_collection_method_stmt(CollectionTarget::Variable(name), &method);
            }
            let args = self.parse_method_call_args()?;
            return Ok(Stmt::ObjectMethodCall {
                target: ObjectTarget::Variable(name),
                method,
                args,
            });
        }
        // Real VBA's `Call` grammar is `Call name [(argumentlist)]` — the
        // parens are optional, required only when passing arguments. Found
        // missing (`Call Foo` with no args was a syntax error, while
        // `Call Foo()` and bare `Foo` both already worked) during 0.7.0
        // release verification; unrelated to that round's own changes —
        // this function hasn't been touched since the 2026-06-21
        // hand-written-parser rewrite.
        let args = if *self.peek() == Tok::LParen {
            self.advance();
            let args = self.parse_arg_list()?;
            self.expect_tok(Tok::RParen)?;
            args
        } else {
            Vec::new()
        };
        Ok(Stmt::CallSub { name, args })
    }

    pub(super) fn parse_method_call_args(&mut self) -> Result<Vec<Expr>, String> {
        if *self.peek() == Tok::LParen {
            self.advance();
            let args = self.parse_arg_list()?;
            self.expect_tok(Tok::RParen)?;
            return Ok(args);
        }
        if self.is_stmt_end() {
            return Ok(Vec::new());
        }
        let mut args = vec![self.parse_call_arg()?];
        while *self.peek() == Tok::Comma {
            self.advance();
            args.push(self.parse_call_arg()?);
        }
        Ok(args)
    }

    // ── Range family ───────────────────────────────────────────────────────────

    pub(super) fn parse_range_stmt(&mut self) -> Result<Stmt, String> {
        self.expect_ident("range")?;
        self.expect_tok(Tok::LParen)?;
        let addr = self.consume_range_addr()?;
        self.expect_tok(Tok::RParen)?;
        if *self.peek() == Tok::Eq {
            self.advance();
            let value = self.parse_expr()?;
            return Ok(Stmt::RangeWrite {
                addr,
                is_formula: false,
                value,
            });
        }
        self.expect_tok(Tok::Dot)?;

        let prop = self.consume_ident()?;
        match prop.as_str() {
            "value" | "value2" | "formula" => {
                let is_formula = prop == "formula";
                self.expect_tok(Tok::Eq)?;
                let value = self.parse_expr()?;
                Ok(Stmt::RangeWrite {
                    addr,
                    is_formula,
                    value,
                })
            }
            "copy" => {
                // Optional: Destination:=Range("dst") — a bare `.Copy` (no
                // Destination) only populates the clipboard (Milestone B6b).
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
                Ok(Stmt::RangeCopy { src: addr, dst })
            }
            "paste" => Ok(Stmt::RangePaste {
                dest_addr: addr,
                transpose: None,
            }),
            "pastespecial" => {
                // Optional kwargs; only Transpose:= is modeled (Milestone
                // B6b) — others (Paste:=, Operation:=, SkipBlanks:=, ...)
                // are evaluated and discarded, same convention as
                // `Stmt::SetAppProp` for unmodeled Application properties.
                let mut transpose = None;
                while *self.peek() != Tok::Newline && *self.peek() != Tok::Eof {
                    if !matches!(self.peek(), Tok::Ident(_)) {
                        self.advance();
                        continue;
                    }
                    let kw_name = self.consume_ident()?;
                    if *self.peek() != Tok::ColonEq {
                        continue;
                    }
                    self.advance(); // :=
                    match kw_name.as_str() {
                        "transpose" => {
                            transpose = Some(self.parse_expr()?);
                        }
                        _ => {
                            self.parse_expr()?;
                        }
                    }
                    if *self.peek() == Tok::Comma {
                        self.advance();
                    }
                }
                Ok(Stmt::RangePaste {
                    dest_addr: addr,
                    transpose,
                })
            }
            "sort" => {
                // Key1:=, Order1:=, Key2:=, ..., Header:=, Orientation:=,
                // MatchCase:= -- evaluated by the VM (`vm/range_sort.rs`).
                let args = self.parse_bare_call_args()?;
                Ok(Stmt::RangeSort { addr, args })
            }
            "autofilter" => {
                let args = self.parse_bare_call_args()?;
                Ok(Stmt::RangeAutoFilter { addr, args })
            }
            "advancedfilter" => {
                let args = self.parse_bare_call_args()?;
                Ok(Stmt::ObjectMethod {
                    object: ObjectExpr::RangeLit(addr),
                    method: prop,
                    args,
                })
            }
            // A bare `Range(addr).Delete`/`.Insert` (no `EntireRow`/`EntireColumn`
            // qualifier) shifts by row -- this VM's pre-existing convention, unchanged.
            "delete" => Ok(Stmt::RangeDelete {
                addr,
                axis: Axis::Row,
            }),
            "insert" => {
                // optional kwargs
                while *self.peek() != Tok::Newline && *self.peek() != Tok::Eof {
                    self.advance();
                }
                Ok(Stmt::RangeInsert {
                    addr,
                    axis: Axis::Row,
                })
            }
            "offset" => {
                self.expect_tok(Tok::LParen)?;
                let row_off = self.parse_expr()?;
                self.expect_tok(Tok::Comma)?;
                let col_off = self.parse_expr()?;
                self.expect_tok(Tok::RParen)?;
                self.expect_tok(Tok::Dot)?;
                self.expect_ident("value")?;
                self.expect_tok(Tok::Eq)?;
                let value = self.parse_expr()?;
                Ok(Stmt::RangeOffsetWrite {
                    addr: addr.to_uppercase(),
                    row_off,
                    col_off,
                    value,
                })
            }
            "entirerow" | "entirecolumn" => {
                // `axis` is which dimension `addr`'s Delete/Insert shifts along -- the
                // whole reason #8 (EntireColumn.Delete deleting the row instead) was a
                // bug: Delete/Insert used to ignore which of the two this was.
                let axis = if prop == "entirecolumn" {
                    Axis::Column
                } else {
                    Axis::Row
                };
                self.expect_tok(Tok::Dot)?;
                let method = self.consume_ident()?;
                match method.as_str() {
                    "delete" => Ok(Stmt::RangeDelete { addr, axis }),
                    "insert" => {
                        // optional kwargs (Shift:=, CopyOrigin:=), same convention as
                        // the bare `Range(addr).Insert` arm above.
                        while *self.peek() != Tok::Newline && *self.peek() != Tok::Eof {
                            self.advance();
                        }
                        Ok(Stmt::RangeInsert { addr, axis })
                    }
                    "clearcontents" | "clear" => Ok(Stmt::RangeClear {
                        addr,
                        contents_only: method == "clearcontents",
                    }),
                    _ => {
                        // Leave the trailing newline for the caller's own
                        // `eat_stmt_end()` (the "range" dispatch arm) — unlike
                        // `skip_to_eol()`, which would consume it too and
                        // cause a spurious "expected newline" error when
                        // this is the last statement before End Sub.
                        self.skip_to_stmt_end();
                        Ok(Stmt::Unsupported {
                            reason: format!("EntireRow/EntireColumn.{} is not implemented", method),
                        })
                    }
                }
            }
            "clearcontents" | "clear" => Ok(Stmt::RangeClear {
                addr,
                contents_only: prop == "clearcontents",
            }),
            "name" => {
                self.expect_tok(Tok::Eq)?;
                let name = self.consume_str()?;
                Ok(Stmt::RangeName { addr, name })
            }
            _ => {
                // range_noop_stmt
                self.skip_to_stmt_end();
                Ok(Stmt::Unsupported {
                    reason: format!("Range property/method '{}' is not implemented", prop),
                })
            }
        }
    }

    pub(super) fn parse_cell_write_stmt(&mut self) -> Result<Stmt, String> {
        self.expect_ident("cells")?;
        self.expect_tok(Tok::LParen)?;
        let row = self.parse_expr()?;
        self.expect_tok(Tok::Comma)?;
        let col = self.parse_expr()?;
        self.expect_tok(Tok::RParen)?;
        if *self.peek() == Tok::Dot {
            self.advance();
            let property = self.consume_ident()?;
            if !matches!(property.as_str(), "value" | "value2") {
                return Err(format!(
                    "unexpected property after Cells(...): {}",
                    property
                ));
            }
        }
        self.expect_tok(Tok::Eq)?;
        let value = self.parse_expr()?;
        Ok(Stmt::CellWrite { row, col, value })
    }

    /// `Rows(index).Insert`/`.Delete` and `Columns(index).Insert`/`.Delete` -- `index`
    /// is an `Expr` (like `Cells(row, col)`'s row/col, not `Range`'s string-literal-only
    /// addressing), since a real macro commonly loops with a variable row/column number.
    pub(super) fn parse_rows_cols_stmt(&mut self, kw: &str, axis: Axis) -> Result<Stmt, String> {
        self.expect_ident(kw)?;
        self.parse_rows_cols_rest(kw, axis)
    }

    /// `Rows`/`Columns` statement tail, with the keyword itself already consumed
    /// (shared with the sheet-qualified `Sheets(s).Rows(...)` form).
    pub(super) fn parse_rows_cols_rest(&mut self, kw: &str, axis: Axis) -> Result<Stmt, String> {
        self.expect_tok(Tok::LParen)?;
        let index = self.parse_expr()?;
        self.expect_tok(Tok::RParen)?;
        self.expect_tok(Tok::Dot)?;
        let mut method = self.consume_ident()?;
        // `Rows(n).EntireRow.Delete` / `Columns(n).EntireColumn.Insert` -- the
        // qualifier names the same lines `Rows`/`Columns` already does, so it's a
        // no-op. (It used to fall through to `Unsupported`, a silent no-op.) The
        // cross-axis form (`Rows(n).EntireColumn`) means *every* column and stays
        // unsupported.
        let same_axis_qualifier = match axis {
            Axis::Row => "entirerow",
            Axis::Column => "entirecolumn",
        };
        if method == same_axis_qualifier && *self.peek() == Tok::Dot {
            self.advance();
            method = self.consume_ident()?;
        }
        match method.as_str() {
            "insert" => {
                // optional kwargs (Shift:=, CopyOrigin:=), same convention as
                // Range(addr).Insert.
                while *self.peek() != Tok::Newline && *self.peek() != Tok::Eof {
                    self.advance();
                }
                Ok(Stmt::RowColInsert { axis, index })
            }
            "delete" => Ok(Stmt::RowColDelete { axis, index }),
            _ => {
                self.skip_to_stmt_end();
                Ok(Stmt::Unsupported {
                    reason: format!("{}({{index}}).{} is not implemented", kw, method),
                })
            }
        }
    }
}
