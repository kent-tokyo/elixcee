//! Application, worksheet-function and sheet statements.

use super::*;

impl Parser {
    pub(super) fn parse_application_stmt(&mut self) -> Result<Stmt, String> {
        self.expect_ident("application")?;
        self.expect_tok(Tok::Dot)?;
        let prop = self.consume_ident()?;
        match prop.as_str() {
            "worksheetfunction" => self.parse_wsf_call_stmt(None),
            "run" => {
                let args = if *self.peek() == Tok::LParen {
                    self.advance();
                    let args = self.parse_arg_list()?;
                    self.expect_tok(Tok::RParen)?;
                    args
                } else {
                    self.parse_bare_call_args()?
                };
                Ok(Stmt::Assignment {
                    var: "_".into(),
                    value: Expr::FuncCall {
                        name: "__application_run".to_string(),
                        args,
                    },
                })
            }
            // `Application.Calculate` / `.CalculateFull`: recalculate now.
            "calculate" | "calculatefull" | "calculatefullrebuild" => Ok(Stmt::Assignment {
                var: "_".into(),
                value: Expr::FuncCall {
                    name: "__application_calculate".to_string(),
                    args: Vec::new(),
                },
            }),
            // Pausing has no effect without a clock to wait on.
            "wait" => {
                self.skip_to_stmt_end();
                Ok(Stmt::Assignment {
                    var: "_".into(),
                    value: Expr::Integer(0),
                })
            }
            "ontime" => {
                let args = if *self.peek() == Tok::LParen {
                    self.advance();
                    let args = self.parse_arg_list()?;
                    self.expect_tok(Tok::RParen)?;
                    args
                } else {
                    self.parse_bare_call_args()?
                };
                Ok(Stmt::Assignment {
                    var: "_".into(),
                    value: Expr::FuncCall {
                        name: "__application_ontime".to_string(),
                        args,
                    },
                })
            }
            "calculation" => {
                self.expect_tok(Tok::Eq)?;
                let val = self.consume_ident()?;
                let mode = if val.to_ascii_lowercase().contains("automatic") {
                    CalcModeValue::Automatic
                } else {
                    CalcModeValue::Manual
                };
                Ok(Stmt::SetCalcMode(mode))
            }
            other => {
                self.expect_tok(Tok::Eq)?;
                let value = self.parse_expr()?;
                Ok(Stmt::SetAppProp {
                    prop: other.to_string(),
                    value,
                })
            }
        }
    }

    pub(super) fn parse_wsf_call_stmt(&mut self, _prefix: Option<()>) -> Result<Stmt, String> {
        // consume "worksheetfunction" if still present
        if self.is_ident("worksheetfunction") {
            self.advance();
        }
        self.expect_tok(Tok::Dot)?;
        let name = self.consume_ident()?;
        self.expect_tok(Tok::LParen)?;
        let args = self.parse_arg_list()?;
        self.expect_tok(Tok::RParen)?;
        Ok(Stmt::Assignment {
            var: "_".into(),
            value: Expr::FuncCall {
                name: format!("wsf_{}", name),
                args,
            },
        })
    }

    /// A sheet key inside `Sheets(...)`/`Worksheets(...)`: any expression.
    /// A string is a sheet name; a number is a 1-based index in tab order
    /// (`Vm::resolve_sheet_expr`, which also records `diagnose` evidence for
    /// an out-of-range index).
    ///
    /// Unlike the pre-B6a `.Cells(...)` path, a string name is kept in its
    /// as-written case here (not lowercased at parse time) — resolution
    /// (`Vm::resolve_sheet_expr`) lowercases only when it needs a
    /// `self.sheets` lookup key, so `diagnose`'s evidence can still show
    /// the name the macro actually wrote.
    pub(super) fn parse_sheet_key(&mut self) -> Result<Expr, String> {
        if let Some(workbook) = self.pending_workbook.take() {
            let sheet = self.parse_sheet_key()?;
            return Ok(Expr::WorkbookQualifiedSheet {
                workbook: Box::new(workbook),
                sheet: Box::new(sheet),
            });
        }
        match self.peek().clone() {
            Tok::RParen => Err("expected a sheet name or index, got RParen".to_string()),
            // A literal (`"Data"`, `2`) or a computed key (`Worksheets(i)`,
            // `Worksheets("Data" & n)`), evaluated at run time; a number is
            // a 1-based tab index.
            _ => self.parse_expr(),
        }
    }

    /// Parses the `.Cells(r,c).Value = ...` / `.Range(addr).Value|Formula =
    /// ...` / `.Delete` suffix shared by `Sheets(...)` and
    /// `Workbooks(...).Worksheets(...)` statement forms.
    pub(super) fn parse_sheet_property_write(&mut self, sheet: Expr) -> Result<Stmt, String> {
        self.expect_tok(Tok::Dot)?;
        let method = self.consume_ident()?;
        match method.as_str() {
            "delete" => Ok(Stmt::SheetsDelete { sheet }),
            "activate" | "select" => Ok(Stmt::SheetActivate { sheet }),
            "name" | "visible" => {
                self.expect_tok(Tok::Eq)?;
                let value = self.parse_expr()?;
                Ok(Stmt::SheetPropertySet {
                    sheet,
                    property: method,
                    value,
                })
            }
            "cells" => {
                self.expect_tok(Tok::LParen)?;
                let row = self.parse_expr()?;
                self.expect_tok(Tok::Comma)?;
                let col = self.parse_expr()?;
                self.expect_tok(Tok::RParen)?;
                if *self.peek() == Tok::Dot {
                    self.advance();
                    let prop = self.consume_ident()?;
                    if !matches!(prop.as_str(), "value" | "value2") {
                        return Err(format!("unexpected property after Cells(...): {}", prop));
                    }
                }
                self.expect_tok(Tok::Eq)?;
                let value = self.parse_expr()?;
                Ok(Stmt::SheetCellWrite {
                    sheet,
                    row,
                    col,
                    value,
                })
            }
            "range" => {
                self.expect_tok(Tok::LParen)?;
                let addr = self.consume_range_addr()?;
                self.expect_tok(Tok::RParen)?;
                let is_formula = if *self.peek() == Tok::Dot {
                    self.advance();
                    let prop = self.consume_ident()?;
                    match prop.as_str() {
                        "entirerow" => {
                            return self.parse_sheet_range_entire_edit(sheet, addr, Axis::Row);
                        }
                        "entirecolumn" => {
                            return self.parse_sheet_range_entire_edit(sheet, addr, Axis::Column);
                        }
                        "value" | "value2" => false,
                        "formula" => true,
                        other => {
                            return Err(format!("unexpected property after Range(...): {}", other));
                        }
                    }
                } else {
                    false
                };
                self.expect_tok(Tok::Eq)?;
                let value = self.parse_expr()?;
                Ok(Stmt::SheetRangeWrite {
                    sheet,
                    addr,
                    is_formula,
                    value,
                })
            }
            "paste" => {
                // Worksheets(sheet).Paste Destination:=Range(addr) — real
                // VBA's Worksheet.Paste has no Transpose:= parameter
                // (Milestone B6b).
                self.expect_ident("destination")?;
                self.expect_tok(Tok::ColonEq)?;
                self.expect_ident("range")?;
                self.expect_tok(Tok::LParen)?;
                let dest_addr = self.consume_range_addr()?;
                self.expect_tok(Tok::RParen)?;
                Ok(Stmt::SheetRangePaste { sheet, dest_addr })
            }
            "protect" | "unprotect" => {
                // Optional kwargs; only UserInterfaceOnly:= is modeled
                // (Milestone B6c) — others (Password:=, DrawingObjects:=,
                // Contents:=, etc.) are evaluated and discarded, same
                // convention as `Stmt::SetAppProp`/`.PasteSpecial`.
                let mut ui_only = None;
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
                        "userinterfaceonly" => {
                            ui_only = Some(self.parse_expr()?);
                        }
                        _ => {
                            self.parse_expr()?;
                        }
                    }
                    if *self.peek() == Tok::Comma {
                        self.advance();
                    }
                }
                Ok(Stmt::SheetProtection {
                    sheet,
                    protect: method == "protect",
                    ui_only,
                })
            }
            "rows" | "columns" => {
                let axis = if method == "rows" {
                    Axis::Row
                } else {
                    Axis::Column
                };
                match self.parse_rows_cols_rest(&method, axis)? {
                    Stmt::RowColDelete { axis, index } => Ok(Stmt::SheetRowColEdit {
                        sheet,
                        axis,
                        index,
                        delete: true,
                    }),
                    Stmt::RowColInsert { axis, index } => Ok(Stmt::SheetRowColEdit {
                        sheet,
                        axis,
                        index,
                        delete: false,
                    }),
                    other => Ok(other),
                }
            }
            _ => {
                self.skip_to_stmt_end();
                Ok(Stmt::Unsupported {
                    reason: format!("Sheets(...).{} is not implemented", method),
                })
            }
        }
    }

    /// `Sheets(s).Range(addr).EntireRow/.EntireColumn.Delete/.Insert` -- the
    /// cursor is just past `EntireRow`/`EntireColumn`. `addr` becomes a
    /// `"first:last"` line spec on `axis`; a non-A1 `addr` (a defined name) is
    /// reported as unsupported rather than guessed at.
    pub(super) fn parse_sheet_range_entire_edit(
        &mut self,
        sheet: Expr,
        addr: String,
        axis: Axis,
    ) -> Result<Stmt, String> {
        self.expect_tok(Tok::Dot)?;
        let method = self.consume_ident()?;
        let delete = match method.as_str() {
            "delete" => true,
            "insert" => false,
            _ => {
                self.skip_to_stmt_end();
                return Ok(Stmt::Unsupported {
                    reason: format!(
                        "Sheets(...).Range(...).Entire*.{} is not implemented",
                        method
                    ),
                });
            }
        };
        // optional kwargs (Shift:=, CopyOrigin:=)
        while *self.peek() != Tok::Newline && *self.peek() != Tok::Eof {
            self.advance();
        }
        let Some(((r1, c1), (r2, c2))) = crate::types::parse_range_addr(&addr) else {
            return Ok(Stmt::Unsupported {
                reason: if addr.contains(RANGE_ADDR_SLOT) {
                    "Sheets(...).Range(...).Entire* needs a literal A1 address".to_string()
                } else {
                    format!(
                        "Sheets(...).Range(\"{}\").Entire* needs an A1 address",
                        addr
                    )
                },
            });
        };
        let spec = match axis {
            Axis::Row => format!("{}:{}", r1, r2),
            Axis::Column => format!("{}:{}", column_letters(c1), column_letters(c2)),
        };
        Ok(Stmt::SheetRowColEdit {
            sheet,
            axis,
            index: Expr::Str(spec),
            delete,
        })
    }

    pub(super) fn parse_sheets_stmt(&mut self) -> Result<Stmt, String> {
        // worksheets or sheets
        self.consume_ident()?; // consume "worksheets" or "sheets"
        if *self.peek() == Tok::Dot {
            // sheets.add ...
            self.advance(); // dot
            let method = self.consume_ident()?;
            if method == "add" {
                // `Worksheets.Add`, `Worksheets.Add After:=ws`,
                // `Worksheets.Add(Before:=Worksheets(1)).Name = "X"`.
                let args = if *self.peek() == Tok::LParen {
                    self.advance();
                    let args = self.parse_arg_list()?;
                    self.expect_tok(Tok::RParen)?;
                    args
                } else if *self.peek() == Tok::Dot {
                    Vec::new()
                } else {
                    self.parse_bare_call_args()?
                };
                let object = ObjectExpr::SheetsAdd(args);
                if *self.peek() == Tok::Dot
                    && self.is_ident_at(1, "name")
                    && *self.peek_at(2) == Tok::Eq
                {
                    self.pos += 3;
                    let value = self.parse_expr()?;
                    return Ok(Stmt::ObjectPropertySet {
                        object,
                        property: "name".to_string(),
                        value,
                    });
                }
                return Ok(Stmt::ObjectMethod {
                    object,
                    method: "activate".to_string(),
                    args: Vec::new(),
                });
            }
            // Leave the trailing newline for the caller's own `eat_stmt_end()`
            // (the "worksheets"/"sheets" dispatch arm) — see the identical
            // note on the EntireRow/EntireColumn fallback above.
            self.skip_to_stmt_end();
            return Ok(Stmt::Unsupported {
                reason: format!("Sheets.{} is not implemented", method),
            });
        }
        self.expect_tok(Tok::LParen)?;
        let sheet = self.parse_sheet_key()?;
        self.expect_tok(Tok::RParen)?;
        self.parse_sheet_property_write(sheet)
    }

    /// `Workbooks(workbook).Worksheets(sheet).Cells(...)`/`.Range(...)` —
    /// Milestone B6a. elixcee never has more than one workbook loaded, so
    /// this exists only so a mismatched workbook name/index can be
    /// diagnosed (`ResolutionFailureKind::WorkbookNotFound`), not to model
    /// real multi-workbook switching.
    pub(super) fn parse_workbook_qualified_stmt(&mut self) -> Result<Stmt, String> {
        self.expect_ident("workbooks")?;
        if *self.peek() == Tok::Dot && self.is_ident_at(1, "open") {
            self.advance();
            self.advance();
            let args = self.parse_method_call_args()?;
            return Ok(Stmt::WorkbookMethod {
                workbook: ObjectExpr::WorkbooksOpen(args),
                method: String::new(),
                args: Vec::new(),
            });
        }
        self.expect_tok(Tok::LParen)?;
        let workbook = self.parse_sheet_key()?;
        self.expect_tok(Tok::RParen)?;
        self.expect_tok(Tok::Dot)?;
        if ["close", "activate", "save", "saveas", "savecopyas"]
            .iter()
            .any(|m| self.is_ident(m))
        {
            let method = self.consume_ident()?;
            let args = self.parse_method_call_args()?;
            return Ok(Stmt::WorkbookMethod {
                workbook: ObjectExpr::WorkbooksItem(Box::new(workbook)),
                method,
                args,
            });
        }
        if !(self.is_ident("worksheets") || self.is_ident("sheets")) {
            self.skip_to_stmt_end();
            return Ok(Stmt::Unsupported {
                reason:
                    "Workbooks(...) is only supported followed by .Worksheets(...)/.Sheets(...)"
                        .to_string(),
            });
        }
        self.advance();
        self.expect_tok(Tok::LParen)?;
        let sheet = self.parse_sheet_key()?;
        self.expect_tok(Tok::RParen)?;
        let qualified = Expr::WorkbookQualifiedSheet {
            workbook: Box::new(workbook),
            sheet: Box::new(sheet),
        };
        self.parse_sheet_property_write(qualified)
    }
}
