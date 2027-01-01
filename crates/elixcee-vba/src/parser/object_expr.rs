//! Cell, range, sheet and worksheet-function expressions.

use super::*;

impl Parser {
    pub(super) fn parse_rows_cols_count(&mut self, kw: &str, expr: Expr) -> Result<Expr, String> {
        self.expect_ident(kw)?;
        // `Rows(5)` / `Columns(2)` on its own, as in `.Copy Rows(5)`: the
        // Range of that line.
        if *self.peek() == Tok::LParen {
            let open = self.pos;
            self.advance();
            let index = self.parse_expr()?;
            self.expect_tok(Tok::RParen)?;
            if matches!(self.peek(), Tok::Comma | Tok::RParen) || self.is_stmt_end() {
                let helper = if kw == "columns" {
                    "__columns_address"
                } else {
                    "__rows_address"
                };
                return Ok(Expr::FuncCall {
                    name: "range".to_string(),
                    args: vec![Expr::FuncCall {
                        name: helper.to_string(),
                        args: vec![index],
                    }],
                });
            }
            self.pos = open;
        }
        self.expect_tok(Tok::Dot)?;
        self.expect_ident("count")?;
        Ok(expr)
    }

    pub(super) fn parse_cells_expr(&mut self) -> Result<Expr, String> {
        self.expect_ident("cells")?;
        if *self.peek() == Tok::Dot {
            // cells.Find(...)
            self.advance();
            self.expect_ident("find")?;
            self.expect_tok(Tok::LParen)?;
            let mut what_expr = Expr::Str(String::new());
            let mut match_case = None;
            // parse kwargs: What:=expr, ...
            while *self.peek() != Tok::RParen && *self.peek() != Tok::Eof {
                let kw_name = self.consume_ident()?;
                self.expect_tok(Tok::ColonEq)?;
                let val = self.parse_expr()?;
                if kw_name == "what" {
                    what_expr = val;
                } else if kw_name == "matchcase" {
                    match_case = Some(Box::new(val));
                }
                if *self.peek() == Tok::Comma {
                    self.advance();
                }
            }
            self.expect_tok(Tok::RParen)?;
            self.expect_tok(Tok::Dot)?;
            let prop_kw = self.consume_ident()?;
            let find_row = prop_kw == "row";
            return Ok(Expr::CellsFind {
                what: Box::new(what_expr),
                find_row,
                match_case,
            });
        }
        self.expect_tok(Tok::LParen)?;
        let row = self.parse_expr()?;
        self.expect_tok(Tok::Comma)?;
        let col = self.parse_expr()?;
        self.expect_tok(Tok::RParen)?;
        // A bare `Cells(r, c)` reads its default `.Value` (and inside
        // `Range(Cells(...), Cells(...))` names that cell's address).
        if *self.peek() != Tok::Dot {
            return Ok(Expr::CellRead {
                row: Box::new(row),
                col: Box::new(col),
            });
        }
        self.expect_tok(Tok::Dot)?;
        let prop = self.consume_ident()?;
        match prop.as_str() {
            "value" | "value2" => Ok(Expr::CellRead {
                row: Box::new(row),
                col: Box::new(col),
            }),
            "end" => {
                self.expect_tok(Tok::LParen)?;
                let dir_str = self.consume_ident()?;
                let dir = match dir_str.as_str() {
                    "xlup" => XlDir::Up,
                    "xldown" => XlDir::Down,
                    "xltoleft" => XlDir::Left,
                    "xltoright" => XlDir::Right,
                    other => return Err(format!("unknown xl_dir: {}", other)),
                };
                self.expect_tok(Tok::RParen)?;
                self.expect_tok(Tok::Dot)?;
                let end_prop = self.consume_ident()?;
                let prop = if end_prop == "row" {
                    XlEndProp::Row
                } else {
                    XlEndProp::Column
                };
                Ok(Expr::CellsEndProp {
                    row: Box::new(row),
                    col: Box::new(col),
                    dir,
                    prop,
                })
            }
            other => Err(format!("unexpected property after Cells(...): {}", other)),
        }
    }

    pub(super) fn parse_range_expr(&mut self) -> Result<Expr, String> {
        self.expect_ident("range")?;
        self.expect_tok(Tok::LParen)?;
        let addr = self.consume_range_addr()?.to_uppercase();
        self.expect_tok(Tok::RParen)?;
        // Without '.value': used as a Range object arg to WSF (e.g. WorksheetFunction.Sum(Range("A1:A3")))
        if *self.peek() != Tok::Dot {
            return Ok(Expr::FuncCall {
                name: "range".into(),
                args: vec![Expr::Str(addr)],
            });
        }
        self.advance(); // consume '.'
        let prop = self.consume_ident()?;
        match prop.as_str() {
            "value" | "value2" => Ok(Expr::RangeRead { addr }),
            "offset" => {
                self.expect_tok(Tok::LParen)?;
                let row_off = self.parse_expr()?;
                self.expect_tok(Tok::Comma)?;
                let col_off = self.parse_expr()?;
                self.expect_tok(Tok::RParen)?;
                self.expect_tok(Tok::Dot)?;
                self.expect_ident("value")?;
                Ok(Expr::RangeOffsetRead {
                    addr,
                    row_off: Box::new(row_off),
                    col_off: Box::new(col_off),
                })
            }
            other => Err(format!("unexpected property after Range(...): {}", other)),
        }
    }

    /// Parses the `.Cells(r,c).Value` / `.Range(addr).Value` suffix shared
    /// by `Sheets(...)`/`Worksheets(...)` and `Workbooks(...).Worksheets(...)`
    /// read expressions.
    pub(super) fn parse_sheet_property_read(&mut self, sheet: Expr) -> Result<Expr, String> {
        self.expect_tok(Tok::Dot)?;
        let prop = self.consume_ident()?;
        match prop.as_str() {
            "cells" => {
                self.expect_tok(Tok::LParen)?;
                let row = self.parse_expr()?;
                self.expect_tok(Tok::Comma)?;
                let col = self.parse_expr()?;
                self.expect_tok(Tok::RParen)?;
                if *self.peek() == Tok::Dot {
                    self.advance();
                    let value_property = self.consume_ident()?;
                    if !matches!(value_property.as_str(), "value" | "value2") {
                        return Err(format!(
                            "unexpected property after Cells(...): {}",
                            value_property
                        ));
                    }
                }
                Ok(Expr::SheetCellRead {
                    sheet: Box::new(sheet),
                    row: Box::new(row),
                    col: Box::new(col),
                })
            }
            "range" => {
                self.expect_tok(Tok::LParen)?;
                let addr = self.consume_range_addr()?.to_uppercase();
                self.expect_tok(Tok::RParen)?;
                if *self.peek() == Tok::Dot {
                    self.advance();
                    let value_property = self.consume_ident()?;
                    if !matches!(value_property.as_str(), "value" | "value2") {
                        return Err(format!(
                            "unexpected property after Range(...): {}",
                            value_property
                        ));
                    }
                }
                Ok(Expr::SheetRangeRead {
                    sheet: Box::new(sheet),
                    addr,
                })
            }
            "name" | "index" | "visible" | "codename" => Ok(Expr::FuncCall {
                name: format!("__worksheet_{}", prop),
                args: vec![sheet],
            }),
            "listobjects" if *self.peek() == Tok::Dot && self.is_ident_at(1, "count") => {
                self.pos += 2;
                Ok(Expr::FuncCall {
                    name: "__worksheet_listobjects_count".to_string(),
                    args: vec![sheet],
                })
            }
            other => Err(format!(
                "unexpected property after sheet reference: {}",
                other
            )),
        }
    }

    pub(super) fn parse_sheet_cell_read(&mut self) -> Result<Expr, String> {
        self.consume_ident()?; // "worksheets" or "sheets"
        self.expect_tok(Tok::LParen)?;
        let sheet = self.parse_sheet_key()?;
        self.expect_tok(Tok::RParen)?;
        self.parse_sheet_property_read(sheet)
    }

    /// `Workbooks(workbook).Worksheets(sheet).Cells(...)`/`.Range(...)` read
    /// form — see `parse_workbook_qualified_stmt` for the write-side twin
    /// and the same "no real multi-workbook model" caveat.
    pub(super) fn parse_workbook_qualified_read(&mut self) -> Result<Expr, String> {
        self.expect_ident("workbooks")?;
        self.expect_tok(Tok::LParen)?;
        let workbook = self.parse_sheet_key()?;
        self.expect_tok(Tok::RParen)?;
        self.expect_tok(Tok::Dot)?;
        if self.is_ident("name") {
            self.advance();
            return Ok(Expr::FuncCall {
                name: "__workbook_name".to_string(),
                args: vec![workbook],
            });
        }
        if !(self.is_ident("worksheets") || self.is_ident("sheets")) {
            return Err(format!(
                "expected Worksheets(...)/Sheets(...) after Workbooks(...), got {:?}",
                self.peek()
            ));
        }
        self.advance();
        self.expect_tok(Tok::LParen)?;
        let sheet = self.parse_sheet_key()?;
        self.expect_tok(Tok::RParen)?;
        let qualified = Expr::WorkbookQualifiedSheet {
            workbook: Box::new(workbook),
            sheet: Box::new(sheet),
        };
        self.parse_sheet_property_read(qualified)
    }

    pub(super) fn parse_application_wsf_expr(&mut self) -> Result<Expr, String> {
        self.expect_ident("application")?;
        self.expect_tok(Tok::Dot)?;
        if self.is_ident("worksheetfunction") {
            return self.parse_wsf_expr();
        }
        // `Application.Match(...)`, `Application.VLookup(...)`,
        // `Application.Evaluate(...)`: worksheet functions that return an
        // error value instead of raising one. `Application.Run(...)` calls a
        // procedure by name.
        let name = self.consume_ident()?;
        if name == "pathseparator" {
            return Ok(Expr::Str(std::path::MAIN_SEPARATOR.to_string()));
        }
        if matches!(
            name.as_str(),
            "enableevents" | "screenupdating" | "displayalerts" | "statusbar"
        ) && *self.peek() != Tok::LParen
        {
            return Ok(Expr::FuncCall {
                name: "__app_setting".to_string(),
                args: vec![Expr::Str(name)],
            });
        }
        if matches!(
            name.as_str(),
            "union" | "intersect" | "range" | "cells" | "activesheet" | "worksheets" | "sheets"
        ) || *self.peek() != Tok::LParen
        {
            return Err(format!(
                "Application.{} is not supported in an expression",
                name
            ));
        }
        self.advance();
        let args = self.parse_arg_list()?;
        self.expect_tok(Tok::RParen)?;
        Ok(Expr::FuncCall {
            name: if name == "run" {
                "__application_run".to_string()
            } else {
                format!("app_{}", name)
            },
            args,
        })
    }

    pub(super) fn parse_wsf_expr(&mut self) -> Result<Expr, String> {
        // peek: already consumed "worksheetfunction" if coming from application path;
        // or still need to consume it
        if self.is_ident("worksheetfunction") {
            self.advance();
        }
        self.expect_tok(Tok::Dot)?;
        let name = self.consume_ident()?;
        self.expect_tok(Tok::LParen)?;
        let args = self.parse_arg_list()?;
        self.expect_tok(Tok::RParen)?;
        Ok(Expr::FuncCall {
            name: format!("wsf_{}", name),
            args,
        })
    }

    pub(super) fn parse_ident_expr(&mut self) -> Result<Expr, String> {
        let name = self.consume_ident()?;
        if *self.peek() == Tok::LParen {
            self.advance();
            let args = self.parse_arg_list()?;
            self.expect_tok(Tok::RParen)?;
            // arr(i).Field — array element field read
            if *self.peek() == Tok::Dot && matches!(self.peek_at(1), Tok::Ident(_)) {
                self.advance(); // consume '.'
                let field = self.consume_ident()?.to_lowercase();
                if self.is_record_name(&name) && self.is_path_tail() {
                    let path = vec![PathStep::Index(args), PathStep::Field(field)];
                    let path = self.parse_record_path(path)?;
                    return Ok(Expr::RecordPathGet { var: name, path });
                }
                return Ok(Expr::ArrayRecordGet {
                    name,
                    indices: args,
                    field,
                });
            }
            let mut expr = Expr::FuncCall { name, args };
            while *self.peek() == Tok::LParen {
                self.advance();
                let indices = self.parse_arg_list()?;
                self.expect_tok(Tok::RParen)?;
                expr = Expr::ElementAt {
                    base: Box::new(expr),
                    indices,
                };
            }
            Ok(expr)
        } else if *self.peek() == Tok::Dot
            && self.is_ident_at(1, "item")
            && *self.peek_at(2) == Tok::LParen
            // A record may have a field called `Item`.
            && !self.is_record_name(&name)
        {
            self.advance(); // '.'
            self.advance(); // 'item'
            self.advance(); // '('
            let args = self.parse_arg_list()?;
            self.expect_tok(Tok::RParen)?;
            if args.len() == 1 {
                Ok(Expr::CollectionItem {
                    target: CollectionTarget::Variable(name),
                    index: Box::new(args.into_iter().next().unwrap()),
                })
            } else {
                Ok(Expr::ObjectMethodCall {
                    target: ObjectTarget::Variable(name),
                    method: "item".to_string(),
                    args,
                })
            }
        } else if *self.peek() == Tok::Dot
            && (self.is_ident_at(1, "range") || self.is_ident_at(1, "cells"))
            && *self.peek_at(2) == Tok::LParen
        {
            // x = <var>.Range(addr).Value / x = <var>.Cells(r,c).Value —
            // read-side twin of the statement-dispatch branch in
            // `parse_ident_stmt` (Phase 2C item 7); see its comment for the
            // full rationale.
            self.parse_sheet_property_read(Expr::ObjectVarSheet(name))
        } else if *self.peek() == Tok::Dot
            && (self.is_ident_at(1, "worksheets") || self.is_ident_at(1, "sheets"))
            && *self.peek_at(2) == Tok::LParen
        {
            // x = <var>.Worksheets(...)/.Sheets(...) — read-side twin
            // (Phase 2C item 8); same paren guard as the statement-dispatch
            // branch in `parse_ident_stmt` (a paren-less `wb.Worksheets.
            // Count` or a UDT field literally named "worksheets"/"sheets"
            // must still fall through to the generic `RecordGet` path).
            self.advance(); // '.'
            self.pending_workbook = Some(Expr::Var(name));
            let read = self.parse_sheet_cell_read();
            self.pending_workbook = None;
            read
        } else if *self.peek() == Tok::Dot
            && matches!(self.peek_at(1), Tok::Ident(_))
            && *self.peek_at(2) == Tok::LParen
        {
            self.advance(); // '.'
            let method = self.consume_ident()?;
            self.advance(); // '('
            let args = self.parse_arg_list()?;
            self.expect_tok(Tok::RParen)?;
            if self.is_record_name(&name)
                && *self.peek() == Tok::Dot
                && matches!(self.peek_at(1), Tok::Ident(_))
            {
                let path = vec![
                    PathStep::Field(method.to_lowercase()),
                    PathStep::Index(args),
                ];
                let path = self.parse_record_path(path)?;
                return Ok(Expr::RecordPathGet { var: name, path });
            }
            Ok(Expr::ObjectMethodCall {
                target: ObjectTarget::Variable(name),
                method,
                args,
            })
        } else if *self.peek() == Tok::Dot {
            // p.field  or  p.a.b.c
            self.advance(); // consume '.'
            let field = self.consume_ident()?.to_lowercase();
            let mut fields = vec![field];
            while *self.peek() == Tok::Dot && matches!(self.peek_at(1), Tok::Ident(_)) {
                self.advance(); // consume '.'
                fields.push(self.consume_ident()?.to_lowercase());
            }
            if fields.len() > 1 && self.is_record_name(&name) && *self.peek() == Tok::LParen {
                let path = fields.into_iter().map(PathStep::Field).collect();
                let path = self.parse_record_path(path)?;
                return Ok(Expr::RecordPathGet { var: name, path });
            }
            if fields.len() == 1 {
                Ok(Expr::RecordGet {
                    var: name,
                    field: fields.remove(0),
                })
            } else {
                Ok(Expr::RecordGetNested { var: name, fields })
            }
        } else {
            Ok(Expr::Var(name))
        }
    }

    /// True when more of a record path follows an `arr(i).field`.
    pub(super) fn is_path_tail(&self) -> bool {
        *self.peek() == Tok::LParen
            || (*self.peek() == Tok::Dot && matches!(self.peek_at(1), Tok::Ident(_)))
    }

    /// Reads the `.field` and `(i, j)` steps that continue `path`.
    pub(super) fn parse_record_path(
        &mut self,
        mut path: Vec<PathStep>,
    ) -> Result<Vec<PathStep>, String> {
        loop {
            if *self.peek() == Tok::LParen {
                self.advance();
                let args = self.parse_arg_list()?;
                self.expect_tok(Tok::RParen)?;
                path.push(PathStep::Index(args));
            } else if *self.peek() == Tok::Dot && matches!(self.peek_at(1), Tok::Ident(_)) {
                self.advance();
                path.push(PathStep::Field(self.consume_ident()?.to_lowercase()));
            } else {
                return Ok(path);
            }
        }
    }
}
