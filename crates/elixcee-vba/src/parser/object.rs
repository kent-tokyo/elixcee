//! Object expressions (ranges, sheets, collections).

use super::*;

impl Parser {
    /// Parses one reference-typed expression: `Range("...")`, an existing
    /// object variable, or `Union(...)`/`.Areas(n)`/`.SpecialCells(...)`
    /// applied to either of those. Returns `Ok(None)` (not `Err`) for
    /// anything it doesn't recognize — callers must still consume/skip the
    /// remainder of the statement themselves (see `parse_set`); partial
    /// speculative token consumption before bailing is harmless since every
    /// caller falls back to `skip_to_eol` on `None`.
    pub(super) fn parse_object_expr(&mut self) -> Result<Option<ObjectExpr>, String> {
        self.nested(Self::parse_object_expr_unbounded)
    }

    fn parse_object_expr_unbounded(&mut self) -> Result<Option<ObjectExpr>, String> {
        match self.peek().clone() {
            Tok::Dot if self.is_ident_at(1, "item") && *self.peek_at(2) == Tok::LParen => {
                self.advance(); // '.'
                self.advance(); // 'item'
                self.advance(); // '('
                let index = self.parse_expr()?;
                self.expect_tok(Tok::RParen)?;
                Ok(Some(ObjectExpr::CollectionItem {
                    target: CollectionTarget::CurrentWith,
                    index: Box::new(index),
                }))
            }
            Tok::Dot if matches!(self.peek_at(1), Tok::Ident(_)) => {
                self.advance();
                let member = self.consume_ident()?;
                if *self.peek() == Tok::LParen {
                    self.advance();
                    let args = self.parse_arg_list()?;
                    self.expect_tok(Tok::RParen)?;
                    let call = ObjectExpr::MethodCall {
                        target: ObjectTarget::CurrentWith,
                        method: member.clone(),
                        args,
                    };
                    // `.Range("A1").Offset(1)`, `.Cells(r, 1).End(xlUp)`
                    if NAV_MEMBERS.contains(&member.as_str()) {
                        self.parse_object_suffix(call)
                    } else {
                        Ok(Some(call))
                    }
                } else {
                    let read = ObjectExpr::Member {
                        target: ObjectTarget::CurrentWith,
                        member: member.clone(),
                    };
                    if NAV_MEMBERS.contains(&member.as_str())
                        && (member != "sort" || self.sort_is_object_at(0))
                    {
                        self.parse_object_suffix(read)
                    } else {
                        Ok(Some(read))
                    }
                }
            }
            Tok::Ident(ref s) if s == "new" => {
                self.advance();
                if self.is_ident("collection") {
                    self.advance();
                    Ok(Some(ObjectExpr::NewCollection))
                } else if self.is_ident("scripting")
                    && *self.peek_at(1) == Tok::Dot
                    && self.is_ident_at(2, "dictionary")
                {
                    self.advance();
                    self.advance();
                    self.advance();
                    Ok(Some(ObjectExpr::NewDictionary))
                } else {
                    Ok(Some(ObjectExpr::NewClass(self.consume_ident()?)))
                }
            }
            // `CreateObject("Scripting.Dictionary")` (late binding, the
            // common form in real macros) is the same pure in-memory
            // dictionary as `New Scripting.Dictionary`. Every other ProgID
            // stays unmodeled, so the run is still stopped as an external
            // effect.
            Tok::Ident(ref s)
                if s == "createobject"
                    && *self.peek_at(1) == Tok::LParen
                    && matches!(self.peek_at(2), Tok::Str(p) if p.eq_ignore_ascii_case("scripting.dictionary"))
                    && *self.peek_at(3) == Tok::RParen =>
            {
                self.pos += 4;
                Ok(Some(ObjectExpr::NewDictionary))
            }
            Tok::Ident(ref s) if s == "range" => {
                self.advance();
                self.expect_tok(Tok::LParen)?;
                let addr = self.consume_range_addr()?.to_uppercase();
                self.expect_tok(Tok::RParen)?;
                self.parse_object_suffix(ObjectExpr::RangeLit(addr))
            }
            // `Cells.Find(...)` / `Columns(1).Find(...)` / `Rows(2).Find(...)`
            // on the active sheet.
            Tok::Ident(ref s)
                if s == "cells"
                    && *self.peek_at(1) == Tok::Dot
                    && matches!(self.peek_at(2), Tok::Ident(_)) =>
            {
                self.advance();
                self.parse_object_suffix(ObjectExpr::RangeLit(WHOLE_SHEET_ADDR.to_string()))
            }
            Tok::Ident(ref s)
                if (s == "columns" || s == "rows") && *self.peek_at(1) == Tok::LParen =>
            {
                let helper = if s == "columns" {
                    "__columns_address"
                } else {
                    "__rows_address"
                };
                self.advance();
                self.advance();
                let index = self.parse_expr()?;
                self.expect_tok(Tok::RParen)?;
                let slot = self.range_addr_slots.len();
                self.range_addr_slots.push(Expr::FuncCall {
                    name: helper.to_string(),
                    args: vec![index],
                });
                self.parse_object_suffix(ObjectExpr::RangeLit(range_addr_slot(slot)))
            }
            Tok::Ident(ref s)
                if matches!(s.as_str(), "worksheets" | "sheets")
                    && *self.peek_at(1) == Tok::Dot
                    && self.is_ident_at(2, "add") =>
            {
                self.pos += 3;
                let args = if *self.peek() == Tok::LParen {
                    self.advance();
                    let args = self.parse_arg_list()?;
                    self.expect_tok(Tok::RParen)?;
                    args
                } else {
                    Vec::new()
                };
                self.parse_object_suffix(ObjectExpr::SheetsAdd(args))
            }
            Tok::Ident(ref s) if matches!(s.as_str(), "worksheets" | "sheets") => {
                let method = self.consume_ident()?;
                self.expect_tok(Tok::LParen)?;
                let sheet = self.parse_sheet_key()?;
                self.expect_tok(Tok::RParen)?;
                self.parse_object_suffix(ObjectExpr::MethodCall {
                    target: ObjectTarget::Variable("thisworkbook".to_string()),
                    method,
                    args: vec![sheet],
                })
            }
            // `Cells(r, c)` / `Rows(n)`-less `Rows` / `ActiveSheet` / the
            // `ThisWorkbook.`/`Application.` qualifiers in object position.
            Tok::Ident(ref s) if s == "cells" && *self.peek_at(1) == Tok::LParen => {
                self.advance();
                self.advance();
                let args = self.parse_arg_list()?;
                self.expect_tok(Tok::RParen)?;
                self.parse_object_suffix(ObjectExpr::Nav {
                    base: Box::new(active_sheet_object()),
                    member: "cells".to_string(),
                    args,
                })
            }
            Tok::Ident(ref s) if s == "activesheet" => {
                self.advance();
                self.parse_object_suffix(active_sheet_object())
            }
            Tok::Ident(ref s)
                if matches!(
                    s.as_str(),
                    "thisworkbook" | "activeworkbook" | "application"
                ) && *self.peek_at(1) == Tok::Dot
                    && (self.is_ident_at(2, "worksheets")
                        || self.is_ident_at(2, "sheets")
                        || self.is_ident_at(2, "activesheet")
                        || self.is_ident_at(2, "union")
                        || self.is_ident_at(2, "intersect")
                        || self.is_ident_at(2, "range")
                        || self.is_ident_at(2, "cells")) =>
            {
                let qualifier = self.consume_ident()?;
                self.advance();
                if self.is_ident("worksheets") || self.is_ident("sheets") {
                    self.pending_workbook = Some(Expr::Var(qualifier));
                }
                let object = self.parse_object_expr();
                self.pending_workbook = None;
                object
            }
            Tok::Ident(ref s) if s == "workbooks" && *self.peek_at(1) == Tok::LParen => {
                self.advance();
                self.advance();
                let item = self.parse_expr()?;
                self.expect_tok(Tok::RParen)?;
                self.parse_object_suffix(ObjectExpr::WorkbooksItem(Box::new(item)))
            }
            Tok::Ident(ref s)
                if s == "workbooks"
                    && *self.peek_at(1) == Tok::Dot
                    && self.is_ident_at(2, "open") =>
            {
                self.pos += 3;
                let args = if *self.peek() == Tok::LParen {
                    self.advance();
                    let args = self.parse_arg_list()?;
                    self.expect_tok(Tok::RParen)?;
                    args
                } else {
                    Vec::new()
                };
                self.parse_object_suffix(ObjectExpr::WorkbooksOpen(args))
            }
            Tok::Ident(ref s) if s == "intersect" => {
                self.advance();
                self.expect_tok(Tok::LParen)?;
                let mut parts = vec![];
                loop {
                    match self.parse_object_expr()? {
                        Some(p) => parts.push(p),
                        None => return Ok(None),
                    }
                    if *self.peek() == Tok::Comma {
                        self.advance();
                    } else {
                        break;
                    }
                }
                self.expect_tok(Tok::RParen)?;
                self.parse_object_suffix(ObjectExpr::Intersect(parts))
            }
            Tok::Ident(ref s) if s == "union" => {
                self.advance();
                self.expect_tok(Tok::LParen)?;
                let mut parts = vec![];
                loop {
                    match self.parse_object_expr()? {
                        Some(p) => parts.push(p),
                        None => return Ok(None),
                    }
                    if *self.peek() == Tok::Comma {
                        self.advance();
                    } else {
                        break;
                    }
                }
                self.expect_tok(Tok::RParen)?;
                self.parse_object_suffix(ObjectExpr::Union(parts))
            }
            Tok::Ident(ref name)
                if matches!(name.as_str(), "createobject" | "getobject")
                    && *self.peek_at(1) == Tok::LParen =>
            {
                // These two built-ins cross elixcee's external-object
                // boundary.  Their call syntax is indistinguishable from a
                // Collection's default `Item` member at this stage, so keep
                // them on the established Unsupported/security path instead
                // of treating them as `collection(index)`.
                Ok(None)
            }
            Tok::Ident(name) => {
                // A bare identifier in object position: an existing object
                // variable (`Set b = a`, `Set b = a.Areas(1)`). A directly
                // following argument list is Collection's default `Item`
                // member (`Set b = items(1)`); known external object
                // factories are excluded above and stay Unsupported.
                self.advance();
                if *self.peek() == Tok::LParen {
                    self.advance();
                    let indices = self.parse_arg_list()?;
                    self.expect_tok(Tok::RParen)?;
                    if indices.len() == 1 {
                        Ok(Some(ObjectExpr::CollectionItem {
                            target: CollectionTarget::Variable(name),
                            index: Box::new(indices.into_iter().next().unwrap()),
                        }))
                    } else {
                        Ok(Some(ObjectExpr::ObjectArrayItem { name, indices }))
                    }
                } else if *self.peek() == Tok::Dot
                    && self.is_ident_at(1, "item")
                    && *self.peek_at(2) == Tok::LParen
                {
                    self.advance(); // '.'
                    self.advance(); // 'item'
                    self.advance(); // '('
                    let args = self.parse_arg_list()?;
                    self.expect_tok(Tok::RParen)?;
                    if args.len() == 1 {
                        Ok(Some(ObjectExpr::CollectionItem {
                            target: CollectionTarget::Variable(name),
                            index: Box::new(args.into_iter().next().unwrap()),
                        }))
                    } else {
                        Ok(Some(ObjectExpr::MethodCall {
                            target: ObjectTarget::Variable(name),
                            method: "item".to_string(),
                            args,
                        }))
                    }
                } else if *self.peek() == Tok::Dot
                    && ["areas", "specialcells", "find", "findnext", "findprevious"]
                        .iter()
                        .any(|member| self.is_ident_at(1, member))
                {
                    self.parse_object_suffix(ObjectExpr::Var(name))
                } else if *self.peek() == Tok::Dot
                    && TABLE_NAV_MEMBERS
                        .iter()
                        .any(|member| self.is_ident_at(1, member))
                {
                    // `lo.ListRows.Add`, `ws.ListObjects("T").DataBodyRange`.
                    self.parse_object_suffix(ObjectExpr::Var(name))
                } else if *self.peek() == Tok::Dot && matches!(self.peek_at(1), Tok::Ident(_)) {
                    self.advance();
                    let member = self.consume_ident()?;
                    let object = if *self.peek() == Tok::LParen {
                        self.advance();
                        let args = self.parse_arg_list()?;
                        self.expect_tok(Tok::RParen)?;
                        ObjectExpr::MethodCall {
                            target: ObjectTarget::Variable(name),
                            method: member,
                            args,
                        }
                    } else if member == "cells" {
                        // `ws.Cells` as a whole: every cell of the sheet.
                        ObjectExpr::MethodCall {
                            target: ObjectTarget::Variable(name),
                            method: "range".to_string(),
                            args: vec![Expr::Str(WHOLE_SHEET_ADDR.to_string())],
                        }
                    } else {
                        ObjectExpr::Member {
                            target: ObjectTarget::Variable(name),
                            member,
                        }
                    };
                    // `ws.Range("A:A").Find(...)`, `ws.Cells.Find(...)`.
                    self.parse_object_suffix(object)
                } else {
                    self.parse_object_suffix(ObjectExpr::Var(name))
                }
            }
            _ => Ok(None),
        }
    }

    /// Chains zero or more `.Areas(n)` / `.SpecialCells(Type[, Value])`
    /// suffixes onto `base`. Any other `.property` (notably `.Value`, which
    /// belongs to a different grammar entirely — see `Stmt::RecordSet`'s
    /// object-variable special case in the VM) is left unconsumed: this
    /// function only ever advances past a `.` it's about to fully parse.
    /// Whether a `.Sort` whose next token is at `offset` is the Sort
    /// *object* (`ws.Sort.SortFields...`, `With ws.Sort`) rather than the
    /// `Range.Sort Key1:=...` method: it is followed by a `.` or ends the
    /// statement.
    pub(super) fn sort_is_object_at(&self, offset: usize) -> bool {
        matches!(
            self.peek_at(offset),
            Tok::Dot | Tok::Newline | Tok::Eof | Tok::Colon
        )
    }

    pub(super) fn parse_object_suffix(
        &mut self,
        base: ObjectExpr,
    ) -> Result<Option<ObjectExpr>, String> {
        let mut cur = base;
        loop {
            if *self.peek() != Tok::Dot {
                break;
            }
            self.count_operator()?;
            if self.is_ident_at(1, "find") && *self.peek_at(2) == Tok::LParen {
                self.advance(); // '.'
                self.advance(); // 'find'
                cur = self.parse_find_args(cur)?;
                continue;
            }
            if (self.is_ident_at(1, "findnext") || self.is_ident_at(1, "findprevious"))
                && *self.peek_at(2) == Tok::LParen
            {
                self.advance(); // '.'
                let previous = self.consume_ident()? == "findprevious";
                self.advance(); // '('
                if self.is_ident("after") && *self.peek_at(1) == Tok::ColonEq {
                    self.advance();
                    self.advance();
                }
                let after = if *self.peek() == Tok::RParen {
                    None
                } else {
                    Some(Box::new(self.parse_find_after()?))
                };
                self.expect_tok(Tok::RParen)?;
                cur = ObjectExpr::FindNext {
                    base: Box::new(cur),
                    after,
                    previous,
                };
                continue;
            }
            if let Tok::Ident(member) = self.peek_at(1).clone()
                && (member != "sort" || self.sort_is_object_at(2))
                && (NAV_MEMBERS.contains(&member.as_str())
                    || (matches!(member.as_str(), "worksheets" | "sheets")
                        && *self.peek_at(2) == Tok::LParen
                        && matches!(
                            cur,
                            ObjectExpr::WorkbooksItem(_) | ObjectExpr::WorkbooksOpen(_)
                        )))
            {
                self.advance(); // '.'
                self.advance(); // member
                let args = if *self.peek() == Tok::LParen {
                    self.advance();
                    let args = self.parse_arg_list()?;
                    self.expect_tok(Tok::RParen)?;
                    args
                } else {
                    Vec::new()
                };
                cur = ObjectExpr::Nav {
                    base: Box::new(cur),
                    member,
                    args,
                };
                continue;
            }
            // `lo.ListRows.Add` / `ws.ListObjects.Add(...)` / `.ListRows.Item(i)`
            // used as an object: followed by `(`, `.` or the end of the
            // statement (a bare-argument `.Add a, b` stays a method call).
            if let ObjectExpr::Nav { member: list, .. } = &cur
                && matches!(
                    list.as_str(),
                    "listrows" | "listobjects" | "listcolumns" | "formatconditions" | "sortfields"
                )
                && (self.is_ident_at(1, "add")
                    || self.is_ident_at(1, "item")
                    || (list == "sortfields" && self.is_ident_at(1, "add2"))
                    || (list == "formatconditions"
                        && [
                            "adduniquevalues",
                            "addtop10",
                            "addaboveaverage",
                            "adddatabar",
                            "addcolorscale",
                        ]
                        .iter()
                        .any(|m| self.is_ident_at(1, m))))
                && matches!(
                    self.peek_at(2),
                    Tok::LParen | Tok::Dot | Tok::Newline | Tok::Eof | Tok::Colon
                )
            {
                self.advance(); // '.'
                let member = self.consume_ident()?;
                let args = if *self.peek() == Tok::LParen {
                    self.advance();
                    let args = self.parse_arg_list()?;
                    self.expect_tok(Tok::RParen)?;
                    args
                } else {
                    Vec::new()
                };
                cur = ObjectExpr::Nav {
                    base: Box::new(cur),
                    member,
                    args,
                };
                continue;
            }
            let is_areas = self.is_ident_at(1, "areas") && *self.peek_at(2) == Tok::LParen;
            let is_special = self.is_ident_at(1, "specialcells");
            if !is_areas && !is_special {
                break;
            }
            self.advance(); // '.'
            self.advance(); // 'areas' | 'specialcells'
            if is_areas {
                self.expect_tok(Tok::LParen)?;
                let index = self.parse_expr()?;
                self.expect_tok(Tok::RParen)?;
                cur = ObjectExpr::Area(Box::new(cur), Box::new(index));
            } else {
                self.expect_tok(Tok::LParen)?;
                if self.is_ident("type") && *self.peek_at(1) == Tok::ColonEq {
                    self.advance();
                    self.advance();
                }
                let cell_type = self.parse_expr()?;
                let value = if *self.peek() == Tok::Comma {
                    self.advance();
                    if self.is_ident("value") && *self.peek_at(1) == Tok::ColonEq {
                        self.advance();
                        self.advance();
                    }
                    Some(Box::new(self.parse_expr()?))
                } else {
                    None
                };
                self.expect_tok(Tok::RParen)?;
                cur = ObjectExpr::SpecialCells {
                    base: Box::new(cur),
                    cell_type: Box::new(cell_type),
                    value,
                };
            }
        }
        Ok(Some(cur))
    }

    /// The argument list of `.Find(...)`, with `.Find` already consumed.
    pub(super) fn parse_find_args(&mut self, base: ObjectExpr) -> Result<ObjectExpr, String> {
        const POSITIONS: [&str; 7] = [
            "what",
            "after",
            "lookin",
            "lookat",
            "searchorder",
            "searchdirection",
            "matchcase",
        ];
        self.expect_tok(Tok::LParen)?;
        let mut what = None;
        let mut after = None;
        let mut options = FindOptions::default();
        let mut position = 0;
        while *self.peek() != Tok::RParen {
            let name = if matches!(self.peek(), Tok::Ident(_)) && *self.peek_at(1) == Tok::ColonEq {
                let name = self.consume_ident()?;
                self.advance(); // ':='
                name
            } else {
                POSITIONS.get(position).copied().unwrap_or("").to_string()
            };
            position += 1;
            if *self.peek() == Tok::Comma {
                // An empty positional argument: `.Find("x", , xlValues)`.
                self.advance();
                continue;
            }
            match name.as_str() {
                "after" => after = Some(Box::new(self.parse_find_after()?)),
                other => {
                    let value = Box::new(self.parse_expr()?);
                    match other {
                        "what" => what = Some(value),
                        "lookin" => options.look_in = Some(value),
                        "lookat" => options.look_at = Some(value),
                        "searchorder" => options.search_order = Some(value),
                        "searchdirection" => options.search_direction = Some(value),
                        "matchcase" => options.match_case = Some(value),
                        // MatchByte:=, SearchFormat:= have no effect here.
                        _ => {}
                    }
                }
            }
            if *self.peek() == Tok::Comma {
                self.advance();
            } else {
                break;
            }
        }
        self.expect_tok(Tok::RParen)?;
        let what = what.ok_or_else(|| "Find requires a What argument".to_string())?;
        Ok(ObjectExpr::Find {
            base: Box::new(base),
            what,
            after,
            options,
        })
    }

    /// The `After` cell of `Find`/`FindNext`: a Range object expression.
    pub(super) fn parse_find_after(&mut self) -> Result<ObjectExpr, String> {
        if self.is_ident("cells") && *self.peek_at(1) == Tok::LParen {
            self.advance();
            self.advance();
            let row = self.parse_expr()?;
            self.expect_tok(Tok::Comma)?;
            let col = self.parse_expr()?;
            self.expect_tok(Tok::RParen)?;
            let index = self.range_addr_slots.len();
            self.range_addr_slots.push(range_addr_part(Expr::CellRead {
                row: Box::new(row),
                col: Box::new(col),
            }));
            return Ok(ObjectExpr::RangeLit(range_addr_slot(index)));
        }
        self.parse_object_expr()?
            .ok_or_else(|| "Find: After must be a Range".to_string())
    }
}
