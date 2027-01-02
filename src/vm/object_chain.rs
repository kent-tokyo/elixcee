//! Chained Range/Worksheet members: `Range("A1").Offset(1, 0).Address`,
//! `ws.Cells(ws.Rows.Count, 1).End(xlUp).Row`, `Set r = r.Resize(2, 3)`,
//! `ws.Range("A1:B2").ClearContents`, `Intersect(a, b)`.
//!
//! Navigation members (`NAV_MEMBERS`) turn one object into another; the last
//! member of a read is a scalar property. Statements on a chained Range
//! either run here (Value/Formula writes, Copy, ClearContents, ...) or are
//! handed to the literal-address statement of the same name, run against
//! the Range's own sheet.

use super::*;

/// Excel's last row and column.
pub(super) const MAX_ROW: u32 = 1_048_576;
pub(super) const MAX_COL: u32 = 16_384;

/// Name of the temporary local variables used to hand evaluated values to a
/// re-parsed literal-address statement (see `exec_on_range_literal`).
const TEMP_PREFIX: &str = "__elixcee_chain_";

impl Vm {
    /// One navigation step from `object`.
    pub(super) fn object_nav(
        &mut self,
        object: ObjectRef,
        member: &str,
        args: &[Expr],
    ) -> Result<ObjectRef, String> {
        if let Some(id) = host_id(&object) {
            return self.host_nav(id, member, args);
        }
        match object {
            ObjectRef::Range(range) => self.range_nav(range, member, args),
            ObjectRef::Worksheet(key) => self.worksheet_nav(key, member, args),
            ObjectRef::Workbook | ObjectRef::HostWorkbook(_)
                if matches!(member, "worksheets" | "sheets") && args.len() == 1 =>
            {
                self.workbook_sheet(&object, &args[0])
            }
            ObjectRef::Table(table) => self.table_nav(table, member, args),
            ObjectRef::Rule(rule) => self.rule_nav(rule, member, args),
            ObjectRef::AutoFilter(filter) => self.autofilter_nav(filter, member, args),
            ObjectRef::Sort(sort) => self.sort_nav(sort, member, args),
            ObjectRef::Nothing => Err(OBJECT_NOT_SET.to_string()),
            _ => Err(format!(
                "Object member '{}' requires a Range or Worksheet",
                member
            )),
        }
    }

    fn range_nav(
        &mut self,
        range: RangeRef,
        member: &str,
        args: &[Expr],
    ) -> Result<ObjectRef, String> {
        let first = *range
            .areas
            .first()
            .ok_or_else(|| "Range has no areas".to_string())?;
        if matches!(member, "validation" | "formatconditions" | "borders") {
            return self.range_rule_nav(range, member, args);
        }
        let sheet = range.sheet.clone();
        let single = |rect: Rect| Ok(ObjectRef::Range(RangeRef::single(sheet.clone(), rect)));
        match member {
            "offset" => {
                let values =
                    self.chain_args(args, &["rowoffset", "columnoffset"], "Range.Offset")?;
                let dr = optional_i64(&values[0])?;
                let dc = optional_i64(&values[1])?;
                let areas = range
                    .areas
                    .iter()
                    .map(|area| shift_rect(*area, dr, dc))
                    .collect::<Result<Vec<_>, _>>()?;
                Ok(ObjectRef::Range(RangeRef { sheet, areas }))
            }
            "resize" => {
                let values = self.chain_args(args, &["rowsize", "columnsize"], "Range.Resize")?;
                let rows = match &values[0] {
                    Some(v) => positive_size(v, "Range.Resize row size")?,
                    None => first.rows(),
                };
                let cols = match &values[1] {
                    Some(v) => positive_size(v, "Range.Resize column size")?,
                    None => first.cols(),
                };
                let end_row = first
                    .start_row
                    .checked_add(rows - 1)
                    .filter(|r| *r <= MAX_ROW);
                let end_col = first
                    .start_col
                    .checked_add(cols - 1)
                    .filter(|c| *c <= MAX_COL);
                match (end_row, end_col) {
                    (Some(end_row), Some(end_col)) => single(Rect {
                        end_row,
                        end_col,
                        ..first
                    }),
                    _ => Err("Range.Resize: the result is outside the worksheet".to_string()),
                }
            }
            "end" => {
                let values = self.chain_args(args, &["direction"], "Range.End")?;
                let direction = values[0]
                    .as_ref()
                    .ok_or_else(|| "Range.End requires a direction".to_string())?;
                let direction = to_f64(direction)? as i64;
                let (row, col) =
                    self.range_end(&sheet, first.start_row, first.start_col, direction)?;
                single(Rect {
                    start_row: row,
                    start_col: col,
                    end_row: row,
                    end_col: col,
                })
            }
            "currentregion" => {
                no_args(args, "Range.CurrentRegion")?;
                let rect = self.current_region(&sheet, first);
                single(rect)
            }
            "entirerow" => {
                no_args(args, "Range.EntireRow")?;
                let areas = range
                    .areas
                    .iter()
                    .map(|area| Rect {
                        start_col: 1,
                        end_col: MAX_COL,
                        ..*area
                    })
                    .collect();
                Ok(ObjectRef::Range(RangeRef { sheet, areas }))
            }
            "entirecolumn" => {
                no_args(args, "Range.EntireColumn")?;
                let areas = range
                    .areas
                    .iter()
                    .map(|area| Rect {
                        start_row: 1,
                        end_row: MAX_ROW,
                        ..*area
                    })
                    .collect();
                Ok(ObjectRef::Range(RangeRef { sheet, areas }))
            }
            "cells" | "item" if args.is_empty() => Ok(ObjectRef::Range(range)),
            "cells" | "item" => self.range_default_item(&range, args).map(ObjectRef::Range),
            "range" => {
                let addr = self.range_args_addr(args, "Range.Range")?;
                self.relative_address_ref(&range, &addr)
                    .map(ObjectRef::Range)
            }
            "rows" | "columns" if args.is_empty() => Ok(ObjectRef::Range(range)),
            "rows" | "columns" => {
                let values = self.chain_args(args, &["index"], "Range.Rows")?;
                let index = values[0]
                    .clone()
                    .ok_or_else(|| format!("Range.{} requires an index", member))?;
                let index = to_cell_index(index, "Range.Rows index")?;
                if member == "rows" {
                    let row = first.start_row + index - 1;
                    if index > first.rows() || row > MAX_ROW {
                        return Err("Range.Rows index is out of bounds".to_string());
                    }
                    single(Rect {
                        start_row: row,
                        end_row: row,
                        ..first
                    })
                } else {
                    let col = first.start_col + index - 1;
                    if index > first.cols() || col > MAX_COL {
                        return Err("Range.Columns index is out of bounds".to_string());
                    }
                    single(Rect {
                        start_col: col,
                        end_col: col,
                        ..first
                    })
                }
            }
            "worksheet" | "parent" => Ok(ObjectRef::Worksheet(sheet)),
            "mergearea" => {
                no_args(args, "Range.MergeArea")?;
                self.range_merge_area(&range).map(ObjectRef::Range)
            }
            "usedrange" => self.worksheet_nav(sheet, member, args),
            other => Err(format!("Range member '{}' is not implemented", other)),
        }
    }

    pub(super) fn worksheet_nav(
        &mut self,
        key: String,
        member: &str,
        args: &[Expr],
    ) -> Result<ObjectRef, String> {
        let whole = |key: String| {
            ObjectRef::Range(RangeRef::single(
                key,
                Rect {
                    start_row: 1,
                    start_col: 1,
                    end_row: MAX_ROW,
                    end_col: MAX_COL,
                },
            ))
        };
        match member {
            "range" => {
                let addr = self.range_args_addr(args, "Worksheet.Range")?;
                let areas = parse_multi_area_addr(&addr)
                    .or_else(|| whole_line_areas(&addr))
                    .or_else(|| self.structured_ref_rect(&key, &addr).map(|rect| vec![rect]))
                    .ok_or_else(|| format!("Worksheet.Range: invalid address '{}'", addr))?;
                Ok(ObjectRef::Range(RangeRef { sheet: key, areas }))
            }
            "listobjects" => self.worksheet_list_objects(key, args),
            "autofilter" if args.is_empty() => Ok(self.autofilter_object(&key, None)),
            "sort" => {
                no_args(args, "Worksheet.Sort")?;
                Ok(Vm::sort_object(key, None))
            }
            "pagesetup" => {
                no_args(args, "Worksheet.PageSetup")?;
                Ok(ObjectRef::Rule(RuleRef::PageSetup(key)))
            }
            "hyperlinks" => {
                no_args(args, "Worksheet.Hyperlinks")?;
                Ok(ObjectRef::Rule(RuleRef::Hyperlinks(key)))
            }
            "tab" => {
                no_args(args, "Worksheet.Tab")?;
                Ok(ObjectRef::Rule(RuleRef::Tab(key)))
            }
            "names" => {
                no_args(args, "Worksheet.Names")?;
                Ok(ObjectRef::Rule(RuleRef::Names(Some(key))))
            }
            "cells" if args.is_empty() => Ok(whole(key)),
            "cells" => match args {
                [row, col] => {
                    let row = to_cell_index(self.eval_expr(row)?, "row")?;
                    let col = self.eval_expr(col)?;
                    let col = column_index(col)?;
                    Ok(ObjectRef::Range(RangeRef::single(
                        key,
                        Rect {
                            start_row: row,
                            start_col: col,
                            end_row: row,
                            end_col: col,
                        },
                    )))
                }
                _ => {
                    let whole = whole(key);
                    let ObjectRef::Range(range) = whole else {
                        unreachable!()
                    };
                    self.range_default_item(&range, args).map(ObjectRef::Range)
                }
            },
            "rows" | "columns" if args.is_empty() => Ok(whole(key)),
            "rows" | "columns" => {
                let values = self.chain_args(args, &["index"], "Worksheet.Rows")?;
                let index = values[0]
                    .clone()
                    .ok_or_else(|| format!("Worksheet.{} requires an index", member))?;
                let spec = match (&index, member) {
                    (Variant::Str(text), _) => text.clone(),
                    (_, "rows") => (to_cell_index(index, "Rows index")?.to_string()).into(),
                    (_, _) => column_letters(column_index(index)?).into(),
                };
                let spec = if spec.contains(':') {
                    spec
                } else {
                    format!("{spec}:{spec}").into()
                };
                let areas = whole_line_areas(&spec)
                    .ok_or_else(|| format!("Worksheet.{}: invalid index '{}'", member, spec))?;
                Ok(ObjectRef::Range(RangeRef { sheet: key, areas }))
            }
            "usedrange" => {
                no_args(args, "Worksheet.UsedRange")?;
                let ((start_row, start_col), (end_row, end_col)) =
                    self.sheet_used_range(&key).unwrap_or(((1, 1), (1, 1)));
                Ok(ObjectRef::Range(RangeRef::single(
                    key,
                    Rect {
                        start_row,
                        start_col,
                        end_row,
                        end_col,
                    },
                )))
            }
            other => Err(format!("Worksheet member '{}' is not implemented", other)),
        }
    }

    /// `Range.End(direction)` from (`row`, `col`) on `sheet`, as Excel
    /// moves with Ctrl+arrow: to the edge of the current block when the
    /// start cell and its neighbour are filled, otherwise to the next
    /// filled cell (or the sheet edge).
    pub(super) fn range_end(
        &mut self,
        sheet: &str,
        row: u32,
        col: u32,
        direction: i64,
    ) -> Result<(u32, u32), String> {
        // xlUp -4162, xlDown -4121, xlToLeft -4159, xlToRight -4161.
        let (vertical, forward) = match direction {
            -4162 => (true, false),
            -4121 => (true, true),
            -4159 => (false, false),
            -4161 => (false, true),
            other => return Err(format!("Range.End: unknown direction {}", other)),
        };
        // End steps over hidden and filtered-out rows.
        let hidden = if vertical {
            self.hidden_rows_on_sheet(sheet)
        } else {
            Vec::new()
        };
        let to_visible = |r: u32| r - hidden.partition_point(|h| *h < r) as u32;
        let from_visible = |v: u32| {
            let mut r = v;
            for h in &hidden {
                if *h > r {
                    break;
                }
                r += 1;
            }
            r
        };
        let filled: BTreeSet<u32> = self
            .0
            .xl
            .sheets
            .get(sheet)
            .map(|cells| {
                cells
                    .iter()
                    .filter(|(_, cell)| {
                        !matches!(cell.value, Variant::Empty) || cell.formula.is_some()
                    })
                    .filter_map(|((r, c), _)| match vertical {
                        true if *c == col => Some(*r),
                        false if *r == row => Some(*c),
                        _ => None,
                    })
                    .filter(|i| hidden.binary_search(i).is_err())
                    .map(to_visible)
                    .collect()
            })
            .unwrap_or_default();
        let start = if vertical { to_visible(row) } else { col };
        let limit = if vertical {
            MAX_ROW - hidden.len() as u32
        } else {
            MAX_COL
        };
        let stop = if forward {
            if start >= limit {
                limit
            } else if filled.contains(&start) && filled.contains(&(start + 1)) {
                let mut cur = start + 1;
                while cur < limit && filled.contains(&(cur + 1)) {
                    cur += 1;
                }
                cur
            } else {
                filled.range(start + 1..).next().copied().unwrap_or(limit)
            }
        } else if start <= 1 {
            1
        } else if filled.contains(&start) && filled.contains(&(start - 1)) {
            let mut cur = start - 1;
            while cur > 1 && filled.contains(&(cur - 1)) {
                cur -= 1;
            }
            cur
        } else {
            filled.range(..start).next_back().copied().unwrap_or(1)
        };
        Ok(if vertical {
            (from_visible(stop), col)
        } else {
            (row, stop)
        })
    }

    /// `Range.CurrentRegion`: grows `start` while any cell touching its
    /// border (diagonals included) is filled.
    pub(super) fn current_region(&self, sheet: &str, start: Rect) -> Rect {
        let Some(cells) = self.0.xl.sheets.get(sheet) else {
            return start;
        };
        let filled = |row: u32, col: u32| {
            cells
                .get(&(row, col))
                .is_some_and(|cell| !matches!(cell.value, Variant::Empty) || cell.formula.is_some())
        };
        // Whether a row (column) has a filled cell between two columns (rows).
        let row_hit = |row: u32, left: u32, right: u32| {
            let (_, row_cells) = cells.row_span(row, left, right);
            row_cells
                .iter()
                .any(|cell| !matches!(cell.value, Variant::Empty) || cell.formula.is_some())
        };
        let col_hit = |col: u32, top: u32, bottom: u32| (top..=bottom).any(|r| filled(r, col));
        // The region is the smallest rectangle around `start` whose border is
        // empty, so each side can be pushed out as far as it goes before the
        // others, instead of one ring at a time.
        let mut rect = start;
        loop {
            let before = rect;
            let (left, right) = (
                rect.start_col.saturating_sub(1).max(1),
                (rect.end_col + 1).min(MAX_COL),
            );
            while rect.end_row < MAX_ROW && row_hit(rect.end_row + 1, left, right) {
                rect.end_row += 1;
            }
            while rect.start_row > 1 && row_hit(rect.start_row - 1, left, right) {
                rect.start_row -= 1;
            }
            let (top, bottom) = (
                rect.start_row.saturating_sub(1).max(1),
                (rect.end_row + 1).min(MAX_ROW),
            );
            while rect.end_col < MAX_COL && col_hit(rect.end_col + 1, top, bottom) {
                rect.end_col += 1;
            }
            while rect.start_col > 1 && col_hit(rect.start_col - 1, top, bottom) {
                rect.start_col -= 1;
            }
            if rect == before {
                break;
            }
        }
        if rect == start && start.rows() == 1 && start.cols() == 1 {
            return start;
        }
        rect
    }

    /// `Intersect(a, b, ...)`: the cells common to every argument, or
    /// `Nothing`. Only the first area of each argument is used.
    pub(super) fn intersect_objects(&mut self, parts: &[ObjectExpr]) -> Result<ObjectRef, String> {
        let mut result: Option<RangeRef> = None;
        for part in parts {
            let object = self.eval_object_expr(part)?;
            let ObjectRef::Range(range) = object else {
                return Err("Intersect expects Range arguments".to_string());
            };
            result = Some(match result {
                None => range,
                Some(current) => {
                    if current.sheet != range.sheet {
                        return Err("Intersect: ranges are on different worksheets".to_string());
                    }
                    let mut areas = Vec::new();
                    for a in &current.areas {
                        for b in &range.areas {
                            let rect = Rect {
                                start_row: a.start_row.max(b.start_row),
                                start_col: a.start_col.max(b.start_col),
                                end_row: a.end_row.min(b.end_row),
                                end_col: a.end_col.min(b.end_col),
                            };
                            if rect.start_row <= rect.end_row && rect.start_col <= rect.end_col {
                                areas.push(rect);
                            }
                        }
                    }
                    if areas.is_empty() {
                        return Ok(ObjectRef::Nothing);
                    }
                    RangeRef {
                        sheet: current.sheet,
                        areas,
                    }
                }
            });
        }
        result
            .map(ObjectRef::Range)
            .ok_or_else(|| "Intersect requires at least two ranges".to_string())
    }

    /// `Worksheets.Add([Before], [After])`: a new sheet before/after the
    /// given one (at the end when neither is given), which becomes the
    /// active sheet, as in Excel.
    pub(super) fn sheets_add(&mut self, args: &[Expr]) -> Result<ObjectRef, String> {
        let active = self.0.active_sheet.clone();
        self.reject_host_structure_edit(&active, "adding a sheet")?;
        let mut before = None;
        let mut after = None;
        let mut position = 0;
        for arg in args {
            let (slot, value) = match arg {
                Expr::NamedArg { name, value } => (name.as_str(), value.as_ref()),
                Expr::OmittedArg => {
                    position += 1;
                    continue;
                }
                other => {
                    position += 1;
                    match position {
                        1 => ("before", other),
                        2 => ("after", other),
                        _ => ("count", other),
                    }
                }
            };
            match slot {
                "before" | "after" => {
                    let ObjectRef::Worksheet(key) = self.expr_to_object(value)? else {
                        return Err(format!("Worksheets.Add: {} must be a Worksheet", slot));
                    };
                    let index = self
                        .0
                        .xl
                        .sheet_order
                        .iter()
                        .position(|candidate| *candidate == key)
                        .ok_or_else(|| format!("Worksheets.Add: no sheet '{}'", key))?;
                    if slot == "before" {
                        before = Some(index);
                    } else {
                        after = Some(index + 1);
                    }
                }
                "count" => {
                    if to_f64(&self.eval_expr(value)?)? != 1.0 {
                        return Err("Worksheets.Add: only Count:=1 is supported".to_string());
                    }
                }
                "type" => {}
                other => return Err(format!("Worksheets.Add: unknown argument '{}'", other)),
            }
        }
        let mut n = self.0.xl.sheets.len() + 1;
        let mut name = format!("sheet{n}");
        while self.0.xl.sheets.contains_key(&name) {
            n += 1;
            name = format!("sheet{n}");
        }
        // Excel names the new tab `SheetN`; the key stays lowercase.
        self.ensure_sheet_at(&format!("Sheet{n}"), before.or(after));
        self.assign_new_sheet_code_name(&name);
        self.0.active_sheet = name.clone();
        Ok(ObjectRef::Worksheet(name))
    }

    /// Reads `member` of an object expression (see `Expr::ObjectRead`).
    pub(super) fn eval_object_read(
        &mut self,
        object: &ObjectExpr,
        member: &str,
        args: &[Expr],
    ) -> Result<Variant, String> {
        // `.Rows.Count` / `.Columns.Count` count lines, not cells.
        if member == "count"
            && let ObjectExpr::Nav {
                base,
                member: lines,
                args: line_args,
            } = object
            && line_args.is_empty()
            && matches!(lines.as_str(), "rows" | "columns")
        {
            let base = self.eval_object_expr(base)?;
            return match base {
                ObjectRef::Range(range) => {
                    let first = range
                        .areas
                        .first()
                        .ok_or_else(|| "Range has no areas".to_string())?;
                    Ok(Variant::Integer(if lines == "rows" {
                        first.rows()
                    } else {
                        first.cols()
                    } as i64))
                }
                ObjectRef::Worksheet(_) => {
                    Ok(Variant::Integer(
                        if lines == "rows" { MAX_ROW } else { MAX_COL } as i64,
                    ))
                }
                _ => Err(format!("{}.Count requires a Range or Worksheet", lines)),
            };
        }
        let object = self.eval_object_expr(object)?;
        self.object_member_value(object, member, args)
    }

    /// A scalar property of `object`. An empty `member` is the default
    /// value. A navigation member returns the default value of its result.
    pub(super) fn object_member_value(
        &mut self,
        object: ObjectRef,
        member: &str,
        args: &[Expr],
    ) -> Result<Variant, String> {
        if let Some(id) = host_id(&object) {
            return self.host_value(id, member, args);
        }
        match object {
            ObjectRef::Range(range) => self.range_property(range, member, args),
            ObjectRef::Worksheet(key) => match member {
                "name" | "index" | "visible" | "codename" => {
                    self.eval_worksheet_property(&Vm::sheet_key_expr(&key), member)
                }
                "autofiltermode" => Ok(Variant::Boolean(self.0.xl.autofilters.contains_key(&key))),
                "filtermode" => Ok(Variant::Boolean(self.worksheet_filter_mode(&key))),
                _ if NAV_MEMBERS.contains(&member) => {
                    let next = self.worksheet_nav(key, member, args)?;
                    self.object_member_value(next, "", &[])
                }
                _ => Err(format!(
                    "Worksheet property '{}' is not implemented",
                    member
                )),
            },
            ObjectRef::AutoFilter(filter) => self.autofilter_member_value(filter, member),
            ObjectRef::Rule(rule) => {
                if member.starts_with("add") || member == "item" {
                    let next = self.rule_nav(rule, member, args)?;
                    return self.object_member_value(next, "", &[]);
                }
                if member.is_empty() {
                    return Err(format!("{} has no default value", rule_type_name(&rule)));
                }
                self.rule_member_value(rule, member)
            }
            ObjectRef::Table(table) => {
                if NAV_MEMBERS.contains(&member) || matches!(member, "add" | "item") {
                    let next = self.table_nav(table, member, args)?;
                    return self.object_member_value(next, "", &[]);
                }
                if member.is_empty() {
                    // A table object's default value: its range's.
                    return Err(format!(
                        "{} has no default value; read .Range.Value",
                        table_type_name(&table)
                    ));
                }
                self.table_member_value(table, member)
            }
            ObjectRef::Sort(sort) => {
                if NAV_MEMBERS.contains(&member) || matches!(member, "add" | "add2" | "item") {
                    let next = self.sort_nav(sort, member, args)?;
                    return self.object_member_value(next, "", &[]);
                }
                if member.is_empty() {
                    return Err(format!("{} has no default value", sort_type_name(&sort)));
                }
                self.sort_member_value(sort, member)
            }
            ObjectRef::Nothing => Err(OBJECT_NOT_SET.to_string()),
            ObjectRef::Dictionary(id) => self.dictionary_property(id, member),
            // `c.Item(1).Name`: an object held by a Collection.
            ObjectRef::Class(id) if args.is_empty() => self.class_member_value(id, member),
            // `c(1).Count` on a Collection inside a Collection.
            ObjectRef::Collection(id) if member == "count" => {
                let items = &self.0.vba.collections.get(&id).ok_or(OBJECT_NOT_SET)?.items;
                Ok(Variant::Integer(items.len() as i64))
            }
            _ => Err(format!("Object property '{}' is not implemented", member)),
        }
    }

    fn range_property(
        &mut self,
        range: RangeRef,
        member: &str,
        args: &[Expr],
    ) -> Result<Variant, String> {
        let first = *range
            .areas
            .first()
            .ok_or_else(|| "Range has no areas".to_string())?;
        let cell = |vm: &Self| {
            vm.0.xl
                .sheets
                .get(&range.sheet)
                .and_then(|cells| cells.get(&(first.start_row, first.start_col)))
                .cloned()
        };
        match member {
            "" | "value" | "value2" => {
                no_args(args, "Range.Value")?;
                self.read_range_ref_value(&range)
            }
            "formula" | "formular1c1" => {
                no_args(args, "Range.Formula")?;
                Ok(match cell(self) {
                    Some(CellContent {
                        formula: Some(formula),
                        ..
                    }) => Variant::Str(if formula.starts_with('=') {
                        formula.into()
                    } else {
                        format!("={formula}").into()
                    }),
                    Some(content) => Variant::Str(vba_to_str(&content.value).into()),
                    None => Variant::Str(String::new().into()),
                })
            }
            "hasformula" => {
                no_args(args, "Range.HasFormula")?;
                let cells = self.0.xl.sheets.get(&range.sheet);
                let mut with = 0usize;
                let total = range.cell_count();
                for area in &range.areas {
                    for row in area.start_row..=area.end_row {
                        for col in area.start_col..=area.end_col {
                            if cells
                                .and_then(|cells| cells.get(&(row, col)))
                                .is_some_and(|cell| cell.formula.is_some())
                            {
                                with += 1;
                            }
                        }
                    }
                }
                Ok(if with == 0 {
                    Variant::Boolean(false)
                } else if with == total {
                    Variant::Boolean(true)
                } else {
                    Variant::Null
                })
            }
            "text" => {
                no_args(args, "Range.Text")?;
                let value = cell(self)
                    .map(|content| content.value)
                    .unwrap_or(Variant::Empty);
                let format =
                    self.range_number_format(&range.sheet, first.start_row, first.start_col);
                Ok(Variant::Str(display_text(&value, format.as_deref()).into()))
            }
            "numberformat" => {
                no_args(args, "Range.NumberFormat")?;
                Ok(Variant::Str(
                    (self
                        .range_number_format(&range.sheet, first.start_row, first.start_col)
                        .unwrap_or_else(|| "General".to_string()))
                    .into(),
                ))
            }
            "address" => {
                let values = self.chain_args(
                    args,
                    &[
                        "rowabsolute",
                        "columnabsolute",
                        "referencestyle",
                        "external",
                    ],
                    "Range.Address",
                )?;
                let row_abs = values[0].as_ref().is_none_or(is_truthy);
                let col_abs = values[1].as_ref().is_none_or(is_truthy);
                let external = values[3].as_ref().is_some_and(is_truthy);
                let cell = |row: u32, col: u32| {
                    format!(
                        "{}{}{}{}",
                        if col_abs { "$" } else { "" },
                        column_letters(col),
                        if row_abs { "$" } else { "" },
                        row
                    )
                };
                let text = range
                    .areas
                    .iter()
                    .map(|area| {
                        if let Some(line) = whole_line_address(*area, row_abs, col_abs) {
                            return line;
                        }
                        let start = cell(area.start_row, area.start_col);
                        if area.rows() == 1 && area.cols() == 1 {
                            start
                        } else {
                            format!("{}:{}", start, cell(area.end_row, area.end_col))
                        }
                    })
                    .collect::<Vec<_>>()
                    .join(",");
                Ok(Variant::Str(if external {
                    format!("'{}'!{}", self.sheet_display_name(&range.sheet), text).into()
                } else {
                    text.into()
                }))
            }
            "row" => {
                no_args(args, "Range.Row")?;
                Ok(Variant::Integer(first.start_row as i64))
            }
            "column" => {
                no_args(args, "Range.Column")?;
                Ok(Variant::Integer(first.start_col as i64))
            }
            "areas.count" => Ok(Variant::Integer(range.areas.len() as i64)),
            "mergecells" => {
                no_args(args, "Range.MergeCells")?;
                Ok(self.range_merge_cells(&range))
            }
            _ if FORMAT_PROPERTIES.contains(&member) => {
                no_args(args, "Range format property")?;
                self.range_format_read(&range, member)
            }
            "count" | "countlarge" => {
                no_args(args, "Range.Count")?;
                Ok(Variant::Integer(range.cell_count() as i64))
            }
            "name" if args.is_empty() => Err("Range.Name read is not implemented".to_string()),
            _ if NAV_MEMBERS.contains(&member) => {
                let next = self.range_nav(range, member, args)?;
                self.object_member_value(next, "", &[])
            }
            other => Err(format!("Range property '{}' is not implemented", other)),
        }
    }

    pub(super) fn range_number_format(&self, sheet: &str, row: u32, col: u32) -> Option<String> {
        self.0
            .xl
            .pending_number_formats
            .get(sheet)
            .and_then(|formats| formats.get(&(row, col)))
            .or_else(|| {
                self.0
                    .xl
                    .cell_number_formats
                    .get(sheet)
                    .and_then(|formats| formats.get(&(row, col)))
            })
            .cloned()
            .filter(|format| !format.eq_ignore_ascii_case("general"))
    }

    /// `<object>.<property path> = value` (see `Stmt::ObjectPropertySet`).
    pub(super) fn exec_object_property_set(
        &mut self,
        object: &ObjectExpr,
        property: &str,
        value: &Expr,
    ) -> Result<(), String> {
        let object = self.eval_object_expr(object)?;
        if let Some(id) = host_id(&object) {
            let value = elixcee_vba::vm::HostValue::Value(self.eval_expr(value)?);
            return self.host_set(id, property, &[], value);
        }
        match object {
            ObjectRef::Range(range) => match property {
                "numberformat" => {
                    let code = vba_to_str(&self.eval_expr(value)?);
                    self.check_sheet_not_protected(&range.sheet, &range.sheet)?;
                    if range.cell_count() > 1_000_000 {
                        return Err(
                            "Range.NumberFormat on whole rows or columns is not supported"
                                .to_string(),
                        );
                    }
                    for area in &range.areas {
                        self.set_number_format_on_sheet(
                            &range.sheet,
                            area.start_row,
                            area.start_col,
                            area.end_row,
                            area.end_col,
                            &code,
                        );
                    }
                    Ok(())
                }
                "value" | "value2" | "formula" => {
                    let value = self.eval_expr(value)?;
                    self.write_range_ref_value(&range, property == "formula", &value)
                }
                _ if FORMAT_PROPERTIES.contains(&property) => {
                    let value = self.eval_expr(value)?;
                    self.range_format_write(&range, property, &value)
                }
                "mergecells" => {
                    let value = self.eval_expr(value)?;
                    self.range_merge_cells_write(&range, &value)
                }
                "name" => {
                    let name = vba_to_str(&self.eval_expr(value)?);
                    let area = *range
                        .single_rect()
                        .ok_or_else(|| "Range.Name: multi-area range".to_string())?;
                    let stmt = Stmt::RangeName {
                        addr: rect_address(area),
                        name,
                    };
                    self.with_active_sheet(&range.sheet, |vm| vm.exec_stmt_inner(&stmt))
                }
                other => Err(format!("Range property '{}' can't be set here", other)),
            },
            ObjectRef::Table(table) => self.table_property_set(table, property, value),
            ObjectRef::Rule(rule) => {
                let value = self.eval_expr(value)?;
                self.rule_property_set(rule, property, &value)
            }
            ObjectRef::Sort(sort) => {
                let value = self.eval_expr(value)?;
                self.sort_property_set(sort, property, &value)
            }
            ObjectRef::Worksheet(key) if matches!(property, "name" | "visible") => {
                self.set_worksheet_property(&Vm::sheet_key_expr(&key), property, value)
            }
            ObjectRef::Worksheet(key) if property == "autofiltermode" => {
                let value = self.eval_expr(value)?;
                self.set_worksheet_autofilter_mode(&key, &value)
            }
            ObjectRef::Nothing => Err(OBJECT_NOT_SET.to_string()),
            _ => Err(format!("Object property '{}' can't be set here", property)),
        }
    }

    /// `<object>.<method> args` (see `Stmt::ObjectMethod`).
    pub(super) fn exec_object_method(
        &mut self,
        object: &ObjectExpr,
        method: &str,
        args: &[Expr],
    ) -> Result<(), String> {
        let object = self.eval_object_expr(object)?;
        if let Some(id) = host_id(&object) {
            return self.host_call(id, method, args);
        }
        let range = match object {
            ObjectRef::Range(range) => range,
            ObjectRef::Worksheet(key) => {
                if method == "delete" {
                    return self.exec_stmt_inner(&Stmt::SheetsDelete {
                        sheet: Vm::sheet_key_expr(&key),
                    });
                }
                return self.worksheet_method(&key, method, args);
            }
            ObjectRef::AutoFilter(filter) => return self.autofilter_method(filter, method, args),
            ObjectRef::Table(table) => return self.table_method(table, method, args),
            ObjectRef::Rule(rule) => return self.rule_method(rule, method, args),
            ObjectRef::Sort(sort) => return self.sort_method(sort, method, args),
            ObjectRef::Nothing => return Err(OBJECT_NOT_SET.to_string()),
            _ => return Err(format!("Object method '{}' is not implemented", method)),
        };
        self.range_object_method(range, method, args)
    }

    /// `<range>.<method> args` for a Range however it was reached: a chain
    /// (`Range("A1").Offset(1).Delete`) or a `Set` variable (`r.Delete`).
    pub(super) fn range_object_method(
        &mut self,
        range: RangeRef,
        method: &str,
        args: &[Expr],
    ) -> Result<(), String> {
        match method {
            "clearcontents" | "clear" => {
                for area in range.areas.clone() {
                    self.clear_range_on_sheet(&range.sheet, area, method == "clearcontents")?;
                }
                Ok(())
            }
            "clearformats" => {
                for area in range.areas.clone() {
                    self.clear_formats_on_sheet(&range.sheet, area)?;
                }
                Ok(())
            }
            // Each column repeats its first cell down the range.
            "filldown" => {
                for area in range.areas.clone() {
                    for col in area.start_col..=area.end_col {
                        let top = Rect::cell(area.start_row, col);
                        let below = Rect {
                            start_row: area.start_row.saturating_add(1),
                            end_col: col,
                            start_col: col,
                            end_row: area.end_row,
                        };
                        if below.start_row > below.end_row {
                            continue;
                        }
                        self.copy_areas_to_clipboard(range.sheet.clone(), vec![top], String::new());
                        let destination = rect_address(below);
                        self.with_active_sheet(&range.sheet, |vm| {
                            vm.do_paste(&destination, PasteOptions::default())
                        })?;
                    }
                }
                self.0.xl.clipboard = None;
                Ok(())
            }
            "copy" => {
                let destination = match args {
                    [] => None,
                    [Expr::NamedArg { name, value }] if name == "destination" => {
                        Some(value.as_ref())
                    }
                    [other] => Some(other),
                    _ => return Err("Range.Copy takes one Destination argument".to_string()),
                };
                let display = range_address_text(&range);
                self.copy_areas_to_clipboard(range.sheet.clone(), range.areas.clone(), display);
                if let Some(destination) = destination {
                    let ObjectRef::Range(target) = self.expr_to_object(destination)? else {
                        return Err("Range.Copy: Destination must be a Range".to_string());
                    };
                    let first = *target
                        .areas
                        .first()
                        .ok_or_else(|| "Range has no areas".to_string())?;
                    let addr = format!("{}{}", column_letters(first.start_col), first.start_row);
                    self.with_active_sheet(&target.sheet, |vm| {
                        vm.do_paste(&addr, PasteOptions::default())
                    })?;
                }
                Ok(())
            }
            "paste" | "pastespecial" => {
                let options = self.paste_options(args)?;
                let addr = range_address_text(&range);
                self.with_active_sheet(&range.sheet, |vm| vm.do_paste(&addr, options))
            }
            "delete" | "insert" => {
                let values = self.chain_args(
                    args,
                    &["shift", "copyorigin"],
                    if method == "delete" {
                        "Range.Delete"
                    } else {
                        "Range.Insert"
                    },
                )?;
                // xlShiftToLeft -4159 / xlToLeft, xlShiftToRight -4161.
                let axis = match values[0].as_ref().map(to_f64).transpose()? {
                    Some(shift) if shift == -4159.0 || shift == -4161.0 => Axis::Column,
                    _ => Axis::Row,
                };
                let area = *range
                    .single_rect()
                    .ok_or_else(|| format!("Range.{}: multi-area range", method))?;
                let addr = rect_address(area);
                let stmt = if method == "delete" {
                    Stmt::RangeDelete { addr, axis }
                } else {
                    Stmt::RangeInsert { addr, axis }
                };
                self.with_active_sheet(&range.sheet, |vm| vm.exec_stmt_inner(&stmt))
            }
            "select" | "activate" => self.select_range(range),
            // Recalculating the whole workbook covers the range. Without this
            // arm the literal-address fallback below re-enters here forever.
            "calculate" => {
                no_args(args, "Range.Calculate")?;
                self.recalculate_all()
            }
            "printout" | "printpreview" => self.skip_unsupported(&format!(
                "Range.{method}: nothing is printed when a macro runs headless"
            )),
            "merge" | "unmerge" => self.range_merge_method(&range, method, args),
            "autofilter" => self.range_autofilter(range, args),
            "advancedfilter" => self.range_advanced_filter(range, args),
            "sort" => self.range_sort(range, args),
            "borderaround" => self.border_around(&range, args),
            "autofit" => {
                no_args(args, "Range.AutoFit")?;
                self.range_autofit(&range)
            }
            "replace" => self.range_replace(&range, args),
            "removeduplicates" => self.range_remove_duplicates(&range, args),
            "addcomment" => self.range_add_comment(&range, args),
            "clearcomments" => {
                no_args(args, "Range.ClearComments")?;
                self.range_clear_comments(&range)
            }
            _ => {
                // Hand everything else (ClearFormats, Merge, AutoFit,
                // Font.Bold, Sort, ...) to the literal-address statement.
                let mut bindings = Vec::new();
                let mut rendered = Vec::new();
                for (index, arg) in args.iter().enumerate() {
                    let name = format!("{TEMP_PREFIX}a{index}");
                    match arg {
                        Expr::NamedArg {
                            name: arg_name,
                            value,
                        } => {
                            bindings.push((name.clone(), self.eval_expr(value)?));
                            rendered.push(format!("{}:={}", arg_name, name));
                        }
                        Expr::OmittedArg => rendered.push(String::new()),
                        other => {
                            bindings.push((name.clone(), self.eval_expr(other)?));
                            rendered.push(name);
                        }
                    }
                }
                let text = if rendered.is_empty() {
                    method.to_string()
                } else {
                    format!("{} {}", method, rendered.join(", "))
                };
                self.exec_on_range_literal(&range, &text, bindings)
            }
        }
    }

    /// Runs `Range("<addr>").<rest>` on `range`'s sheet, with `bindings` as
    /// temporary local variables, by parsing it as a statement. Lets a
    /// chained Range reuse every literal-address Range statement.
    fn exec_on_range_literal(
        &mut self,
        range: &RangeRef,
        rest: &str,
        bindings: Vec<(String, Variant)>,
    ) -> Result<(), String> {
        let area = *range
            .single_rect()
            .ok_or_else(|| "this operation needs a single-area Range".to_string())?;
        let source = format!(
            "Sub {TEMP_PREFIX}sub()\nRange(\"{}\").{}\nEnd Sub\n",
            rect_address(area),
            rest
        );
        let program = parser::parse(&source)?;
        let body = program
            .subs
            .into_iter()
            .next()
            .map(|sub| sub.body)
            .unwrap_or_default();
        if let Some(Stmt::Unsupported { reason }) = body.first().map(|s| &s.stmt) {
            return Err(reason.clone());
        }
        // A method the statement parser hands straight back to
        // `range_object_method` would recurse until the stack overflows.
        let running = format!("{TEMP_PREFIX}running {rest}");
        if self.0.variables.contains_key(&running) {
            let method = rest.split(' ').next().unwrap_or(rest);
            return Err(format!("Range method '{method}' is not implemented"));
        }
        let mut bindings = bindings;
        bindings.push((running, Variant::Empty));
        let names: Vec<String> = bindings.iter().map(|(name, _)| name.clone()).collect();
        let previous: Vec<Option<Variant>> = bindings
            .into_iter()
            .map(|(name, value)| self.0.variables.insert(name, value))
            .collect();
        let result = self.with_active_sheet(&range.sheet, |vm| {
            body.iter()
                .try_for_each(|stmt| vm.exec_stmt_inner(&stmt.stmt))
        });
        for (name, previous) in names.into_iter().zip(previous) {
            match previous {
                Some(value) => {
                    self.0.variables.insert(name, value);
                }
                None => {
                    self.0.variables.remove(&name);
                }
            }
        }
        result
    }

    /// Runs `f` with `sheet` as the active sheet, then restores it.
    pub(super) fn with_active_sheet<T>(
        &mut self,
        sheet: &str,
        f: impl FnOnce(&mut Self) -> Result<T, String>,
    ) -> Result<T, String> {
        if self.0.active_sheet == sheet {
            return f(self);
        }
        let previous = std::mem::replace(&mut self.0.active_sheet, sheet.to_string());
        let result = f(self);
        self.0.active_sheet = previous;
        result
    }

    /// The Range or Worksheet an argument expression names, such as the
    /// `Range("C1")` of `.Copy Range("C1")` or a Range variable.
    pub(super) fn expr_to_object(&mut self, expr: &Expr) -> Result<ObjectRef, String> {
        match expr {
            Expr::WithRangeAddrs { addrs, expr } => {
                let values = self.eval_range_addrs(addrs)?;
                let mut filled = (**expr).clone();
                filled.fill_range_addrs(&values);
                self.expr_to_object(&filled)
            }
            Expr::ObjectRead {
                object,
                member,
                args,
            } if member.is_empty() && args.is_empty() => self.eval_object_expr(object),
            Expr::RangeRead { addr } => self.eval_object_expr(&ObjectExpr::RangeLit(addr.clone())),
            Expr::FuncCall { name, args } if name == "range" => {
                let addr = self.range_args_addr(args, "Range")?;
                self.eval_object_expr(&ObjectExpr::RangeLit(addr))
            }
            Expr::CellRead { row, col } => {
                let sheet = self.0.active_sheet.clone();
                self.worksheet_nav(sheet, "cells", &[(**row).clone(), (**col).clone()])
            }
            Expr::SheetRangeRead { sheet, addr } => {
                let (key, display) = self.resolve_sheet_expr(sheet)?;
                self.require_sheet_exists(&display, &key)?;
                self.worksheet_nav(key, "range", &[Expr::Str(addr.clone())])
            }
            Expr::SheetCellRead { sheet, row, col } => {
                let (key, display) = self.resolve_sheet_expr(sheet)?;
                self.require_sheet_exists(&display, &key)?;
                self.worksheet_nav(key, "cells", &[(**row).clone(), (**col).clone()])
            }
            Expr::Var(name) => self.resolve_object_name(name),
            // `r.Columns(2)`, `ws.Range("B1")`, `.Cells(1, 2)` inside a With.
            Expr::ObjectMethodCall {
                target,
                method,
                args,
            } if NAV_MEMBERS.contains(&method.as_str()) => {
                let object = self
                    .object_target_ref(target)?
                    .ok_or_else(|| "expected a Range".to_string())?;
                match object {
                    ObjectRef::Worksheet(_) | ObjectRef::Range(_) | ObjectRef::Table(_) => {
                        self.object_nav(object, method, args)
                    }
                    _ => Err("expected a Range".to_string()),
                }
            }
            _ => Err("expected a Range".to_string()),
        }
    }
}

fn no_args(args: &[Expr], what: &str) -> Result<(), String> {
    if args.is_empty() {
        Ok(())
    } else {
        Err(format!("{} takes no arguments", what))
    }
}

fn optional_i64(value: &Option<Variant>) -> Result<i64, String> {
    match value {
        Some(value) => Ok(to_f64(value)?.round() as i64),
        None => Ok(0),
    }
}

fn positive_size(value: &Variant, what: &str) -> Result<u32, String> {
    let size = to_f64(value)?.round() as i64;
    if size < 1 {
        return Err(format!("{} must be at least 1", what));
    }
    u32::try_from(size).map_err(|_| format!("{} is too large", what))
}

fn shift_rect(area: Rect, dr: i64, dc: i64) -> Result<Rect, String> {
    let shift = |value: u32, delta: i64, limit: u32| {
        let shifted = value as i64 + delta;
        if (1..=limit as i64).contains(&shifted) {
            Ok(shifted as u32)
        } else {
            Err("Range.Offset: the result is outside the worksheet".to_string())
        }
    };
    Ok(Rect {
        start_row: shift(area.start_row, dr, MAX_ROW)?,
        end_row: shift(area.end_row, dr, MAX_ROW)?,
        start_col: shift(area.start_col, dc, MAX_COL)?,
        end_col: shift(area.end_col, dc, MAX_COL)?,
    })
}

/// A column given as a number or as letters (`Cells(1, "B")`).
fn column_index(value: Variant) -> Result<u32, String> {
    if let Variant::Str(text) = &value
        && !text.is_empty()
        && text.bytes().all(|b| b.is_ascii_alphabetic())
    {
        return parse_cell_addr(&format!("{}1", text))
            .map(|(_, col)| col)
            .ok_or_else(|| format!("invalid column '{}'", text));
    }
    to_cell_index(value, "col")
}

fn rect_address(area: Rect) -> String {
    let start = format!("{}{}", column_letters(area.start_col), area.start_row);
    if area.rows() == 1 && area.cols() == 1 {
        start
    } else {
        format!("{}:{}{}", start, column_letters(area.end_col), area.end_row)
    }
}

fn range_address_text(range: &RangeRef) -> String {
    range
        .areas
        .iter()
        .map(|area| rect_address(*area))
        .collect::<Vec<_>>()
        .join(",")
}

/// `Range.Text`: the value as the cell's number format displays it.
pub(super) fn display_text(value: &Variant, format: Option<&str>) -> String {
    match (value, format) {
        (Variant::Integer(n), Some(code)) => formula::numfmt_format_number(*n as f64, code),
        (Variant::Float(n), Some(code)) => formula::numfmt_format_number(*n, code),
        (Variant::Date(n), Some(code)) => formula::numfmt_format_number(*n as f64, code),
        (Variant::Str(text), Some(code)) => formula::numfmt_format_text(text, code),
        (other, _) => vba_to_str(other),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Runs `body` as `Sub M` after A1=1, A2=2, A3="x" on Sheet1 and
    /// returns the VM.
    fn run(body: &str) -> Vm {
        let source = format!(
            "Sub Helper()\n    Range(\"E1\").Value = \"ran\"\nEnd Sub\n\
             Sub M()\n    Range(\"A1\").Value = 1\n    Range(\"A2\").Value = 2\n    \
             Range(\"A3\").Value = \"x\"\n{body}\nEnd Sub\n"
        );
        let program = parser::parse(&source).unwrap_or_else(|e| panic!("parse: {e}\n{source}"));
        let mut vm = Vm::new();
        vm.run_sub(&program, "M")
            .unwrap_or_else(|e| panic!("run: {e}\n{source}"));
        vm
    }

    fn cell(vm: &Vm, sheet: &str, addr: &str) -> Variant {
        let (row, col) = parse_cell_addr(addr).unwrap();
        vm.get_sheet_cells(sheet)
            .and_then(|cells| cells.get(&(row, col)))
            .map(|c| c.value.clone())
            .unwrap_or(Variant::Empty)
    }

    fn b1(body: &str) -> Variant {
        cell(&run(body), "sheet1", "B1")
    }

    fn s(text: &str) -> Variant {
        Variant::Str(text.to_string().into())
    }

    #[test]
    fn range_member_chains_read_scalar_properties() {
        assert_eq!(
            b1("Range(\"B1\").Value = Range(\"A1\").Offset(1, 1).Address"),
            s("$B$2")
        );
        assert_eq!(
            b1("Range(\"B1\").Value = Range(\"B2\").Address(False, False)"),
            s("B2")
        );
        assert_eq!(
            b1("Range(\"B1\").Value = Range(\"C2\").Row + Range(\"C2\").Column"),
            Variant::Integer(5)
        );
        assert_eq!(
            b1("Range(\"B1\").Value = Range(\"A1:B5\").Rows.Count"),
            Variant::Integer(5)
        );
        assert_eq!(
            b1("Range(\"B1\").Value = Range(\"A1:B5\").Columns.Count"),
            Variant::Integer(2)
        );
        assert_eq!(
            b1("Range(\"B1\").Value = Range(\"A1:B5\").Count"),
            Variant::Integer(10)
        );
        assert_eq!(
            b1("Range(\"B1\").Value = Range(\"A2\").EntireRow.Address"),
            s("$2:$2")
        );
        assert_eq!(
            b1("Range(\"B1\").Value = Range(\"A1\").CurrentRegion.Address"),
            s("$A$1:$A$3")
        );
    }

    #[test]
    fn range_variables_no_longer_read_unknown_members_as_empty() {
        assert_eq!(
            b1("Set r = Range(\"A1:B5\")\nRange(\"B1\").Value = r.Count"),
            Variant::Integer(10)
        );
        assert_eq!(
            b1(
                "Range(\"C1\").Formula = \"=1+1\"\nSet r = Range(\"C1\")\nRange(\"B1\").Value = r.HasFormula"
            ),
            Variant::Boolean(true)
        );
        assert_eq!(
            b1("Set r = Range(\"A2\")\nRange(\"B1\").Value = r.CurrentRegion.Rows.Count"),
            Variant::Integer(3)
        );
        let program =
            parser::parse("Sub M()\n    Set r = Range(\"A1\")\n    x = r.Interior\nEnd Sub\n")
                .unwrap();
        let error = Vm::new().run_sub(&program, "M").unwrap_err();
        assert!(error.contains("not implemented"), "{error}");
    }

    #[test]
    fn end_moves_like_ctrl_arrow() {
        assert_eq!(
            b1("Range(\"B1\").Value = Range(\"A1\").End(xlDown).Row"),
            Variant::Integer(3)
        );
        assert_eq!(
            b1("Range(\"B1\").Value = Range(\"A3\").End(xlUp).Row"),
            Variant::Integer(1)
        );
        // From an empty cell: the next filled cell.
        assert_eq!(
            b1("Range(\"B1\").Value = Range(\"A10\").End(xlUp).Row"),
            Variant::Integer(3)
        );
        assert_eq!(
            b1(
                "Set ws = Worksheets(\"Sheet1\")\nRange(\"B1\").Value = ws.Cells(ws.Rows.Count, \"A\").End(xlUp).Row"
            ),
            Variant::Integer(3)
        );
        assert_eq!(
            b1("Range(\"B1\").Value = Range(\"A\" & Rows.Count).End(xlUp).Row"),
            Variant::Integer(3)
        );
        assert_eq!(
            b1("Set r = Range(\"A1\")\nRange(\"B1\").Value = r.End(xlDown).Row"),
            Variant::Integer(3)
        );
    }

    #[test]
    fn set_and_write_through_offset_and_resize() {
        let vm = run(
            "Set r = Range(\"A1\").Offset(1, 1)\nr.Value = 5\nRange(\"D1\").Resize(2, 1).Value = 7\nRange(\"A1\").Offset(0, 5).Value = 9\nSet g = Range(\"A1\")\nSet h = g.Resize(2, 2)\nRange(\"G1\").Value = h.Address",
        );
        assert_eq!(cell(&vm, "sheet1", "B2"), Variant::Integer(5));
        assert_eq!(cell(&vm, "sheet1", "D2"), Variant::Integer(7));
        assert_eq!(cell(&vm, "sheet1", "F1"), Variant::Integer(9));
        assert_eq!(cell(&vm, "sheet1", "G1"), s("$A$1:$B$2"));
    }

    #[test]
    fn for_each_and_with_over_a_chained_range() {
        assert_eq!(
            b1(
                "Dim t\nFor Each c In Range(\"A1\").Resize(2, 1)\n    t = t & c.Value\nNext\nRange(\"B1\").Value = t"
            ),
            s("12")
        );
        assert_eq!(
            b1("With Range(\"A1\").Offset(1, 0)\n    Range(\"B1\").Value = .Value\nEnd With"),
            Variant::Integer(2)
        );
    }

    #[test]
    fn intersect_returns_the_common_cells_or_nothing() {
        assert_eq!(
            b1(
                "Set r = Intersect(Range(\"A1:B2\"), Range(\"B1:C2\"))\nRange(\"D1\").Value = r.Address\nRange(\"B1\").Value = Range(\"D1\").Value"
            ),
            s("$B$1:$B$2")
        );
        assert_eq!(
            b1(
                "If Intersect(Range(\"A1\"), Range(\"C1\")) Is Nothing Then Range(\"B1\").Value = \"none\""
            ),
            s("none")
        );
    }

    #[test]
    fn copy_delete_and_clear_through_chains() {
        assert_eq!(
            b1("Range(\"A1\").Copy Range(\"C1\")\nRange(\"B1\").Value = Range(\"C1\").Value"),
            Variant::Integer(1)
        );
        assert_eq!(
            b1("Range(\"A1\").Delete Shift:=xlShiftUp\nRange(\"B1\").Value = Range(\"A1\").Value"),
            Variant::Integer(2)
        );
        assert_eq!(
            b1(
                "Set ws = ActiveSheet\nws.Range(\"A1:A2\").ClearContents\nRange(\"B1\").Value = Range(\"A3\").Value"
            ),
            s("x")
        );
        let vm = run("Cells.ClearContents");
        assert_eq!(cell(&vm, "sheet1", "A3"), Variant::Empty);
        let vm = run(
            "Worksheets.Add.Name = \"Z\"\nWorksheets(\"Sheet1\").Range(\"A1:A3\").Copy Destination:=Worksheets(\"Z\").Range(\"B1\")",
        );
        assert_eq!(cell(&vm, "z", "B3"), s("x"));
    }

    #[test]
    fn worksheets_add_positions_names_and_activates_the_new_sheet() {
        let vm =
            run("Worksheets.Add(Before:=Worksheets(1)).Name = \"First\"\nRange(\"A1\").Value = 5");
        assert_eq!(vm.xl.sheet_order, vec!["first", "sheet1"]);
        assert_eq!(cell(&vm, "first", "A1"), Variant::Integer(5));
        let vm = run("Set ws = Worksheets.Add(After:=Worksheets(1))\nws.Name = \"Q\"");
        assert_eq!(vm.xl.sheet_order, vec!["sheet1", "q"]);
        let vm = run("Sheets.Add\nSheets.Add");
        assert_eq!(vm.xl.sheet_order, vec!["sheet1", "sheet2", "sheet3"]);
    }

    #[test]
    fn worksheet_and_application_functions_use_the_formula_engine() {
        let setup = "Range(\"C1\").Value = \"a\"\nRange(\"C2\").Value = \"b\"\n";
        assert_eq!(
            b1(&format!(
                "{setup}Range(\"B1\").Value = WorksheetFunction.VLookup(2, Range(\"A1:C2\"), 3, False)"
            )),
            s("b")
        );
        assert_eq!(
            b1(&format!(
                "{setup}Range(\"B1\").Value = Application.VLookup(2, Range(\"A1:C2\"), 3, False)"
            )),
            s("b")
        );
        assert_eq!(
            b1(
                "Range(\"B1\").Value = WorksheetFunction.SumIfs(Range(\"A1:A2\"), Range(\"A1:A2\"), \">1\")"
            ),
            Variant::Integer(2)
        );
        assert_eq!(
            b1("Range(\"B1\").Value = Application.Match(2, Range(\"A1:A3\"), 0)"),
            Variant::Integer(2)
        );
        assert_eq!(
            b1("Range(\"B1\").Value = IsError(Application.Match(9, Range(\"A1:A3\"), 0))"),
            Variant::Boolean(true)
        );
        assert_eq!(
            b1("Range(\"B1\").Value = Application.Evaluate(\"1+2\")"),
            Variant::Integer(3)
        );
        let program = parser::parse(
            "Sub M()\n    Range(\"A1\").Value = 1\n    x = WorksheetFunction.VLookup(9, Range(\"A1:B2\"), 2, False)\nEnd Sub\n",
        )
        .unwrap();
        let error = Vm::new().run_sub(&program, "M").unwrap_err();
        assert!(
            error.contains("Unable to get the vlookup property"),
            "{error}"
        );
    }

    #[test]
    fn application_run_calls_a_procedure_by_name() {
        let vm = run("Application.Run \"Helper\"");
        assert_eq!(cell(&vm, "sheet1", "E1"), s("ran"));
        let vm = run("Application.Run \"Module1.Helper\"");
        assert_eq!(cell(&vm, "sheet1", "E1"), s("ran"));
    }

    #[test]
    fn vba_builtins_choose_switch_strreverse_timer() {
        assert_eq!(b1("Range(\"B1\").Value = Choose(2, \"a\", \"b\")"), s("b"));
        assert_eq!(
            b1("Range(\"B1\").Value = Switch(1 = 2, \"a\", 1 = 1, \"b\")"),
            s("b")
        );
        assert_eq!(b1("Range(\"B1\").Value = StrReverse(\"abc\")"), s("cba"));
        assert_eq!(
            b1("t = Timer\nRange(\"B1\").Value = (t >= 0)"),
            Variant::Boolean(true)
        );
    }

    #[test]
    fn dictionary_keys_and_items_are_arrays() {
        assert_eq!(
            b1(
                "Dim d As New Scripting.Dictionary\nd.Add \"a\", 1\nk = d.Keys\nRange(\"B1\").Value = k(0)"
            ),
            s("a")
        );
        assert_eq!(
            b1(
                "Dim d As New Scripting.Dictionary\nd.Add \"a\", 1\nv = d.Items\nRange(\"B1\").Value = v(0)"
            ),
            Variant::Integer(1)
        );
    }

    #[test]
    fn number_format_and_text() {
        assert_eq!(
            b1("Range(\"A1\").NumberFormat = \"0.00\"\nRange(\"B1\").Value = Range(\"A1\").Text"),
            s("1.00")
        );
    }

    #[test]
    fn unsupported_chained_members_stay_reported_not_silently_run() {
        let program = parser::parse(
            "Sub M()\n    Range(\"A1\").Offset(1, 0).Comment.Visible = True\nEnd Sub\n",
        )
        .unwrap();
        let body = &program.subs[0].body;
        assert!(
            matches!(&body[0].stmt, Stmt::Unsupported { reason } if reason.contains("comment.visible")),
            "{:?}",
            body[0].stmt
        );
    }

    fn run_err(body: &str) -> String {
        let source = format!(
            "Sub M()\n    Range(\"A1\").Value = 1\n    Range(\"A2\").Value = 2\n{body}\nEnd Sub\n"
        );
        match parser::parse(&source) {
            Err(error) => error,
            Ok(program) => Vm::new()
                .run_sub(&program, "M")
                .expect_err(&format!("expected an error from:\n{source}")),
        }
    }

    #[test]
    fn range_navigation_members_cover_rows_columns_and_entire_column() {
        assert_eq!(
            b1("Range(\"B1\").Value = Range(\"C2\").EntireColumn.Address"),
            s("$C:$C")
        );
        assert_eq!(
            b1("Range(\"B1\").Value = Range(\"A1:C3\").Rows(2).Address"),
            s("$A$2:$C$2")
        );
        assert_eq!(
            b1("Range(\"B1\").Value = Range(\"A1:C3\").Columns(3).Address"),
            s("$C$1:$C$3")
        );
        assert_eq!(
            b1("Range(\"B1\").Value = Range(\"A1:C3\").Rows.Address"),
            s("$A$1:$C$3")
        );
        assert_eq!(
            b1("Range(\"B1\").Value = Range(\"B2:D4\").Range(\"B2\").Address"),
            s("$C$3")
        );
        assert_eq!(
            b1("Range(\"B1\").Value = Range(\"B2:D4\").Cells.Address"),
            s("$B$2:$D$4")
        );
        assert_eq!(
            b1("Set r = Range(\"B2:D4\")\nRange(\"B1\").Value = r.Item(2, 2).Address"),
            s("$C$3")
        );
        assert_eq!(
            b1("Range(\"B1\").Value = Range(\"A1\").Resize(2).Address"),
            s("$A$1:$A$2")
        );
        assert_eq!(
            b1("Range(\"B1\").Value = Range(\"A1:B2\").Resize(, 3).Address"),
            s("$A$1:$C$2")
        );
        assert_eq!(
            b1("Range(\"B1\").Value = LCase(Range(\"A1\").Worksheet.Name)"),
            s("sheet1")
        );
        assert_eq!(
            b1("Range(\"B1\").Value = LCase(Range(\"A1\").Parent.Name)"),
            s("sheet1")
        );
        assert_eq!(
            b1("Range(\"B1\").Value = Range(\"A1\").UsedRange.Address"),
            s("$A$1:$A$3")
        );
        assert_eq!(
            b1("Range(\"B1\").Value = Range(\"A1\").Formula"),
            Variant::Str("1".into())
        );
        assert_eq!(
            b1("Range(\"C5\").Formula = \"=1+2\"\nRange(\"B1\").Value = Range(\"C5\").Formula"),
            s("=1+2")
        );
        assert_eq!(b1("Range(\"B1\").Value = Range(\"Z99\").Formula"), s(""));
        assert_eq!(
            b1("Range(\"B1\").Value = Range(\"A1\").NumberFormat"),
            s("General")
        );
        assert_eq!(
            b1("Range(\"B1\").Value = Range(\"A1\").Offset(1, 0).Value"),
            Variant::Integer(2)
        );
    }

    #[test]
    fn worksheet_navigation_members() {
        assert_eq!(
            b1("Range(\"B1\").Value = ActiveSheet.Rows(3).Address"),
            s("$3:$3")
        );
        assert_eq!(
            b1("Range(\"B1\").Value = ActiveSheet.Columns(2).Address"),
            s("$B:$B")
        );
        assert_eq!(
            b1("Range(\"B1\").Value = ActiveSheet.Columns(\"C:D\").Address"),
            s("$C:$D")
        );
        assert_eq!(
            b1("Range(\"B1\").Value = ActiveSheet.Rows(\"2:4\").Address"),
            s("$2:$4")
        );
        assert_eq!(
            b1("Range(\"B1\").Value = ActiveSheet.Cells(2, 3).Address"),
            s("$C$2")
        );
        assert_eq!(
            b1("Range(\"B1\").Value = ActiveSheet.Cells.Count > 1"),
            Variant::Boolean(true)
        );
        assert_eq!(
            b1("Range(\"B1\").Value = ThisWorkbook.Worksheets(\"Sheet1\").Range(\"A2\").Value"),
            Variant::Integer(2)
        );
        assert_eq!(
            b1("Range(\"B1\").Value = ActiveSheet.UsedRange.Rows.Count"),
            Variant::Integer(3)
        );
    }

    #[test]
    fn range_end_walks_every_direction() {
        let vm = run(
            "Range(\"C1\").Value = 5\nRange(\"B1\").Value = Range(\"A1\").End(xlDown).Address\n\
             Range(\"B2\").Value = Range(\"A3\").End(xlUp).Address\n\
             Range(\"B3\").Value = Range(\"A1\").End(xlToRight).Address\n\
             Range(\"B4\").Value = Range(\"C1\").End(xlToLeft).Address\n\
             Range(\"B5\").Value = Range(\"A10\").End(xlUp).Address\n\
             Range(\"B6\").Value = Range(\"F7\").End(xlToLeft).Address",
        );
        assert_eq!(cell(&vm, "sheet1", "B1"), s("$A$3"));
        assert_eq!(cell(&vm, "sheet1", "B2"), s("$A$1"));
        assert_eq!(cell(&vm, "sheet1", "B5"), s("$A$3"));
        assert_eq!(cell(&vm, "sheet1", "B6"), s("$A$7"));
        assert!(run_err("x = Range(\"A1\").End(7)").contains("unknown direction"));
    }

    #[test]
    fn range_property_setters_and_methods() {
        let vm = run(
            "Range(\"C1:C2\").Name = \"Pair\"\nRange(\"B1\").Value = Range(\"Pair\").Count\n\
             Range(\"A1:A2\").Copy Destination:=Range(\"D1\")\n\
             Range(\"A1:A2\").Copy Range(\"F1\")\n\
             Range(\"A2\").EntireRow.Insert\n\
             Range(\"G1\").NumberFormat = \"0.00\"\nRange(\"B4\").Value = Range(\"G1\").NumberFormat",
        );
        assert_eq!(cell(&vm, "sheet1", "B1"), Variant::Integer(2));
        // The row insert pushes the pasted row 2 down to row 3.
        assert_eq!(cell(&vm, "sheet1", "D3"), Variant::Integer(2));
        assert_eq!(cell(&vm, "sheet1", "F1"), Variant::Integer(1));
        assert_eq!(cell(&vm, "sheet1", "A3"), Variant::Integer(2));
        assert_eq!(cell(&vm, "sheet1", "B4"), s("0.00"));
    }

    #[test]
    fn worksheet_methods_and_counts() {
        let vm = run(
            "Worksheets.Add After:=Worksheets(1)\nSheets(\"Sheet1\").Range(\"B1\").Value = Worksheets.Count\n\
             Worksheets.Add Count:=1\nSheets(\"Sheet1\").Range(\"B2\").Value = Worksheets.Count\n\
             Worksheets(2).Delete\nSheets(\"Sheet1\").Range(\"B3\").Value = Worksheets.Count",
        );
        assert_eq!(cell(&vm, "sheet1", "B1"), Variant::Integer(2));
        assert_eq!(cell(&vm, "sheet1", "B2"), Variant::Integer(3));
        assert_eq!(cell(&vm, "sheet1", "B3"), Variant::Integer(2));
    }

    #[test]
    fn object_chain_errors_are_specific() {
        for (body, needle) in [
            ("Set r = Nothing\nx = r.Value", "Object"),
            ("x = Range(\"A1:C3\").Rows(9).Address", "out of bounds"),
            ("x = Range(\"A1:C3\").Columns(9).Address", "out of bounds"),
            (
                "x = Range(\"XFD1\").Resize(1, 2).Address",
                "outside the worksheet",
            ),
            (
                "Set ws = ActiveSheet\nx = ws.Bogus.Address",
                "not implemented",
            ),
            ("Set ws = ActiveSheet\nx = ws.Bogus", "not implemented"),
            ("Set ws = ActiveSheet\nws.Bogus", "not implemented"),
            (
                "Set r = Range(\"A1\")\nx = r.Bogus.Address",
                "not implemented",
            ),
            ("Worksheets.Add Count:=2", "Count:=1"),
            ("Worksheets.Add Foo:=2", "unknown argument"),
            ("Worksheets.Add Before:=3", "expected a Range"),
            ("Range(\"A1:B2\").Copy 1, 2", "one Destination"),
            ("Range(\"A1:B2\").Copy Destination:=5", "expected a Range"),
            (
                "Range(\"Z1:Z2\").NumberFormat = 1\nRange(\"A:A\").NumberFormat = \"0\"",
                "whole rows",
            ),
            ("x = Intersect(Range(\"A1\"), 5)", "Range arguments"),
            (
                "x = Intersect(Range(\"A1\"), Worksheets.Add.Range(\"A1\"))",
                "different worksheets",
            ),
        ] {
            let error = run_err(body);
            assert!(error.contains(needle), "{body}: {error}");
        }
    }
}
