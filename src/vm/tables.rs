//! VBA's table objects: `ws.ListObjects`, `ListObject`, `ListRows` /
//! `ListRow` and `ListColumns` / `ListColumn`, over the tables the VM
//! already models (`Vm::tables`, saved by the table writer).
//!
//! Every object names its table by sheet key and the table's internal
//! `name` (`TableDef::name`), which a rename never changes and which is unique
//! in the workbook, and is looked up again on each use. So a reference stays
//! valid while rows are added or deleted and after `lo.Name = ...`, the way
//! Excel's objects do. The user-visible name is `display_name`.
use super::object_chain::MAX_ROW;

use super::*;

/// Rows of a table, 1-based and inclusive.
struct TableLayout {
    top: u32,
    left: u32,
    bottom: u32,
    right: u32,
    header_rows: u32,
    totals_rows: u32,
}

impl TableLayout {
    fn first_data_row(&self) -> u32 {
        self.top + self.header_rows
    }

    fn last_data_row(&self) -> u32 {
        self.bottom - self.totals_rows
    }

    fn data_rows(&self) -> u32 {
        (self.last_data_row() + 1).saturating_sub(self.first_data_row())
    }

    fn columns(&self) -> u32 {
        self.right - self.left + 1
    }
}

fn rect(sheet: &str, top: u32, left: u32, bottom: u32, right: u32) -> ObjectRef {
    ObjectRef::Range(RangeRef::single(
        sheet.to_string(),
        Rect {
            start_row: top,
            start_col: left,
            end_row: bottom,
            end_col: right,
        },
    ))
}

impl Vm {
    /// The table a `TableRef` names: by internal name first (what table
    /// objects hold), then by display name.
    fn table_index(&self, sheet: &str, name: &str) -> Result<usize, String> {
        self.0
            .xl
            .tables
            .get(sheet)
            .and_then(|tables| {
                tables
                    .iter()
                    .position(|t| t.name.eq_ignore_ascii_case(name))
                    .or_else(|| {
                        tables
                            .iter()
                            .position(|t| t.display_name.eq_ignore_ascii_case(name))
                    })
            })
            .ok_or_else(|| format!("Table '{}' not found", name))
    }

    fn table_def(&self, sheet: &str, name: &str) -> Result<&TableDef, String> {
        let index = self.table_index(sheet, name)?;
        Ok(&self.0.xl.tables[sheet][index])
    }

    fn table_layout(&self, sheet: &str, name: &str) -> Result<TableLayout, String> {
        let table = self.table_def(sheet, name)?;
        let ((top, left), (bottom, right)) = table.ref_range;
        Ok(TableLayout {
            top,
            left,
            bottom,
            right,
            header_rows: table.header_row_count,
            totals_rows: table.totals_row_count,
        })
    }

    /// `ws.ListObjects` / `ws.ListObjects(name or index)`.
    pub(super) fn worksheet_list_objects(
        &mut self,
        sheet: String,
        args: &[Expr],
    ) -> Result<ObjectRef, String> {
        match args {
            [] => Ok(ObjectRef::Table(TableRef::ListObjects(sheet))),
            [item] => {
                let item = self.eval_expr(item)?;
                self.list_object_item(sheet, &item)
            }
            _ => Err("ListObjects takes one name or index".to_string()),
        }
    }

    fn list_object_item(&mut self, sheet: String, item: &Variant) -> Result<ObjectRef, String> {
        let tables = self
            .0
            .xl
            .tables
            .get(&sheet)
            .map(Vec::as_slice)
            .unwrap_or_default();
        let found = match item {
            Variant::Integer(_) | Variant::Float(_) => {
                let n = to_f64(item)? as i64;
                usize::try_from(n - 1).ok().and_then(|i| tables.get(i))
            }
            other => {
                let name = vba_to_str(other);
                // `ListObjects("Sales")` means the name the user sees.
                tables
                    .iter()
                    .find(|t| t.display_name.eq_ignore_ascii_case(&name))
                    .or_else(|| tables.iter().find(|t| t.name.eq_ignore_ascii_case(&name)))
            }
        };
        let table = found.ok_or_else(|| "Subscript out of range".to_string())?;
        Ok(ObjectRef::Table(TableRef::ListObject {
            name: table.name.clone(),
            sheet,
        }))
    }

    /// The cells a structured reference names inside `Range(...)` on `sheet`:
    /// `Sales` (its data rows), `Sales[Amount]`, `Sales[#All]`,
    /// `Sales[[#Headers],[Amount]]`, `Sales[[Qty]:[Amount]]`, ... — the
    /// forms the macro recorder writes. `None` when `text` names no table
    /// on that sheet or a column it doesn't have.
    pub(super) fn structured_ref_rect(&self, sheet: &str, text: &str) -> Option<Rect> {
        let text = text.trim();
        let (name, spec) = match text.find('[') {
            Some(i) if text.ends_with(']') => (&text[..i], &text[i + 1..text.len() - 1]),
            Some(_) => return None,
            None => (text, ""),
        };
        let tables = self.0.xl.tables.get(sheet)?;
        let table = tables
            .iter()
            .find(|t| t.display_name.eq_ignore_ascii_case(name))
            .or_else(|| tables.iter().find(|t| t.name.eq_ignore_ascii_case(name)))?;
        let ((top, left), (bottom, right)) = table.ref_range;
        let first_data = top + table.header_row_count;
        let last_data = bottom - table.totals_row_count;
        // Split `[#All],[Qty]:[Amount]` (or a bare `Amount` / `#All`) into
        // its parts.
        let parts: Vec<&str> = if spec.starts_with('[') {
            spec.split(',').map(str::trim).collect()
        } else if spec.is_empty() {
            Vec::new()
        } else {
            vec![spec]
        };
        let (mut row1, mut row2) = (first_data, last_data);
        let (mut col1, mut col2) = (left, right);
        let column = |label: &str| {
            let label = label.trim().trim_start_matches('[').trim_end_matches(']');
            table
                .columns
                .iter()
                .position(|c| c.name.eq_ignore_ascii_case(label))
                .map(|i| left + i as u32)
        };
        for part in parts {
            let inner = part.trim_start_matches('[').trim_end_matches(']');
            match inner.to_ascii_lowercase().as_str() {
                "#all" => (row1, row2) = (top, bottom),
                "#data" => (row1, row2) = (first_data, last_data),
                "#headers" if table.header_row_count > 0 => (row1, row2) = (top, top),
                "#totals" if table.totals_row_count > 0 => (row1, row2) = (bottom, bottom),
                "#this row" | "@" | "#headers" | "#totals" => return None,
                _ => {
                    let (a, b) = match part.split_once("]:[") {
                        Some((a, b)) => (column(a)?, column(b)?),
                        None => {
                            let c = column(part)?;
                            (c, c)
                        }
                    };
                    (col1, col2) = (a.min(b), a.max(b));
                }
            }
        }
        if row1 > row2 {
            return None;
        }
        Some(Rect {
            start_row: row1,
            start_col: col1,
            end_row: row2,
            end_col: col2,
        })
    }

    /// What `lo.Sort.Apply` sorts: the header row (if any) and the data
    /// rows, never the totals row; and whether there is a header row.
    pub(super) fn table_sort_block(&self, sheet: &str, name: &str) -> Result<(Rect, bool), String> {
        let layout = self.table_layout(sheet, name)?;
        Ok((
            Rect {
                start_row: layout.top,
                start_col: layout.left,
                end_row: layout.last_data_row(),
                end_col: layout.right,
            },
            layout.header_rows > 0,
        ))
    }

    /// One navigation step from a table object.
    pub(super) fn table_nav(
        &mut self,
        table: TableRef,
        member: &str,
        args: &[Expr],
    ) -> Result<ObjectRef, String> {
        match (table, member) {
            (TableRef::ListObject { sheet, name }, "autofilter") if args.is_empty() => {
                Ok(self.autofilter_object(&sheet, Some(name)))
            }
            (TableRef::ListObjects(sheet), "item") => {
                let [item] = args else {
                    return Err("ListObjects.Item takes one name or index".to_string());
                };
                let item = self.eval_expr(item)?;
                self.list_object_item(sheet, &item)
            }
            (TableRef::ListObjects(sheet), "add") => self.list_objects_add(&sheet, args),
            (TableRef::ListObject { sheet, name }, "sort") if args.is_empty() => {
                Ok(Vm::sort_object(sheet, Some(name)))
            }
            (TableRef::ListObject { sheet, name }, member) => {
                self.list_object_nav(sheet, name, member, args)
            }
            (TableRef::ListRows { sheet, name }, "add") => self.list_rows_add(&sheet, &name, args),
            (TableRef::ListRows { sheet, name }, "item") => {
                self.list_object_nav(sheet, name, "listrows", args)
            }
            (TableRef::ListColumns { sheet, name }, "item") => {
                self.list_object_nav(sheet, name, "listcolumns", args)
            }
            (TableRef::ListRow { sheet, name, index }, "range") if args.is_empty() => {
                let layout = self.table_layout(&sheet, &name)?;
                let row = layout.first_data_row() + index - 1;
                if index == 0 || row > layout.last_data_row() {
                    return Err("ListRow no longer exists".to_string());
                }
                Ok(rect(&sheet, row, layout.left, row, layout.right))
            }
            (TableRef::ListColumn { sheet, name, index }, "range" | "databodyrange")
                if args.is_empty() =>
            {
                let layout = self.table_layout(&sheet, &name)?;
                let col = layout.left + index - 1;
                if member == "range" {
                    return Ok(rect(&sheet, layout.top, col, layout.bottom, col));
                }
                if layout.data_rows() == 0 {
                    return Ok(ObjectRef::Nothing);
                }
                Ok(rect(
                    &sheet,
                    layout.first_data_row(),
                    col,
                    layout.last_data_row(),
                    col,
                ))
            }
            (table, member) => Err(format!(
                "{} member '{}' is not implemented",
                table_type_name(&table),
                member
            )),
        }
    }

    /// The range a `ListObject`/`ListRow`/`ListColumn` variable stands for
    /// when it is followed by `.Range(...)`/`.Cells(...)`: its own `.Range`,
    /// so `lr.Range(1, 2)` is the second cell of the row.
    pub(super) fn object_variable_range(&mut self, name: &str) -> Result<Option<RangeRef>, String> {
        match self.object_variable_ref(name) {
            Some(ObjectRef::Range(base)) => Ok(Some(base)),
            Some(ObjectRef::Table(
                table @ (TableRef::ListObject { .. }
                | TableRef::ListRow { .. }
                | TableRef::ListColumn { .. }),
            )) => match self.table_nav(table, "range", &[])? {
                ObjectRef::Range(base) => Ok(Some(base)),
                _ => Ok(None),
            },
            _ => Ok(None),
        }
    }

    /// `var.Range(addr)` on a Range or table variable. A table object's
    /// `.Range(r, c)` is its range's default `Item`, which the parser hands
    /// over as the address `"r:c"`.
    pub(super) fn object_variable_address(
        &mut self,
        name: &str,
        addr: &str,
    ) -> Result<Option<RangeRef>, String> {
        let is_table = matches!(self.object_variable_ref(name), Some(ObjectRef::Table(_)));
        let Some(base) = self.object_variable_range(name)? else {
            return Ok(None);
        };
        if is_table
            && let Some((row, col)) = addr.split_once(':')
            && let (Ok(row), Ok(col)) = (row.trim().parse::<u32>(), col.trim().parse::<u32>())
            && row > 0
            && col > 0
        {
            let anchor = base
                .areas
                .first()
                .ok_or_else(|| "Range has no areas".to_string())?;
            let row = anchor.start_row.saturating_add(row - 1);
            let col = anchor.start_col.saturating_add(col - 1);
            return Ok(Some(RangeRef::single(
                base.sheet.clone(),
                Rect {
                    start_row: row,
                    start_col: col,
                    end_row: row,
                    end_col: col,
                },
            )));
        }
        self.relative_address_ref(&base, addr).map(Some)
    }

    fn list_object_nav(
        &mut self,
        sheet: String,
        name: String,
        member: &str,
        args: &[Expr],
    ) -> Result<ObjectRef, String> {
        let layout = self.table_layout(&sheet, &name)?;
        match member {
            "range" if args.is_empty() => Ok(rect(
                &sheet,
                layout.top,
                layout.left,
                layout.bottom,
                layout.right,
            )),
            "databodyrange" => {
                if layout.data_rows() == 0 {
                    return Ok(ObjectRef::Nothing);
                }
                Ok(rect(
                    &sheet,
                    layout.first_data_row(),
                    layout.left,
                    layout.last_data_row(),
                    layout.right,
                ))
            }
            "headerrowrange" => {
                if layout.header_rows == 0 {
                    return Ok(ObjectRef::Nothing);
                }
                Ok(rect(
                    &sheet,
                    layout.top,
                    layout.left,
                    layout.top,
                    layout.right,
                ))
            }
            "totalsrowrange" => {
                if layout.totals_rows == 0 {
                    return Ok(ObjectRef::Nothing);
                }
                Ok(rect(
                    &sheet,
                    layout.bottom,
                    layout.left,
                    layout.bottom,
                    layout.right,
                ))
            }
            "parent" => Ok(ObjectRef::Worksheet(sheet)),
            "listrows" => match args {
                [] => Ok(ObjectRef::Table(TableRef::ListRows { sheet, name })),
                [item] => {
                    let n = to_f64(&self.eval_expr(item)?)? as i64;
                    if n < 1 || n > layout.data_rows() as i64 {
                        return Err("Subscript out of range".to_string());
                    }
                    Ok(ObjectRef::Table(TableRef::ListRow {
                        sheet,
                        name,
                        index: n as u32,
                    }))
                }
                _ => Err("ListRows takes one index".to_string()),
            },
            "listcolumns" => match args {
                [] => Ok(ObjectRef::Table(TableRef::ListColumns { sheet, name })),
                [item] => {
                    let item = self.eval_expr(item)?;
                    let index = match item {
                        Variant::Integer(_) | Variant::Float(_) => {
                            let n = to_f64(&item)? as i64;
                            (n >= 1 && n <= layout.columns() as i64).then_some(n as u32)
                        }
                        other => {
                            let wanted = vba_to_str(&other);
                            self.table_def(&sheet, &name)?
                                .columns
                                .iter()
                                .position(|c| c.name.eq_ignore_ascii_case(&wanted))
                                .map(|i| i as u32 + 1)
                        }
                    }
                    .ok_or_else(|| "Subscript out of range".to_string())?;
                    Ok(ObjectRef::Table(TableRef::ListColumn {
                        sheet,
                        name,
                        index,
                    }))
                }
                _ => Err("ListColumns takes one name or index".to_string()),
            },
            other => Err(format!("ListObject member '{}' is not implemented", other)),
        }
    }

    /// A scalar property of a table object.
    pub(super) fn table_member_value(
        &mut self,
        table: TableRef,
        member: &str,
    ) -> Result<Variant, String> {
        let count = |n: usize| Ok(Variant::Integer(n as i64));
        match (&table, member) {
            (TableRef::ListObjects(sheet), "count") => {
                count(self.0.xl.tables.get(sheet).map_or(0, Vec::len))
            }
            (TableRef::ListRows { sheet, name }, "count") => {
                count(self.table_layout(sheet, name)?.data_rows() as usize)
            }
            (TableRef::ListColumns { sheet, name }, "count") => {
                count(self.table_layout(sheet, name)?.columns() as usize)
            }
            (TableRef::ListObject { sheet, name }, "name" | "displayname") => Ok(Variant::Str(
                (self.table_def(sheet, name)?.display_name.clone()).into(),
            )),
            (TableRef::ListObject { sheet, name }, "showtotals") => Ok(Variant::Boolean(
                self.table_layout(sheet, name)?.totals_rows > 0,
            )),
            (TableRef::ListObject { sheet, name }, "showheaders") => Ok(Variant::Boolean(
                self.table_layout(sheet, name)?.header_rows > 0,
            )),
            (TableRef::ListColumn { sheet, name, index }, "name") => {
                let table = self.table_def(sheet, name)?;
                table
                    .columns
                    .get(*index as usize - 1)
                    .map(|c| Variant::Str(c.name.clone().into()))
                    .ok_or_else(|| "ListColumn no longer exists".to_string())
            }
            (TableRef::ListRow { index, .. } | TableRef::ListColumn { index, .. }, "index") => {
                count(*index as usize)
            }
            _ => {
                // Everything else reads the value of the object's range
                // (`lr.Range.Value` written as `lr.Range`), or is unknown.
                Err(format!(
                    "{} property '{}' is not implemented",
                    table_type_name(&table),
                    member
                ))
            }
        }
    }

    /// `lo.Name = "Sales"` (also `DisplayName`).
    pub(super) fn table_property_set(
        &mut self,
        table: TableRef,
        property: &str,
        value: &Expr,
    ) -> Result<(), String> {
        match (table, property) {
            (TableRef::ListObject { sheet, name }, "name" | "displayname") => {
                let new_name = vba_to_str(&self.eval_expr(value)?);
                if new_name.is_empty() || new_name.contains(char::is_whitespace) {
                    return Err(format!("Invalid table name '{}'", new_name));
                }
                let own = self.table_index(&sheet, &name)?;
                let taken = self.0.xl.tables.iter().any(|(key, tables)| {
                    tables.iter().enumerate().any(|(i, t)| {
                        !(key == &sheet && i == own)
                            && (t.display_name.eq_ignore_ascii_case(&new_name)
                                || t.name.eq_ignore_ascii_case(&new_name))
                    })
                });
                if taken {
                    return Err(format!("A table named '{}' already exists", new_name));
                }
                let old_name = self.0.xl.tables[&sheet][own].display_name.clone();
                self.edit_table_on_sheet(
                    &sheet,
                    &name,
                    Some(&new_name),
                    None,
                    None,
                    None,
                    &[],
                    &[],
                )?;
                self.rename_table_in_formulas(&old_name, &new_name);
                Ok(())
            }
            (TableRef::ListObject { sheet, name }, "showtotals") => {
                let value = self.eval_expr(value)?;
                self.set_show_totals(&sheet, &name, is_truthy(&value))
            }
            (table, property) => Err(format!(
                "{} property '{}' can't be set",
                table_type_name(&table),
                property
            )),
        }
    }

    /// `ListObject.ShowTotals = x`: adds or removes the row below the data,
    /// with Excel's default label and a SUBTOTAL over the last column.
    fn set_show_totals(&mut self, sheet: &str, name: &str, show: bool) -> Result<(), String> {
        let layout = self.table_layout(sheet, name)?;
        if show == (layout.totals_rows > 0) {
            return Ok(());
        }
        self.check_sheet_not_protected(sheet, sheet)?;
        let row = if show {
            layout.bottom + 1
        } else {
            layout.bottom
        };
        if row > MAX_ROW {
            return Err("the table is at the last row of the sheet".to_string());
        }
        let used = self.0.xl.sheets.get(sheet).is_some_and(|cells| {
            (layout.left..=layout.right).any(|col| {
                cells
                    .get(&(row, col))
                    .is_some_and(|c| !matches!(c.value, Variant::Empty) || c.formula.is_some())
            })
        });
        if show && used {
            return Err("ShowTotals: the row below the table is not empty".to_string());
        }
        let bottom = if show { row } else { row - 1 };
        let new_ref = self.checked_table_extent(sheet, name, &layout, bottom)?;
        let index = self.table_index(sheet, name)?;
        if let Some(table) = self
            .0
            .xl
            .tables
            .get_mut(sheet)
            .and_then(|tables| tables.get_mut(index))
        {
            table.totals_row_count = u32::from(show);
            table
                .pending_edits
                .push(TableEditOp::SetTotalsRowCount(table.totals_row_count));
        }
        self.edit_table_on_sheet(sheet, name, None, Some(new_ref), None, None, &[], &[])?;
        self.0.xl.workbook_formula_structure_dirty = true;
        if !show {
            if let Some(cells) = self.0.xl.sheets.get_mut(sheet) {
                for col in layout.left..=layout.right {
                    cells.remove(&(row, col));
                }
            }
            return Ok(());
        }
        let table = self.table_def(sheet, name)?;
        let table_name = table.display_name.clone();
        let column = table
            .columns
            .last()
            .map(|c| c.name.clone())
            .ok_or_else(|| "the table has no columns".to_string())?;
        let numeric = (layout.first_data_row()..=layout.bottom).any(|r| {
            let value = self
                .0
                .xl
                .sheets
                .get(sheet)
                .and_then(|cells| cells.get(&(r, layout.right)))
                .map(|cell| &cell.value);
            matches!(
                value,
                Some(
                    Variant::Integer(_)
                        | Variant::Float(_)
                        | Variant::Currency(_)
                        | Variant::Date(_)
                )
            )
        });
        if layout.columns() > 1 {
            let label = match self.0.vba.formula_locale {
                formula::FormulaLocale::JaJp => "集計",
                formula::FormulaLocale::EnUs => "Total",
            };
            self.set_cell_value_on_sheet(sheet, row, layout.left, Variant::Str(label.into()))?;
        }
        let escaped: String = column
            .chars()
            .flat_map(|c| {
                matches!(c, '[' | ']' | '#' | '\'')
                    .then_some('\'')
                    .into_iter()
                    .chain([c])
            })
            .collect();
        let formula = format!(
            "=SUBTOTAL({},{table_name}[{escaped}])",
            if numeric { 109 } else { 103 }
        );
        let target = RangeRef::single(
            sheet.to_string(),
            Rect {
                start_row: row,
                start_col: layout.right,
                end_row: row,
                end_col: layout.right,
            },
        );
        self.write_range_ref_value(&target, true, &Variant::Str(formula.into()))
    }

    /// Excel rewrites `Old[Column]` to `New[Column]` in every formula when a
    /// table is renamed; without it the formulas point at no table.
    fn rename_table_in_formulas(&mut self, old: &str, new: &str) {
        let mut changed = false;
        for (sheet, cells) in self.0.xl.sheets.iter_mut() {
            for (position, cell) in cells.iter_mut() {
                let Some(formula) = cell.formula.as_deref() else {
                    continue;
                };
                if let Some(rewritten) = rename_table_refs(formula, old, new) {
                    cell.formula = Some(rewritten);
                    if let Some(cache) = self.0.xl.formula_ast_cache.get_mut(sheet) {
                        cache.remove(position);
                    }
                    changed = true;
                }
            }
        }
        if changed {
            self.0.xl.formula_plan.clear();
            self.0.xl.workbook_formula_structure_dirty = true;
        }
    }

    /// A table method used as a statement.
    pub(super) fn table_method(
        &mut self,
        table: TableRef,
        method: &str,
        args: &[Expr],
    ) -> Result<(), String> {
        match (table, method) {
            (TableRef::ListRows { sheet, name }, "add") => {
                self.list_rows_add(&sheet, &name, args).map(|_| ())
            }
            (TableRef::ListObjects(sheet), "add") => {
                self.list_objects_add(&sheet, args).map(|_| ())
            }
            (TableRef::ListRow { sheet, name, index }, "delete") => {
                self.list_row_delete(&sheet, &name, index)
            }
            (TableRef::ListObject { sheet, name }, "resize") => {
                let [target] = args else {
                    return Err("ListObject.Resize takes one Range".to_string());
                };
                let ObjectRef::Range(range) = self.expr_to_object(target)? else {
                    return Err("ListObject.Resize needs a Range".to_string());
                };
                let area = *range
                    .single_rect()
                    .ok_or_else(|| "ListObject.Resize needs one area".to_string())?;
                let layout = self.table_layout(&sheet, &name)?;
                if range.sheet != sheet
                    || area.start_row != layout.top
                    || area.start_col != layout.left
                {
                    return Err("ListObject.Resize must keep the table's top-left cell".to_string());
                }
                if area.end_col != layout.right {
                    return Err("ListObject.Resize can only change the number of rows".to_string());
                }
                self.set_table_bottom(&sheet, &name, area.end_row)
            }
            (table, method) => {
                let reason = format!(
                    "{} method '{}' is not modeled",
                    table_type_name(&table),
                    method
                );
                self.skip_unsupported(&reason)
            }
        }
    }

    fn checked_table_extent(
        &self,
        sheet: &str,
        name: &str,
        layout: &TableLayout,
        bottom: u32,
    ) -> Result<MergeRect, String> {
        if bottom < layout.top + layout.header_rows + layout.totals_rows {
            return Err("a table needs at least its header row".to_string());
        }
        let new_ref = ((layout.top, layout.left), (bottom, layout.right));
        let own = self.table_index(sheet, name)?;
        if let Some(tables) = self.0.xl.tables.get(sheet)
            && tables
                .iter()
                .enumerate()
                .any(|(i, t)| i != own && rects_overlap(t.ref_range, new_ref))
        {
            return Err("the table would overlap another table".to_string());
        }
        Ok(new_ref)
    }

    fn set_table_bottom(&mut self, sheet: &str, name: &str, bottom: u32) -> Result<(), String> {
        let layout = self.table_layout(sheet, name)?;
        let new_ref = self.checked_table_extent(sheet, name, &layout, bottom)?;
        self.edit_table_on_sheet(sheet, name, None, Some(new_ref), None, None, &[], &[])?;
        if let Some(index) = self.table_index(sheet, name).ok()
            && let Some(table) = self
                .0
                .xl
                .tables
                .get_mut(sheet)
                .and_then(|t| t.get_mut(index))
            && table.auto_filter_ref.is_some()
        {
            let filter_bottom = bottom - table.totals_row_count;
            table.auto_filter_ref =
                Some(((layout.top, layout.left), (filter_bottom, layout.right)));
        }
        Ok(())
    }

    /// `lo.ListRows.Add [Position]`: insert at a data-row position or append.
    /// The table grows into a vacant row. Its own cells below the insertion
    /// point move within the table columns.
    fn list_rows_add(
        &mut self,
        sheet: &str,
        name: &str,
        args: &[Expr],
    ) -> Result<ObjectRef, String> {
        self.check_sheet_not_protected(sheet, sheet)?;
        let layout = self.table_layout(sheet, name)?;
        let position = args
            .iter()
            .find_map(|arg| match arg {
                Expr::NamedArg { name, value } if name.eq_ignore_ascii_case("position") => {
                    Some(value.as_ref())
                }
                Expr::NamedArg { .. } | Expr::OmittedArg => None,
                other => Some(other),
            })
            .map(|arg| self.eval_expr(arg))
            .transpose()?;
        let append_index = layout.data_rows() + 1;
        let index = position
            .as_ref()
            .map(to_i64_rounded)
            .transpose()?
            .unwrap_or(i64::from(append_index));
        if !(1..=i64::from(append_index)).contains(&index) {
            return Err("Subscript out of range".into());
        }
        let index = index as u32;
        let row = layout.bottom + 1;
        if row > MAX_ROW {
            return Err("the table is at the last row of the sheet".to_string());
        }
        let below_used = self.0.xl.sheets.get(sheet).is_some_and(|cells| {
            (layout.left..=layout.right).any(|col| {
                cells
                    .get(&(row, col))
                    .is_some_and(|c| !matches!(c.value, Variant::Empty) || c.formula.is_some())
            })
        });
        if below_used {
            return Err(
                "ListRows.Add: the row below the table is not empty (cells are not shifted)"
                    .to_string(),
            );
        }
        self.checked_table_extent(sheet, name, &layout, row)?;
        let at = layout.first_data_row() + index - 1;
        if at <= layout.bottom {
            self.move_range_on_sheet(
                sheet,
                formula::MoveRect {
                    r1: at,
                    c1: layout.left,
                    r2: layout.bottom,
                    c2: layout.right,
                },
                at + 1,
                layout.left,
            )?;
            self.invalidate_formula_results();
        }
        self.set_table_bottom(sheet, name, row)?;
        Ok(ObjectRef::Table(TableRef::ListRow {
            sheet: sheet.to_string(),
            name: name.to_string(),
            index,
        }))
    }

    /// `lo.ListRows(i).Delete`: the rows below inside the table move up.
    fn list_row_delete(&mut self, sheet: &str, name: &str, index: u32) -> Result<(), String> {
        let layout = self.table_layout(sheet, name)?;
        if index == 0 || index > layout.data_rows() {
            return Err("ListRow no longer exists".to_string());
        }
        self.check_sheet_not_protected(sheet, sheet)?;
        let deleted = layout.first_data_row() + index - 1;
        let cells = self
            .0
            .xl
            .sheets
            .get_mut(sheet)
            .ok_or_else(|| format!("Sheet '{}' not found", sheet))?;
        for col in layout.left..=layout.right {
            cells.remove(&(deleted, col));
            for row in deleted + 1..=layout.bottom {
                if let Some(content) = cells.remove(&(row, col)) {
                    cells.insert((row - 1, col), content);
                }
            }
        }
        self.0.xl.workbook_formula_structure_dirty = true;
        self.set_table_bottom(sheet, name, layout.bottom - 1)
    }

    /// `ws.ListObjects.Add(SourceType, Source, LinkSource, XlListObjectHasHeaders)`:
    /// a table over an existing range whose first row holds the headers.
    fn list_objects_add(&mut self, sheet: &str, args: &[Expr]) -> Result<ObjectRef, String> {
        let mut positional = Vec::new();
        let mut named: HashMap<String, &Expr> = HashMap::new();
        for arg in args {
            match arg {
                Expr::NamedArg { name, value } => {
                    named.insert(name.to_lowercase(), value.as_ref());
                }
                other => positional.push(other),
            }
        }
        let arg = |name: &str, position: usize| {
            named.get(name).copied().or_else(|| {
                positional
                    .get(position)
                    .copied()
                    .filter(|e| !matches!(e, Expr::OmittedArg))
            })
        };
        if let Some(source_type) = arg("sourcetype", 0) {
            let source_type = to_f64(&self.eval_expr(source_type)?)?;
            if source_type != 1.0 {
                return Err("ListObjects.Add supports only SourceType xlSrcRange".to_string());
            }
        }
        if let Some(headers) = arg("xllistobjecthasheaders", 3) {
            let headers = to_f64(&self.eval_expr(headers)?)?;
            if headers == 2.0 {
                return Err(
                    "ListObjects.Add with xlNo (no header row) is not supported".to_string()
                );
            }
        }
        let source =
            arg("source", 1).ok_or_else(|| "ListObjects.Add needs a Source range".to_string())?;
        let ObjectRef::Range(range) = self.expr_to_object(source)? else {
            return Err("ListObjects.Add needs a Source range".to_string());
        };
        let area = *range
            .single_rect()
            .ok_or_else(|| "ListObjects.Add needs a one-area range".to_string())?;
        if range.sheet != sheet {
            return Err("ListObjects.Add: the Source is on another sheet".to_string());
        }
        let existing: Vec<String> = self
            .0
            .xl
            .tables
            .values()
            .flat_map(|tables| {
                // A renamed table keeps its original `name`, so avoid both.
                tables
                    .iter()
                    .flat_map(|t| [t.display_name.to_lowercase(), t.name.to_lowercase()])
            })
            .collect();
        let name = (1..)
            .map(|n| format!("Table{}", n))
            .find(|candidate| !existing.contains(&candidate.to_lowercase()))
            .expect("an unused name exists");
        self.create_table_on_sheet(
            sheet,
            (
                (area.start_row, area.start_col),
                (area.end_row, area.end_col),
            ),
            Some(&name),
            Some(&name),
            Some("TableStyleMedium2"),
        )?;
        Ok(ObjectRef::Table(TableRef::ListObject {
            sheet: sheet.to_string(),
            name,
        }))
    }

    /// The items `For Each` visits in a table collection.
    pub(super) fn table_for_each_items(
        &mut self,
        table: &TableRef,
    ) -> Result<Vec<ObjectRef>, String> {
        Ok(match table {
            TableRef::ListObjects(sheet) => self
                .0
                .xl
                .tables
                .get(sheet)
                .map(|tables| {
                    tables
                        .iter()
                        .map(|t| {
                            ObjectRef::Table(TableRef::ListObject {
                                sheet: sheet.clone(),
                                name: t.name.clone(),
                            })
                        })
                        .collect()
                })
                .unwrap_or_default(),
            TableRef::ListRows { sheet, name } => (1..=self.table_layout(sheet, name)?.data_rows())
                .map(|index| {
                    ObjectRef::Table(TableRef::ListRow {
                        sheet: sheet.clone(),
                        name: name.clone(),
                        index,
                    })
                })
                .collect(),
            TableRef::ListColumns { sheet, name } => {
                (1..=self.table_layout(sheet, name)?.columns())
                    .map(|index| {
                        ObjectRef::Table(TableRef::ListColumn {
                            sheet: sheet.clone(),
                            name: name.clone(),
                            index,
                        })
                    })
                    .collect()
            }
            other => {
                return Err(format!(
                    "For Each over a {} is not supported",
                    table_type_name(other)
                ));
            }
        })
    }
}

/// `formula` with each structured reference to table `old` (`old[...]`,
/// any case, outside string literals) renamed to `new`; `None` if there is none.
fn rename_table_refs(formula: &str, old: &str, new: &str) -> Option<String> {
    let chars: Vec<char> = formula.chars().collect();
    let old_chars: Vec<char> = old.chars().collect();
    let is_name_char = |c: char| c.is_alphanumeric() || c == '_' || c == '.' || c == '\\';
    let mut out = String::with_capacity(formula.len());
    let mut changed = false;
    let mut in_string = false;
    let mut i = 0;
    while i < chars.len() {
        let c = chars[i];
        if c == '"' {
            in_string = !in_string;
        }
        if !in_string
            && (i == 0 || !is_name_char(chars[i - 1]))
            && chars.len() > i + old_chars.len()
            && chars[i + old_chars.len()] == '['
            && chars[i..i + old_chars.len()]
                .iter()
                .zip(&old_chars)
                .all(|(a, b)| a.to_lowercase().eq(b.to_lowercase()))
        {
            out.push_str(new);
            i += old_chars.len();
            changed = true;
            continue;
        }
        out.push(c);
        i += 1;
    }
    changed.then_some(out)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::parser;

    fn run(vm: &mut Vm, body: &str) -> Result<(), String> {
        let src = format!("Sub Main()\n{body}\nEnd Sub\n");
        let prog = parser::parse(&src).map_err(|e| e.to_string())?;
        vm.run_sub(&prog, "Main")
    }

    const SETUP: &str = "    Dim ws As Worksheet
    Set ws = ActiveSheet
    ws.Range(\"A1\").Value = \"Item\": ws.Range(\"B1\").Value = \"Qty\"
    ws.Range(\"A2\").Value = \"apple\": ws.Range(\"B2\").Value = 3
    ws.Range(\"A3\").Value = \"pear\": ws.Range(\"B3\").Value = 5
    ws.ListObjects.Add(xlSrcRange, ws.Range(\"A1:B3\"), , xlYes).Name = \"Stock\"
    Dim lo As ListObject
    Set lo = ws.ListObjects(\"Stock\")
";

    fn text(vm: &Vm, row: u32, col: u32) -> String {
        vba_to_str(&vm.get_cell(row, col))
    }

    #[test]
    fn list_objects_add_creates_a_named_table() {
        let mut vm = Vm::new();
        run(
            &mut vm,
            &format!(
                "{SETUP}    Range(\"D1\").Value = lo.Name & \"|\" & lo.Range.Address & \"|\" & ws.ListObjects.Count
    Range(\"D2\").Value = lo.HeaderRowRange.Address & \"|\" & lo.DataBodyRange.Address
    Range(\"D3\").Value = TypeName(lo) & \"|\" & ws.ListObjects(1).Name"
            ),
        )
        .unwrap();
        assert_eq!(text(&vm, 1, 4), "Stock|$A$1:$B$3|1");
        assert_eq!(text(&vm, 2, 4), "$A$1:$B$1|$A$2:$B$3");
        assert_eq!(text(&vm, 3, 4), "ListObject|Stock");
        let table = &vm.xl.tables.values().next().unwrap()[0];
        assert_eq!(table.display_name, "Stock");
    }

    #[test]
    fn list_rows_add_delete_and_for_each() {
        let mut vm = Vm::new();
        run(
            &mut vm,
            &format!(
                "{SETUP}    Dim lr As ListRow
    Set lr = lo.ListRows.Add
    lr.Range(1, 1).Value = \"plum\"
    lr.Range(1, 2).Value = 7
    lo.ListRows.Add
    lo.ListRows(4).Range.Value = Array(\"fig\", 1)
    lo.ListRows(2).Delete
    total = 0
    names = \"\"
    For Each lr In lo.ListRows
        total = total + lr.Range(1, 2).Value
        names = names & lr.Index & lr.Range(1, 1).Value
    Next
    Range(\"D1\").Value = lo.ListRows.Count & \"|\" & total & \"|\" & names & \"|\" & lo.Range.Address"
            ),
        )
        .unwrap();
        assert_eq!(text(&vm, 1, 4), "3|11|1apple2plum3fig|$A$1:$B$4");
        assert_eq!(text(&vm, 5, 1), "");
    }

    #[test]
    fn list_columns_resolve_by_name_and_index() {
        let mut vm = Vm::new();
        run(
            &mut vm,
            &format!(
                "{SETUP}    Range(\"D1\").Value = lo.ListColumns(\"Qty\").Index & lo.ListColumns(1).Name & lo.ListColumns.Count
    Range(\"D2\").Value = Application.WorksheetFunction.Sum(lo.ListColumns(\"Qty\").DataBodyRange)
    Range(\"D3\").Value = lo.ListColumns(2).Range.Address"
            ),
        )
        .unwrap();
        assert_eq!(text(&vm, 1, 4), "2Item2");
        assert_eq!(text(&vm, 2, 4), "8");
        assert_eq!(text(&vm, 3, 4), "$B$1:$B$3");
    }

    #[test]
    fn missing_table_and_bad_names_are_errors() {
        let mut vm = Vm::new();
        let err = run(
            &mut vm,
            &format!("{SETUP}    Set lo = ws.ListObjects(\"Nope\")"),
        )
        .unwrap_err();
        assert!(err.contains("Nope") || err.contains("Subscript"), "{err}");
        let mut vm = Vm::new();
        let err = run(&mut vm, &format!("{SETUP}    lo.Name = \"has space\"")).unwrap_err();
        assert!(err.contains("Invalid table name"), "{err}");
    }

    #[test]
    fn table_members_methods_and_their_errors() {
        let mut vm = Vm::new();
        vm.print_msgbox = false;
        let r = run(
            &mut vm,
            &format!(
                "{SETUP}    On Error Resume Next
    MsgBox \"1 \" & ws.ListObjects.Item(1).Name & ws.ListObjects.Item(\"stock\").Name & \" \" & Err.Description: Err.Clear
    x = ws.ListObjects.Item(1, 2).Name
    MsgBox \"2 \" & Err.Description: Err.Clear
    x = ws.ListObjects(1, 2).Name
    MsgBox \"3 \" & Err.Description: Err.Clear
    MsgBox \"4 \" & (lo.TotalsRowRange Is Nothing) & \" \" & lo.ShowTotals & \" \" & lo.ShowHeaders & \" \" & Err.Description: Err.Clear
    x = lo.ListRows(9).Range.Address
    MsgBox \"5 \" & Err.Description: Err.Clear
    x = lo.ListRows(1, 2).Range.Address
    MsgBox \"6 \" & Err.Description: Err.Clear
    x = lo.ListColumns(\"Nope\").Index
    MsgBox \"7 \" & Err.Description: Err.Clear
    x = lo.ListColumns(1, 2).Index
    MsgBox \"8 \" & Err.Description: Err.Clear
    x = lo.Frob
    MsgBox \"9 \" & Err.Description: Err.Clear
    x = lo.ListColumns(1).Frob
    MsgBox \"10 \" & Err.Description: Err.Clear
    lo.Comment = \"c\"
    MsgBox \"11 \" & Err.Description: Err.Clear
    ws.Range(\"A9\").Value = \"H\"
    ws.ListObjects.Add(1, ws.Range(\"A9:A10\"), , 1).Name = \"Other\"
    ws.ListObjects(\"Other\").Name = \"STOCK\"
    MsgBox \"12 \" & Err.Description: Err.Clear
    lo.Resize ws.Range(\"A1:B5\")
    MsgBox \"13 \" & lo.Range.Address & \" \" & Err.Description: Err.Clear
    lo.Resize ws.Range(\"A2:B5\")
    MsgBox \"14 \" & Err.Description: Err.Clear
    lo.Resize ws.Range(\"A1:C5\")
    MsgBox \"15 \" & Err.Description: Err.Clear
    lo.Resize ws.Range(\"A1:B2,D4\")
    MsgBox \"16 \" & Err.Description: Err.Clear
    lo.Resize 5
    MsgBox \"17 \" & Err.Description: Err.Clear
    lo.Resize
    MsgBox \"18 \" & Err.Description: Err.Clear
    lo.Resize ws.Range(\"A1:B12\")
    MsgBox \"19 \" & Err.Description: Err.Clear
    lo.Unlist
    MsgBox \"20 \" & Err.Description: Err.Clear
    lo.ListRows.Add Position:=0
    MsgBox \"21 \" & Err.Description: Err.Clear
    lo.ListRows.Add 6
    MsgBox \"22 \" & lo.ListRows.Count & \" \" & Err.Description: Err.Clear
    ws.Range(\"A6\").Value = \"blocker\"
    lo.ListRows.Add
    MsgBox \"23 \" & Err.Description: Err.Clear
    ws.ListObjects.Add 2, ws.Range(\"F1:F3\")
    MsgBox \"24 \" & Err.Description: Err.Clear
    ws.ListObjects.Add 1, ws.Range(\"F1:F3\"), , 2
    MsgBox \"25 \" & Err.Description: Err.Clear
    ws.ListObjects.Add 1
    MsgBox \"26 \" & Err.Description: Err.Clear
    ws.ListObjects.Add 1, ws.Range(\"F1:F3,H1:H2\")
    MsgBox \"27 \" & Err.Description: Err.Clear
    Worksheets.Add.Name = \"S2\"
    Worksheets(\"Sheet1\").ListObjects.Add 1, Worksheets(\"S2\").Range(\"A1:A3\")
    MsgBox \"28 \" & Err.Description: Err.Clear
    ws.ListObjects.Add SourceType:=1, Source:=ws.Range(\"J1:K4\"), XlListObjectHasHeaders:=1
    MsgBox \"29 \" & ws.ListObjects.Count & \" \" & Err.Description: Err.Clear
    ws.ListObjects.Add 1, ws.Range(\"A2:B2\")
    MsgBox \"30 \" & Err.Description: Err.Clear
    Dim t
    For Each t In ws.ListObjects
        MsgBox \"31 \" & t.Name
    Next
    lo.ListRows(1).Delete
    lo.ListRows(1).Delete
    MsgBox \"32 \" & lo.ListRows.Count & \" \" & (lo.DataBodyRange Is Nothing) & \" \" & Err.Description: Err.Clear
    Set c = lo.ListColumns(2)
    lo.Resize ws.Range(\"A1:B1\")
    MsgBox \"33 \" & Err.Description: Err.Clear"
            ),
        );
        r.unwrap();
        let expected = [
            "1 StockStock ",
            "2 ListObjects.Item takes one name or index",
            "3 ListObjects takes one name or index",
            "4 True False True ",
            "5 Subscript out of range",
            "6 ListRows takes one index",
            "7 Subscript out of range",
            "8 ListColumns takes one name or index",
            "9 ListObject property 'frob' is not implemented",
            "10 ListColumn property 'frob' is not implemented",
            "11 ListObject property 'comment' can't be set",
            "12 A table named 'STOCK' already exists",
            "13 $A$1:$B$5 ",
            "14 ListObject.Resize must keep the table's top-left cell",
            "15 ListObject.Resize can only change the number of rows",
            "16 ListObject.Resize needs one area",
            "17 expected a Range",
            "18 ListObject.Resize takes one Range",
            "19 the table would overlap another table",
            "20 ",
            "21 Subscript out of range",
            "22 4 Subscript out of range",
            "23 ListRows.Add: the row below the table is not empty (cells are not shifted)",
            "24 ListObjects.Add supports only SourceType xlSrcRange",
            "25 ListObjects.Add with xlNo (no header row) is not supported",
            "26 ListObjects.Add needs a Source range",
            "27 ListObjects.Add needs a one-area range",
            "28 ListObjects.Add: the Source is on another sheet",
            "29 2 table header row must have no blank cells",
            "30 table range overlaps an existing table on this sheet",
            "31 Stock",
            "31 Other",
            "32 2 False ",
            "33 a table needs at least its header row",
        ];
        assert_eq!(vm.take_messages(), expected);
    }

    #[test]
    fn list_rows_add_inserts_at_a_position_and_preserves_adjacent_cells() {
        let mut vm = Vm::new();
        let program = parser::parse(
            r#"
Sub MySub()
    Range("A1").Value = "Item"
    Range("B1").Value = "Cost"
    Range("A2").Value = 1
    Range("A3").Value = 2
    Range("B3").Formula = "=A3*2"
    Range("B3").NumberFormat = "0.000"
    Range("D3").Value = "adjacent"
    Range("E1").Formula = "=B3"
    Set lo = ActiveSheet.ListObjects.Add(xlSrcRange, Range("A1:B3"), , xlYes)
    Set inserted = lo.ListRows.Add(Position:=2)
    inserted.Range.Cells(1, 1).Value = 3
    Range("E2").Value = lo.ListRows.Count
    Range("E3").Value = Range("E1").Value
End Sub
"#,
        )
        .unwrap();
        vm.run_sub(&program, "MySub").unwrap();
        assert_eq!(vm.get_cell(3, 1), Variant::Integer(3));
        assert_eq!(vm.get_cell(4, 1), Variant::Integer(2));
        assert_eq!(vm.get_cell(4, 2), Variant::Integer(4));
        assert_eq!(vm.get_cell_number_format(4, 2), Some("0.000"));
        assert_eq!(vm.get_cell(3, 4), Variant::Str("adjacent".into()));
        assert_eq!(vm.get_cell(2, 5), Variant::Integer(3));
        assert_eq!(vm.get_cell(3, 5), Variant::Integer(4));
    }

    /// `Range.Formula = "=SUM(Sales[Amt])"` is accepted and calculated, and
    /// renaming the table rewrites the formula as Excel does.
    #[test]
    fn structured_reference_formulas_from_vba_follow_table_renames() {
        let mut vm = Vm::new();
        vm.print_msgbox = false;
        run(
            &mut vm,
            "    Range(\"A1\").Value = \"Amt\": Range(\"A2\").Value = 2: Range(\"A3\").Value = 5
    Dim lo As ListObject
    Set lo = ActiveSheet.ListObjects.Add(xlSrcRange, Range(\"A1:A3\"), , xlYes)
    lo.Name = \"Sales\"
    Range(\"C1\").Formula = \"=SUM(Sales[Amt])\"
    MsgBox Range(\"C1\").Value
    lo.Name = \"Regions\"
    lo.ListRows.Add
    lo.ListRows(3).Range.Value = 10
    MsgBox Range(\"C1\").Formula",
        )
        .unwrap();
        assert_eq!(vm.take_messages(), ["7", "=SUM(Regions[Amt])"]);
        vm.recalculate_all().unwrap();
        assert_eq!(vm.get_cell(1, 3), Variant::Integer(17));
        let err = run(&mut vm, "    Range(\"D1\").Formula = \"=SUM(Nope[Amt])\"").unwrap_err();
        assert!(err.contains("Expected"), "{err}");
    }

    /// Tables whose names differ only in digits or non-ASCII text keep
    /// separate structured references (their stand-in names collided).
    #[test]
    fn structured_references_to_similar_table_names_stay_apart() {
        let mut vm = Vm::new();
        vm.print_msgbox = false;
        run(
            &mut vm,
            "    Range(\"A1\").Value = \"Amt\": Range(\"A2\").Value = 1
    Range(\"B1\").Value = \"Amt\": Range(\"B2\").Value = 20
    Range(\"C1\").Value = \"Amt\": Range(\"C2\").Value = 300
    Range(\"D1\").Value = \"Amt\": Range(\"D2\").Value = 4000
    ActiveSheet.ListObjects.Add xlSrcRange, Range(\"A1:A2\"), , xlYes
    ActiveSheet.ListObjects.Add xlSrcRange, Range(\"B1:B2\"), , xlYes
    ActiveSheet.ListObjects.Add(xlSrcRange, Range(\"C1:C2\"), , xlYes).Name = \"売上\"
    ActiveSheet.ListObjects.Add(xlSrcRange, Range(\"D1:D2\"), , xlYes).Name = \"費用\"
    Range(\"F1\").Formula = \"=SUM(Table1[Amt])\"
    Range(\"F2\").Formula = \"=SUM(Table2[Amt])\"
    Range(\"F3\").Formula = \"=SUM(売上[Amt])\"
    Range(\"F4\").Formula = \"=SUM(費用[Amt])\"",
        )
        .unwrap();
        vm.recalculate_all().unwrap();
        let got: Vec<Variant> = (1..=4).map(|r| vm.get_cell(r, 6)).collect();
        assert_eq!(
            got,
            [1, 20, 300, 4000].map(Variant::Integer),
            "{:?}",
            vm.xl.tables["sheet1"]
                .iter()
                .map(|t| &t.display_name)
                .collect::<Vec<_>>()
        );
    }

    #[test]
    fn rename_table_refs_rewrites_only_that_tables_references() {
        let cases = [
            ("=SUM(Sales[Amt])", Some("=SUM(Regions[Amt])")),
            (
                "=sales[@Amt]*2+SALES[[#Totals],[Amt]]",
                Some("=Regions[@Amt]*2+Regions[[#Totals],[Amt]]"),
            ),
            ("=SUM(MySales[Amt])+\"Sales[x]\"", None),
            ("=Sales!A1+Sales2[Amt]", None),
        ];
        for (formula, expected) in cases {
            assert_eq!(
                rename_table_refs(formula, "Sales", "Regions").as_deref(),
                expected,
                "{formula}"
            );
        }
    }

    /// A table object keeps working after `lo.Name = ...`, and tables created
    /// after a rename never reuse a live internal name (1.0.21 evaluation).
    #[test]
    fn table_objects_survive_renames_and_new_tables_get_unique_names() {
        let mut vm = Vm::new();
        vm.print_msgbox = false;
        run(
            &mut vm,
            "    Range(\"A1\").Value = \"Region\": Range(\"A2\").Value = \"Kyoto\"
    Range(\"B1\").Value = \"Amount\": Range(\"B2\").Value = 2
    ActiveSheet.ListObjects.Add(xlSrcRange, Range(\"A1:A2\"), , xlYes).Name = \"Sales\"
    ActiveSheet.ListObjects.Add(xlSrcRange, Range(\"B1:B2\"), , xlYes).Name = \"Costs\"
    MsgBox ActiveSheet.ListObjects(\"Costs\").Range.Address & \" \" & ActiveSheet.ListObjects(\"Sales\").Range.Address
    Dim lo As ListObject
    Set lo = ActiveSheet.ListObjects(\"Sales\")
    lo.Name = \"Regions\"
    lo.ListRows.Add
    lo.ListRows(2).Range.Value = \"Osaka\"
    MsgBox lo.Name & \" \" & lo.Range.Address & \" \" & Range(\"A3\").Value
    Dim t
    For Each t In ActiveSheet.ListObjects
        t.Name = t.Name & \"X\"
        MsgBox t.Name & \" \" & t.Range.Address
    Next
    On Error Resume Next
    lo.Name = \"Table2\"
    MsgBox Err.Description",
        )
        .unwrap();
        assert_eq!(
            vm.take_messages(),
            [
                "$B$1:$B$2 $A$1:$A$2",
                "Regions $A$1:$A$3 Osaka",
                "RegionsX $A$1:$A$3",
                "CostsX $B$1:$B$2",
                "A table named 'Table2' already exists",
            ]
        );
        let names: Vec<&str> = vm.xl.tables["sheet1"]
            .iter()
            .map(|t| t.name.as_str())
            .collect();
        assert_eq!(names, ["Table1", "Table2"]);
    }

    #[test]
    fn renamed_tables_keep_their_names_and_chains_read_through() {
        let mut vm = Vm::new();
        vm.print_msgbox = false;
        run(
            &mut vm,
            &format!(
                "{SETUP}    ws.Range(\"A9\").Value = \"H\"
    Dim other As ListObject
    Set other = ws.ListObjects.Add(xlSrcRange, ws.Range(\"A9:A10\"), , xlYes)
    MsgBox other.Name & \" \" & other.Range.Address & \" \" & ws.ListObjects(2).Name
    MsgBox lo.Parent.Name & \" \" & lo.DataBodyRange.Rows.Count & \" \" & lo.HeaderRowRange.Cells.Count
    Dim t
    For Each t In ws.ListObjects
        MsgBox t.Name & \" \" & t.Range.Address
    Next"
            ),
        )
        .unwrap();
        assert_eq!(
            vm.take_messages(),
            [
                "Table2 $A$9:$A$10 Table2",
                "sheet1 2 2",
                "Stock $A$1:$B$3",
                "Table2 $A$9:$A$10"
            ]
        );
    }
}
