//! Statement execution: worksheet statements.

use super::*;

impl Vm {
    pub(super) fn exec_sheet_stmt(&mut self, stmt: &Stmt) -> Result<(), String> {
        match stmt {
            Stmt::SheetCellWrite {
                sheet,
                row,
                col,
                value,
            } => {
                if let Expr::ObjectVarSheet(name) = sheet
                    && let Some(base) = self.object_variable_range(name)?
                {
                    let target = self.relative_cell_ref(&base, row, col)?;
                    let value = self.eval_expr(value)?;
                    self.write_range_ref_value(&target, false, &value)?;
                    return Ok(());
                }
                let (key, display) = self.resolve_sheet_expr(sheet)?;
                self.check_strict_sheet_exists(&display, &key)?;
                self.check_sheet_not_protected(&key, &display)?;
                let r = to_cell_index(self.eval_expr(row)?, "row")?;
                let c = to_cell_index(self.eval_expr(col)?, "col")?;
                let v = self.eval_expr(value)?;
                if !self.strict_resolution {
                    self.ensure_sheet(&key);
                }
                self.set_cell_value_on_sheet(&key, r, c, v)?;
            }
            Stmt::SheetRangeWrite {
                sheet,
                addr,
                is_formula,
                value,
            } => {
                if let Expr::ObjectVarSheet(name) = sheet
                    && let Some(target) = self.object_variable_address(name, addr)?
                {
                    let value = self.eval_expr(value)?;
                    self.write_range_ref_value(&target, *is_formula, &value)?;
                    return Ok(());
                }
                let (key, display) = self.resolve_sheet_expr(sheet)?;
                self.check_strict_sheet_exists(&display, &key)?;
                self.check_sheet_not_protected(&key, &display)?;
                let ((r1, c1), (r2, c2)) = parse_range_addr(addr)
                    .ok_or_else(|| format!("SheetRangeWrite: invalid address '{}'", addr))?;
                let v = self.eval_expr(value)?;
                if !self.strict_resolution {
                    self.ensure_sheet(&key);
                }
                if *is_formula {
                    let s = vba_to_str(&v);
                    self.check_area_cells(Rect {
                        start_row: r1,
                        start_col: c1,
                        end_row: r2,
                        end_col: c2,
                    })?;
                    let prev = self.active_sheet.clone();
                    self.active_sheet = key.clone();
                    self.auto_event_suppression_depth += 1;
                    let result = (|| -> Result<(), String> {
                        for r in r1..=r2 {
                            for c in c1..=c2 {
                                self.set_cell_formula(r, c, &s)?;
                            }
                        }
                        Ok(())
                    })();
                    self.auto_event_suppression_depth -= 1;
                    let notify = result.and_then(|()| {
                        self.dispatch_worksheet_change_after_range_write(
                            &key,
                            Rect {
                                start_row: r1,
                                start_col: c1,
                                end_row: r2,
                                end_col: c2,
                            },
                        )
                    });
                    self.active_sheet = prev;
                    notify?;
                } else if matches!(v, Variant::Array(_) | Variant::VbaArray(_)) {
                    // `ws.Range("A1:C1").Value = Array(...)` spreads the
                    // array over the range, like the unqualified form.
                    let target = RangeRef::single(
                        key.clone(),
                        Rect {
                            start_row: r1,
                            start_col: c1,
                            end_row: r2,
                            end_col: c2,
                        },
                    );
                    self.write_range_ref_value(&target, false, &v)?;
                } else {
                    for r in r1..=r2 {
                        for c in c1..=c2 {
                            self.set_cell_value_on_sheet(&key, r, c, v.clone())?;
                        }
                    }
                }
            }
            Stmt::SheetPropertySet {
                sheet,
                property,
                value,
            } => {
                self.set_worksheet_property(sheet, property, value)?;
            }
            Stmt::SheetActivate { sheet } => {
                self.activate_worksheet(sheet)?;
            }
            Stmt::WithSheet { sheet_name, body } => {
                // `With Worksheets("Data")` while a host workbook is active
                // names that workbook's sheet.
                let host_key;
                let sheet_name = if let WorkbookScope::Host(index) = self.active_scope()
                    && self.host_of_key(sheet_name).is_none()
                {
                    let display = self.sheet_display_name(sheet_name);
                    host_key = self
                        .resolve_sheet_in_scope(
                            WorkbookScope::Host(index),
                            Variant::Str(display.into()),
                        )?
                        .0;
                    &host_key
                } else {
                    sheet_name
                };
                self.check_strict_sheet_exists(sheet_name, &sheet_name.to_lowercase())?;
                let prev = self.active_sheet.clone();
                if !self.strict_resolution {
                    self.ensure_sheet(sheet_name);
                }
                let key = sheet_name.to_lowercase();
                self.active_sheet = key.clone();
                self.cell_index_dirty = true;
                // Pushes onto the runtime With stack *as well as* swapping
                // the active sheet: the swap is what makes an ordinary
                // `Range(...)`/`Cells(...)` statement in the body land on
                // this sheet, the stack entry is what makes a bare
                // `.member` resolve against it (bare `.member` is no longer
                // rewritten at parse time, so without this push it would
                // find an empty stack).
                let result = self.run_with_body(WithValue::Sheet(key), body);
                self.active_sheet = prev;
                self.cell_index_dirty = true;
                result?;
            }
            Stmt::SheetsAdd => {
                let active = self.active_sheet.clone();
                self.reject_host_structure_edit(&active, "adding a sheet")?;
                // `self.sheets.len() + 1` alone collides whenever the sheet
                // set has a gap (e.g. Sheet2 was deleted, leaving Sheet1/
                // Sheet3 -- len()==2 would compute "sheet3", which already
                // exists). ensure_sheet() no-ops on an existing key, so an
                // unguarded collision silently drops the Add entirely.
                // Probe upward from the same starting point until a free
                // name is found.
                let mut n = self.sheets.len() + 1;
                let mut new_name = format!("sheet{n}");
                while self.sheets.contains_key(&new_name) {
                    n += 1;
                    new_name = format!("sheet{n}");
                }
                self.ensure_sheet(&new_name);
                self.assign_new_sheet_code_name(&new_name);
            }
            Stmt::SheetsDelete { sheet } => {
                let (key, display) = self.resolve_sheet_expr(sheet)?;
                self.remove_sheet(&key, &display)?;
            }
            Stmt::SheetProtection {
                sheet,
                protect,
                ui_only,
            } => {
                let (key, display) = self.resolve_sheet_expr(sheet)?;
                self.require_sheet_exists(&display, &key)?;
                if *protect {
                    // UserInterfaceOnly:=True means real Excel blocks manual
                    // UI edits but not macro writes — since elixcee has no
                    // UI to block, that leaves the sheet macro-writable.
                    let ui_only = match ui_only {
                        Some(e) => is_truthy(&self.eval_expr(e)?),
                        None => false,
                    };
                    if !ui_only {
                        self.protected_sheets.insert(key);
                    }
                } else {
                    self.protected_sheets.remove(&key);
                }
            }
            _ => unreachable!("not a sheet statement"),
        }
        Ok(())
    }
}
