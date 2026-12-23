//! Statement execution: range statements.

use super::*;

impl Vm {
    pub(super) fn exec_range_stmt(&mut self, stmt: &Stmt) -> Result<(), String> {
        match stmt {
            Stmt::RangeName { addr, name } => {
                self.named_ranges.insert(name.to_lowercase(), addr.clone());
            }
            Stmt::RangeWrite {
                addr,
                is_formula,
                value,
            } => {
                let active = self.active_sheet.clone();
                self.check_sheet_not_protected(&active, &active)?;
                let v = self.eval_expr(value)?;
                self.check_variant_budget(&v)?;
                let ((r1, c1), (r2, c2)) = self
                    .resolve_range_addr(addr)
                    .ok_or_else(|| format!("RangeWrite: invalid address '{}'", addr))?;
                if *is_formula {
                    let s = vba_to_str(&v);
                    self.check_area_cells(Rect {
                        start_row: r1,
                        start_col: c1,
                        end_row: r2,
                        end_col: c2,
                    })?;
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
                    result?;
                    self.dispatch_worksheet_change_after_range_write(
                        &active,
                        Rect {
                            start_row: r1,
                            start_col: c1,
                            end_row: r2,
                            end_col: c2,
                        },
                    )?;
                } else {
                    let sheet = self.active_sheet.clone();
                    self.set_scalar_range_on_sheet(
                        &sheet,
                        Rect {
                            start_row: r1,
                            start_col: c1,
                            end_row: r2,
                            end_col: c2,
                        },
                        &v,
                    )?;
                }
            }
            Stmt::RangeClear {
                addr,
                contents_only,
            } => {
                let ((r1, c1), (r2, c2)) = self
                    .resolve_range_addr(addr)
                    .ok_or_else(|| format!("RangeClear: invalid address '{}'", addr))?;
                let sheet = self.active_sheet.clone();
                self.clear_range_on_sheet(
                    &sheet,
                    Rect {
                        start_row: r1,
                        start_col: c1,
                        end_row: r2,
                        end_col: c2,
                    },
                    *contents_only,
                )?;
            }
            Stmt::RangeOffsetWrite {
                addr,
                row_off,
                col_off,
                value,
            } => {
                let active = self.active_sheet.clone();
                self.check_sheet_not_protected(&active, &active)?;
                let v = self.eval_expr(value)?;
                let (base_r, base_c) = parse_cell_addr(addr)
                    .ok_or_else(|| format!("RangeOffsetWrite: invalid address '{}'", addr))?;
                let ro = to_f64(&self.eval_expr(row_off)?)? as i64;
                let co = to_f64(&self.eval_expr(col_off)?)? as i64;
                let row = base_r as i64 + ro;
                let col = base_c as i64 + co;
                if !(1..=u32::MAX as i64).contains(&row) || !(1..=u32::MAX as i64).contains(&col) {
                    return Err(
                        "RangeOffsetWrite: offset resolves outside worksheet coordinates"
                            .to_string(),
                    );
                }
                self.set_cell_value_on_sheet(&active, row as u32, col as u32, v)?;
            }
            Stmt::RangeDelete { addr, axis } => {
                let active = self.active_sheet.clone();
                self.check_sheet_not_protected(&active, &active)?;
                // `Range("A:C")` / `Range("2:3")` -- a whole-column/-row address
                // names its own axis, whatever qualifier came with it.
                if let Some((axis, start, count)) = parse_whole_line_spec(addr) {
                    return self.delete_or_insert_lines(axis, start, count, true);
                }
                let ((r1, c1), (r2, c2)) = self
                    .resolve_range_addr(addr)
                    .ok_or_else(|| format!("RangeDelete: invalid address '{}'", addr))?;
                match axis {
                    Axis::Row => self.delete_rows(r1, r2 - r1 + 1)?,
                    Axis::Column => self.delete_cols(c1, c2 - c1 + 1)?,
                }
            }
            Stmt::RangeInsert { addr, axis } => {
                let active = self.active_sheet.clone();
                self.check_sheet_not_protected(&active, &active)?;
                if let Some((axis, start, count)) = parse_whole_line_spec(addr) {
                    return self.delete_or_insert_lines(axis, start, count, false);
                }
                let ((r1, c1), (r2, c2)) = self
                    .resolve_range_addr(addr)
                    .ok_or_else(|| format!("RangeInsert: invalid address '{}'", addr))?;
                match axis {
                    Axis::Row => self.insert_rows(r1, r2 - r1 + 1)?,
                    Axis::Column => self.insert_cols(c1, c2 - c1 + 1)?,
                }
            }
            Stmt::RowColDelete { axis, index } => {
                let active = self.active_sheet.clone();
                self.check_sheet_not_protected(&active, &active)?;
                let (start, count) = self.resolve_row_col_index(*axis, index, "RowColDelete")?;
                return self.delete_or_insert_lines(*axis, start, count, true);
            }
            Stmt::RowColInsert { axis, index } => {
                let active = self.active_sheet.clone();
                self.check_sheet_not_protected(&active, &active)?;
                let (start, count) = self.resolve_row_col_index(*axis, index, "RowColInsert")?;
                return self.delete_or_insert_lines(*axis, start, count, false);
            }
            Stmt::SheetRowColEdit {
                sheet,
                axis,
                index,
                delete,
            } => {
                let (key, display) = self.resolve_sheet_expr(sheet)?;
                self.check_strict_sheet_exists(&display, &key)?;
                if !self.sheets.contains_key(&key) {
                    return Err(format!("Sheets(\"{}\"): no such sheet", display));
                }
                self.check_sheet_not_protected(&key, &display)?;
                let (start, count) = self.resolve_row_col_index(*axis, index, "SheetRowColEdit")?;
                match (axis, delete) {
                    (Axis::Row, true) => self.delete_rows_on_sheet(&key, start, count)?,
                    (Axis::Column, true) => self.delete_cols_on_sheet(&key, start, count)?,
                    (Axis::Row, false) => self.insert_rows_on_sheet(&key, start, count)?,
                    (Axis::Column, false) => self.insert_cols_on_sheet(&key, start, count)?,
                }
            }
            Stmt::RangeSort { addr, args } => {
                let ((r1, c1), (r2, c2)) = self
                    .resolve_range_addr(addr)
                    .ok_or_else(|| format!("RangeSort: invalid address '{}'", addr))?;
                let range = RangeRef::single(
                    self.active_sheet.clone(),
                    Rect {
                        start_row: r1,
                        start_col: c1,
                        end_row: r2,
                        end_col: c2,
                    },
                );
                self.range_sort(range, args)?;
            }
            Stmt::RangeAutoFilter { addr, args } => {
                let active = self.active_sheet.clone();
                let ((r1, c1), (r2, c2)) = self
                    .resolve_range_addr(addr)
                    .ok_or_else(|| format!("RangeAutoFilter: invalid address '{}'", addr))?;
                let range = RangeRef::single(
                    active,
                    Rect {
                        start_row: r1,
                        start_col: c1,
                        end_row: r2,
                        end_col: c2,
                    },
                );
                return self.range_autofilter(range, args);
            }
            Stmt::RangeCopy { src, dst } => {
                let areas = self
                    .resolve_multi_area_addr(src)
                    .ok_or_else(|| format!("RangeCopy: invalid source range '{}'", src))?;
                // `resolve_multi_area_addr` never returns `Some(vec![])` — every
                // comma-separated piece (at least 1) must itself parse.
                let sheet = self.active_sheet.clone();
                self.copy_areas_to_clipboard(sheet, areas, src.clone());
                if let Some(dst_addr) = dst {
                    self.do_paste(dst_addr, false)?;
                }
            }
            Stmt::RangeObjectCopy { var, dst } => {
                self.require_live_object(var)?;
                let obj = self
                    .object_variable_ref(var)
                    .ok_or_else(|| format!("'{}' is Nothing — Set was never called", var))?;
                let r = expect_range_ref(obj, "Copy")?;
                let display = format!("<{}>", var);
                self.copy_areas_to_clipboard(r.sheet, r.areas, display);
                if let Some(dst_addr) = dst {
                    self.do_paste(dst_addr, false)?;
                }
            }
            Stmt::RangePaste {
                dest_addr,
                transpose,
            } => {
                let t = match transpose {
                    Some(e) => is_truthy(&self.eval_expr(e)?),
                    None => false,
                };
                self.do_paste(dest_addr, t)?;
            }
            Stmt::SheetRangePaste { sheet, dest_addr } => {
                let (key, display) = self.resolve_sheet_expr(sheet)?;
                self.check_strict_sheet_exists(&display, &key)?;
                let prev = self.active_sheet.clone();
                if !self.strict_resolution {
                    self.ensure_sheet(&key);
                }
                self.active_sheet = key;
                self.cell_index_dirty = true;
                let result = self.do_paste(dest_addr, false);
                self.active_sheet = prev;
                self.cell_index_dirty = true;
                result?;
            }
            _ => unreachable!("not a range statement"),
        }
        Ok(())
    }
}
