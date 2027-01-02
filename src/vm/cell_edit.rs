//! Single-cell and range value edits.

use super::*;

impl Vm {
    pub fn get_cell(&self, row: u32, col: u32) -> Variant {
        self.cells()
            .get(&(row, col))
            .map(|c| c.value.clone())
            .unwrap_or(Variant::Empty)
    }

    /// A cell of the active sheet as a macro's `.Value` reads it.
    pub(super) fn read_cell(&self, row: u32, col: u32) -> Variant {
        self.as_formatted(&self.0.active_sheet, (row, col), self.get_cell(row, col))
    }

    /// Store a scalar cell value through the same edit, spill, and dependency
    /// invalidation path used by formula-aware VM edits.
    pub fn set_cell_value(&mut self, row: u32, col: u32, value: Variant) -> Result<(), String> {
        let active = self.0.active_sheet.clone();
        self.set_cell_value_on_sheet(&active, row, col, value)
    }

    pub(super) fn set_cell_value_on_sheet(
        &mut self,
        sheet: &str,
        row: u32,
        col: u32,
        value: Variant,
    ) -> Result<(), String> {
        validate_cell_coordinates(row, col)?;
        self.check_sheet_not_protected(sheet, sheet)?;
        self.check_variant_budget(&value)?;
        self.charge_retained(&value)?;
        if self.write_as_formula(sheet, Rect::cell(row, col), &value)? {
            return Ok(());
        }
        let value = self
            .cell_input(sheet, Rect::cell(row, col), &value)
            .unwrap_or(value);
        let value = self.keep_currency(sheet, row, col, value);
        let value = worksheet_scalar(value);
        self.record_cell_edit_history(
            sheet,
            Rect {
                start_row: row,
                start_col: col,
                end_row: row,
                end_col: col,
            },
        );
        self.drop_rich_text_in(sheet, (row, col), (row, col));
        let mut spill_changed = Vec::new();
        self.clear_spill_for_anchor(sheet, (row, col), &mut spill_changed);
        let keep_plan = spill_changed.is_empty() && self.track_value_edit(sheet, (row, col));
        // Macro reads recalculate only sheets marked here. No key allocation
        // when the sheet is already marked: a macro writes cells one at a time.
        if !self.0.xl.recalc_pending.contains(sheet) {
            self.0.xl.recalc_pending.insert(sheet.to_string());
        }
        if !keep_plan {
            self.0.xl.formula_plan.remove(sheet);
            self.0.xl.formula_dirty_cells.remove(sheet);
        }
        self.sheet_cells_mut(sheet)
            .ok_or_else(|| format!("sheet '{}' not found", sheet))?
            .insert(
                (row, col),
                CellContent {
                    formula: None,
                    value,
                },
            );
        if let Some(asts) = self.0.xl.formula_ast_cache.get_mut(sheet) {
            asts.remove(&(row, col));
        }
        if let Some(dirty) = self.0.xl.workbook_formula_dirty.get_mut(sheet) {
            dirty.extend(spill_changed);
            dirty.insert((row, col));
        } else {
            let mut dirty: HashSet<_> = spill_changed.into_iter().collect();
            dirty.insert((row, col));
            self.0
                .xl
                .workbook_formula_dirty
                .insert(sheet.to_string(), dirty);
        }
        self.0.xl.workbook_formula_tracking_valid = true;
        self.0.xl.workbook_formula_structure_dirty |= !keep_plan;
        if keep_plan {
            self.mark_formula_dependents(sheet, &[(row, col)]);
        }
        if self.tracing() {
            let span = self.0.vba.current_span;
            self.record_trace("cell_change", span, format!("{}!R{}C{}", sheet, row, col));
        }
        self.dispatch_worksheet_change_after_range_write(
            sheet,
            Rect {
                start_row: row,
                start_col: col,
                end_row: row,
                end_col: col,
            },
        )
    }

    /// Whether the sheet's dependency plan stays valid when a value is written
    /// to `position`, so the next recalculation can evaluate only the cells
    /// that depend on it.
    fn track_value_edit(&mut self, sheet: &str, position: (u32, u32)) -> bool {
        /// Each tracked edit scans every range reference, so a macro writing
        /// many cells stops tracking and rebuilds the plan once instead.
        const MAX_TRACKED_EDITS: u32 = 64;
        if self
            .0
            .xl
            .spill_rects
            .get(sheet)
            .is_some_and(|r| !r.is_empty())
        {
            return false;
        }
        let Some(plan) = self.0.xl.formula_plan.get_mut(sheet) else {
            return false;
        };
        if !plan.value_edit_safe
            || plan.tracked_edits >= MAX_TRACKED_EDITS
            || plan.position_to_index.contains_key(&position)
            || self
                .0
                .xl
                .sheets
                .get(sheet)
                .and_then(|cells| cells.get(&position))
                .is_some_and(|cell| cell.formula.is_some())
        {
            return false;
        }
        plan.tracked_edits += 1;
        true
    }

    pub(super) fn set_scalar_range_on_sheet(
        &mut self,
        sheet: &str,
        area: Rect,
        value: &Variant,
    ) -> Result<(), String> {
        self.check_sheet_not_protected(sheet, sheet)?;
        self.check_variant_budget(value)?;
        self.check_area_cells(area)?;
        // Every cell gets its own copy of the handle, but a large array
        // source is stored once.
        self.charge_retained(value)?;
        // A cell cannot hold Null: `Range.Value = Null` leaves it empty in Excel
        let value = if matches!(value, Variant::Null) {
            &Variant::Empty
        } else {
            value
        };
        // `Range("A1:C2").Value = arr`: a VBA array is laid over the range
        // the way Excel does it (see `vba_array_cells`).
        let spread;
        let value = match value {
            Variant::VbaArray(array) => {
                spread = Variant::Array((vba_array_cells(array, area)?).into());
                &spread
            }
            _ => value,
        };
        if self.write_as_formula(sheet, area, value)? {
            return Ok(());
        }
        let typed = self.cell_input(sheet, area, value);
        let value = typed.as_ref().unwrap_or(value);
        let rounded = self.keep_currency_in(sheet, area, value);
        let value = rounded.as_ref().unwrap_or(value);
        let incoming = match value {
            Variant::Array(values) => {
                let expected = area.rows() as usize * area.cols() as usize;
                if values.len() != expected {
                    return Err(format!(
                        "Range.Value: array shape mismatch ({} values for {}x{} range)",
                        values.len(),
                        area.rows(),
                        area.cols()
                    ));
                }
                Some(values.as_slice())
            }
            _ => None,
        };
        let span = self.0.vba.current_span;
        self.record_trace(
            "cell_change",
            span,
            format!(
                "{}!R{}C{}:R{}C{}",
                sheet, area.start_row, area.start_col, area.end_row, area.end_col
            ),
        );
        self.record_cell_edit_history(sheet, area);
        let mut spill_changed = Vec::new();
        if self
            .0
            .xl
            .spill_rects
            .get(sheet)
            .is_some_and(|r| !r.is_empty())
        {
            for row in area.start_row..=area.end_row {
                for col in area.start_col..=area.end_col {
                    self.clear_spill_for_anchor(sheet, (row, col), &mut spill_changed);
                }
            }
        }
        self.0.xl.formula_plan.remove(sheet);
        self.0.xl.recalc_pending.insert(sheet.to_string());
        self.0.xl.formula_dirty_cells.remove(sheet);
        // Each map is looked up once, not once a cell.
        let cells = self
            .sheet_cells_mut(sheet)
            .ok_or_else(|| format!("sheet '{}' not found", sheet))?;
        let mut array_index = 0;
        let mut next = || CellContent {
            formula: None,
            value: worksheet_scalar(match incoming {
                Some(values) => {
                    array_index += 1;
                    values[array_index - 1].clone()
                }
                None => value.clone(),
            }),
        };
        for row in area.start_row..=area.end_row {
            // A row written before is overwritten in place.
            if !cells.replace_run(row, area.start_col, area.cols(), &mut next) {
                for col in area.start_col..=area.end_col {
                    cells.insert((row, col), next());
                }
            }
        }
        if let Some(asts) = self.0.xl.formula_ast_cache.get_mut(sheet) {
            asts.retain(|&(row, col), _| !rect_has_cell(area, row, col));
        }
        let dirty = self
            .0
            .xl
            .workbook_formula_dirty
            .entry(sheet.to_string())
            .or_default();
        // The structure flag set below makes the next workbook recalculation
        // a full one, so a large area need not be remembered cell by cell.
        if u64::from(area.rows()) * u64::from(area.cols()) <= 4096 {
            for row in area.start_row..=area.end_row {
                dirty.extend((area.start_col..=area.end_col).map(|col| (row, col)));
            }
        }
        dirty.extend(spill_changed);
        self.0.xl.workbook_formula_tracking_valid = true;
        self.0.xl.workbook_formula_structure_dirty = true;
        self.dispatch_worksheet_change_after_range_write(sheet, area)
    }

    pub(super) fn clear_range_on_sheet(
        &mut self,
        sheet: &str,
        area: Rect,
        contents_only: bool,
    ) -> Result<(), String> {
        self.check_sheet_not_protected(sheet, sheet)?;
        // Only occupied cells need visiting: `Cells.ClearContents` must not
        // walk all 17 billion cells of the grid. Metadata below is cleared
        // by `area` itself.
        let Some(cells) = self.get_sheet_cells(sheet) else {
            return Err(format!("sheet '{}' not found", sheet));
        };
        let cell_area = cells
            .iter_in(
                (area.start_row, area.start_col),
                (area.end_row, area.end_col),
            )
            .fold(None::<Rect>, |bounds, (&(row, col), _)| {
                Some(bounds.map_or(
                    Rect {
                        start_row: row,
                        start_col: col,
                        end_row: row,
                        end_col: col,
                    },
                    |rect| Rect {
                        start_row: rect.start_row.min(row),
                        start_col: rect.start_col.min(col),
                        end_row: rect.end_row.max(row),
                        end_col: rect.end_col.max(col),
                    },
                ))
            });
        // No occupied cell in the area: `(1, 0)` gives an empty range.
        let (row_lo, row_hi, col_lo, col_hi) = cell_area.map_or((1, 0, 1, 0), |rect| {
            (rect.start_row, rect.end_row, rect.start_col, rect.end_col)
        });
        let cell_rows = row_lo..=row_hi;
        let cell_cols = col_lo..=col_hi;
        self.record_cell_edit_history(
            sheet,
            Rect {
                start_row: row_lo,
                start_col: col_lo,
                end_row: row_hi,
                end_col: col_hi,
            },
        );
        let mut spill_changed = Vec::new();
        if self
            .0
            .xl
            .spill_rects
            .get(sheet)
            .is_some_and(|rects| !rects.is_empty())
        {
            for row in cell_rows.clone() {
                for col in cell_cols.clone() {
                    self.clear_spill_for_anchor(sheet, (row, col), &mut spill_changed);
                }
            }
        }
        self.0.xl.formula_plan.remove(sheet);
        self.0.xl.recalc_pending.insert(sheet.to_string());
        self.0.xl.formula_dirty_cells.remove(sheet);
        // Each map is looked up once, not once a cell.
        let Some(cells) = self.sheet_cells_mut(sheet) else {
            return Err(format!("sheet '{}' not found", sheet));
        };
        for row in cell_rows.clone() {
            for col in cell_cols.clone() {
                cells.remove(&(row, col));
            }
        }
        if let Some(asts) = self.0.xl.formula_ast_cache.get_mut(sheet)
            && !asts.is_empty()
        {
            asts.retain(|&(row, col), _| !rect_has_cell(area, row, col));
        }
        let dirty = self
            .0
            .xl
            .workbook_formula_dirty
            .entry(sheet.to_string())
            .or_default();
        // As for a range write: the structure flag set below makes the next
        // workbook recalculation a full one, so a large area need not be
        // remembered cell by cell.
        if (cell_rows.clone().count() as u64) * (cell_cols.clone().count() as u64) <= 4096 {
            for row in cell_rows {
                dirty.extend(cell_cols.clone().map(|col| (row, col)));
            }
        }
        dirty.extend(spill_changed);
        self.0
            .xl
            .cell_tile_cache
            .lock()
            .expect("cell tile cache mutex poisoned")
            .remove(sheet);
        self.0.xl.workbook_formula_tracking_valid = true;
        self.0.xl.workbook_formula_structure_dirty = true;
        if !contents_only {
            self.drop_formats(sheet, area);
            if let Some(comments) = self.0.xl.comment_cells.get_mut(sheet) {
                comments.retain(|&(row, col)| !rect_has_cell(area, row, col));
            }
            // `Range.Clear` also deletes the notes, so the saved file must too.
            let cleared: Vec<(u32, u32)> = self
                .comments_on_sheet(sheet)
                .into_iter()
                .map(|(pos, _)| pos)
                .filter(|&(row, col)| rect_has_cell(area, row, col))
                .collect();
            for (row, col) in cleared {
                self.set_comment_on_sheet(sheet, row, col, None);
            }
        }
        self.dispatch_worksheet_change_after_range_write(sheet, area)
    }

    fn drop_formats(&mut self, sheet: &str, area: Rect) {
        if let Some(formats) = self.0.xl.cell_number_formats.get_mut(sheet) {
            formats.retain(|&(row, col), _| !rect_has_cell(area, row, col));
        }
        if let Some(formats) = self.0.xl.pending_number_formats.get_mut(sheet) {
            formats.retain(|&(row, col), _| !rect_has_cell(area, row, col));
        }
        if let Some(attrs) = self.0.xl.pending_style_attrs.get_mut(sheet) {
            attrs.retain(|&(row, col), _| !rect_has_cell(area, row, col));
        }
        if let Some(copies) = self.0.xl.pending_style_copies.get_mut(sheet) {
            copies.retain(|&(row, col), _| !rect_has_cell(area, row, col));
        }
    }

    /// `Range.ClearFormats`: values and formulas stay.
    pub(super) fn clear_formats_on_sheet(&mut self, sheet: &str, area: Rect) -> Result<(), String> {
        self.check_sheet_not_protected(sheet, sheet)?;
        self.record_cell_edit_history(sheet, area);
        self.drop_formats(sheet, area);
        self.0
            .xl
            .cell_tile_cache
            .lock()
            .expect("cell tile cache mutex poisoned")
            .remove(sheet);
        Ok(())
    }

    /// Writes one formula into every cell of `area` on the active sheet,
    /// moving its relative references with each cell as Excel does.
    /// `r1c1` formulas are read relative to each cell instead.
    pub(super) fn fill_formula(&mut self, area: Rect, formula: &str) -> Result<(), String> {
        let r1c1 = formula.strip_prefix(R1C1_MARK);
        for row in area.start_row..=area.end_row {
            for col in area.start_col..=area.end_col {
                let moved = match r1c1 {
                    Some(text) => Some(r1c1_to_a1(text, row, col)),
                    None => formula::offset_relative_references(
                        formula,
                        i64::from(row - area.start_row),
                        i64::from(col - area.start_col),
                    )
                    .unwrap_or(None),
                };
                self.set_cell_formula(row, col, moved.as_deref().unwrap_or(formula))?;
            }
        }
        Ok(())
    }

    /// The active sheet's resolved number-format code for a cell (GitHub #4), e.g.
    /// `"m/d/yyyy"` for a date-formatted cell -- `None` for a cell with no format, the
    /// General format, or a sheet built purely in-VBA/loaded from `.ods`. Letting a
    /// caller do the serial-number-to-date conversion itself (rather than this VM
    /// guessing and changing `get_cell`'s return type) matches the reporter's own
    /// stated preference and avoids a breaking change to `get_cell`.
    /// [`get_cell_number_format`](Self::get_cell_number_format) on sheet `key`.
    pub fn cell_number_format_on_sheet(&self, key: &str, row: u32, col: u32) -> Option<&str> {
        self.0
            .xl
            .cell_number_formats
            .get(key)?
            .get(&(row, col))
            .map(String::as_str)
    }

    pub fn get_cell_number_format(&self, row: u32, col: u32) -> Option<&str> {
        self.sheet_cell_number_format(&self.0.active_sheet, row, col)
    }

    /// The explicit number format of a cell on the sheet with key `sheet`.
    pub fn sheet_cell_number_format(&self, sheet: &str, row: u32, col: u32) -> Option<&str> {
        self.0
            .xl
            .cell_number_formats
            .get(sheet)?
            .get(&(row, col))
            .map(String::as_str)
    }

    /// Every explicit cell number format of the sheet with key `sheet`.
    #[cfg(feature = "python")]
    pub(crate) fn sheet_number_formats(
        &self,
        sheet: &str,
    ) -> impl Iterator<Item = (&(u32, u32), &String)> {
        self.0
            .xl
            .cell_number_formats
            .get(sheet)
            .into_iter()
            .flatten()
    }

    /// The value a formula shows right after it is written: evaluated on the
    /// active sheet, or `Empty` until the next workbook recalculation when it
    /// reads another sheet (reading the active sheet would mislead).
    pub(super) fn formula_initial_value(
        &self,
        expr: &formula::FormulaExpr,
        row: u32,
        col: u32,
    ) -> Result<Variant, String> {
        if formula::references_another_sheet(expr) {
            return Ok(Variant::Empty);
        }
        let _hidden = self.hidden_rows_guard(&self.0.active_sheet);
        let sheet_number = self
            .0
            .xl
            .sheet_order
            .iter()
            .position(|name| name == &self.0.active_sheet)
            .map_or(1, |index| index + 1);
        formula::with_locale(self.0.vba.formula_locale, || {
            formula::with_deadline(self.0.deadline, || {
                formula::with_sheet_context(sheet_number, self.0.xl.sheet_order.len(), || {
                    formula::with_caller_cell(row, col, || {
                        formula::evaluate_formula(expr, self.cells())
                    })
                })
            })
        })
    }

    /// Adds a new formula to the sheet's dependency plan instead of dropping
    /// the plan, so a macro that writes a formula and then reads a cell does not
    /// rebuild it for every formula. Only for a formula no other formula reads:
    /// it can then be evaluated last without reordering anything.
    fn extend_formula_plan(
        &mut self,
        sheet: &str,
        position: (u32, u32),
        expr: &formula::FormulaExpr,
    ) -> bool {
        if self
            .0
            .xl
            .spill_rects
            .get(sheet)
            .is_some_and(|r| !r.is_empty())
            || formula::references_another_sheet(expr)
            || !reads_only_its_references(expr)
        {
            return false;
        }
        let Some(plan) = self.0.xl.formula_plan.get_mut(sheet) else {
            return false;
        };
        let covers = |&(r1, c1, r2, c2): &(u32, u32, u32, u32)| {
            r1 <= position.0 && position.0 <= r2 && c1 <= position.1 && position.1 <= c2
        };
        if !plan.value_edit_safe
            || plan.position_to_index.contains_key(&position)
            || plan.reverse.contains_key(&position)
            || plan.range_dependents.iter().any(|(range, _)| covers(range))
        {
            return false;
        }
        let mut refs = Vec::new();
        let mut ranges = Vec::new();
        collect_direct_formula_inputs(expr, &mut refs, &mut ranges);
        if refs.contains(&position) || ranges.iter().any(covers) {
            return false;
        }
        refs.sort_unstable();
        refs.dedup();
        let index = plan.cells.len();
        plan.cells
            .push((position.0, position.1, std::sync::Arc::new(expr.clone())));
        plan.order.push(index);
        plan.position_to_index.insert(position, index);
        for reference in refs {
            plan.reverse.entry(reference).or_default().push(index);
        }
        plan.range_dependents
            .extend(ranges.into_iter().map(|range| (range, index)));
        self.0
            .xl
            .formula_dirty_cells
            .entry(sheet.to_string())
            .or_default()
            .insert(position);
        true
    }

    pub fn set_cell_formula(&mut self, row: u32, col: u32, formula: &str) -> Result<(), String> {
        validate_cell_coordinates(row, col)?;
        let active = self.0.active_sheet.clone();
        self.check_sheet_not_protected(&active, &active)?;
        let (expr, structured) = match formula::parse(formula) {
            Ok(expr) => (Some(expr), false),
            // `=SUM(Sales[Amount])`: table syntax the cell parser doesn't
            // read. Accept it when it resolves against this workbook's tables
            // and let workbook recalculation (which rewrites it) compute it.
            Err(error) => {
                let (ranges, _) = self.structured_formula_ranges();
                let normalized = formula::normalize_structured_refs(formula, &ranges, &active, row);
                if normalized == formula || formula::parse(&normalized).is_err() {
                    return Err(error);
                }
                (None, true)
            }
        };
        let value = if let Some(expr) = expr.as_ref().filter(|_| !structured) {
            self.formula_initial_value(expr, row, col)?
        } else {
            Variant::Empty
        };
        self.check_variant_budget(&value)?;
        if let Some(cells) = self.0.xl.sheets.get_mut(&active)
            && cells.implicit_intersection
        {
            // A formula set here is evaluated as a dynamic array formula.
            cells.array_formulas.insert((row, col));
        }
        self.record_cell_edit_history(
            &active,
            Rect {
                start_row: row,
                start_col: col,
                end_row: row,
                end_col: col,
            },
        );
        let mut spill_changed = Vec::new();
        self.clear_spill_for_anchor(&active, (row, col), &mut spill_changed);
        let extended = spill_changed.is_empty()
            && expr
                .as_ref()
                .is_some_and(|expr| self.extend_formula_plan(&active, (row, col), expr));
        if !extended {
            self.0.xl.formula_plan.remove(&active);
            self.0.xl.formula_dirty_cells.remove(&active);
        }
        self.0.xl.recalc_pending.insert(active.to_string());
        let source = formula.to_string();
        self.0.xl.formula_cells_present = true;
        self.cells_mut().insert(
            (row, col),
            CellContent {
                formula: Some(source.clone()),
                value,
            },
        );
        self.0
            .xl
            .formula_ast_cache
            .entry(active)
            .or_default()
            .insert((row, col), (source, expr.map(std::sync::Arc::new)));
        self.0
            .xl
            .workbook_formula_dirty
            .entry(self.0.active_sheet.clone())
            .or_default()
            .extend(spill_changed.iter().copied());
        self.0
            .xl
            .workbook_formula_dirty
            .entry(self.0.active_sheet.clone())
            .or_default()
            .insert((row, col));
        self.0.xl.workbook_formula_tracking_valid = true;
        self.0.xl.workbook_formula_structure_dirty = true;
        self.dispatch_worksheet_change_after_range_write(
            &self.0.active_sheet.clone(),
            Rect {
                start_row: row,
                start_col: col,
                end_row: row,
                end_col: col,
            },
        )?;
        if structured {
            self.recalculate_all()?;
        }
        Ok(())
    }

    /// Register a simple A1 range scoped to one worksheet for workbook formula evaluation.
    /// Dynamic names and structured references remain outside this bounded API.
    pub fn set_sheet_named_range(
        &mut self,
        sheet: &str,
        name: &str,
        address: &str,
    ) -> Result<(), String> {
        let sheet_key = sheet.to_ascii_lowercase();
        if !self.0.xl.sheets.contains_key(&sheet_key) {
            return Err(format!("Sheet '{}' not found", sheet));
        }
        if name.trim().is_empty() {
            return Err("named range name must not be empty".to_string());
        }
        if parse_range_addr(address).is_none() {
            return Err(format!("invalid named range address: {address}"));
        }
        self.0
            .xl
            .scoped_named_ranges
            .entry(sheet_key)
            .or_default()
            .insert(name.to_ascii_lowercase(), address.to_string());
        self.0.xl.workbook_formula_structure_dirty = true;
        Ok(())
    }
}

/// The format Excel gives a cell that a macro writes a `Currency` to.
const CURRENCY_FORMAT: &str = "$#,##0.00_);($#,##0.00)";

impl Vm {
    /// With Excel compatibility on, a `Currency` written to an unformatted
    /// cell gives it a currency format, which `.Value` then reads back as
    /// `Currency`. The cell itself holds a number, as in Excel.
    fn keep_currency(&mut self, sheet: &str, row: u32, col: u32, value: Variant) -> Variant {
        match value {
            Variant::Currency(scaled)
                if self.0.vba.excel_compat
                    && self.cell_number_format_on_sheet(sheet, row, col).is_none() =>
            {
                self.set_number_format_on_sheet(sheet, row, col, row, col, CURRENCY_FORMAT);
                // Excel stores what the format shows: whole cents.
                Variant::Currency((scaled as f64 / 100.0).round_ties_even() as i64 * 100)
            }
            other => other,
        }
    }

    /// `.Value = "=A1*2"` enters a formula, as typing it would. True when
    /// `value` was such a text and has been written.
    fn write_as_formula(
        &mut self,
        sheet: &str,
        area: Rect,
        value: &Variant,
    ) -> Result<bool, String> {
        let formula = match value {
            Variant::Str(text) if text.len() > 1 && text.starts_with('=') => text,
            _ => return Ok(false),
        };
        if !self.0.vba.excel_compat || self.0.vba.call_stack.is_empty() {
            return Ok(false);
        }
        if self.cell_number_format_on_sheet(sheet, area.start_row, area.start_col) == Some("@") {
            return Ok(false);
        }
        let previous = std::mem::replace(&mut self.0.active_sheet, sheet.to_string());
        let result = self.fill_formula(area, formula);
        self.0.active_sheet = previous;
        result.map(|()| true)
    }

    /// [`Self::keep_currency`] for a write of `value` over `area`: the value
    /// to store instead, when any of it changed.
    fn keep_currency_in(&mut self, sheet: &str, area: Rect, value: &Variant) -> Option<Variant> {
        let values = match value {
            Variant::Array(values) => values.as_slice(),
            scalar => std::slice::from_ref(scalar),
        };
        if !self.0.vba.excel_compat || !values.iter().any(|v| matches!(v, Variant::Currency(_))) {
            return None;
        }
        let mut stored = values.to_vec();
        let mut index = 0;
        for row in area.start_row..=area.end_row {
            for col in area.start_col..=area.end_col {
                let at = index % values.len();
                stored[at] = self.keep_currency(sheet, row, col, values[at].clone());
                index += 1;
            }
        }
        match value {
            Variant::Array(_) => Some(Variant::Array(stored.into())),
            _ => stored.pop(),
        }
    }

    /// `value` of a cell as `.Value` returns it under Excel compatibility.
    pub(super) fn as_formatted(&self, sheet: &str, at: (u32, u32), value: Variant) -> Variant {
        let currency = self.0.vba.excel_compat
            && matches!(value, Variant::Float(_) | Variant::Integer(_))
            && self
                .cell_number_format_on_sheet(sheet, at.0, at.1)
                .is_some_and(|format| format.contains("$#"));
        match value {
            Variant::Float(n) if currency => Variant::Currency((n * 10_000.0).round() as i64),
            Variant::Integer(n) if currency => Variant::Currency(n.saturating_mul(10_000)),
            // A cell's number is a Double in Excel.
            Variant::Integer(n) if self.0.vba.excel_compat && !self.0.vba.call_stack.is_empty() => {
                Variant::Float(n as f64)
            }
            other => other,
        }
    }
}

// Worksheets store binary numbers and blanks. Currency and Null are VBA subtypes.
fn worksheet_scalar(value: Variant) -> Variant {
    match value {
        Variant::Currency(value) => Variant::Float(elixcee_types::currency_to_f64(value)),
        Variant::Null => Variant::Empty,
        other => other,
    }
}

/// Marks text that `Range.FormulaR1C1` wrote, for [`Vm::fill_formula`].
pub(super) use elixcee_vba::vm::R1C1_MARK;

/// `=RC[-1]*1.1` written for the cell at (`row`, `col`) in A1 style.
/// Text in quotes and names that only look like references stay.
fn r1c1_to_a1(formula: &str, row: u32, col: u32) -> String {
    let chars: Vec<char> = formula.chars().collect();
    let mut out = String::with_capacity(formula.len());
    let mut quote = None;
    let mut i = 0;
    let part = |at: &mut usize, axis: char, base: u32| -> Option<(i64, bool)> {
        if !chars.get(*at)?.eq_ignore_ascii_case(&axis) {
            return None;
        }
        *at += 1;
        let relative = chars.get(*at) == Some(&'[');
        if relative {
            *at += 1;
        }
        let start = *at;
        while chars
            .get(*at)
            .is_some_and(|c| c.is_ascii_digit() || (relative && *c == '-'))
        {
            *at += 1;
        }
        let number: Option<i64> = chars[start..*at].iter().collect::<String>().parse().ok();
        if relative {
            if chars.get(*at) != Some(&']') {
                return None;
            }
            *at += 1;
            Some((i64::from(base) + number?, false))
        } else {
            Some(number.map_or((i64::from(base), false), |n| (n, true)))
        }
    };
    let word = |c: char| c.is_alphanumeric() || c == '_' || c == '.';
    while i < chars.len() {
        let c = chars[i];
        if let Some(open) = quote {
            if c == open {
                quote = None;
            }
        } else if c == '"' || c == '\'' {
            quote = Some(c);
        } else if c.eq_ignore_ascii_case(&'r') && (i == 0 || !word(chars[i - 1])) {
            let mut at = i;
            if let Some((r, abs_row)) = part(&mut at, 'r', row)
                && let Some((c, abs_col)) = part(&mut at, 'c', col)
                && chars
                    .get(at)
                    .is_none_or(|next| !word(*next) && *next != '(')
                && let (Ok(r), Ok(c)) = (u32::try_from(r), u32::try_from(c))
                && r >= 1
                && c >= 1
            {
                if abs_col {
                    out.push('$');
                }
                out.push_str(&column_letters(c));
                if abs_row {
                    out.push('$');
                }
                out.push_str(&r.to_string());
                i = at;
                continue;
            }
        }
        out.push(c);
        i += 1;
    }
    out
}
