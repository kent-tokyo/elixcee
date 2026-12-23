//! Recalculation and dynamic-array spills.

use super::*;

impl Vm {
    /// Under automatic calculation, brings formula results up to date before
    /// a macro reads cells of `rect` on `sheet` that hold a formula, the way
    /// Excel recalculates after every write. Reads of plain values never
    /// trigger a recalculation.
    pub(crate) fn settle_formulas_in(&mut self, sheet: &str, rect: Rect) -> Result<(), String> {
        if self.recalc_pending.is_empty() || self.calc_mode != CalculationMode::Automatic {
            return Ok(());
        }
        let Some(cells) = self.sheets.get(sheet) else {
            return Ok(());
        };
        let area = rect.rows() as u64 * rect.cols() as u64;
        let has_formula = if area <= cells.len() as u64 {
            (rect.start_row..=rect.end_row).any(|row| {
                (rect.start_col..=rect.end_col).any(|col| {
                    cells
                        .get(&(row, col))
                        .is_some_and(|cell| cell.formula.is_some())
                })
            })
        } else {
            cells.iter().any(|(&(row, col), cell)| {
                cell.formula.is_some()
                    && (rect.start_row..=rect.end_row).contains(&row)
                    && (rect.start_col..=rect.end_col).contains(&col)
            })
        };
        if has_formula {
            self.refresh_formulas_for_read()?;
        }
        Ok(())
    }

    /// `settle_formulas_in` for every area of `range`.
    pub(crate) fn settle_formulas_in_range(&mut self, range: &RangeRef) -> Result<(), String> {
        for area in range.areas.clone() {
            self.settle_formulas_in(&range.sheet, area)?;
        }
        Ok(())
    }

    pub fn recalculate_all(&mut self) -> Result<(), String> {
        if self
            .cancellation
            .as_ref()
            .is_some_and(|flag| flag.load(Ordering::Relaxed))
        {
            return Err("CANCELED: workbook recalculation was canceled".to_string());
        }
        let active = self.active_sheet.clone();
        let _hidden = self.hidden_rows_guard(&active);
        self.next_append_rows.remove(&active);
        let mut effective_named_ranges = self.loaded_named_ranges.clone();
        effective_named_ranges.extend(self.named_ranges.clone());
        let (structured_ranges, structured_named_ranges) = self.structured_formula_ranges();
        effective_named_ranges.extend(structured_named_ranges);
        let force_workbook_rebuild =
            !self.workbook_formula_tracking_valid || self.workbook_formula_structure_dirty;
        if formula::recalculate_workbook(
            &mut self.sheets,
            &effective_named_ranges,
            &self.scoped_named_ranges,
            &structured_ranges,
            Some(&self.workbook_formula_dirty),
            force_workbook_rebuild,
            Some(&self.sheet_order),
        )? {
            self.formula_plan.clear();
            self.formula_dirty_cells.clear();
            self.workbook_formula_dirty.clear();
            self.workbook_formula_tracking_valid = true;
            self.workbook_formula_structure_dirty = false;
            self.cell_index_dirty = true;
            self.recalc_pending.clear();
            return Ok(());
        }
        // `cells_mut()` intentionally exposes the public cell map for
        // low-level integrations. Such callers can edit a formula source
        // without going through `set_cell_formula`, so a warm dependency
        // plan must be treated as stale when its formula coordinates or
        // source text no longer match the live sheet. Otherwise the empty
        // dirty set below incorrectly turns the recalculation into a no-op
        // and leaves the cached value from the previous formula behind.
        let plan_stale = !self.workbook_formula_tracking_valid
            && self.formula_plan.get(&active).is_some_and(|plan| {
                let live: HashMap<(u32, u32), &str> = self
                    .cells()
                    .iter()
                    .filter_map(|(position, cell)| {
                        cell.formula.as_deref().map(|source| (*position, source))
                    })
                    .collect();
                if live.len() != plan.cells.len() {
                    return true;
                }
                plan.cells.iter().any(|(row, col, expr)| {
                    let Some(source) = live.get(&(*row, *col)) else {
                        return true;
                    };
                    let Ok(parsed) = formula::parse(source) else {
                        return true;
                    };
                    parsed != *expr
                })
            });
        if plan_stale {
            self.formula_plan.remove(&active);
            self.recalc_pending.insert(active.to_string());
            self.formula_dirty_cells.remove(&active);
        }
        let sheet_number = self
            .sheet_order
            .iter()
            .position(|name| name == &active)
            .map_or(1, |index| index + 1);
        // Taken out rather than cloned: it goes back once the loop succeeds.
        // After an error the next recalculation rebuilds it in full.
        if let Some(plan) = self.formula_plan.remove(&active) {
            let dirty = self.formula_dirty_cells.remove(&active).unwrap_or_default();
            if dirty.is_empty() {
                self.formula_plan.insert(active, plan);
                return Ok(());
            }
            let mut dirty_indices = vec![false; plan.cells.len()];
            for position in dirty {
                if let Some(&index) = plan.position_to_index.get(&position) {
                    dirty_indices[index] = true;
                }
            }
            let extent = std::cell::OnceCell::new();
            for &idx in &plan.order {
                if self
                    .cancellation
                    .as_ref()
                    .is_some_and(|flag| flag.load(Ordering::Relaxed))
                {
                    return Err("CANCELED: workbook recalculation was canceled".to_string());
                }
                if !dirty_indices[idx] {
                    continue;
                }
                let (row, col, ref expr) = plan.cells[idx];
                let value =
                    formula::with_sheet_context(sheet_number, self.sheet_order.len(), || {
                        formula::with_caller_cell(row, col, || {
                            formula::evaluate_formula_lazy(expr, self.cells(), &extent)
                        })
                    })?;
                if let Some(cell) = self
                    .sheets
                    .get_mut(&active)
                    .and_then(|m| m.get_mut(&(row, col)))
                {
                    cell.value = value;
                }
            }
            self.cell_index_dirty = true;
            self.formula_plan.insert(active, plan);
            return Ok(());
        }
        // Collect all formula cells and parse them. A formula containing a
        // sheet-qualified reference (0.14.0-A2, e.g. `=Sheet2!A1`) now PARSES
        // successfully but is deliberately excluded here, same as a genuine
        // parse failure -- `formula::evaluate` refuses to evaluate one (see
        // `references_another_sheet`), and recalculating the whole workbook
        // must not fail just because one formula references another sheet;
        // that formula's cached value is simply left as-is, same as it
        // already was for every cross-sheet formula before 0.14.0-A2 (when
        // all of them failed to parse at all).
        let formula_sources: Vec<(u32, u32, String)> = {
            self.cells()
                .iter()
                .filter_map(|((r, c), cell)| {
                    cell.formula
                        .as_ref()
                        .map(|formula| (*r, *c, formula.clone()))
                })
                .collect()
        };
        let formula_cells: Vec<(u32, u32, formula::FormulaExpr)> = {
            let live_positions: HashSet<(u32, u32)> = formula_sources
                .iter()
                .map(|(row, col, _)| (*row, *col))
                .collect();
            let cache = self.formula_ast_cache.entry(active.clone()).or_default();
            cache.retain(|position, _| live_positions.contains(position));
            formula_sources
                .into_iter()
                .filter_map(|(row, col, source)| {
                    let parsed = match cache.get(&(row, col)) {
                        Some((cached_source, parsed)) if cached_source == &source => parsed.clone(),
                        _ => {
                            let parsed = formula::parse(&source).ok();
                            cache.insert((row, col), (source, parsed.clone()));
                            parsed
                        }
                    }?;
                    if formula::references_another_sheet(&parsed) {
                        None
                    } else {
                        Some((row, col, parsed))
                    }
                })
                .collect()
        };

        // Sort by dependency order so that A2=A1+1 evaluates after A1
        let order = topo_sort_formulas(&formula_cells, self.spill_rects.get(&active))?;

        let mut reverse: HashMap<(u32, u32), Vec<usize>> = HashMap::new();
        let mut range_dependents = Vec::new();
        for (index, (_, _, expr)) in formula_cells.iter().enumerate() {
            let mut refs = HashSet::new();
            let mut ranges = Vec::new();
            collect_direct_formula_inputs(expr, &mut refs, &mut ranges);
            for reference in refs {
                reverse.entry(reference).or_default().push(index);
            }
            for range in ranges {
                range_dependents.push((range, index));
            }
        }
        // Update cell values directly, bypassing cells_mut() to avoid N dirty-flag sets.
        let extent = std::cell::OnceCell::new();
        for &idx in &order {
            if self
                .cancellation
                .as_ref()
                .is_some_and(|flag| flag.load(Ordering::Relaxed))
            {
                return Err("CANCELED: workbook recalculation was canceled".to_string());
            }
            let (row, col, ref expr) = formula_cells[idx];
            let value = formula::with_sheet_context(sheet_number, self.sheet_order.len(), || {
                formula::with_caller_cell(row, col, || {
                    formula::evaluate_formula_lazy(expr, self.cells(), &extent)
                })
            })?;
            if let Some(cell) = self
                .sheets
                .get_mut(&active)
                .and_then(|m| m.get_mut(&(row, col)))
            {
                cell.value = value;
            }
        }
        // Mark index dirty once (formula values changed, End queries may be stale)
        if !formula_cells.is_empty() {
            self.cell_index_dirty = true;
        }
        self.formula_dirty_cells.remove(&active);
        let position_to_index = formula_cells
            .iter()
            .enumerate()
            .map(|(index, (row, col, _))| ((*row, *col), index))
            .collect();
        self.formula_plan.insert(
            active.clone(),
            FormulaPlan {
                cells: formula_cells,
                order,
                position_to_index,
                reverse,
                range_dependents,
            },
        );
        Ok(())
    }

    /// Recalculates formulas on every worksheet, applies array results as
    /// spills, then recalculates once more so formulas depending on spill cells
    /// observe the newly written values. The existing `recalculate_all()`
    /// contract is unchanged and this opt-in path does not add edit history.
    pub fn recalculate_all_with_spills(&mut self) -> Result<(), String> {
        let original_active = self.active_sheet.clone();
        let before = self.capture_edit_history();
        let sheets = self.sheet_order.clone();
        let result = (|| {
            for sheet in sheets {
                if self
                    .cancellation
                    .as_ref()
                    .is_some_and(|flag| flag.load(Ordering::Relaxed))
                {
                    return Err("CANCELED: workbook recalculation was canceled".to_string());
                }
                if !self.sheets.contains_key(&sheet) {
                    continue;
                }
                self.active_sheet = sheet;
                self.recalculate_all()?;
                self.materialize_active_sheet_spills()?;
            }
            self.recalculate_all()
        })();
        self.active_sheet = original_active;
        if let Err(error) = result {
            self.restore_edit_history(before);
            return Err(error);
        }
        Ok(())
    }

    pub(super) fn materialize_active_sheet_spills(&mut self) -> Result<(), String> {
        let pending = self
            .cells()
            .iter()
            .filter_map(|(&(row, col), cell)| {
                cell.formula
                    .as_ref()
                    .filter(|_| matches!(cell.value, Variant::Array(_)))
                    .map(|formula| ((row, col), formula::parse(formula).ok(), cell.value.clone()))
            })
            .collect::<Vec<_>>();
        let mut planned = Vec::with_capacity(pending.len());
        for &((row, col), ref parsed, ref value) in &pending {
            let shape = parsed
                .as_ref()
                .and_then(|expr| formula_spill_shape(expr, self.cells(), value))
                .or_else(|| value.array_shape())
                .expect("array formula values always have a spill plan");
            let rect = SpillRect::new(row, col, shape)?;
            self.plan_spill_rect(rect)?;
            planned.push(((row, col), rect));
        }
        for (index, &((row, col), rect)) in planned.iter().enumerate() {
            for &((other_row, other_col), other_rect) in planned.iter().skip(index + 1) {
                if (row, col) != (other_row, other_col) && rect.intersects(&other_rect) {
                    return Err(format!(
                        "#SPILL!: array anchors {}:{} and {}:{} overlap",
                        row, col, other_row, other_col
                    ));
                }
            }
        }
        for ((row, col), parsed, value) in pending {
            self.apply_spill_for_formula_untracked(row, col, parsed.as_ref(), &value)?;
        }
        Ok(())
    }

    pub(super) fn apply_spill_for_formula_untracked(
        &mut self,
        origin_row: u32,
        origin_col: u32,
        formula: Option<&formula::FormulaExpr>,
        value: &Variant,
    ) -> Result<SpillRect, String> {
        let shape = formula
            .and_then(|expr| formula_spill_shape(expr, self.cells(), value))
            .or_else(|| value.array_shape())
            .ok_or_else(|| "cannot apply a scalar value as a spill".to_string())?;
        let rect = SpillRect::new(origin_row, origin_col, shape)?;
        self.plan_spill_rect(rect)?;
        let Variant::Array(values) = value else {
            return Err("formula spill value must be a flat array".to_string());
        };
        self.apply_spill_rect_values(rect, values)
    }

    /// Plans the worksheet footprint for a dynamic-array value without
    /// mutating the sheet. `None` means the value is scalar. An error names
    /// the first occupied cell that would collide with the spill rectangle;
    /// callers can convert that result to Excel's `#SPILL!` behavior when
    /// wiring the actual spill writer.
    pub fn plan_spill_for_value(
        &self,
        origin_row: u32,
        origin_col: u32,
        value: &Variant,
    ) -> Result<Option<SpillRect>, String> {
        let Some(shape) = value.array_shape() else {
            return Ok(None);
        };
        let rect = SpillRect::new(origin_row, origin_col, shape)?;
        self.plan_spill_rect(rect)?;
        Ok(Some(rect))
    }

    pub(super) fn plan_spill_rect(&self, rect: SpillRect) -> Result<(), String> {
        let shape = rect.shape;
        let Some(cells) = self.sheets.get(&self.active_sheet) else {
            return Ok(());
        };
        for row_offset in 0..shape.rows {
            for col_offset in 0..shape.cols {
                let Some(position) = rect.cell_at(row_offset, col_offset) else {
                    continue;
                };
                if position == (rect.origin_row, rect.origin_col) {
                    continue;
                }
                let owned_by_same_anchor = self
                    .spill_rects
                    .get(&self.active_sheet)
                    .and_then(|anchors| anchors.get(&(rect.origin_row, rect.origin_col)))
                    .is_some_and(|old_rect| old_rect.contains(position));
                if !owned_by_same_anchor
                    && cells.get(&position).is_some_and(|cell| {
                        cell.formula.is_some() || !matches!(cell.value, Variant::Empty)
                    })
                {
                    return Err(format!(
                        "#SPILL!: target cell {}:{} is occupied",
                        position.0, position.1
                    ));
                }
            }
        }
        Ok(())
    }

    /// Applies a dynamic-array value to the active worksheet. The anchor's
    /// existing formula is preserved; newly occupied cells receive values
    /// without formulas. Planning is completed before mutation, so a
    /// collision cannot leave a partial spill behind.
    pub fn apply_spill_for_value(
        &mut self,
        origin_row: u32,
        origin_col: u32,
        value: &Variant,
    ) -> Result<SpillRect, String> {
        let rect = self
            .plan_spill_for_value(origin_row, origin_col, value)?
            .ok_or_else(|| "cannot apply a scalar value as a spill".to_string())?;
        self.record_spill_edit_history(rect);
        self.apply_spill_for_value_untracked(origin_row, origin_col, value)
    }

    pub(super) fn apply_spill_for_value_untracked(
        &mut self,
        origin_row: u32,
        origin_col: u32,
        value: &Variant,
    ) -> Result<SpillRect, String> {
        let Some(rect) = self.plan_spill_for_value(origin_row, origin_col, value)? else {
            return Err("cannot apply a scalar value as a spill".to_string());
        };
        let values = match value {
            Variant::Array(values) => values,
            _ => unreachable!("plan_spill_for_value rejects scalar values"),
        };
        self.apply_spill_rect_values(rect, values)
    }

    pub(super) fn apply_spill_rect_values(
        &mut self,
        rect: SpillRect,
        values: &[Variant],
    ) -> Result<SpillRect, String> {
        if rect.shape.cell_count() != values.len() {
            return Err("spill value count does not match its shape".to_string());
        }
        let shape = rect.shape;
        let origin_row = rect.origin_row;
        let origin_col = rect.origin_col;
        let active = self.active_sheet.clone();
        let mut changed = Vec::with_capacity(shape.cell_count().max(1));
        self.clear_spill_for_anchor(&active, (origin_row, origin_col), &mut changed);
        let Some(cells) = self.sheets.get_mut(&active) else {
            return Err(format!("unknown active sheet '{}'", active));
        };
        if shape.is_empty() {
            let formula = cells
                .get(&(origin_row, origin_col))
                .and_then(|cell| cell.formula.clone());
            cells.insert(
                (origin_row, origin_col),
                CellContent {
                    formula,
                    value: Variant::Empty,
                },
            );
            changed.push((origin_row, origin_col));
        } else {
            for row_offset in 0..shape.rows {
                for col_offset in 0..shape.cols {
                    let position = rect
                        .cell_at(row_offset, col_offset)
                        .expect("validated spill rectangle cell");
                    let flat_index = row_offset * shape.cols + col_offset;
                    let formula = if position == (origin_row, origin_col) {
                        cells.get(&position).and_then(|cell| cell.formula.clone())
                    } else {
                        None
                    };
                    cells.insert(
                        position,
                        CellContent {
                            formula,
                            value: values[flat_index].clone(),
                        },
                    );
                    changed.push(position);
                }
            }
        }
        self.cell_index_dirty = true;
        self.next_append_rows.remove(&active);
        self.workbook_formula_dirty
            .entry(active.clone())
            .or_default()
            .extend(changed.iter().copied());
        self.workbook_formula_tracking_valid = true;
        self.mark_formula_dependents(&active, &changed);
        self.cell_tile_cache
            .lock()
            .expect("cell tile cache mutex poisoned")
            .remove(&active);
        if shape.is_empty() {
            if let Some(anchors) = self.spill_rects.get_mut(&active) {
                anchors.remove(&(origin_row, origin_col));
            }
        } else {
            self.spill_rects
                .entry(active)
                .or_default()
                .insert((origin_row, origin_col), rect);
        }
        Ok(rect)
    }

    /// Applies a rectangular two-dimensional array to the active worksheet.
    /// Ragged rows are rejected before any mutation. This is the shape-aware
    /// entry point for functions such as `TRANSPOSE`; the legacy flat
    /// `Variant::Array` path remains one row for compatibility.
    pub fn apply_spill_matrix(
        &mut self,
        origin_row: u32,
        origin_col: u32,
        matrix: &[Vec<Variant>],
    ) -> Result<SpillRect, String> {
        let rows = matrix.len();
        let cols = matrix.first().map_or(0, Vec::len);
        if matrix.iter().any(|row| row.len() != cols) {
            return Err("spill matrix rows must have equal widths".to_string());
        }
        let rect = SpillRect::new(origin_row, origin_col, ArrayShape::new(rows, cols))?;
        self.plan_spill_rect(rect)?;
        let values = matrix
            .iter()
            .flat_map(|row| row.iter().cloned())
            .collect::<Vec<_>>();
        self.record_spill_edit_history(rect);
        self.apply_spill_rect_values(rect, &values)
    }

    pub fn set_calc_mode(&mut self, mode: CalculationMode) -> Result<(), String> {
        let was_manual = self.calc_mode == CalculationMode::Manual;
        self.calc_mode = mode;
        if was_manual && self.calc_mode == CalculationMode::Automatic {
            self.recalculate_all()?;
        }
        Ok(())
    }

    /// Find the last non-empty row in `col` at or above `max_row` (xlUp).
    /// Find the last non-empty row in `col` at or above `max_row` (xlUp).
    pub fn last_nonempty_row(&mut self, col: u32, max_row: u32) -> u32 {
        if self.cell_index_dirty {
            self.rebuild_cell_index();
        }
        self.col_rows
            .get(&col)
            .and_then(|rows| rows.range(..=max_row).next_back().copied())
            .unwrap_or(1)
    }

    /// Find the last non-empty column in `row` at or left of `max_col` (xlToLeft).
    pub fn last_nonempty_col(&mut self, row: u32, max_col: u32) -> u32 {
        if self.cell_index_dirty {
            self.rebuild_cell_index();
        }
        self.row_cols
            .get(&row)
            .and_then(|cols| cols.range(..=max_col).next_back().copied())
            .unwrap_or(1)
    }
}
