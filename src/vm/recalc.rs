//! Recalculation and dynamic-array spills.

use super::*;

impl Vm {
    /// Where the active sheet's cell map lives, to tie a `range_cache` scope
    /// to it.
    fn cells_address(&self) -> usize {
        self.cells() as *const CellMap as usize
    }

    /// Under automatic calculation, brings formula results up to date before
    /// a macro reads cells of `rect` on `sheet` that hold a formula, the way
    /// Excel recalculates after every write. Reads of plain values never
    /// trigger a recalculation.
    pub(crate) fn settle_formulas_in(&mut self, sheet: &str, rect: Rect) -> Result<(), String> {
        if self.0.xl.recalc_pending.is_empty()
            || !self.0.xl.formula_cells_present
            || self.0.calc_mode != CalculationMode::Automatic
        {
            return Ok(());
        }
        let Some(cells) = self.0.xl.sheets.get(sheet) else {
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

    /// Fails once the host has canceled or the deadline has passed.
    fn check_recalc_interrupted(&self) -> Result<(), String> {
        if self
            .0
            .vba
            .cancellation
            .as_ref()
            .is_some_and(|flag| flag.load(Ordering::Relaxed))
        {
            return Err("CANCELED: workbook recalculation was canceled".to_string());
        }
        if self
            .0
            .deadline
            .is_some_and(|deadline| std::time::Instant::now() >= deadline)
        {
            return Err("TIMEOUT: workbook recalculation exceeded the deadline".to_string());
        }
        Ok(())
    }

    /// The locale worksheet functions currently use.
    pub fn formula_locale(&self) -> formula::FormulaLocale {
        self.0.vba.formula_locale
    }

    /// Selects the locale for worksheet functions. Call
    /// [`recalculate_all`](Self::recalculate_all) to refresh cached results.
    /// Makes macros behave like Excel where elixcee's default differs: a cell
    /// reads assigned text as typed input (`"1,000"` becomes a number),
    /// comparison is Binary without `Option Compare`, `TypeName(1)` is
    /// `Integer` and using a missing sheet raises error 9. Off by default.
    pub fn set_excel_compat(&mut self, enabled: bool) {
        self.0.vba.excel_compat = enabled;
    }

    /// The value a macro's write stores in the cells of `area`, when Excel
    /// compatibility reads some of it as typed input. A cell formatted as
    /// Text keeps what was written.
    pub(super) fn cell_input(&self, sheet: &str, area: Rect, value: &Variant) -> Option<Variant> {
        if !self.0.vba.excel_compat || self.0.vba.call_stack.is_empty() {
            return None;
        }
        let today = unix_epoch_days() as i64 + 25569;
        let typed = |item: &Variant| match item {
            Variant::Str(text) => excel_cell_input(text, self.0.vba.formula_locale, today),
            other => other.clone(),
        };
        let values = match value {
            Variant::Str(_) => std::slice::from_ref(value),
            Variant::Array(items) => items.as_slice(),
            _ => return None,
        };
        let text_cells: HashSet<(u32, u32)> = self
            .0
            .xl
            .cell_number_formats
            .get(sheet)
            .into_iter()
            .flatten()
            .filter(|&(&(row, col), format)| {
                format == "@"
                    && (area.start_row..=area.end_row).contains(&row)
                    && (area.start_col..=area.end_col).contains(&col)
            })
            .map(|(&at, _)| at)
            .collect();
        if text_cells.is_empty() {
            return Some(match value {
                Variant::Str(_) => typed(value),
                _ => Variant::Array(values.iter().map(typed).collect::<Vec<_>>().into()),
            });
        }
        if matches!(value, Variant::Str(_))
            && area.start_row == area.end_row
            && area.start_col == area.end_col
        {
            return None;
        }
        // The Text cells keep the string, so each cell needs its own value.
        let mut stored = Vec::new();
        for row in area.start_row..=area.end_row {
            for col in area.start_col..=area.end_col {
                let item = &values[stored.len() % values.len()];
                stored.push(if text_cells.contains(&(row, col)) {
                    item.clone()
                } else {
                    typed(item)
                });
            }
        }
        Some(Variant::Array(stored.into()))
    }

    pub fn set_formula_locale(&mut self, locale: formula::FormulaLocale) {
        if self.0.vba.formula_locale != locale {
            self.0.vba.formula_locale = locale;
            self.invalidate_formula_results();
        }
    }

    pub fn recalculate_all(&mut self) -> Result<(), String> {
        formula::with_locale(self.0.vba.formula_locale, || self.recalculate_with_locale())
    }

    fn recalculate_with_locale(&mut self) -> Result<(), String> {
        self.check_recalc_interrupted()?;
        let active = self.0.active_sheet.clone();
        let _hidden = self.hidden_rows_guard(&active);
        self.0.xl.next_append_rows.remove(&active);
        let mut effective_named_ranges = self.0.xl.loaded_named_ranges.clone();
        effective_named_ranges.extend(self.0.named_ranges.clone());
        let (structured_ranges, structured_named_ranges) = self.structured_formula_ranges();
        effective_named_ranges.extend(structured_named_ranges);
        let force_workbook_rebuild = !self.0.xl.workbook_formula_tracking_valid
            || self.0.xl.workbook_formula_structure_dirty;
        if formula::recalculate_workbook(
            &mut self.0.xl.sheets,
            &effective_named_ranges,
            &self.0.xl.scoped_named_ranges,
            &structured_ranges,
            Some(&self.0.xl.workbook_formula_dirty),
            force_workbook_rebuild,
            Some(&self.0.xl.sheet_order),
            Some(&mut self.0.xl.workbook_plan),
        )? {
            self.0.xl.formula_plan.clear();
            self.0.xl.formula_dirty_cells.clear();
            self.0.xl.workbook_formula_dirty.clear();
            self.0.xl.workbook_formula_tracking_valid = true;
            self.0.xl.workbook_formula_structure_dirty = false;
            self.0.xl.recalc_pending.clear();
            return Ok(());
        }
        // `cells_mut()` intentionally exposes the public cell map for
        // low-level integrations. Such callers can edit a formula source
        // without going through `set_cell_formula`, so a warm dependency
        // plan must be treated as stale when its formula coordinates or
        // source text no longer match the live sheet. Otherwise the empty
        // dirty set below incorrectly turns the recalculation into a no-op
        // and leaves the cached value from the previous formula behind.
        let plan_stale = !self.0.xl.workbook_formula_tracking_valid
            && self.0.xl.formula_plan.get(&active).is_some_and(|plan| {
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
                let cache = self.0.xl.formula_ast_cache.get(&active);
                plan.cells.iter().any(|(row, col, expr)| {
                    let Some(source) = live.get(&(*row, *col)) else {
                        return true;
                    };
                    // Unchanged text keeps its cached parse: no need to
                    // parse it again.
                    if let Some((cached_source, Some(parsed))) =
                        cache.and_then(|cache| cache.get(&(*row, *col)))
                        && cached_source == source
                    {
                        return !std::sync::Arc::ptr_eq(parsed, expr) && parsed != expr;
                    }
                    let Ok(parsed) = formula::parse(source) else {
                        return true;
                    };
                    parsed != **expr
                })
            });
        if plan_stale {
            self.0.xl.formula_plan.remove(&active);
            self.0.xl.recalc_pending.insert(active.to_string());
            self.0.xl.formula_dirty_cells.remove(&active);
        }
        let sheet_number = self
            .0
            .xl
            .sheet_order
            .iter()
            .position(|name| name == &active)
            .map_or(1, |index| index + 1);
        // Taken out rather than cloned: it goes back once the loop succeeds.
        // After an error the next recalculation rebuilds it in full.
        if let Some(mut plan) = self.0.xl.formula_plan.remove(&active) {
            plan.tracked_edits = 0;
            let dirty = self
                .0
                .xl
                .formula_dirty_cells
                .remove(&active)
                .unwrap_or_default();
            if dirty.is_empty() {
                self.0.xl.formula_plan.insert(active, plan);
                return Ok(());
            }
            let mut dirty_indices = vec![false; plan.cells.len()];
            for position in dirty {
                if let Some(&index) = plan.position_to_index.get(&position) {
                    dirty_indices[index] = true;
                }
            }
            let extent = std::cell::OnceCell::new();
            let _shared = formula::range_cache::Scope::for_address(self.cells_address());
            for &idx in &plan.order {
                self.check_recalc_interrupted()?;
                if !dirty_indices[idx] {
                    continue;
                }
                let (row, col, ref expr) = plan.cells[idx];
                let intersects = self.cells().intersects_implicitly((row, col));
                let value = formula::with_deadline(self.0.deadline, || {
                    formula::with_sheet_context(sheet_number, self.0.xl.sheet_order.len(), || {
                        formula::with_caller_cell(row, col, || {
                            formula::with_implicit_intersection(intersects, || {
                                formula::evaluate_formula_lazy(expr, self.cells(), &extent)
                            })
                        })
                    })
                })?;
                if let Some(cell) = self
                    .0
                    .xl
                    .sheets
                    .get_mut(&active)
                    .and_then(|m| m.get_mut(&(row, col)))
                {
                    cell.value = value;
                    formula::range_cache::note_write(row, col);
                }
            }
            self.0.xl.formula_plan.insert(active, plan);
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
        let formula_cells: Vec<(u32, u32, std::sync::Arc<formula::FormulaExpr>)> = {
            let empty = CellMap::new();
            let cells = self.0.xl.sheets.get(&active).unwrap_or(&empty);
            let cache = self
                .0
                .xl
                .formula_ast_cache
                .entry(active.clone())
                .or_default();
            cache.retain(|position, _| {
                cells
                    .get(position)
                    .is_some_and(|cell| cell.formula.is_some())
            });
            cells
                .iter()
                .filter_map(|(&(row, col), cell)| {
                    let source = cell.formula.as_ref()?;
                    let parsed = match cache.get(&(row, col)) {
                        Some((cached_source, parsed)) if cached_source == source => parsed.clone(),
                        _ => {
                            let parsed = formula::parse(source).ok().map(std::sync::Arc::new);
                            cache.insert((row, col), (source.clone(), parsed.clone()));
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
        let order = topo_sort_formulas(&formula_cells, self.0.xl.spill_rects.get(&active))?;

        let mut reverse: HashMap<(u32, u32), Vec<usize>> = HashMap::new();
        let mut range_dependents = Vec::new();
        let mut refs = Vec::new();
        let mut ranges = Vec::new();
        for (index, (_, _, expr)) in formula_cells.iter().enumerate() {
            collect_direct_formula_inputs(expr, &mut refs, &mut ranges);
            refs.sort_unstable();
            refs.dedup();
            for reference in refs.drain(..) {
                reverse.entry(reference).or_default().push(index);
            }
            for range in ranges.drain(..) {
                range_dependents.push((range, index));
            }
        }
        // Update cell values directly, bypassing cells_mut() to avoid N dirty-flag sets.
        let extent = std::cell::OnceCell::new();
        let _shared = formula::range_cache::Scope::for_address(self.cells_address());
        for &idx in &order {
            self.check_recalc_interrupted()?;
            let (row, col, ref expr) = formula_cells[idx];
            let intersects = self.cells().intersects_implicitly((row, col));
            let value = formula::with_deadline(self.0.deadline, || {
                formula::with_sheet_context(sheet_number, self.0.xl.sheet_order.len(), || {
                    formula::with_caller_cell(row, col, || {
                        formula::with_implicit_intersection(intersects, || {
                            formula::evaluate_formula_lazy(expr, self.cells(), &extent)
                        })
                    })
                })
            })?;
            if let Some(cell) = self
                .0
                .xl
                .sheets
                .get_mut(&active)
                .and_then(|m| m.get_mut(&(row, col)))
            {
                cell.value = value;
                formula::range_cache::note_write(row, col);
            }
        }
        self.0.xl.formula_dirty_cells.remove(&active);
        let position_to_index = formula_cells
            .iter()
            .enumerate()
            .map(|(index, (row, col, _))| ((*row, *col), index))
            .collect();
        let value_edit_safe = formula_cells
            .iter()
            .all(|(_, _, expr)| reads_only_its_references(expr));
        self.0.xl.formula_plan.insert(
            active.clone(),
            FormulaPlan {
                cells: formula_cells,
                order,
                position_to_index,
                reverse,
                range_dependents,
                value_edit_safe,
                tracked_edits: 0,
            },
        );
        Ok(())
    }

    /// Recalculates formulas on every worksheet, applies array results as
    /// spills, then recalculates once more so formulas depending on spill cells
    /// observe the newly written values. The existing `recalculate_all()`
    /// contract is unchanged and this opt-in path does not add edit history.
    pub fn recalculate_all_with_spills(&mut self) -> Result<(), String> {
        let original_active = self.0.active_sheet.clone();
        let before = self.capture_edit_history();
        let sheets = self.0.xl.sheet_order.clone();
        let result = (|| {
            for sheet in sheets {
                self.check_recalc_interrupted()?;
                if !self.0.xl.sheets.contains_key(&sheet) {
                    continue;
                }
                self.0.active_sheet = sheet;
                self.recalculate_all()?;
                self.materialize_active_sheet_spills()?;
            }
            self.recalculate_all()
        })();
        self.0.active_sheet = original_active;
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
                .and_then(|expr| {
                    formula::with_locale(self.0.vba.formula_locale, || {
                        formula_spill_shape(expr, self.cells(), value)
                    })
                })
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
            .and_then(|expr| {
                formula::with_locale(self.0.vba.formula_locale, || {
                    formula_spill_shape(expr, self.cells(), value)
                })
            })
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
        let Some(cells) = self.0.xl.sheets.get(&self.0.active_sheet) else {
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
                    .0
                    .xl
                    .spill_rects
                    .get(&self.0.active_sheet)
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
        let active = self.0.active_sheet.clone();
        let mut changed = Vec::with_capacity(shape.cell_count().max(1));
        self.clear_spill_for_anchor(&active, (origin_row, origin_col), &mut changed);
        let Some(cells) = self.0.xl.sheets.get_mut(&active) else {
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
        self.0.xl.next_append_rows.remove(&active);
        self.0
            .xl
            .workbook_formula_dirty
            .entry(active.clone())
            .or_default()
            .extend(changed.iter().copied());
        self.0.xl.workbook_formula_tracking_valid = true;
        self.mark_formula_dependents(&active, &changed);
        self.0
            .xl
            .cell_tile_cache
            .lock()
            .expect("cell tile cache mutex poisoned")
            .remove(&active);
        if shape.is_empty() {
            if let Some(anchors) = self.0.xl.spill_rects.get_mut(&active) {
                anchors.remove(&(origin_row, origin_col));
            }
        } else {
            self.0
                .xl
                .spill_rects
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
        let was_manual = self.0.calc_mode == CalculationMode::Manual;
        self.0.calc_mode = mode;
        if was_manual && self.0.calc_mode == CalculationMode::Automatic {
            self.recalculate_all()?;
        }
        Ok(())
    }

    /// Find the last non-empty row in `col` at or above `max_row` (xlUp).
    pub fn last_nonempty_row(&mut self, col: u32, max_row: u32) -> u32 {
        self.cells().last_value_row(col, max_row).unwrap_or(1)
    }

    /// Find the last non-empty column in `row` at or left of `max_col` (xlToLeft).
    pub fn last_nonempty_col(&mut self, row: u32, max_col: u32) -> u32 {
        self.cells().last_value_col(row, max_col).unwrap_or(1)
    }
}
