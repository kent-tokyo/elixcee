//! Undo, redo and edit transactions.

use super::*;

impl Vm {
    /// Undo the most recent explicit cell/value or cell/formula edit.
    /// Returns false when the bounded history is empty or a transaction is
    /// active.
    pub fn undo_edit(&mut self) -> bool {
        if self.0.xl.edit_transaction.is_some() {
            return false;
        }
        let Some(previous) = self.0.xl.edit_undo.pop() else {
            return false;
        };
        let inverse = self.apply_edit_history_entry(previous);
        self.0.xl.edit_redo.push(inverse);
        true
    }

    /// Redo the most recently undone explicit cell edit.
    /// Returns false when there is no redo entry or a transaction is active.
    pub fn redo_edit(&mut self) -> bool {
        if self.0.xl.edit_transaction.is_some() {
            return false;
        }
        let Some(next) = self.0.xl.edit_redo.pop() else {
            return false;
        };
        let inverse = self.apply_edit_history_entry(next);
        self.0.xl.edit_undo.push(inverse);
        true
    }

    pub fn can_undo_edit(&self) -> bool {
        self.0.xl.edit_transaction.is_none() && !self.0.xl.edit_undo.is_empty()
    }

    pub fn can_redo_edit(&self) -> bool {
        self.0.xl.edit_transaction.is_none() && !self.0.xl.edit_redo.is_empty()
    }

    /// Start a transaction for explicit cell/formula edits.
    pub fn begin_edit_transaction(&mut self) -> Result<(), String> {
        if self.0.xl.edit_transaction.is_some() {
            return Err("an edit transaction is already active".to_string());
        }
        self.0.xl.edit_transaction = Some(EditTransaction {
            state: self.capture_edit_history(),
            undo_len: self.0.xl.edit_undo.len(),
        });
        Ok(())
    }

    /// Commit the current transaction as one undoable edit.
    pub fn commit_edit_transaction(&mut self) -> bool {
        let Some(transaction) = self.0.xl.edit_transaction.take() else {
            return false;
        };
        self.push_edit_undo(EditHistoryEntry::Full(Box::new(transaction.state)));
        true
    }

    /// Abort the current transaction and restore its pre-edit state.
    pub fn abort_edit_transaction(&mut self) -> bool {
        let Some(transaction) = self.0.xl.edit_transaction.take() else {
            return false;
        };
        self.restore_edit_history(transaction.state);
        self.0.xl.edit_undo.truncate(transaction.undo_len);
        true
    }

    pub(super) fn capture_edit_history(&self) -> EditHistoryState {
        EditHistoryState {
            sheets: self.0.xl.sheets.clone(),
            active_sheet: self.0.active_sheet.clone(),
            next_append_rows: self.0.xl.next_append_rows.clone(),
            formula_ast_cache: self.0.xl.formula_ast_cache.clone(),
            formula_plan: self.0.xl.formula_plan.clone(),
            formula_dirty_cells: self.0.xl.formula_dirty_cells.clone(),
            workbook_formula_dirty: self.0.xl.workbook_formula_dirty.clone(),
            workbook_formula_tracking_valid: self.0.xl.workbook_formula_tracking_valid,
            workbook_formula_structure_dirty: self.0.xl.workbook_formula_structure_dirty,
            ooxml_structural_edit_dirty: self.0.xl.ooxml_structural_edit_dirty,
            spill_rects: self.0.xl.spill_rects.clone(),
            cell_style_indices: self.0.xl.cell_style_indices.clone(),
            cell_number_formats: self.0.xl.cell_number_formats.clone(),
            pending_number_formats: self.0.xl.pending_number_formats.clone(),
            pending_style_attrs: self.0.xl.pending_style_attrs.clone(),
            pending_style_copies: self.0.xl.pending_style_copies.clone(),
            rich_text_cells: self.0.xl.rich_text_cells.clone(),
        }
    }

    pub(super) fn record_edit_history(&mut self) {
        // A transaction already owns its pre-edit snapshot. Recording another
        // full VM clone for every range/cell inside it defeats the bounded
        // transaction contract on large workbooks; commit records the single
        // pre-transaction state as one undo entry.
        if self.0.xl.edit_transaction.is_some() {
            return;
        }
        let state = self.capture_edit_history();
        self.push_edit_undo(EditHistoryEntry::Full(Box::new(state)));
    }

    /// `record_edit_history` for an edit that changes cells of `area` on
    /// `sheet` only (and may clear spill ranges there): records just those
    /// cells instead of a copy of the workbook. A `Worksheet_Change` handler
    /// can change anything, so with one active the full snapshot is kept.
    pub(super) fn record_cell_edit_history(&mut self, sheet: &str, area: Rect) {
        if self.0.xl.edit_transaction.is_some() {
            return;
        }
        let has_change_handler = self.0.enable_events
            && self
                .0
                .xl
                .auto_event_program
                .as_ref()
                .is_some_and(|program| {
                    program
                        .subs
                        .iter()
                        .any(|sub| sub.name.eq_ignore_ascii_case("worksheet_change"))
                });
        if has_change_handler || !self.0.xl.sheets.contains_key(sheet) {
            self.record_edit_history();
            return;
        }
        let delta = self.capture_cell_edit_delta(sheet, area);
        self.push_edit_undo(EditHistoryEntry::Cells(Box::new(delta)));
    }

    /// History for writing spill `rect` on the active sheet.
    pub(super) fn record_spill_edit_history(&mut self, rect: SpillRect) {
        let rows = rect.shape.rows.max(1) as u32;
        let cols = rect.shape.cols.max(1) as u32;
        let active = self.0.active_sheet.clone();
        self.record_cell_edit_history(
            &active,
            Rect {
                start_row: rect.origin_row,
                start_col: rect.origin_col,
                end_row: rect.origin_row.saturating_add(rows - 1),
                end_col: rect.origin_col.saturating_add(cols - 1),
            },
        );
    }

    pub(super) fn push_edit_undo(&mut self, entry: EditHistoryEntry) {
        self.0.xl.edit_undo.push(entry);
        // Bounded history forgets the oldest step, never the newest.
        if self.0.xl.edit_undo.len() > MAX_EDIT_HISTORY {
            let excess = self.0.xl.edit_undo.len() - MAX_EDIT_HISTORY;
            self.0.xl.edit_undo.drain(..excess);
        }
        self.0.xl.edit_redo.clear();
    }

    pub(super) fn capture_cell_edit_delta(&self, sheet: &str, area: Rect) -> CellEditDelta {
        let empty = CellMap::new();
        let cells = self.0.xl.sheets.get(sheet).unwrap_or(&empty);
        let mut positions: Vec<(u32, u32)> = Vec::new();
        let span =
            |start: u32, end: u32| u64::from(end.saturating_sub(start)) + u64::from(end >= start);
        let area_cells = span(area.start_row, area.end_row) * span(area.start_col, area.end_col);
        if area_cells <= cells.len() as u64 {
            positions.reserve_exact(area_cells as usize);
            for row in area.start_row..=area.end_row {
                for col in area.start_col..=area.end_col {
                    positions.push((row, col));
                }
            }
        } else {
            // A large area (`Cells.ClearContents`): only occupied cells matter.
            positions.extend(
                cells
                    .keys()
                    .copied()
                    .filter(|&(row, col)| rect_has_cell(area, row, col)),
            );
        }
        let spill_rects = self.0.xl.spill_rects.get(sheet).cloned();
        if let Some(rects) = &spill_rects {
            for rect in rects.values() {
                for row_offset in 0..rect.shape.rows {
                    for col_offset in 0..rect.shape.cols {
                        if let Some(position) = rect.cell_at(row_offset, col_offset) {
                            positions.push(position);
                        }
                    }
                }
            }
            positions.sort_unstable();
            positions.dedup();
        }
        let asts = self.0.xl.formula_ast_cache.get(sheet);
        CellEditDelta {
            sheet: sheet.to_string(),
            opaque_errors: if cells.opaque_errors.is_empty() {
                HashSet::new()
            } else {
                positions
                    .iter()
                    .copied()
                    .filter(|pos| cells.opaque_errors.contains(pos))
                    .collect()
            },
            sort_permutation: None,
            rich_text: self
                .0
                .xl
                .rich_text_cells
                .get(sheet)
                .map_or_else(HashMap::new, |rich| {
                    positions
                        .iter()
                        .filter_map(|pos| Some((*pos, rich.get(pos)?.clone())))
                        .collect()
                }),
            asts: asts
                .filter(|map| !map.is_empty())
                .map(|map| {
                    positions
                        .iter()
                        .filter_map(|position| Some((*position, map.get(position)?.clone())))
                        .collect()
                })
                .unwrap_or_default(),
            cells: positions
                .iter()
                .copied()
                .zip(cells.get_in_order(&positions).map(|cell| cell.cloned()))
                .collect(),
            spill_rects,
            active_sheet: self.0.active_sheet.clone(),
            next_append_rows: self.0.xl.next_append_rows.clone(),
            ooxml_structural_edit_dirty: self.0.xl.ooxml_structural_edit_dirty,
        }
    }

    /// Restores `entry` and returns the entry that restores the state it replaced.
    pub(super) fn apply_edit_history_entry(&mut self, entry: EditHistoryEntry) -> EditHistoryEntry {
        match entry {
            EditHistoryEntry::Full(state) => {
                let current = self.capture_edit_history();
                self.restore_edit_history(*state);
                EditHistoryEntry::Full(Box::new(current))
            }
            EditHistoryEntry::Cells(delta) => {
                EditHistoryEntry::Cells(Box::new(self.swap_cell_edit_delta(*delta)))
            }
        }
    }

    pub(super) fn swap_cell_edit_delta(&mut self, delta: CellEditDelta) -> CellEditDelta {
        let CellEditDelta {
            sheet,
            cells,
            opaque_errors,
            sort_permutation,
            rich_text,
            asts,
            spill_rects,
            active_sheet,
            next_append_rows,
            ooxml_structural_edit_dirty,
        } = delta;
        let mut changed = Vec::with_capacity(cells.len());
        let mut current_errors = HashSet::new();
        let inverse_sort = sort_permutation.map(|order| {
            self.permute_sort_styles(&sheet, &order);
            order.inverse()
        });
        let positions: Vec<(u32, u32)> = cells.iter().map(|(position, _)| *position).collect();
        let cells = match self.0.xl.sheets.get_mut(&sheet) {
            Some(map) => cells
                .into_iter()
                .map(|(position, old)| {
                    changed.push(position);
                    if map.opaque_errors.contains(&position) {
                        current_errors.insert(position);
                    }
                    let current = match old {
                        Some(content) => map.insert(position, content),
                        None => map.remove(&position),
                    };
                    if opaque_errors.contains(&position) {
                        map.opaque_errors.insert(position);
                    }
                    (position, current)
                })
                .collect(),
            // The sheet is gone (deleted since): nothing to put back.
            None => Vec::new(),
        };
        let mut current_rich_text = HashMap::new();
        if !rich_text.is_empty() || self.0.xl.rich_text_cells.contains_key(&sheet) {
            let map = self.0.xl.rich_text_cells.entry(sheet.clone()).or_default();
            for position in &positions {
                if let Some(current) = map.remove(position) {
                    current_rich_text.insert(*position, current);
                }
            }
            map.extend(rich_text);
        }
        let ast_map = self
            .0
            .xl
            .formula_ast_cache
            .entry(sheet.clone())
            .or_default();
        let mut restored: HashMap<_, _> = asts.into_iter().collect();
        let mut asts = Vec::new();
        for position in positions {
            let current = match restored.remove(&position) {
                Some(ast) => ast_map.insert(position, ast),
                None => ast_map.remove(&position),
            };
            if let Some(ast) = current {
                asts.push((position, ast));
            }
        }
        let spill_rects = match spill_rects {
            Some(rects) => self.0.xl.spill_rects.insert(sheet.clone(), rects),
            None => self.0.xl.spill_rects.remove(&sheet),
        };
        let active_sheet = std::mem::replace(&mut self.0.active_sheet, active_sheet);
        let next_append_rows = std::mem::replace(&mut self.0.xl.next_append_rows, next_append_rows);
        let ooxml_structural_edit_dirty = std::mem::replace(
            &mut self.0.xl.ooxml_structural_edit_dirty,
            ooxml_structural_edit_dirty,
        );
        // The restored cells are edits like any other: their formulas need
        // re-planning and their dependents recalculating.
        self.0.xl.formula_plan.remove(&sheet);
        self.0.xl.recalc_pending.insert(sheet.to_string());
        self.0.xl.formula_dirty_cells.remove(&sheet);
        self.0
            .xl
            .workbook_formula_dirty
            .entry(sheet.clone())
            .or_default()
            .extend(changed);
        self.0.xl.workbook_formula_structure_dirty = true;
        self.0
            .xl
            .cell_tile_cache
            .lock()
            .expect("cell tile cache mutex poisoned")
            .remove(&sheet);
        CellEditDelta {
            sheet,
            cells,
            opaque_errors: current_errors,
            sort_permutation: inverse_sort,
            rich_text: current_rich_text,
            asts,
            spill_rects,
            active_sheet,
            next_append_rows,
            ooxml_structural_edit_dirty,
        }
    }

    pub(super) fn restore_edit_history(&mut self, state: EditHistoryState) {
        self.0.xl.sheets = state.sheets;
        self.0.active_sheet = state.active_sheet;
        self.0.xl.next_append_rows = state.next_append_rows;
        self.0.xl.formula_ast_cache = state.formula_ast_cache;
        self.0.xl.formula_plan = state.formula_plan;
        self.0.xl.formula_dirty_cells = state.formula_dirty_cells;
        self.0.xl.workbook_formula_dirty = state.workbook_formula_dirty;
        self.0.xl.workbook_formula_tracking_valid = state.workbook_formula_tracking_valid;
        self.0.xl.workbook_formula_structure_dirty = state.workbook_formula_structure_dirty;
        self.0.xl.ooxml_structural_edit_dirty = state.ooxml_structural_edit_dirty;
        self.0.xl.spill_rects = state.spill_rects;
        self.0.xl.cell_style_indices = state.cell_style_indices;
        self.0.xl.cell_number_formats = state.cell_number_formats;
        self.0.xl.pending_number_formats = state.pending_number_formats;
        self.0.xl.pending_style_attrs = state.pending_style_attrs;
        self.0.xl.pending_style_copies = state.pending_style_copies;
        self.0.xl.rich_text_cells = state.rich_text_cells;
        self.0.xl.cell_tile_cache = Arc::new(Mutex::new(HashMap::new()));
        self.0.xl.cell_tile_cache_clock = Arc::new(AtomicU64::new(0));
    }
}
