//! Row/column insert, delete and move, and the reference rewrites they need.

use super::*;

impl Vm {
    /// Resolve a range address, expanding named ranges if needed.
    /// Accepts both "A1:B3" syntax and registered range names (case-insensitive).
    pub(super) fn resolve_range_addr(&self, addr: &str) -> Option<((u32, u32), (u32, u32))> {
        if let Some(r) = parse_range_addr(addr) {
            return Some(r);
        }
        self.named_ranges
            .get(&addr.to_lowercase())
            .and_then(|real| parse_range_addr(real))
    }

    /// Multi-area sibling of `resolve_range_addr` (Milestone B7a) — used
    /// only by Copy-source and Paste-destination resolution, not any of the
    /// other ~11 `parse_range_addr`/`resolve_range_addr` call sites (sort,
    /// sheet-range write, formula evaluation), which have no need for
    /// comma-separated addresses.
    pub(super) fn resolve_multi_area_addr(&self, addr: &str) -> Option<Vec<Rect>> {
        if let Some(r) = parse_multi_area_addr(addr) {
            return Some(r);
        }
        self.named_ranges
            .get(&addr.to_lowercase())
            .and_then(|real| parse_multi_area_addr(real))
            .or_else(|| {
                self.structured_ref_rect(&self.active_sheet, addr)
                    .map(|rect| vec![rect])
            })
    }

    pub fn cells(&self) -> &CellMap {
        self.sheets
            .get(&self.active_sheet)
            .expect("active sheet must exist")
    }

    pub fn cells_mut(&mut self) -> &mut CellMap {
        self.cell_index_dirty = true;
        self.workbook_formula_tracking_valid = false;
        self.recalc_pending.insert(self.active_sheet.clone());
        self.cell_tile_cache
            .lock()
            .expect("cell tile cache mutex poisoned")
            .remove(&self.active_sheet);
        self.next_append_rows.remove(&self.active_sheet);
        self.sheets
            .get_mut(&self.active_sheet)
            .expect("active sheet must exist")
    }

    /// Walks every sheet's formula cells EXACTLY ONCE, offering each one
    /// (`host_key`, current formula text) to `rewrite_fn`, and writing back
    /// whatever it returns (`Ok(Some(new_text))`) -- restoring a leading `=`
    /// iff the original had one, since `CellContent::formula` doesn't
    /// consistently carry one (XLSX-loaded formulas never do, VBA/Python-set
    /// ones often do -- see `xlsx_cell_xml`'s own defensive strip) and a
    /// rewritten formula must not visibly disagree with an untouched
    /// sibling's convention (e.g. via `FORMULATEXT()`). `Ok(None)` or `Err`
    /// (a formula this parser can't parse at all -- external workbook
    /// references, 3D references, anything else the parser doesn't cover)
    /// both leave the formula completely untouched -- the same "stale until
    /// you touch it" status quo every such formula already had.
    ///
    /// Shared plumbing for every workbook-wide formula-text rewrite: 0.14.0-A2's
    /// structural-edit reference shift and sheet-rename's qualifier rewrite
    /// (both below), and range move later (see ROADMAP.md's 0.14.0-A note) --
    /// only what actually gets rewritten differs per caller.
    pub(super) fn rewrite_formulas_workbook_wide<F>(&mut self, mut rewrite_fn: F)
    where
        F: FnMut(&str, &str) -> Result<Option<String>, String>,
    {
        for (host_key, cells) in self.sheets.iter_mut() {
            let updates: Vec<((u32, u32), String)> = cells
                .iter()
                .filter_map(|(&pos, content)| {
                    let f = content.formula.as_ref()?;
                    match rewrite_fn(host_key, f) {
                        Ok(Some(new_f)) => {
                            let final_f = if f.trim_start().starts_with('=') {
                                format!("={new_f}")
                            } else {
                                new_f
                            };
                            Some((pos, final_f))
                        }
                        _ => None,
                    }
                })
                .collect();
            for (pos, new_f) in updates {
                if let Some(formula) = cells.formula_mut(&pos) {
                    *formula = Some(new_f);
                }
            }
        }
    }

    /// Rewrites every formula cell-reference in the WHOLE workbook for a row/column
    /// insert or delete on `edited_key` (`formula::shift_references`, 0.14.0-A /
    /// 0.14.0-A2), in place, before the physical row/col shift below moves any
    /// cells on `edited_key` itself. Every formula cell on every sheet is checked,
    /// not just the ones on `edited_key` -- a formula hosted on a different sheet
    /// can still hold a `Sheet2!A1`-style reference INTO `edited_key`, and an
    /// unqualified reference is only relative to its own host sheet, so whether it
    /// shifts depends on whether the host sheet IS `edited_key` (see
    /// `formula::shift_references`'s own doc comment for the full targeting rule).
    /// `edited_key` is cloned up front so the closure below can borrow it without
    /// also borrowing `self` for the parameter.
    pub(super) fn rewrite_formulas_for_structural_edit(
        &mut self,
        edited_key: &str,
        axis: formula::RefAxis,
        edit: formula::StructuralEdit,
    ) {
        let edited_key = edited_key.to_string();
        self.rewrite_formulas_workbook_wide(|host_key, f| {
            formula::shift_references(f, host_key, &edited_key, axis, edit)
        });
    }

    /// Keep the address-only subset of loaded defined names aligned with row
    /// and column edits. Workbook-scoped names are shifted only when their
    /// target is explicit (`Sheet!A1`); an unqualified workbook name has
    /// context-dependent Excel semantics and is left untouched. Sheet-local
    /// names have an unambiguous host sheet, so both qualified and
    /// unqualified references are shifted there. Unsupported definitions are
    /// never present in these maps and remain opaque in the source XML.
    pub(super) fn rewrite_loaded_named_ranges_for_structural_edit(
        &mut self,
        edited_key: &str,
        axis: formula::RefAxis,
        edit: formula::StructuralEdit,
    ) {
        self.defined_name_structural_edits
            .push((edited_key.to_string(), axis, edit));
        for address in self.loaded_named_ranges.values_mut() {
            if !address.contains('!') {
                continue;
            }
            if let Ok(Some(rewritten)) =
                formula::shift_references(address, edited_key, edited_key, axis, edit)
            {
                *address = rewritten;
            }
        }
        for (host_key, names) in &mut self.scoped_named_ranges {
            for address in names.values_mut() {
                if let Ok(Some(rewritten)) =
                    formula::shift_references(address, host_key, edited_key, axis, edit)
                {
                    *address = rewritten;
                }
            }
        }
    }

    /// Shifts every merge on `key` for a row/col structural edit -- `shift_merge_rect`,
    /// see its own doc comment for the exact clamp/drop rules (0.14.0-B Phase 2). Unlike
    /// formula references, merges are per-sheet-only here: nothing else in the workbook
    /// can hold a "reference" to a merge, so only `key`'s own map needs touching.
    pub(super) fn shift_merged_ranges_for_structural_edit(
        &mut self,
        key: &str,
        axis: formula::RefAxis,
        edit: formula::StructuralEdit,
    ) {
        let Some(merges) = self.merged_ranges.get(key) else {
            return;
        };
        let shifted: Vec<MergeRect> = merges
            .iter()
            .filter_map(|&rect| shift_merge_rect(rect, axis, edit))
            .collect();
        self.merged_ranges.insert(key.to_string(), shifted);
    }

    /// Moves every `Range` object the macro still holds -- `Set r = ...`
    /// variables (local, suspended caller frames and module level) and open
    /// `With` targets -- along with a row/column insert or delete on `key`,
    /// the way Excel keeps a `Range` object pointing at the same cells. A
    /// range whose cells are all deleted becomes `Nothing` (Excel's "object
    /// required" on the next use).
    pub(super) fn shift_range_objects_for_structural_edit(
        &mut self,
        key: &str,
        axis: formula::RefAxis,
        edit: formula::StructuralEdit,
    ) {
        let shift = |range: &mut RangeRef| -> bool {
            if range.sheet != key {
                return true;
            }
            range.areas = range
                .areas
                .iter()
                .filter_map(|area| {
                    let rect = (
                        (area.start_row, area.start_col),
                        (area.end_row, area.end_col),
                    );
                    let ((r1, c1), (r2, c2)) = shift_table_rect(rect, axis, edit)?;
                    Some(Rect {
                        start_row: r1,
                        start_col: c1,
                        end_row: r2,
                        end_col: c2,
                    })
                })
                .collect();
            !range.areas.is_empty()
        };
        let shift_object = |object: &mut ObjectRef| {
            if let ObjectRef::Range(range) = object
                && !shift(range)
            {
                *object = ObjectRef::Nothing;
            }
        };
        self.object_variables.values_mut().for_each(shift_object);
        self.module_object_variables
            .values_mut()
            .for_each(shift_object);
        for frame in &mut self.suspended_frames {
            frame.object_variables.values_mut().for_each(shift_object);
        }
        for value in &mut self.with_stack {
            match value {
                WithValue::Range(range) | WithValue::Format(range, _) => {
                    if !shift(range) {
                        *value = WithValue::Unmodeled;
                    }
                }
                WithValue::Object(object) => shift_object(object),
                _ => {}
            }
        }
    }

    /// Shifts every table's `ref` on `key` for a row/col structural edit (0.16.0-A1) --
    /// `shift_table_rect`, same 2D-rect shape as `shift_merged_ranges_for_structural_edit`
    /// above but WITHOUT that function's merge-specific single-cell-collapse rule (a
    /// table has no "must span at least 2 cells" invariant the way a merge does). A
    /// table whose range collapses entirely (fully inside a deleted band) is dropped.
    /// Read-only bookkeeping only -- 0.16.0-A1 has no table-editing API yet, this just
    /// keeps `tables()` reporting a table's real current position after an edit.
    pub(super) fn shift_tables_for_structural_edit(
        &mut self,
        key: &str,
        axis: formula::RefAxis,
        edit: formula::StructuralEdit,
    ) {
        let Some(tables) = self.tables.get(key) else {
            return;
        };
        let shifted: Vec<TableDef> = tables
            .iter()
            .filter_map(|t| {
                let new_ref = shift_table_rect(t.ref_range, axis, edit)?;
                // The nested `<autoFilter>` (if present) covers the same area as the
                // table's own `ref` in every real fixture seen so far -- shift it
                // identically rather than leaving it stale. Dropped (not just left as
                // the pre-edit value) if it collapses on its own, same policy as the
                // table's own ref.
                let new_auto_filter_ref = t
                    .auto_filter_ref
                    .and_then(|r| shift_table_rect(r, axis, edit));
                // 0.16.0-B2: `autofilter_columns`' `col_offset` is relative to
                // `auto_filter_ref`'s own left edge -- same shift shape
                // `shift_autofilters_for_structural_edit` already uses for the
                // standalone case, reused here rather than duplicated as a new
                // primitive. Dropped entirely if `auto_filter_ref` itself collapsed
                // (nothing left to be relative to); row-axis edits never touch a
                // column offset.
                let autofilter_columns = match new_auto_filter_ref {
                    None => Vec::new(),
                    Some(_) if axis == formula::RefAxis::Row => t.autofilter_columns.clone(),
                    Some(new_afr) => {
                        let old_c1 = t.auto_filter_ref.map(|r| r.0.1).unwrap_or(0);
                        let new_c1 = new_afr.0.1;
                        t.autofilter_columns
                            .iter()
                            .filter_map(|c| {
                                match formula::shift_cell_coord(old_c1 + c.col_offset, edit) {
                                    formula::CellShift::Unchanged => Some(c.clone()),
                                    formula::CellShift::Deleted => None,
                                    formula::CellShift::Moved(new_abs) => {
                                        let new_offset = new_abs - new_c1;
                                        if new_offset == c.col_offset {
                                            Some(c.clone())
                                        } else {
                                            Some(FilterColumn {
                                                col_offset: new_offset,
                                                dirty: true,
                                                ..c.clone()
                                            })
                                        }
                                    }
                                }
                            })
                            .collect()
                    }
                };
                let old_offsets: HashSet<u32> =
                    t.autofilter_columns.iter().map(|c| c.col_offset).collect();
                let new_offsets: HashSet<u32> =
                    autofilter_columns.iter().map(|c| c.col_offset).collect();
                let mut new_t = TableDef {
                    ref_range: new_ref,
                    auto_filter_ref: new_auto_filter_ref,
                    autofilter_columns: autofilter_columns.clone(),
                    ..t.clone()
                };
                // 0.16.0-A2: persist the shift, closing the gap 0.16.0-A1 left behind
                // (in-memory `tables()` already reported it correctly; the saved file
                // never did). Recorded even if `source_part` is empty -- the writer
                // simply has nothing to patch in that case, same as any other edit on
                // a table with no real source part.
                new_t.pending_edits.push(TableEditOp::Resize(new_ref));
                if let Some(afr) = new_auto_filter_ref {
                    new_t.pending_edits.push(TableEditOp::ResizeAutoFilter(afr));
                }
                // A dropped or moved column needs its stale-`colId` XML entry cleared
                // before (if moved) the new one is written -- `SetFilterColumn`'s own
                // write-time patch only ever replaces an entry matching its OWN
                // `col_offset`, so a renumbered offset would otherwise leave both the
                // old and new `<filterColumn>` present.
                for old in old_offsets.difference(&new_offsets) {
                    new_t
                        .pending_edits
                        .push(TableEditOp::ClearFilterColumn(*old));
                }
                for c in autofilter_columns.iter().filter(|c| c.dirty) {
                    new_t.pending_edits.push(TableEditOp::SetFilterColumn(
                        c.col_offset,
                        c.criteria.clone(),
                    ));
                }
                Some(new_t)
            })
            .collect();
        self.tables.insert(key.to_string(), shifted);
    }

    /// Edits an existing table on `key` (0.16.0-A2) -- rename (`display_name`), resize
    /// (`ref_range`), restyle, totals-row show/hide, and column add/remove. `name` matches
    /// against the table's CURRENT `display_name` first, falling back to its legacy `name`
    /// (the two are usually identical; only `display_name` is ever mutated by this call,
    /// so `name` stays a stable lookup key across renames).
    ///
    /// Mutates the matched `TableDef`'s typed fields directly and immediately (no
    /// `pending_*` deferred-resolution needed here, unlike `set_style_on_sheet` -- each
    /// `<table>` is its own independent record, never shared/interned the way `<cellXfs>`
    /// is), so `tables()` reflects every change right away. The corresponding
    /// `TableEditOp`s are ALSO recorded on `pending_edits`, applied against the table's
    /// original raw bytes at save time (`reader::apply_table_edits`) -- see
    /// `internal_docs/tables-0.16.0-a-design.md`'s A2 Addendum for why a full
    /// reserialize-from-struct isn't safe (`id`/`xr:uid`/`xr3:uid` and attribute order
    /// would be silently dropped).
    ///
    /// Column ADD only ever appends at the table's right edge (widening `ref` by one
    /// column); column REMOVE accepts any existing column by name, narrows `ref` by one
    /// column, and -- matching real Excel's own UI behavior -- deletes every cell in that
    /// column's full range within the table (header row through totals row, not just the
    /// data rows) and shifts every column to its right left by one to close the gap.
    /// Validated fully (every requested column name exists) before any mutation happens,
    /// matching this codebase's "all-or-nothing" convention for multi-part edits
    /// (`set_range`).
    ///
    /// Structured references/calculated-column authoring remain out of scope entirely
    /// (milestone-wide exclusion) -- a newly added column has no
    /// `calculated_column_formula`, and an existing one's formula text is left untouched
    /// by every operation here.
    #[allow(clippy::too_many_arguments)]
    pub fn edit_table_on_sheet(
        &mut self,
        key: &str,
        name: &str,
        display_name: Option<&str>,
        ref_range: Option<MergeRect>,
        style_name: Option<&str>,
        totals_row_shown: Option<bool>,
        add_columns: &[String],
        remove_columns: &[String],
    ) -> Result<(), String> {
        let Some(tables) = self.tables.get(key) else {
            return Err(format!("Sheet '{key}' has no tables"));
        };
        let Some(idx) = tables
            .iter()
            .position(|t| t.display_name == name || t.name == name)
        else {
            return Err(format!("Table '{name}' not found on sheet '{key}'"));
        };
        // Validate every requested removal BEFORE mutating anything -- an unknown column
        // name must reject the whole call, not partially apply.
        for col_name in remove_columns {
            if !tables[idx].columns.iter().any(|c| &c.name == col_name) {
                return Err(format!("Column '{col_name}' not found on table '{name}'"));
            }
        }
        self.workbook_formula_structure_dirty = true;

        // Column removals shift cell data -- collected here (needs the table's CURRENT
        // ref/column-position state, computed one removal at a time since each shifts
        // subsequent positions) and applied after the table mutation below releases its
        // borrow into `self.tables`. `orig_c2` is the table's right boundary BEFORE this
        // removal narrows it -- the shift bound, not "shift until an empty cell", since a
        // legitimately blank cell inside the table's own data must not stop the shift early.
        let mut cell_shifts: Vec<(u32, u32, u32, u32)> = Vec::new(); // (abs_col_removed, row1, row2, orig_c2)

        let tables = self.tables.get_mut(key).expect("checked above");
        let table = &mut tables[idx];

        if let Some(dn) = display_name {
            table.display_name = dn.to_string();
            table
                .pending_edits
                .push(TableEditOp::SetDisplayName(dn.to_string()));
        }
        if let Some(rect) = ref_range {
            table.ref_range = rect;
            table.pending_edits.push(TableEditOp::Resize(rect));
        }
        if let Some(sn) = style_name {
            table.style_name = Some(sn.to_string());
            table
                .pending_edits
                .push(TableEditOp::SetStyle(Some(sn.to_string())));
        }
        if let Some(shown) = totals_row_shown {
            table.totals_row_shown = shown;
            table
                .pending_edits
                .push(TableEditOp::SetTotalsRowShown(shown));
        }
        for col_name in remove_columns {
            let pos = table
                .columns
                .iter()
                .position(|c| &c.name == col_name)
                .expect("validated above");
            let ((r1, c1), (r2, c2)) = table.ref_range;
            let abs_col = c1 + pos as u32;
            table.columns.remove(pos);
            table.ref_range = ((r1, c1), (r2, c2.saturating_sub(1)));
            table
                .pending_edits
                .push(TableEditOp::RemoveColumn(col_name.clone()));
            // `RemoveColumn`'s own XML patch only touches `<tableColumns>` -- the root
            // `ref` needs its own explicit op, same as any other resize.
            table
                .pending_edits
                .push(TableEditOp::Resize(table.ref_range));
            cell_shifts.push((abs_col, r1, r2, c2));
        }
        for col_name in add_columns {
            table.columns.push(TableColumn {
                id: None,
                name: col_name.clone(),
                totals_row_function: None,
                totals_row_label: None,
                calculated_column_formula: None,
            });
            let ((r1, c1), (r2, c2)) = table.ref_range;
            table.ref_range = ((r1, c1), (r2, c2 + 1));
            table
                .pending_edits
                .push(TableEditOp::AddColumn(col_name.clone()));
            // Same as RemoveColumn: AddColumn's own XML patch only touches
            // `<tableColumns>`, ref needs its own explicit resize op.
            table
                .pending_edits
                .push(TableEditOp::Resize(table.ref_range));
        }

        // Apply each removal's cell-data delete + left-shift, in request order. Full
        // `CellContent` (formula text included, not just a resolved value) is moved via
        // direct HashMap remove/insert -- `read_rect`/`write_rect` only carry `Variant`
        // values and would silently drop a shifted cell's formula. Shifts exactly
        // `[abs_col+1, orig_c2]`, never further -- bounded by the table's own original
        // width, not by scanning for the first empty cell (a legitimately blank cell
        // inside the table's own data must not stop the shift early).
        let Some(cells) = self.sheet_cells_mut(key) else {
            return Ok(());
        };
        for (abs_col, r1, r2, orig_c2) in cell_shifts {
            for row in r1..=r2 {
                cells.remove(&(row, abs_col));
                for col in (abs_col + 1)..=orig_c2 {
                    match cells.remove(&(row, col)) {
                        Some(v) => {
                            cells.insert((row, col - 1), v);
                        }
                        None => {
                            cells.remove(&(row, col - 1));
                        }
                    }
                }
            }
        }
        Ok(())
    }

    /// Sets (replacing any existing criteria on the same column) or adds `col_offset`'s
    /// filter criteria on `table_name`'s own nested `<autoFilter>` (0.16.0-B2). Reuses
    /// the exact same `FilterColumn`/`FilterCriteria` model and `evaluate_and_hide_rows`
    /// engine `set_filter_column_on_sheet` (0.16.0-B1) built for the standalone case --
    /// the only new code is where the criteria is stored (`TableDef.autofilter_columns`)
    /// and how it's persisted (`TableEditOp::SetFilterColumn`, patching the table's own
    /// nested `<autoFilter>` span, not the worksheet-level one). `Err` if `table_name`
    /// doesn't exist, has no `<autoFilter>` at all (e.g. an 0.16.0-A3-created table with
    /// filtering never turned on), or `col_offset` falls outside its width -- same
    /// "reject a bad index rather than swallow it" bias as the standalone method.
    pub fn set_table_filter_column_on_sheet(
        &mut self,
        key: &str,
        table_name: &str,
        col_offset: u32,
        criteria: FilterCriteria,
    ) -> Result<(), String> {
        let Some(tables) = self.tables.get(key) else {
            return Err(format!("Sheet '{key}' has no tables"));
        };
        let Some(idx) = tables
            .iter()
            .position(|t| t.display_name == table_name || t.name == table_name)
        else {
            return Err(format!("Table '{table_name}' not found on sheet '{key}'"));
        };
        let tables = self.tables.get_mut(key).expect("checked above");
        let table = &mut tables[idx];
        let Some(af_ref) = table.auto_filter_ref else {
            return Err(format!("Table '{table_name}' has no autoFilter"));
        };
        let width = af_ref.1.1 - af_ref.0.1;
        if col_offset > width {
            return Err(format!(
                "col_offset {col_offset} out of range (table autoFilter spans {} column(s))",
                width + 1
            ));
        }
        match table
            .autofilter_columns
            .iter_mut()
            .find(|c| c.col_offset == col_offset)
        {
            Some(existing) => {
                existing.criteria = criteria.clone();
                existing.raw_span = None;
                existing.dirty = false;
            }
            None => table.autofilter_columns.push(FilterColumn {
                col_offset,
                hidden_button: false,
                show_button: true,
                criteria: criteria.clone(),
                raw_span: None,
                dirty: false,
            }),
        }
        table
            .pending_edits
            .push(TableEditOp::SetFilterColumn(col_offset, criteria));
        self.reapply_table_autofilter_hide_state(key, idx);
        Ok(())
    }

    /// Removes `col_offset`'s filter criteria on `table_name`'s own nested
    /// `<autoFilter>` (0.16.0-B2), leaving the autofilter itself (and its other
    /// columns' criteria) in place. `Err` if `table_name` doesn't exist or has no
    /// `<autoFilter>`; a `col_offset` with no active criteria is a silent no-op, same
    /// convention as `clear_filter_column_on_sheet`.
    pub fn clear_table_filter_column_on_sheet(
        &mut self,
        key: &str,
        table_name: &str,
        col_offset: u32,
    ) -> Result<(), String> {
        let Some(tables) = self.tables.get(key) else {
            return Err(format!("Sheet '{key}' has no tables"));
        };
        let Some(idx) = tables
            .iter()
            .position(|t| t.display_name == table_name || t.name == table_name)
        else {
            return Err(format!("Table '{table_name}' not found on sheet '{key}'"));
        };
        let tables = self.tables.get_mut(key).expect("checked above");
        let table = &mut tables[idx];
        if table.auto_filter_ref.is_none() {
            return Err(format!("Table '{table_name}' has no autoFilter"));
        }
        table
            .autofilter_columns
            .retain(|c| c.col_offset != col_offset);
        table
            .pending_edits
            .push(TableEditOp::ClearFilterColumn(col_offset));
        self.reapply_table_autofilter_hide_state(key, idx);
        Ok(())
    }

    /// Shifts every data-validation rule's `sqref` areas on `key` for a row/col
    /// structural edit (0.16.0-C) -- reuses `shift_table_rect`'s exact 2D-rect
    /// arithmetic (a `sqref` area, like a table `ref`, has no "must span >=2 cells"
    /// invariant a merge has). A rule's MULTI-area `sqref` keeps whichever individual
    /// areas survive the shift; a rule whose EVERY area collapses is dropped entirely
    /// (nothing left to validate). Only marks a rule `dirty` (and this sheet
    /// `data_validations_touched`) when the shift genuinely changed something -- an
    /// edit that doesn't intersect a given rule's `sqref` at all leaves it byte-for-byte
    /// untouched, same "don't reorder what didn't change" discipline as `TableDef`'s own
    /// write path. `raw_span` itself is NOT patched here: only the parsed `sqref` field
    /// updates now, the actual `with_attr` patch happens once at save time (see
    /// `resolve_data_validations_for_sheet`, `src/lib.rs`) -- mirrors how
    /// `shift_tables_for_structural_edit` above only touches `TableDef`'s parsed fields,
    /// never `raw_entries` bytes, until save.
    pub(super) fn shift_data_validations_for_structural_edit(
        &mut self,
        key: &str,
        axis: formula::RefAxis,
        edit: formula::StructuralEdit,
    ) {
        let Some(rules) = self.data_validations.get(key) else {
            return;
        };
        let mut any_changed = false;
        let shifted: Vec<DataValidationRule> = rules
            .iter()
            .filter_map(|r| {
                let new_sqref: Vec<MergeRect> = r
                    .sqref
                    .iter()
                    .filter_map(|&rect| shift_table_rect(rect, axis, edit))
                    .collect();
                if new_sqref.is_empty() {
                    any_changed = true;
                    return None;
                }
                if new_sqref == r.sqref {
                    return Some(r.clone());
                }
                any_changed = true;
                Some(DataValidationRule {
                    sqref: new_sqref,
                    dirty: true,
                    ..r.clone()
                })
            })
            .collect();
        if any_changed {
            self.data_validations_touched.insert(key.to_string());
        }
        self.data_validations.insert(key.to_string(), shifted);
    }

    /// Keeps read-only SpecialCells metadata aligned with row/column edits.
    pub(super) fn shift_special_cells_metadata_for_structural_edit(
        &mut self,
        key: &str,
        axis: formula::RefAxis,
        edit: formula::StructuralEdit,
    ) {
        if let Some(images) = self.new_images.get_mut(key) {
            // A picture over deleted rows/columns stays, moved to the first
            // surviving one, as Excel does.
            for image in images.iter_mut() {
                let coordinate = match axis {
                    formula::RefAxis::Row => &mut image.row,
                    formula::RefAxis::Col => &mut image.col,
                };
                *coordinate = formula::shift_bound_low(*coordinate, edit).max(1);
            }
        }
        if let Some(charts) = self.new_charts.get_mut(key) {
            for chart in charts.iter_mut() {
                let coordinate = match axis {
                    formula::RefAxis::Row => &mut chart.from_row,
                    formula::RefAxis::Col => &mut chart.from_col,
                };
                *coordinate = formula::shift_bound_low(*coordinate, edit).max(1);
            }
        }
        if let Some(rules) = self.new_conditional_formats.get(key) {
            let shifted: Vec<ConditionalFormatRule> = rules
                .iter()
                .filter_map(|rule| {
                    let sqref: Vec<_> = rule
                        .sqref
                        .iter()
                        .filter_map(|&rect| shift_table_rect(rect, axis, edit))
                        .collect();
                    (!sqref.is_empty()).then(|| ConditionalFormatRule {
                        sqref,
                        ..rule.clone()
                    })
                })
                .collect();
            self.new_conditional_formats
                .insert(key.to_string(), shifted);
        }
        if let Some(groups) = self.conditional_format_ranges.get(key) {
            let shifted: Vec<Vec<MergeRect>> = groups
                .iter()
                .filter_map(|group| {
                    let rects: Vec<_> = group
                        .iter()
                        .filter_map(|&rect| shift_table_rect(rect, axis, edit))
                        .collect();
                    (!rects.is_empty()).then_some(rects)
                })
                .collect();
            self.conditional_format_ranges
                .insert(key.to_string(), shifted);
        }
        if let Some(comments) = self.comment_cells.get(key) {
            let shifted = comments
                .iter()
                .filter_map(|&(row, col)| {
                    let coordinate = match axis {
                        formula::RefAxis::Row => row,
                        formula::RefAxis::Col => col,
                    };
                    match formula::shift_cell_coord(coordinate, edit) {
                        formula::CellShift::Deleted => None,
                        formula::CellShift::Unchanged => Some((row, col)),
                        formula::CellShift::Moved(next) => Some(match axis {
                            formula::RefAxis::Row => (next, col),
                            formula::RefAxis::Col => (row, next),
                        }),
                    }
                })
                .collect();
            self.comment_cells.insert(key.to_string(), shifted);
        }
    }

    /// Shifts `key`'s standalone autofilter for a row/col structural edit (0.16.0-B) --
    /// `ref_range` reuses `shift_table_rect`'s exact 2D-rect arithmetic, like `tables`/
    /// `data_validations`' own `sqref` areas. A row-axis edit never touches `col_offset`
    /// (rows don't affect which column a `FilterColumn` targets) -- only a column-axis
    /// edit converts each offset to an absolute column (`old ref_range.c1 + col_offset`),
    /// shifts it via `formula::shift_cell_coord` (single-index shape, matching
    /// `row_heights`' own per-cell shift more than a range's), drops the column entirely
    /// if its absolute position falls inside a deleted band, then reconverts against the
    /// NEW `ref_range`'s left edge. Marks `dirty` only when a column's offset actually
    /// changes numerically -- an edit outside `ref_range` shifts both the rect and every
    /// column's absolute position by the same delta, leaving relative offsets (and thus
    /// `raw_span`) untouched, same "don't reorder what didn't change" discipline as
    /// `shift_data_validations_for_structural_edit`. The whole autofilter is dropped if
    /// `ref_range` itself collapses to nothing.
    pub(super) fn shift_autofilters_for_structural_edit(
        &mut self,
        key: &str,
        axis: formula::RefAxis,
        edit: formula::StructuralEdit,
    ) {
        let Some(af) = self.autofilters.get(key) else {
            return;
        };
        let Some(new_ref) = shift_table_rect(af.ref_range, axis, edit) else {
            self.autofilters.remove(key);
            self.autofilters_touched.insert(key.to_string());
            return;
        };
        let mut any_changed = new_ref != af.ref_range;
        let old_c1 = af.ref_range.0.1;
        let new_c1 = new_ref.0.1;
        let mut dropped = false;
        let columns: Vec<FilterColumn> = af
            .columns
            .iter()
            .filter_map(|c| {
                if axis == formula::RefAxis::Row {
                    return Some(c.clone());
                }
                match formula::shift_cell_coord(old_c1 + c.col_offset, edit) {
                    formula::CellShift::Unchanged => Some(c.clone()),
                    formula::CellShift::Deleted => {
                        dropped = true;
                        None
                    }
                    formula::CellShift::Moved(new_abs) => {
                        let new_offset = new_abs - new_c1;
                        if new_offset == c.col_offset {
                            Some(c.clone())
                        } else {
                            Some(FilterColumn {
                                col_offset: new_offset,
                                dirty: true,
                                ..c.clone()
                            })
                        }
                    }
                }
            })
            .collect();
        if dropped || columns.iter().any(|c| c.dirty) {
            any_changed = true;
        }
        self.autofilters.insert(
            key.to_string(),
            AutoFilterDef {
                ref_range: new_ref,
                columns,
            },
        );
        if any_changed {
            self.autofilters_touched.insert(key.to_string());
        }
    }

    /// Creates a new table on `key` from scratch (0.16.0-A3). `ref_range`'s first (header)
    /// row must already hold the column names the new table will use -- this call never
    /// writes any cell value itself, matching real Excel/`openpyxl`'s own "Insert Table"
    /// behavior over pre-existing headers (confirmed against a real `openpyxl`-authored
    /// sample; see `internal_docs/tables-0.16.0-a-design.md`'s A3 Addendum). Rejects a
    /// blank header cell (cheap to check since the row is already being read, and a real,
    /// easy-to-hit corrupt-file-producing case if let through) and a `ref_range` that
    /// overlaps any table already on this sheet (real Excel's own restriction, and the one
    /// deliberate exception to this project's "no speculative validation" default -- the
    /// data needed is already loaded, and the failure mode is a genuinely broken file).
    ///
    /// The new `TableDef`'s `source_part` is left empty, which the writer already treats
    /// as "no raw bytes to patch" (0.16.0-A2's own signal for a table that isn't backed by
    /// any real ZIP part) -- 0.16.0-A3 extends that same signal at save time to mean
    /// "synthesize this table's `xl/tables/tableN.xml`, its owning sheet's `.rels` entry,
    /// `<tableParts>` entry, and `[Content_Types].xml` registration from scratch"
    /// (`reader::render_table_xml`), rather than patching existing bytes the way
    /// `apply_table_edits` does for an already-loaded table.
    pub fn create_table_on_sheet(
        &mut self,
        key: &str,
        ref_range: MergeRect,
        name: Option<&str>,
        display_name: Option<&str>,
        style_name: Option<&str>,
    ) -> Result<(), String> {
        if name.is_none() && display_name.is_none() {
            return Err("create_table requires name or display_name".to_string());
        }
        if let Some(existing) = self.tables.get(key)
            && existing
                .iter()
                .any(|t| rects_overlap(t.ref_range, ref_range))
        {
            return Err("table range overlaps an existing table on this sheet".to_string());
        }

        let ((r1, c1), (_, c2)) = ref_range;
        let header_row = self
            .read_rect(key, r1, c1, r1, c2)
            .into_iter()
            .next()
            .unwrap_or_default();
        let mut columns = Vec::with_capacity(header_row.len());
        for v in &header_row {
            if matches!(v, Variant::Empty) {
                return Err("table header row must have no blank cells".to_string());
            }
            columns.push(TableColumn {
                id: None,
                name: v.to_string(),
                totals_row_function: None,
                totals_row_label: None,
                calculated_column_formula: None,
            });
        }

        let resolved_display_name = display_name.or(name).expect("checked above").to_string();
        let resolved_name = name.unwrap_or(&resolved_display_name).to_string();

        let table = TableDef {
            name: resolved_name,
            display_name: resolved_display_name,
            ref_range,
            header_row_count: 1,
            totals_row_count: 0,
            totals_row_shown: false,
            columns,
            style_name: style_name.map(str::to_string),
            auto_filter_ref: Some(ref_range),
            autofilter_columns: Vec::new(),
            source_part: String::new(),
            pending_edits: Vec::new(),
        };
        self.tables.entry(key.to_string()).or_default().push(table);
        Ok(())
    }

    /// Shifts `key`'s hidden-row/column intervals for a structural edit
    /// (0.14.0-B Phase 3) -- only the axis actually being edited is
    /// touched, since inserting/deleting rows can't affect which COLUMNS
    /// are hidden and vice versa (unlike a merge, which is 2D and can be
    /// affected on either axis). Reuses `shift_interval`'s clamp arithmetic
    /// -- same primitive as merges/formula ranges, no degenerate-size drop
    /// needed here (a hidden interval spanning a single row/column is
    /// perfectly normal, unlike a 1-cell merge). No range-move counterpart:
    /// hidden state belongs to the row/column itself, not to the cell
    /// content that moves through it, so `move_range_on_sheet` (which only
    /// relocates cell contents) has nothing to do with this map.
    pub(super) fn shift_hidden_intervals_for_structural_edit(
        &mut self,
        key: &str,
        axis: formula::RefAxis,
        edit: formula::StructuralEdit,
    ) {
        let Some(vis) = self.sheet_visibility.get_mut(key) else {
            return;
        };
        let intervals = match axis {
            formula::RefAxis::Row => &mut vis.hidden_rows,
            formula::RefAxis::Col => &mut vis.hidden_columns,
        };
        *intervals = intervals
            .iter()
            .filter_map(|&iv| shift_interval(iv, edit))
            .collect();
    }

    /// Shifts `key`'s per-cell style indices and number formats for a
    /// structural edit (0.14.0-B Phase 4) -- `shift_keyed_cell_map`, see its
    /// own doc comment. Unlike merges/hidden intervals, both maps use the
    /// exact same per-cell shape, so one generic helper backs both calls.
    pub(super) fn shift_cell_metadata_for_structural_edit(
        &mut self,
        key: &str,
        axis: formula::RefAxis,
        edit: formula::StructuralEdit,
    ) {
        if let Some(styles) = self.cell_style_indices.get(key) {
            let shifted = shift_keyed_cell_map(styles, axis, edit);
            self.cell_style_indices.insert(key.to_string(), shifted);
        }
        if let Some(formats) = self.cell_number_formats.get(key) {
            let shifted = shift_keyed_cell_map(formats, axis, edit);
            self.cell_number_formats.insert(key.to_string(), shifted);
        }
        if let Some(links) = self.hyperlink_edits.get(key) {
            let shifted = shift_keyed_cell_map(links, axis, edit);
            self.hyperlink_edits.insert(key.to_string(), shifted);
        }
        if let Some(notes) = self.source_comments.get(key) {
            let shifted = shift_keyed_cell_map(notes, axis, edit);
            self.source_comments.insert(key.to_string(), shifted);
        }
        if let Some(notes) = self.comment_edits.get(key) {
            let shifted = shift_keyed_cell_map(notes, axis, edit);
            self.comment_edits.insert(key.to_string(), shifted);
        }
        if let Some(pending) = self.pending_number_formats.get(key) {
            let shifted = shift_keyed_cell_map(pending, axis, edit);
            self.pending_number_formats.insert(key.to_string(), shifted);
        }
        if let Some(pending) = self.pending_style_attrs.get(key) {
            let shifted = shift_keyed_cell_map(pending, axis, edit);
            self.pending_style_attrs.insert(key.to_string(), shifted);
        }
        if let Some(pending) = self.pending_style_copies.get(key) {
            let shifted = shift_style_copy_map(pending, axis, edit);
            self.pending_style_copies.insert(key.to_string(), shifted);
        }
        self.shift_rich_text_for_structural_edit(key, axis, edit);
    }

    /// Shifts `key`'s explicit row heights for a row-axis structural edit
    /// (0.14.0-B Tier 2). Row-axis only by construction -- unlike merges/
    /// hidden intervals, a row height has no column dimension to be affected
    /// by a column-axis edit, so this is only ever called from
    /// `insert_rows_on_sheet`/`delete_rows_on_sheet`, never the `_cols_`
    /// siblings. Reuses `formula::shift_cell_coord` (single-index shape,
    /// matching `cell_style_indices`'s single-cell shape more than a range's).
    /// No range-move counterpart -- a row height belongs to the row itself,
    /// not to the cell content that moves through it, same reasoning as
    /// `sheet_visibility` (0.14.0-B Phase 3).
    pub(super) fn shift_row_heights_for_structural_edit(
        &mut self,
        key: &str,
        edit: formula::StructuralEdit,
    ) {
        let Some(heights) = self.row_heights.get(key) else {
            return;
        };
        let mut shifted = HashMap::new();
        for (&row, &height) in heights {
            match formula::shift_cell_coord(row, edit) {
                formula::CellShift::Unchanged => {
                    shifted.insert(row, height);
                }
                formula::CellShift::Deleted => {}
                formula::CellShift::Moved(new_row) => {
                    shifted.insert(new_row, height);
                }
            }
        }
        self.row_heights.insert(key.to_string(), shifted);
    }

    /// Column-axis mirror of `shift_row_heights_for_structural_edit` --
    /// column-axis only by construction, only ever called from
    /// `insert_cols_on_sheet`/`delete_cols_on_sheet`. `column_widths` is
    /// range-shaped (`(min, max, width)`, like `merged_ranges`'s column
    /// dimension), so this reuses `shift_bound_low`/`shift_bound_high`
    /// instead -- no degenerate-size drop needed, unlike a merge: a
    /// single-column width entry is perfectly ordinary. No range-move
    /// counterpart, same reasoning as row heights above.
    pub(super) fn shift_column_widths_for_structural_edit(
        &mut self,
        key: &str,
        edit: formula::StructuralEdit,
    ) {
        let Some(widths) = self.column_widths.get(key) else {
            return;
        };
        let shifted: Vec<(u32, u32, f64)> = widths
            .iter()
            .filter_map(|&(min, max, width)| {
                let new_low = formula::shift_bound_low(min, edit);
                let new_high = formula::shift_bound_high(max, edit);
                if new_low as i64 > new_high {
                    None
                } else {
                    Some((new_low, new_high as u32, width))
                }
            })
            .collect();
        self.column_widths.insert(key.to_string(), shifted);
    }

    /// Row-axis mirror of `shift_row_heights_for_structural_edit`, for `row_styles`
    /// (0.15.0-C2) instead of `row_heights` -- identical shift logic, just a `u32`
    /// style index carried through instead of an `f64` height.
    pub(super) fn shift_row_styles_for_structural_edit(
        &mut self,
        key: &str,
        edit: formula::StructuralEdit,
    ) {
        let Some(styles) = self.row_styles.get(key) else {
            return;
        };
        let mut shifted = HashMap::new();
        for (&row, &style) in styles {
            match formula::shift_cell_coord(row, edit) {
                formula::CellShift::Unchanged => {
                    shifted.insert(row, style);
                }
                formula::CellShift::Deleted => {}
                formula::CellShift::Moved(new_row) => {
                    shifted.insert(new_row, style);
                }
            }
        }
        self.row_styles.insert(key.to_string(), shifted);
    }

    /// Column-axis mirror of `shift_column_widths_for_structural_edit`, for
    /// `column_styles` (0.15.0-C2) instead of `column_widths` -- identical shift
    /// logic, just a `u32` style index carried through instead of an `f64` width.
    pub(super) fn shift_column_styles_for_structural_edit(
        &mut self,
        key: &str,
        edit: formula::StructuralEdit,
    ) {
        let Some(styles) = self.column_styles.get(key) else {
            return;
        };
        let shifted: Vec<(u32, u32, u32)> = styles
            .iter()
            .filter_map(|&(min, max, style)| {
                let new_low = formula::shift_bound_low(min, edit);
                let new_high = formula::shift_bound_high(max, edit);
                if new_low as i64 > new_high {
                    None
                } else {
                    Some((new_low, new_high as u32, style))
                }
            })
            .collect();
        self.column_styles.insert(key.to_string(), shifted);
    }

    /// Rewrites every formula reference qualified with `old_key` (workbook-wide,
    /// regardless of which sheet hosts the formula) to name `new_name` instead --
    /// `formula::rename_sheet_references`, see its own doc comment for the exact
    /// targeting/quoting rules. Unqualified references are never touched (renaming
    /// a sheet never changes what a bare `A1` means to a formula already on it).
    pub(super) fn rewrite_qualifiers_for_rename(&mut self, old_key: &str, new_name: &str) {
        self.rewrite_formulas_workbook_wide(|_host_key, f| {
            formula::rename_sheet_references(f, old_key, new_name)
        });
    }

    pub(super) fn rewrite_loaded_named_ranges_for_rename(&mut self, old_key: &str, new_name: &str) {
        for address in self.loaded_named_ranges.values_mut() {
            if let Ok(Some(rewritten)) =
                formula::rename_sheet_references(address, old_key, new_name)
            {
                *address = rewritten;
            }
        }
        if let Some(mut names) = self.scoped_named_ranges.remove(old_key) {
            for address in names.values_mut() {
                if let Ok(Some(rewritten)) =
                    formula::rename_sheet_references(address, old_key, new_name)
                {
                    *address = rewritten;
                }
            }
            self.scoped_named_ranges
                .insert(new_name.to_lowercase(), names);
        }
    }

    /// Maps table structured references (`Sales[Amount]`) to stand-in defined
    /// names the formula parser accepts. Each stand-in is letters only and
    /// unique per table, column and specifier (see `structured_token_part`).
    pub(super) fn structured_formula_ranges(
        &self,
    ) -> (HashMap<String, String>, HashMap<String, String>) {
        let mut ranges = HashMap::new();
        let mut named_ranges = HashMap::new();
        let mut register = |pattern: String, token: String, address: String| {
            ranges.insert(pattern.to_ascii_lowercase(), token.clone());
            named_ranges.insert(token, address);
        };
        for (sheet, tables) in &self.tables {
            for table in tables {
                let table_start = table.ref_range.0.0;
                let table_end = table.ref_range.1.0;
                let table_left = table.ref_range.0.1;
                let table_right = table.ref_range.1.1;
                let data_start = table_start + table.header_row_count;
                let data_end = table_end.saturating_sub(table.totals_row_count);
                let col_address = |start: u32, end: u32, col: u32| {
                    let col_letter = crate::formula::eval::col_to_letter(col);
                    format!("{}!{}{}:{}{}", sheet, col_letter, start, col_letter, end)
                };
                let rect_address = |start: u32, end: u32| {
                    format!(
                        "{}!{}{}:{}{}",
                        sheet,
                        crate::formula::eval::col_to_letter(table_left),
                        start,
                        crate::formula::eval::col_to_letter(table_right),
                        end
                    )
                };
                let rect_columns_address = |start: u32, end: u32, left: u32, right: u32| {
                    format!(
                        "{}!{}{}:{}{}",
                        sheet,
                        crate::formula::eval::col_to_letter(left),
                        start,
                        crate::formula::eval::col_to_letter(right),
                        end
                    )
                };
                let table_names = [&table.name, &table.display_name];
                for table_name in table_names {
                    let base_token = format!("elixceetable{}qz", structured_token_part(table_name));
                    register(
                        format!("{}[#Headers]", table_name),
                        format!("{}Headers", base_token).to_ascii_lowercase(),
                        rect_address(table_start, table_start + table.header_row_count - 1),
                    );
                    register(
                        format!("{}[#All]", table_name),
                        format!("{}All", base_token).to_ascii_lowercase(),
                        rect_address(table_start, table_end),
                    );
                    if table.totals_row_count > 0 {
                        register(
                            format!("{}[#Totals]", table_name),
                            format!("{}Totals", base_token).to_ascii_lowercase(),
                            rect_address(table_end - table.totals_row_count + 1, table_end),
                        );
                    }
                    if data_start <= data_end {
                        register(
                            format!("{}[#Data]", table_name),
                            format!("{}Data", base_token).to_ascii_lowercase(),
                            rect_address(data_start, data_end),
                        );
                    }
                    for (index, column) in table.columns.iter().enumerate() {
                        let col = table.ref_range.0.1 + index as u32;
                        let col_letter = crate::formula::eval::col_to_letter(col);
                        let token_base =
                            format!("{}{}qz", base_token, structured_token_part(&column.name));
                        register(
                            format!("{}[{}]", table_name, column.name),
                            token_base.clone().to_ascii_lowercase(),
                            col_address(data_start, data_end, col),
                        );
                        register(
                            format!("{}[@{}]", table_name, column.name),
                            format!(
                                "@sheet:{};rows:{}-{}|{}!{}{{row}}",
                                sheet, data_start, data_end, sheet, col_letter
                            ),
                            col_address(data_start, data_end, col),
                        );
                        register(
                            format!("{}[[#This Row],[{}]]", table_name, column.name),
                            format!(
                                "@sheet:{};rows:{}-{}|{}!{}{{row}}",
                                sheet, data_start, data_end, sheet, col_letter
                            ),
                            col_address(data_start, data_end, col),
                        );
                        register(
                            format!("{}[[#Headers],[{}]]", table_name, column.name),
                            format!("{}Headers", token_base).to_ascii_lowercase(),
                            col_address(table_start, table_start + table.header_row_count - 1, col),
                        );
                        register(
                            format!("{}[[#All],[{}]]", table_name, column.name),
                            format!("{}All", token_base).to_ascii_lowercase(),
                            col_address(table_start, table_end, col),
                        );
                        if data_start <= data_end {
                            register(
                                format!("{}[[#Data],[{}]]", table_name, column.name),
                                format!("{}Data", token_base).to_ascii_lowercase(),
                                col_address(data_start, data_end, col),
                            );
                        }
                        if table.totals_row_count > 0 {
                            register(
                                format!("{}[[#Totals],[{}]]", table_name, column.name),
                                format!("{}Totals", token_base).to_ascii_lowercase(),
                                col_address(table_end - table.totals_row_count + 1, table_end, col),
                            );
                        }
                        let _ = col_letter;
                    }
                    for left_index in 0..table.columns.len() {
                        for right_index in (left_index + 1)..table.columns.len() {
                            let left_col = table.ref_range.0.1 + left_index as u32;
                            let right_col = table.ref_range.0.1 + right_index as u32;
                            let left_name = &table.columns[left_index].name;
                            let right_name = &table.columns[right_index].name;
                            let token_base = format!(
                                "{}{}qz{}qz",
                                base_token,
                                structured_token_part(left_name),
                                structured_token_part(right_name)
                            );
                            register(
                                format!("{}[[{}]:[{}]]", table_name, left_name, right_name),
                                format!("{}Range", token_base).to_ascii_lowercase(),
                                rect_columns_address(data_start, data_end, left_col, right_col),
                            );
                            register(
                                format!(
                                    "{}[[#Headers],[{}]:[{}]]",
                                    table_name, left_name, right_name
                                ),
                                format!("{}HeadersRange", token_base).to_ascii_lowercase(),
                                rect_columns_address(
                                    table_start,
                                    table_start + table.header_row_count - 1,
                                    left_col,
                                    right_col,
                                ),
                            );
                            register(
                                format!("{}[[#All],[{}]:[{}]]", table_name, left_name, right_name),
                                format!("{}AllRange", token_base).to_ascii_lowercase(),
                                rect_columns_address(table_start, table_end, left_col, right_col),
                            );
                            if data_start <= data_end {
                                register(
                                    format!(
                                        "{}[[#Data],[{}]:[{}]]",
                                        table_name, left_name, right_name
                                    ),
                                    format!("{}DataRange", token_base).to_ascii_lowercase(),
                                    rect_columns_address(data_start, data_end, left_col, right_col),
                                );
                            }
                            if table.totals_row_count > 0 {
                                register(
                                    format!(
                                        "{}[[#Totals],[{}]:[{}]]",
                                        table_name, left_name, right_name
                                    ),
                                    format!("{}TotalsRange", token_base).to_ascii_lowercase(),
                                    rect_columns_address(
                                        table_end - table.totals_row_count + 1,
                                        table_end,
                                        left_col,
                                        right_col,
                                    ),
                                );
                            }
                        }
                    }
                }
            }
        }
        (ranges, named_ranges)
    }

    /// Moves the rectangular range `(r1,c1)..(r2,c2)` on `key` so its
    /// top-left corner lands at `(dest_r1, dest_c1)` -- 0.14.0-A4 Stage 3
    /// (cell-move API), same-sheet only. See
    /// `internal_docs/range-move-0.14.0-a4-design.md` for the semantics
    /// research this implements (real Excel has no scriptable path on this
    /// machine, so the design is sourced from Microsoft's own
    /// documentation, not direct observation).
    ///
    /// Two-phase, matching `merge_cells`'s validate-before-mutating
    /// precedent: **scan** every formula cell on `key` via
    /// `formula::translate_references_for_move` first, and reject the
    /// *whole* move with `Err` -- without touching a single cell -- the
    /// moment any formula reports `MoveRewrite::Ambiguous` (a range
    /// reference with exactly one corner inside the moved rectangle; real
    /// Excel's behavior for this shape is confirmed only for a narrower
    /// sub-case, see the design doc's §3/§5). Only once the scan finds no
    /// `Ambiguous` case does **apply** run: formula references are rewritten
    /// first (same ordering precedent as `rewrite_formulas_for_structural_edit`),
    /// then cell contents are physically relocated.
    ///
    /// Source and destination may overlap. Every source cell is read into a
    /// scratch `Vec` and removed from the sheet before any destination
    /// write, so an overlapping move can't clobber a not-yet-relocated
    /// source cell mid-move -- this is new plumbing, not a reuse of
    /// `copy_areas_to_clipboard`/`ClipboardState` (that mechanism is
    /// copy-paste/values-only, not formula-aware; moving is not copying). A
    /// pre-existing cell at the destination that isn't itself part of the
    /// move is silently overwritten, matching real Excel's own paste
    /// behavior.
    ///
    /// Scoped to same-sheet moves only this round -- cross-sheet reference
    /// following is an explicit, disclosed open question (design doc §4-B),
    /// not attempted here. `merged_ranges` moves too (0.14.0-B Phase 2, see
    /// `plan_merge_move`'s own doc comment) -- a merge fully inside `source`
    /// translates as a whole, a merge with only partial overlap rejects the
    /// whole move (same "reject rather than guess" precedent as
    /// `MoveRewrite::Ambiguous`). Per-cell styles and number formats move
    /// with their cell too (0.14.0-B Phase 4, see `translate_keyed_cell_map`)
    /// -- no ambiguous-overlap case is possible there, a point is either
    /// inside `source` or it isn't. `sheet_visibility` (hidden row/column
    /// state) and `row_heights`/`column_widths` (0.14.0-B Tier 2) deliberately
    /// never move here -- all three belong to the row/column itself, not to
    /// the cell content that moves through it. Cached
    /// `.value`s are left stale, same as every other structural edit in this
    /// engine -- recalculation is always the caller's job.
    ///
    /// Caller contract (matches `sort_range_on_sheet`/`merge_cells`'s own
    /// division of responsibility with `src/lib.rs`): `r1 <= r2`, `c1 <= c2`,
    /// and every coordinate already validated against sheet bounds (`idx >=
    /// 1`, `idx <= MAX_ROW`/`MAX_COL`) -- including the *destination*
    /// rectangle's far corner, which the Python-facing wrapper must compute
    /// and check itself (`dest_r1 + (r2 - r1)`, `dest_c1 + (c2 - c1)`) since
    /// this method has no `MAX_ROW`/`MAX_COL` constant of its own to enforce
    /// it. `key` must already be a valid, lowercased sheet key.
    pub fn move_range_on_sheet(
        &mut self,
        key: &str,
        source: formula::MoveRect,
        dest_r1: u32,
        dest_c1: u32,
    ) -> Result<(), String> {
        let formula::MoveRect { r1, c1, r2, c2 } = source;
        debug_assert!(r1 <= r2 && c1 <= c2, "caller must pass a normalized rect");
        let d_row = dest_r1 as i64 - r1 as i64;
        let d_col = dest_c1 as i64 - c1 as i64;
        if d_row == 0 && d_col == 0 {
            return Ok(());
        }
        self.next_append_rows.remove(key);

        let Some(cells) = self.sheets.get(key) else {
            return Err(format!("unknown sheet: {key}"));
        };
        let mut formula_updates: Vec<((u32, u32), String)> = Vec::new();
        for (&pos, content) in cells.iter() {
            let Some(f) = content.formula.as_ref() else {
                continue;
            };
            match formula::translate_references_for_move(f, key, source, d_row, d_col) {
                Ok(formula::MoveRewrite::Unchanged) | Err(_) => {}
                Ok(formula::MoveRewrite::Rewritten(new_f)) => {
                    let final_f = if f.trim_start().starts_with('=') {
                        format!("={new_f}")
                    } else {
                        new_f
                    };
                    formula_updates.push((pos, final_f));
                }
                Ok(formula::MoveRewrite::Ambiguous) => {
                    return Err(format!(
                        "cannot move {}: a range reference has exactly one corner inside \
                         the moved area, and real Excel's behavior for this shape is \
                         unconfirmed -- move rejected rather than guessed at (see \
                         internal_docs/range-move-0.14.0-a4-design.md)",
                        crate::merge_rect_to_a1(&((r1, c1), (r2, c2))),
                    ));
                }
            }
        }

        // Merge scan -- must also complete, with no rejection, before ANY
        // mutation below (same atomicity requirement as the formula scan
        // above): `plan_merge_move`'s `?` bails out here, before either
        // apply step, on a partial-overlap or landed-on-existing-merge
        // rejection (0.14.0-B, see its own doc comment).
        let merge_plan = match self.merged_ranges.get(key) {
            Some(merges) => Some(plan_merge_move(merges, source, d_row, d_col)?),
            None => None,
        };

        if let Some(cells) = self.sheets.get_mut(key) {
            self.cell_tile_cache
                .lock()
                .expect("cell tile cache mutex poisoned")
                .remove(key);
            for (pos, new_f) in formula_updates {
                if let Some(formula) = cells.formula_mut(&pos) {
                    *formula = Some(new_f);
                }
            }
        }

        if let Some(new_merges) = merge_plan {
            self.merged_ranges.insert(key.to_string(), new_merges);
        }

        // A style/number-format belongs to the cell it's on, so it moves
        // with it -- same "relocate whatever's keyed by a moved position"
        // semantics as the CellContent snapshot below, no ambiguous-overlap
        // case possible (a point is either inside `source` or it isn't).
        if let Some(styles) = self.cell_style_indices.get(key) {
            let translated = translate_keyed_cell_map(styles, source, d_row, d_col);
            self.cell_style_indices.insert(key.to_string(), translated);
        }
        if let Some(formats) = self.cell_number_formats.get(key) {
            let translated = translate_keyed_cell_map(formats, source, d_row, d_col);
            self.cell_number_formats.insert(key.to_string(), translated);
        }
        if let Some(pending) = self.pending_number_formats.get(key) {
            let translated = translate_keyed_cell_map(pending, source, d_row, d_col);
            self.pending_number_formats
                .insert(key.to_string(), translated);
        }
        if let Some(pending) = self.pending_style_attrs.get(key) {
            let translated = translate_keyed_cell_map(pending, source, d_row, d_col);
            self.pending_style_attrs.insert(key.to_string(), translated);
        }
        if let Some(pending) = self.pending_style_copies.get(key) {
            let translated = translate_style_copy_map(pending, source, d_row, d_col);
            self.pending_style_copies
                .insert(key.to_string(), translated);
        }

        let snapshot: Vec<((u32, u32), CellContent)> = self
            .get_sheet_cells(key)
            .into_iter()
            .flatten()
            .filter(|((row, col), _)| *row >= r1 && *row <= r2 && *col >= c1 && *col <= c2)
            .map(|((row, col), v)| ((*row, *col), v.clone()))
            .collect();
        let Some(cells) = self.sheet_cells_mut(key) else {
            return Ok(());
        };
        let moved_errors: Vec<_> = cells
            .opaque_errors
            .iter()
            .copied()
            .filter(|&(row, col)| r1 <= row && row <= r2 && c1 <= col && col <= c2)
            .map(|(row, col)| {
                (
                    (i64::from(row) + d_row) as u32,
                    (i64::from(col) + d_col) as u32,
                )
            })
            .collect();
        for (pos, _) in &snapshot {
            cells.remove(pos);
        }
        for ((row, col), content) in snapshot {
            let new_row = (row as i64 + d_row) as u32;
            let new_col = (col as i64 + d_col) as u32;
            cells.insert((new_row, new_col), content);
        }

        cells.opaque_errors.extend(moved_errors);

        Ok(())
    }

    /// Shared bounds check for every row/column insert and delete, run BEFORE
    /// anything is mutated so a rejected edit leaves the workbook untouched.
    ///
    /// * `at`/`count` must be at least 1 and the edited band `at..at+count-1`
    ///   must lie inside the grid (1,048,576 rows / 16,384 columns).
    /// * An insert must not push content off the end of the sheet -- real
    ///   Excel refuses with "can't insert new cells because it would push
    ///   non-empty cells off the end of the worksheet". "Content" here is a
    ///   cell value/formula, a per-cell style or number format, a hyperlink
    ///   or comment, a merged range, or a table. Whole-row/-column metadata
    ///   (heights, widths, row/column styles, hidden markers) and range-shaped
    ///   rules (validation, conditional formatting, filters) are clamped or
    ///   dropped at the edge by the bounded `StructuralEdit::Insert` instead,
    ///   the way Excel truncates them.
    pub fn check_structural_edit(
        &self,
        key: &str,
        axis: formula::RefAxis,
        edit: formula::StructuralEdit,
    ) -> Result<(), String> {
        let limit = formula::StructuralEdit::axis_limit(axis);
        let (what, (at, count)) = match edit {
            formula::StructuralEdit::Insert { at, count, .. } => ("insert", (at, count)),
            formula::StructuralEdit::Delete { at, count } => ("delete", (at, count)),
        };
        let noun = match axis {
            formula::RefAxis::Row => "rows",
            formula::RefAxis::Col => "columns",
        };
        let last = at as u64 + count as u64 - 1;
        if at == 0 || count == 0 || last > limit as u64 {
            return Err(format!(
                "cannot {what} {noun} {at}..{last}: outside the worksheet (1..{limit})",
                last = if count == 0 { at as u64 } else { last },
            ));
        }
        if matches!(edit, formula::StructuralEdit::Delete { .. }) {
            return Ok(());
        }
        // Every line index `> threshold` and `>= at` would be pushed past `limit`.
        let threshold = limit - count;
        let pushed = |idx: u32| idx >= at && idx > threshold;
        let pick = |(r, c): (u32, u32)| match axis {
            formula::RefAxis::Row => r,
            formula::RefAxis::Col => c,
        };
        let refuse = |row: u32, col: u32| -> Result<(), String> {
            Err(format!(
                "cannot insert {count} {noun} at {at}: it would push non-empty cell {}{row} off the end of the worksheet",
                column_letters(col)
            ))
        };
        if let Some(cells) = self.get_sheet_cells(key)
            && let Some((&(r, c), _)) = cells.iter().find(|(pos, cell)| {
                pushed(pick(**pos))
                    && (cell.formula.is_some() || !matches!(cell.value, Variant::Empty))
            })
        {
            return refuse(r, c);
        }
        let keyed: [Option<Vec<(u32, u32)>>; 7] = [
            self.cell_style_indices
                .get(key)
                .map(|m| m.keys().copied().collect()),
            self.cell_number_formats
                .get(key)
                .map(|m| m.keys().copied().collect()),
            self.hyperlink_edits
                .get(key)
                .map(|m| m.keys().copied().collect()),
            self.source_comments
                .get(key)
                .map(|m| m.keys().copied().collect()),
            self.comment_edits
                .get(key)
                .map(|m| m.keys().copied().collect()),
            self.pending_number_formats
                .get(key)
                .map(|m| m.keys().copied().collect()),
            self.pending_style_attrs
                .get(key)
                .map(|m| m.keys().copied().collect()),
        ];
        for (r, c) in keyed.into_iter().flatten().flatten() {
            if pushed(pick((r, c))) {
                return refuse(r, c);
            }
        }
        // A merge or table whose far edge would cross the limit: Excel won't
        // silently truncate either.
        let rects = self
            .merged_ranges
            .get(key)
            .into_iter()
            .flatten()
            .copied()
            .chain(
                self.tables
                    .get(key)
                    .into_iter()
                    .flatten()
                    .map(|t| t.ref_range),
            );
        for ((r1, c1), (r2, c2)) in rects {
            let (hi, lo_r, lo_c) = match axis {
                formula::RefAxis::Row => (r2.max(r1), r1.min(r2), c1.min(c2)),
                formula::RefAxis::Col => (c2.max(c1), r1.min(r2), c1.min(c2)),
            };
            if pushed(hi) {
                return refuse(lo_r, lo_c);
            }
        }
        Ok(())
    }

    /// `insert_rows`'s sheet-parameterized sibling (backs Python's
    /// `insert_rows(..., sheet=None)`). `insert_rows` below just forwards here with
    /// `key = active_sheet` -- VBA's `RowColInsert`/`RangeInsert` call sites don't
    /// change at all. Shifts same-sheet formula cell-references (0.14.0-A -- see
    /// `rewrite_formulas_for_structural_edit`), merges/hidden-intervals/styles/
    /// number-formats (0.14.0-B Tier 1, all four fields), and row heights (0.14.0-B
    /// Tier 2 -- see `shift_row_heights_for_structural_edit`). Cached `.value`s are
    /// left stale, same as any other edit -- callers that need fresh values already call
    /// `recalculate_all()` themselves.
    pub fn insert_rows_on_sheet(
        &mut self,
        key: &str,
        first: u32,
        count: u32,
    ) -> Result<(), String> {
        self.check_sheet_not_protected(key, key)?;
        let edit = formula::StructuralEdit::insert(formula::RefAxis::Row, first, count);
        self.check_structural_edit(key, formula::RefAxis::Row, edit)?;
        self.ooxml_structural_edit_dirty = true;
        self.sheet_rename_only = false;
        self.rewrite_loaded_named_ranges_for_structural_edit(key, formula::RefAxis::Row, edit);
        self.rewrite_formulas_for_structural_edit(key, formula::RefAxis::Row, edit);
        self.shift_merged_ranges_for_structural_edit(key, formula::RefAxis::Row, edit);
        self.shift_tables_for_structural_edit(key, formula::RefAxis::Row, edit);
        self.shift_range_objects_for_structural_edit(key, formula::RefAxis::Row, edit);
        self.shift_data_validations_for_structural_edit(key, formula::RefAxis::Row, edit);
        self.shift_special_cells_metadata_for_structural_edit(key, formula::RefAxis::Row, edit);
        self.shift_autofilters_for_structural_edit(key, formula::RefAxis::Row, edit);
        self.shift_hidden_intervals_for_structural_edit(key, formula::RefAxis::Row, edit);
        self.shift_outlines_for_structural_edit(key, formula::RefAxis::Row, edit);
        self.shift_page_breaks_for_structural_edit(key, formula::RefAxis::Row, edit);
        self.shift_cell_metadata_for_structural_edit(key, formula::RefAxis::Row, edit);
        self.shift_row_heights_for_structural_edit(key, edit);
        self.shift_row_styles_for_structural_edit(key, edit);
        let to_move: Vec<((u32, u32), CellContent)> = self
            .get_sheet_cells(key)
            .into_iter()
            .flatten()
            .filter(|((r, _), _)| *r >= first)
            .map(|((r, c), v)| ((*r, *c), v.clone()))
            .collect();
        let Some(cells) = self.sheet_cells_mut(key) else {
            return Ok(());
        };
        let errors = std::mem::take(&mut cells.opaque_errors);
        for ((r, c), _) in &to_move {
            cells.remove(&(*r, *c));
        }
        // `check_structural_edit` already refused if real content would fall
        // off the sheet; what's left past the limit is an empty placeholder.
        for ((r, c), v) in to_move {
            if r + count <= formula::StructuralEdit::MAX_ROW {
                cells.insert((r + count, c), v);
            }
        }
        cells.opaque_errors = errors
            .into_iter()
            .filter_map(|pos| shifted_cell_position(pos, formula::RefAxis::Row, edit))
            .collect();
        Ok(())
    }

    /// Inserts `count` blank rows at 1-based `first` on the active sheet, shifting
    /// `first` and everything below it down by `count`. Shared by
    /// `Stmt::RangeInsert`'s `Axis::Row` and `Stmt::RowColInsert` (`Rows(n).Insert`).
    pub(super) fn insert_rows(&mut self, first: u32, count: u32) -> Result<(), String> {
        let key = self.active_sheet.clone();
        self.insert_rows_on_sheet(&key, first, count)
    }

    /// `delete_rows`'s sheet-parameterized sibling. Single-pass `retain` that drops
    /// everything at `row >= first` (both the deleted band `[first, last]` *and* the
    /// cells about to be reinserted shifted) before reinserting `to_move` at its new
    /// position -- NOT `row < first || row > last`, which would keep the `row > last`
    /// cells at their stale original position while ALSO inserting a second copy at
    /// the shifted position, duplicating data. See
    /// `delete_rows_on_sheet_removes_the_stale_entry_at_the_pre_shift_row` for the
    /// regression test this exists to keep passing. Shifts same-sheet formula
    /// cell-references first (0.14.0-A -- see `rewrite_formulas_for_structural_edit`);
    /// a reference landing inside the deleted band becomes `#REF!`.
    pub fn delete_rows_on_sheet(
        &mut self,
        key: &str,
        first: u32,
        count: u32,
    ) -> Result<(), String> {
        self.check_sheet_not_protected(key, key)?;
        let edit = formula::StructuralEdit::Delete { at: first, count };
        self.check_structural_edit(key, formula::RefAxis::Row, edit)?;
        self.ooxml_structural_edit_dirty = true;
        self.sheet_rename_only = false;
        self.rewrite_loaded_named_ranges_for_structural_edit(key, formula::RefAxis::Row, edit);
        self.rewrite_formulas_for_structural_edit(key, formula::RefAxis::Row, edit);
        self.shift_merged_ranges_for_structural_edit(key, formula::RefAxis::Row, edit);
        self.shift_tables_for_structural_edit(key, formula::RefAxis::Row, edit);
        self.shift_range_objects_for_structural_edit(key, formula::RefAxis::Row, edit);
        self.shift_data_validations_for_structural_edit(key, formula::RefAxis::Row, edit);
        self.shift_special_cells_metadata_for_structural_edit(key, formula::RefAxis::Row, edit);
        self.shift_autofilters_for_structural_edit(key, formula::RefAxis::Row, edit);
        self.shift_hidden_intervals_for_structural_edit(key, formula::RefAxis::Row, edit);
        self.shift_outlines_for_structural_edit(key, formula::RefAxis::Row, edit);
        self.shift_page_breaks_for_structural_edit(key, formula::RefAxis::Row, edit);
        self.shift_cell_metadata_for_structural_edit(key, formula::RefAxis::Row, edit);
        self.shift_row_heights_for_structural_edit(key, edit);
        self.shift_row_styles_for_structural_edit(key, edit);
        let last = first + count - 1;
        let to_move: Vec<((u32, u32), CellContent)> = self
            .get_sheet_cells(key)
            .into_iter()
            .flatten()
            .filter(|((r, _), _)| *r > last)
            .map(|((r, c), v)| ((*r, *c), v.clone()))
            .collect();
        let Some(cells) = self.sheet_cells_mut(key) else {
            return Ok(());
        };
        let errors = std::mem::take(&mut cells.opaque_errors);
        cells.retain(|&(row, _), _| row < first);
        for ((r, c), v) in to_move {
            cells.insert((r - count, c), v);
        }
        cells.opaque_errors = errors
            .into_iter()
            .filter_map(|pos| shifted_cell_position(pos, formula::RefAxis::Row, edit))
            .collect();
        Ok(())
    }

    /// Deletes `count` rows starting at 1-based `first` (inclusive) on the active
    /// sheet, shifting every row below the deleted range up by `count`. Shared by
    /// `Stmt::RangeDelete`'s `Axis::Row` (`Range(addr).Delete`/`EntireRow.Delete`) and
    /// `Stmt::RowColDelete` (`Rows(n).Delete`) so the two syntactic forms can't drift
    /// apart. Mirrored by `delete_cols` below -- keep the two in sync if either changes.
    /// Shared tail of `Rows(...)`/`Columns(...)`/whole-line `Range(...)` Delete and
    /// Insert: dispatches to `delete_rows`/`delete_cols`/`insert_rows`/`insert_cols`.
    pub(super) fn delete_or_insert_lines(
        &mut self,
        axis: Axis,
        start: u32,
        count: u32,
        delete: bool,
    ) -> Result<(), String> {
        match (axis, delete) {
            (Axis::Row, true) => self.delete_rows(start, count),
            (Axis::Column, true) => self.delete_cols(start, count),
            (Axis::Row, false) => self.insert_rows(start, count),
            (Axis::Column, false) => self.insert_cols(start, count),
        }
    }

    /// Resolves `Rows(index)`/`Columns(index)`'s argument to `(start, count)`: a
    /// number (`Rows(3)`, `Columns(2)`) or, like real VBA, a string spec --
    /// `Rows("3")`/`Rows("2:4")`, `Columns("B")`/`Columns("B:D")`/`Columns("2")`.
    /// A spec naming the other axis (`Rows("A:B")`) is an error, never a guess.
    pub(super) fn resolve_row_col_index(
        &mut self,
        axis: Axis,
        index: &Expr,
        what: &str,
    ) -> Result<(u32, u32), String> {
        let v = self.eval_expr(index)?;
        if let Variant::Str(s) = &v {
            let t = s.trim();
            if let Ok(n) = t.parse::<u32>() {
                if (1..=axis_limit(axis)).contains(&n) {
                    return Ok((n, 1));
                }
                return Err(format!("{}: index {} is out of range", what, n));
            } else if let Some((spec_axis, start, count)) = parse_whole_line_spec(t)
                && spec_axis == axis
            {
                return Ok((start, count));
            }
            return Err(format!("{}: invalid index '{}'", what, s));
        }
        let n = to_f64(&v)?;
        // VBA rounds a fractional index (banker's rounding) before range-checking it.
        let n = n.round_ties_even();
        if !(1.0..=axis_limit(axis) as f64).contains(&n) {
            return Err(format!("{}: index {} is out of range", what, n));
        }
        Ok((n as u32, 1))
    }

    pub(super) fn delete_rows(&mut self, first: u32, count: u32) -> Result<(), String> {
        let key = self.active_sheet.clone();
        self.delete_rows_on_sheet(&key, first, count)
    }

    /// `insert_cols_on_sheet`'s row-axis sibling is `insert_rows_on_sheet` above --
    /// this is `delete_cols`'s sheet-parameterized version, the column-axis mirror of
    /// `delete_rows_on_sheet` (same single-pass `retain(col < first)` correctness
    /// reasoning, on the column instead of the row). Shifts same-sheet formula
    /// cell-references first (0.14.0-A -- see `rewrite_formulas_for_structural_edit`);
    /// a reference landing inside the deleted band becomes `#REF!`.
    pub fn delete_cols_on_sheet(
        &mut self,
        key: &str,
        first: u32,
        count: u32,
    ) -> Result<(), String> {
        self.check_sheet_not_protected(key, key)?;
        let edit = formula::StructuralEdit::Delete { at: first, count };
        self.check_structural_edit(key, formula::RefAxis::Col, edit)?;
        self.ooxml_structural_edit_dirty = true;
        self.sheet_rename_only = false;
        self.rewrite_loaded_named_ranges_for_structural_edit(key, formula::RefAxis::Col, edit);
        self.rewrite_formulas_for_structural_edit(key, formula::RefAxis::Col, edit);
        self.shift_merged_ranges_for_structural_edit(key, formula::RefAxis::Col, edit);
        self.shift_tables_for_structural_edit(key, formula::RefAxis::Col, edit);
        self.shift_range_objects_for_structural_edit(key, formula::RefAxis::Col, edit);
        self.shift_data_validations_for_structural_edit(key, formula::RefAxis::Col, edit);
        self.shift_special_cells_metadata_for_structural_edit(key, formula::RefAxis::Col, edit);
        self.shift_autofilters_for_structural_edit(key, formula::RefAxis::Col, edit);
        self.shift_hidden_intervals_for_structural_edit(key, formula::RefAxis::Col, edit);
        self.shift_outlines_for_structural_edit(key, formula::RefAxis::Col, edit);
        self.shift_page_breaks_for_structural_edit(key, formula::RefAxis::Col, edit);
        self.shift_cell_metadata_for_structural_edit(key, formula::RefAxis::Col, edit);
        self.shift_column_widths_for_structural_edit(key, edit);
        self.shift_column_styles_for_structural_edit(key, edit);
        let last = first + count - 1;
        let to_move: Vec<((u32, u32), CellContent)> = self
            .get_sheet_cells(key)
            .into_iter()
            .flatten()
            .filter(|((_, c), _)| *c > last)
            .map(|((r, c), v)| ((*r, *c), v.clone()))
            .collect();
        let Some(cells) = self.sheet_cells_mut(key) else {
            return Ok(());
        };
        let errors = std::mem::take(&mut cells.opaque_errors);
        cells.retain(|&(_, col), _| col < first);
        for ((r, c), v) in to_move {
            cells.insert((r, c - count), v);
        }
        cells.opaque_errors = errors
            .into_iter()
            .filter_map(|pos| shifted_cell_position(pos, formula::RefAxis::Col, edit))
            .collect();
        Ok(())
    }

    /// `delete_rows`'s column-axis mirror -- deletes `count` columns starting at 1-based
    /// `first` on the active sheet, shifting every column to its right left by `count`.
    pub(super) fn delete_cols(&mut self, first: u32, count: u32) -> Result<(), String> {
        let key = self.active_sheet.clone();
        self.delete_cols_on_sheet(&key, first, count)
    }

    /// `insert_rows_on_sheet`'s column-axis mirror. Shifts same-sheet formula
    /// cell-references first (0.14.0-A -- see `rewrite_formulas_for_structural_edit`).
    pub fn insert_cols_on_sheet(
        &mut self,
        key: &str,
        first: u32,
        count: u32,
    ) -> Result<(), String> {
        self.check_sheet_not_protected(key, key)?;
        let edit = formula::StructuralEdit::insert(formula::RefAxis::Col, first, count);
        self.check_structural_edit(key, formula::RefAxis::Col, edit)?;
        self.ooxml_structural_edit_dirty = true;
        self.sheet_rename_only = false;
        self.rewrite_loaded_named_ranges_for_structural_edit(key, formula::RefAxis::Col, edit);
        self.rewrite_formulas_for_structural_edit(key, formula::RefAxis::Col, edit);
        self.shift_merged_ranges_for_structural_edit(key, formula::RefAxis::Col, edit);
        self.shift_tables_for_structural_edit(key, formula::RefAxis::Col, edit);
        self.shift_range_objects_for_structural_edit(key, formula::RefAxis::Col, edit);
        self.shift_data_validations_for_structural_edit(key, formula::RefAxis::Col, edit);
        self.shift_special_cells_metadata_for_structural_edit(key, formula::RefAxis::Col, edit);
        self.shift_autofilters_for_structural_edit(key, formula::RefAxis::Col, edit);
        self.shift_hidden_intervals_for_structural_edit(key, formula::RefAxis::Col, edit);
        self.shift_outlines_for_structural_edit(key, formula::RefAxis::Col, edit);
        self.shift_page_breaks_for_structural_edit(key, formula::RefAxis::Col, edit);
        self.shift_cell_metadata_for_structural_edit(key, formula::RefAxis::Col, edit);
        self.shift_column_widths_for_structural_edit(key, edit);
        self.shift_column_styles_for_structural_edit(key, edit);
        let to_move: Vec<((u32, u32), CellContent)> = self
            .get_sheet_cells(key)
            .into_iter()
            .flatten()
            .filter(|((_, c), _)| *c >= first)
            .map(|((r, c), v)| ((*r, *c), v.clone()))
            .collect();
        let Some(cells) = self.sheet_cells_mut(key) else {
            return Ok(());
        };
        let errors = std::mem::take(&mut cells.opaque_errors);
        for ((r, c), _) in &to_move {
            cells.remove(&(*r, *c));
        }
        for ((r, c), v) in to_move {
            if c + count <= formula::StructuralEdit::MAX_COL {
                cells.insert((r, c + count), v);
            }
        }
        cells.opaque_errors = errors
            .into_iter()
            .filter_map(|pos| shifted_cell_position(pos, formula::RefAxis::Col, edit))
            .collect();
        Ok(())
    }

    /// `insert_rows`'s column-axis mirror -- inserts `count` blank columns at 1-based
    /// `first` on the active sheet, shifting `first` and everything to its right right
    /// by `count`.
    pub(super) fn insert_cols(&mut self, first: u32, count: u32) -> Result<(), String> {
        let key = self.active_sheet.clone();
        self.insert_cols_on_sheet(&key, first, count)
    }

    pub(super) fn rebuild_cell_index(&mut self) {
        let pairs: Vec<(u32, u32)> = self
            .cells()
            .iter()
            .filter(|(_, cell)| !matches!(cell.value, Variant::Empty))
            .map(|(&(r, c), _)| (r, c))
            .collect();
        self.col_rows.clear();
        self.row_cols.clear();
        for (r, c) in pairs {
            self.col_rows.entry(c).or_default().insert(r);
            self.row_cols.entry(r).or_default().insert(c);
        }
        self.cell_index_dirty = false;
    }
}
