//! Sheet-level operations: sort, merge, styles, validation, filters, dimensions.

use super::*;

impl Vm {
    /// Sorts a rectangular range on `key`, in place, by one 1-based absolute
    /// key column (see `sort_block_on_sheet` for the multi-key form). `header`
    /// keeps the range's first row where it is. A `key_col` left of `c1` is
    /// treated as `c1`, and one right of `c2` leaves the order unchanged;
    /// PyVm's `sort_range` validates `key_col` before calling this.
    ///
    /// Deliberately does NOT check sheet protection -- matches
    /// `write_rect`/`set_range` (a bulk cell-value write from Python).
    /// The VBA `Range.Sort` path checks protection itself.
    #[allow(clippy::too_many_arguments)]
    pub fn sort_range_on_sheet(
        &mut self,
        key: &str,
        r1: u32,
        c1: u32,
        r2: u32,
        c2: u32,
        key_col: u32,
        descending: bool,
        header: bool,
    ) {
        let rect = Rect {
            start_row: r1,
            start_col: c1,
            end_row: r2,
            end_col: c2,
        };
        let keys = [SortKey {
            index: key_col.max(c1),
            descending,
            ..SortKey::default()
        }];
        self.sort_block_on_sheet(key, rect, &keys, Some(header), false, false);
    }

    /// Creates a merge over `(r1,c1)..(r2,c2)` on `key`. Rejects a single-cell
    /// "merge" (nothing would actually be merged) and rejects any merge that
    /// would overlap an existing one on the same sheet -- reusing
    /// `rects_overlap` (Milestone B6c2's Copy/Paste conflict-detection
    /// primitive, already sheet-agnostic and side-channel-free) rather than
    /// `check_merge_conflicts` (Copy/Paste-specific: `&mut self`, writes
    /// `last_resolution_failure`, a diagnostic side channel Python callers
    /// don't read). Two overlapping `<mergeCell>` elements is genuinely
    /// invalid OOXML, not just a fidelity gap, so this is a hard error, not a
    /// disclosed limitation.
    ///
    /// Does NOT touch cell values -- whatever is in the covered cells (if
    /// anything) stays exactly as it was. This VM's merge geometry and cell
    /// values are already orthogonal by design (`write_rect`/`set_range`
    /// explicitly allow writing into a non-anchor merged cell without error;
    /// this is the same precedent applied in the other direction).
    pub fn merge_cells(
        &mut self,
        key: &str,
        r1: u32,
        c1: u32,
        r2: u32,
        c2: u32,
    ) -> Result<(), String> {
        if r1 == r2 && c1 == c2 {
            return Err("a merge must span at least 2 cells".to_string());
        }
        let new_rect = ((r1, c1), (r2, c2));
        // Check BEFORE touching the map -- `.entry().or_default()` would
        // insert an empty Vec for `key` even on a rejected merge, a state
        // mutation on a failure path this project's validate-before-
        // committing convention rules out.
        if let Some(existing) = self.0.xl.merged_ranges.get(key)
            && let Some(&conflict) = existing.iter().find(|&&m| rects_overlap(m, new_rect))
        {
            return Err(format!(
                "merge {} would overlap an existing merge {}",
                crate::merge_rect_to_a1(&new_rect),
                crate::merge_rect_to_a1(&conflict)
            ));
        }
        self.0
            .xl
            .merged_ranges
            .entry(key.to_string())
            .or_default()
            .push(new_rect);
        Ok(())
    }

    /// Removes a merge on `key` whose rect exactly matches `(r1,c1)..(r2,c2)`
    /// -- an inexact/partial match is rejected rather than silently
    /// no-opping, matching this project's "must not silently no-op on
    /// failure" house rule (`rename_sheet`/`move_sheet`/`delete_sheet` all
    /// reject an unknown target the same way).
    pub fn unmerge_cells(
        &mut self,
        key: &str,
        r1: u32,
        c1: u32,
        r2: u32,
        c2: u32,
    ) -> Result<(), String> {
        let target = ((r1, c1), (r2, c2));
        let before = self.0.xl.merged_ranges.get(key).map_or(0, |v| v.len());
        if let Some(merges) = self.0.xl.merged_ranges.get_mut(key) {
            merges.retain(|&m| m != target);
        }
        let after = self.0.xl.merged_ranges.get(key).map_or(0, |v| v.len());
        if after == before {
            return Err(format!(
                "no merge found at {} on sheet '{}'",
                crate::merge_rect_to_a1(&target),
                key
            ));
        }
        Ok(())
    }

    /// Records a `set_number_format` request over `(r1,c1)..(r2,c2)` on `key` (0.15.0-A).
    /// Updates `cell_number_formats` immediately, for read-after-write consistency
    /// (`get_cell_number_format` sees the new value right away, no save/reload needed) --
    /// but does NOT touch `cell_style_indices` or resolve a real `numFmtId`/`cellXf`
    /// record here. That resolution needs the starting `xl/styles.xml` document, which
    /// only exists at save time (see `pending_number_formats`'s own doc comment); this
    /// method only records the request. No error path: the caller (`PyVm::set_number_format`)
    /// already validated `key`/the address before calling in, matching
    /// `insert_rows_on_sheet`'s convention for a method with nothing left to reject.
    pub fn set_number_format_on_sheet(
        &mut self,
        key: &str,
        r1: u32,
        c1: u32,
        r2: u32,
        c2: u32,
        format_code: &str,
    ) {
        let formats = self
            .0
            .xl
            .cell_number_formats
            .entry(key.to_string())
            .or_default();
        let pending = self
            .0
            .xl
            .pending_number_formats
            .entry(key.to_string())
            .or_default();
        let room = rect_room(r1, c1, r2, c2);
        formats.reserve(room.saturating_sub(formats.len()));
        pending.reserve(room.saturating_sub(pending.len()));
        for row in r1..=r2 {
            for col in c1..=c2 {
                formats.insert((row, col), format_code.to_string());
                pending.insert((row, col), format_code.to_string());
            }
        }
    }

    /// After loading a `.xls`/`.xlsb` file, queues its cells' number formats (dates)
    /// for the next save: such a source has no `xl/styles.xml` whose cell formats the
    /// writer could carry over.
    pub(crate) fn queue_loaded_number_formats_for_save(&mut self) {
        for (key, formats) in &self.0.xl.cell_number_formats {
            let pending = self
                .0
                .xl
                .pending_number_formats
                .entry(key.clone())
                .or_default();
            for (pos, code) in formats {
                pending.entry(*pos).or_insert_with(|| code.clone());
            }
        }
    }

    /// Records a `set_style` request over `(r1,c1)..(r2,c2)` on `key` (0.15.0-B). Purely
    /// a pending-edit log, same deferred-to-save-time reasoning as
    /// `set_number_format_on_sheet` (the starting `xl/styles.xml` document `edit` would
    /// need to resolve against only exists at save time). Unlike number-format, there is
    /// no immediate-read side effect to maintain here -- no `get_cell_font`/`get_cell_style`
    /// API exists yet for a caller to observe.
    ///
    /// MERGES `edit`'s fields onto whatever's already pending for each cell rather than
    /// overwriting the whole entry -- see `StyleAttrEdit`'s own doc comment for why (a
    /// `set_style(font=...)` call followed by a later `set_style(fill=...)` on the same
    /// cell, before one save, must not lose the first call's font request).
    pub fn set_style_on_sheet(
        &mut self,
        key: &str,
        r1: u32,
        c1: u32,
        r2: u32,
        c2: u32,
        edit: &StyleAttrEdit,
    ) {
        let pending = self
            .0
            .xl
            .pending_style_attrs
            .entry(key.to_string())
            .or_default();
        pending.reserve(rect_room(r1, c1, r2, c2).saturating_sub(pending.len()));
        for row in r1..=r2 {
            for col in c1..=c2 {
                let existing = pending.entry((row, col)).or_default();
                merge_style_attr_edit(existing, edit);
            }
        }
    }

    /// Records a `set_row_style` request for 1-based `row` on `key` (0.15.0-C2) --
    /// same deferred-to-save-time pending-edit log and same merge-onto-existing
    /// semantics as `set_style_on_sheet`, just keyed by row instead of `(row, col)`.
    /// Resolved by `resolve_pending_row_column_styles` (`src/lib.rs`), chained after
    /// `resolve_pending_style_attrs` at save time.
    pub fn set_row_style_on_sheet(&mut self, key: &str, row: u32, edit: &StyleAttrEdit) {
        let pending = self
            .0
            .xl
            .pending_row_styles
            .entry(key.to_string())
            .or_default();
        let existing = pending.entry(row).or_default();
        merge_style_attr_edit(existing, edit);
    }

    /// Column-axis mirror of `set_row_style_on_sheet` -- see that method's own doc
    /// comment.
    pub fn set_column_style_on_sheet(&mut self, key: &str, col: u32, edit: &StyleAttrEdit) {
        let pending = self
            .0
            .xl
            .pending_column_styles
            .entry(key.to_string())
            .or_default();
        let existing = pending.entry(col).or_default();
        merge_style_attr_edit(existing, edit);
    }

    /// Records a `copy_style` request (0.15.0-C1): every cell in `(r1,c1)..(r2,c2)` on
    /// `key` should end up with whatever style index `src` resolves to at save time.
    /// Purely a pending-edit log, same deferred-to-save-time reasoning as
    /// `set_number_format_on_sheet`/`set_style_on_sheet` -- see `pending_style_copies`'s
    /// own doc comment for the resolution-order contract. A later `copy_style` call
    /// targeting the same destination cell overwrites the earlier one (last call wins,
    /// same as `set_number_format` re-targeting a cell), unlike `set_style`'s
    /// merge-across-calls behavior, since "copy the whole style from X" and "copy the
    /// whole style from Y" have nothing to merge.
    pub fn copy_style_on_sheet(
        &mut self,
        key: &str,
        src: (u32, u32),
        r1: u32,
        c1: u32,
        r2: u32,
        c2: u32,
    ) {
        let pending = self
            .0
            .xl
            .pending_style_copies
            .entry(key.to_string())
            .or_default();
        for row in r1..=r2 {
            for col in c1..=c2 {
                pending.insert((row, col), src);
            }
        }
    }

    /// Adds a new data-validation rule to `key` (0.16.0-C), returning its index in that
    /// sheet's rule list (stable until the rule is removed). Unlike the style engine's
    /// interned `<cellXfs>`/`<fonts>`/`<fills>`/`<borders>` tables, each `<dataValidation>`
    /// is its own independent record -- no sharing, no dedup, no deferred-resolution
    /// `pending_*` pass needed. `raw_span` is built directly from the given fields (via
    /// `build_data_validation_span`) and marked NOT `dirty`: a freshly-built span is
    /// already correct, there's nothing stale to reconcile at save time.
    pub fn add_data_validation_on_sheet(
        &mut self,
        key: &str,
        sqref: Vec<MergeRect>,
        spec: DataValidationSpec,
    ) -> usize {
        let raw_span = crate::build_data_validation_span(&spec, &sqref);
        let rule = DataValidationRule {
            validation_type: spec.validation_type,
            operator: spec.operator,
            formula1: spec.formula1,
            formula2: spec.formula2,
            allow_blank: spec.allow_blank,
            show_input_message: spec.show_input_message,
            prompt_title: spec.prompt_title,
            prompt: spec.prompt,
            show_error_message: spec.show_error_message,
            error_style: spec.error_style,
            error_title: spec.error_title,
            error: spec.error,
            sqref,
            dirty: false,
            raw_span,
        };
        let rules = self
            .0
            .xl
            .data_validations
            .entry(key.to_string())
            .or_default();
        rules.push(rule);
        self.0.xl.data_validations_touched.insert(key.to_string());
        rules.len() - 1
    }

    /// Removes the data-validation rule at `index` on `key` (0.16.0-C), added by
    /// `add_data_validation_on_sheet` or present from load. `Err` on an out-of-range
    /// index rather than a silent no-op -- matches this project's own "a caller-facing
    /// index API should reject a typo, not swallow it" bias (e.g. `delete_sheet`'s own
    /// existence check, contrasted with the VBA-path's pre-existing silent-no-op
    /// precedent it deliberately does NOT inherit).
    pub fn remove_data_validation_on_sheet(
        &mut self,
        key: &str,
        index: usize,
    ) -> Result<(), String> {
        let rules = self
            .0
            .xl
            .data_validations
            .get_mut(key)
            .ok_or_else(|| format!("sheet '{key}' has no data validation rules"))?;
        if index >= rules.len() {
            return Err(format!(
                "data validation index {index} out of range (sheet '{key}' has {} rule(s))",
                rules.len()
            ));
        }
        rules.remove(index);
        self.0.xl.data_validations_touched.insert(key.to_string());
        Ok(())
    }

    /// Turns on a standalone autofilter over `ref_range` on `key` (0.16.0-B), with no
    /// active column criteria yet -- matches real Excel's own state right after toggling
    /// "Filter" on (a bare `<autoFilter ref="...">`, dropdown arrows shown, nothing
    /// hidden). Replaces any existing autofilter on this sheet outright (real Excel only
    /// ever has one at a time, per `CT_Worksheet`'s own `maxOccurs="1"`).
    pub fn add_autofilter_on_sheet(&mut self, key: &str, ref_range: MergeRect) {
        self.0.xl.autofilters.insert(
            key.to_string(),
            AutoFilterDef {
                ref_range,
                columns: Vec::new(),
            },
        );
        self.0.xl.autofilters_touched.insert(key.to_string());
    }

    /// Turns off `key`'s autofilter entirely (0.16.0-B) -- a no-op if none exists.
    /// Reveals every data row currently hidden inside the (former) `ref_range`, matching
    /// real Excel's own "Clear Filter" reveal-everything behavior. This can theoretically
    /// also reveal a row a caller hid for an unrelated reason if it happens to fall
    /// inside `ref_range` -- `sheet_visibility`'s hidden-row intervals carry no
    /// provenance (confirmed: nothing in this codebase distinguishes "hidden by filter"
    /// from "hidden by an explicit hide call"), an accepted limitation matching this
    /// project's minimalism bias, not fixed here.
    pub fn remove_autofilter_on_sheet(&mut self, key: &str) {
        let Some(af) = self.0.xl.autofilters.remove(key) else {
            return;
        };
        let ((r1, _), (r2, _)) = af.ref_range;
        let shown: Vec<_> = ((r1 + 1)..=r2).map(|row| (row, false)).collect();
        self.set_rows_hidden_on_sheet(key, &shown);
        self.0.xl.autofilters_touched.insert(key.to_string());
    }

    /// Sets (replacing any existing criteria on the same column, matching real Excel's
    /// own "one filter per column" model) or adds `col_offset`'s filter criteria on
    /// `key`'s autofilter (0.16.0-B). `Err` if `key` has no autofilter yet, or
    /// `col_offset` falls outside the autofilter's own `ref_range` width -- matches this
    /// project's "reject a bad index rather than swallow it" bias
    /// (`remove_data_validation_on_sheet`). Re-evaluates and rewrites the FULL hidden-row
    /// set for every currently-active column together immediately afterward (see
    /// `reapply_autofilter_hide_state`'s own doc comment for why this can never be
    /// incremental).
    pub fn set_filter_column_on_sheet(
        &mut self,
        key: &str,
        col_offset: u32,
        criteria: FilterCriteria,
    ) -> Result<(), String> {
        let af = self
            .0
            .xl
            .autofilters
            .get_mut(key)
            .ok_or_else(|| format!("sheet '{key}' has no autofilter"))?;
        let width = af.ref_range.1.1 - af.ref_range.0.1;
        if col_offset > width {
            return Err(format!(
                "col_offset {col_offset} out of range (autofilter ref spans {} column(s))",
                width + 1
            ));
        }
        match af.columns.iter_mut().find(|c| c.col_offset == col_offset) {
            Some(existing) => {
                existing.criteria = criteria;
                existing.raw_span = None;
                existing.dirty = false;
            }
            None => af.columns.push(FilterColumn {
                col_offset,
                hidden_button: false,
                show_button: true,
                criteria,
                raw_span: None,
                dirty: false,
            }),
        }
        self.0.xl.autofilters_touched.insert(key.to_string());
        self.reapply_autofilter_hide_state(key);
        Ok(())
    }

    /// Removes `col_offset`'s filter criteria on `key`'s autofilter (0.16.0-B), leaving
    /// the autofilter itself (and its other columns' criteria) in place -- `ref_range`
    /// stays exactly as-is; this only clears one column's own filtering. `Err` if `key`
    /// has no autofilter; a `col_offset` with no active criteria is a silent no-op
    /// (matches `set_row_hidden_on_sheet`'s own "unhiding an already-visible row is a
    /// no-op" convention, not a hard error, since "make sure this column isn't filtered"
    /// is a reasonable thing to call unconditionally).
    pub fn clear_filter_column_on_sheet(
        &mut self,
        key: &str,
        col_offset: u32,
    ) -> Result<(), String> {
        let af = self
            .0
            .xl
            .autofilters
            .get_mut(key)
            .ok_or_else(|| format!("sheet '{key}' has no autofilter"))?;
        af.columns.retain(|c| c.col_offset != col_offset);
        self.0.xl.autofilters_touched.insert(key.to_string());
        self.reapply_autofilter_hide_state(key);
        Ok(())
    }

    /// Re-evaluates EVERY currently-active filter column on `key`'s autofilter against
    /// real cell data and rewrites the full hidden-row set for `ref_range`'s data rows in
    /// one pass (0.16.0-B). Never incremental: multiple `<filterColumn>`s combine via AND
    /// (a row shows only if it passes every active column's criteria, confirmed against
    /// real `CT_AutoFilter` semantics) -- toggling one column can only be judged
    /// correctly by re-checking all of them together, or clearing one column could leave
    /// hidden a row that only ever failed the CLEARED criterion. Evaluated ONCE,
    /// immediately, matching `Stmt::RangeAutoFilter`'s own real one-shot VBA behavior --
    /// never re-evaluated again afterward even if the underlying cell values later
    /// change; call this again (indirectly, via another `set_filter_column_on_sheet`/
    /// `clear_filter_column_on_sheet` call) if that's needed. `Top10` needs the full
    /// column's values to compute a threshold before any row can be judged, so it's
    /// precomputed in its own pass first, unlike every other criteria type (evaluable
    /// per-row independently via `filter_column_matches`).
    pub(super) fn reapply_autofilter_hide_state(&mut self, key: &str) {
        let Some(af) = self.0.xl.autofilters.get(key).cloned() else {
            return;
        };
        self.evaluate_and_hide_rows(key, af.ref_range, &af.columns);
    }

    /// Table-embedded mirror of `reapply_autofilter_hide_state` (0.16.0-B2) -- same
    /// engine (`evaluate_and_hide_rows`), evaluated against `tables[key][table_idx]`'s
    /// own `auto_filter_ref`/`autofilter_columns` instead of the standalone
    /// `autofilters` map. A no-op if the table has no `auto_filter_ref` (nothing to
    /// evaluate against) -- callers (`set_table_filter_column_on_sheet`) already reject
    /// that case before ever reaching here.
    pub(super) fn reapply_table_autofilter_hide_state(&mut self, key: &str, table_idx: usize) {
        let Some(table) = self.0.xl.tables.get(key).and_then(|ts| ts.get(table_idx)) else {
            return;
        };
        let Some(ref_range) = table.auto_filter_ref else {
            return;
        };
        let columns = table.autofilter_columns.clone();
        self.evaluate_and_hide_rows(key, ref_range, &columns);
    }

    /// Shared row-hide engine for both standalone (`reapply_autofilter_hide_state`) and
    /// table-embedded (`reapply_table_autofilter_hide_state`) filter criteria (0.16.0-B/
    /// B2) -- re-evaluates EVERY given `columns` entry against real cell data and
    /// rewrites the full hidden-row set for `ref_range`'s data rows in one pass. Never
    /// incremental: multiple `<filterColumn>`s combine via AND (a row shows only if it
    /// passes every active column's criteria, confirmed against real `CT_AutoFilter`
    /// semantics) -- toggling one column can only be judged correctly by re-checking all
    /// of them together, or clearing one column could leave hidden a row that only ever
    /// failed the CLEARED criterion. Evaluated ONCE, immediately, matching
    /// `Stmt::RangeAutoFilter`'s own real one-shot VBA behavior -- never re-evaluated
    /// again afterward even if the underlying cell values later change. `Top10` needs
    /// the full column's values to compute a threshold before any row can be judged, so
    /// it's precomputed in its own pass first, unlike every other criteria type
    /// (evaluable per-row independently via `filter_column_matches`).
    pub(super) fn evaluate_and_hide_rows(
        &mut self,
        key: &str,
        ref_range: MergeRect,
        columns: &[FilterColumn],
    ) {
        let ((r1, c1), (r2, _)) = ref_range;
        // The filtered sheet's own cells, not the active sheet's.
        let cells = self.0.xl.sheets.get(key);
        let cell = |row: u32, col: u32| {
            cells
                .and_then(|cells| cells.get(&(row, col)))
                .map_or(&Variant::Empty, |c| &c.value)
        };
        let thresholds: HashMap<u32, f64> = columns
            .iter()
            .filter_map(|col| {
                let FilterCriteria::Top10 { top, percent, val } = &col.criteria else {
                    return None;
                };
                let mut values: Vec<f64> = ((r1 + 1)..=r2)
                    .filter_map(|row| match cell(row, c1 + col.col_offset) {
                        value @ (Variant::Integer(_) | Variant::Float(_) | Variant::Date(_)) => {
                            to_f64(value).ok()
                        }
                        _ => None,
                    })
                    .collect();
                if values.is_empty() {
                    return None;
                }
                values.sort_by(|a, b| a.partial_cmp(b).unwrap());
                let n = values.len();
                let count = if *percent {
                    (((*val / 100.0) * n as f64).ceil() as usize).max(1)
                } else {
                    (*val as usize).max(1)
                }
                .min(n);
                let threshold = if *top {
                    values[n - count]
                } else {
                    values[count - 1]
                };
                Some((col.col_offset, threshold))
            })
            .collect();

        let mut changes = Vec::with_capacity((r2.saturating_sub(r1)) as usize);
        for row in (r1 + 1)..=r2 {
            let passes = columns.iter().all(|col| {
                let value = cell(row, c1 + col.col_offset);
                if let FilterCriteria::Top10 { top, .. } = &col.criteria {
                    let number = match value {
                        Variant::Integer(_) | Variant::Float(_) | Variant::Date(_) => {
                            to_f64(value).ok()
                        }
                        _ => None,
                    };
                    return match (thresholds.get(&col.col_offset), number) {
                        (Some(&thresh), Some(v)) => {
                            if *top {
                                v >= thresh
                            } else {
                                v <= thresh
                            }
                        }
                        _ => false,
                    };
                }
                filter_column_matches(&col.criteria, value)
            });
            changes.push((row, !passes));
        }
        self.set_rows_hidden_on_sheet(key, &changes);
    }

    /// `set_row_hidden_on_sheet` for many distinct rows at once: the hidden
    /// intervals are searched and rewritten once, not once per row.
    pub(crate) fn set_rows_hidden_on_sheet(&mut self, key: &str, changes: &[(u32, bool)]) {
        let current = self
            .0
            .xl
            .sheet_visibility
            .get(key)
            .map_or(&[][..], |vis| vis.hidden_rows.as_slice());
        // Merged and sorted, for lookups only.
        let mut merged: Vec<(u32, u32)> = current.iter().map(|iv| (iv.start, iv.end)).collect();
        merged.sort_unstable();
        merged.dedup_by(|next, last| {
            let overlaps = next.0 <= last.1;
            if overlaps {
                last.1 = last.1.max(next.1);
            }
            overlaps
        });
        let hidden = |row: u32| {
            let after = merged.partition_point(|&(start, _)| start <= row);
            after > 0 && row <= merged[after - 1].1
        };
        let mut hide = Vec::new();
        let mut show = Vec::new();
        for &(row, wanted) in changes {
            match (wanted, hidden(row)) {
                (true, false) => hide.push(row),
                (false, true) => show.push(row),
                _ => {}
            }
        }
        if hide.is_empty() && show.is_empty() {
            return;
        }
        show.sort_unstable();
        let vis = self
            .0
            .xl
            .sheet_visibility
            .entry(key.to_string())
            .or_default();
        if !show.is_empty() {
            let mut kept = Vec::with_capacity(vis.hidden_rows.len());
            for iv in &vis.hidden_rows {
                let mut start = iv.start;
                let mut open = true;
                for &row in &show[show.partition_point(|&row| row < iv.start)..] {
                    if row > iv.end {
                        break;
                    }
                    if row > start {
                        kept.push(Interval {
                            start,
                            end: row - 1,
                        });
                    }
                    if row == iv.end {
                        open = false;
                        break;
                    }
                    start = row + 1;
                }
                if open {
                    kept.push(Interval { start, end: iv.end });
                }
            }
            vis.hidden_rows = kept;
        }
        vis.hidden_rows.extend(hide.into_iter().map(|row| Interval {
            start: row,
            end: row,
        }));
        self.invalidate_formula_results();
    }

    /// Every hidden row number on `key`, flattened from `hidden_rows`'
    /// interval-run storage into individual 1-based row numbers, sorted and
    /// deduplicated. Expanded, not interval-form -- a pathological
    /// full-sheet hide (e.g. Excel's own `<row min="1" max="1048576"
    /// hidden="1">` shape for "hide all rows") would eagerly materialize
    /// 1,048,576 numbers; not guarded against, same disclosed-not-fixed
    /// precedent as R1's unbounded `get_range`/`iter_rows` addresses (no
    /// fixture evidence anyone actually does this).
    pub fn hidden_rows_on_sheet(&self, key: &str) -> Vec<u32> {
        let mut set = std::collections::BTreeSet::new();
        if let Some(vis) = self.0.xl.sheet_visibility.get(key) {
            for iv in &vis.hidden_rows {
                set.extend(iv.start..=iv.end);
            }
        }
        set.into_iter().collect()
    }

    /// Column-axis mirror of `hidden_rows_on_sheet`.
    pub fn hidden_columns_on_sheet(&self, key: &str) -> Vec<u32> {
        let mut set = std::collections::BTreeSet::new();
        if let Some(vis) = self.0.xl.sheet_visibility.get(key) {
            for iv in &vis.hidden_columns {
                set.extend(iv.start..=iv.end);
            }
        }
        set.into_iter().collect()
    }

    /// `row`'s explicit height in points on `key` (P2), or `None` if it was never
    /// explicitly set (i.e. it uses the sheet's default row height, which this VM
    /// doesn't store as a queryable value anywhere -- see `row_heights`' own doc
    /// comment). Infallible like `hidden_rows_on_sheet`: an unknown `key` or `row`
    /// just returns `None`, no existence check -- sheet-name validation happens at
    /// the PyO3 boundary (`resolve_sheet_key`), matching this family's convention.
    pub fn row_height_on_sheet(&self, key: &str, row: u32) -> Option<f64> {
        self.0.xl.row_heights.get(key)?.get(&row).copied()
    }

    /// Column-axis mirror of `row_height_on_sheet`. `col`'s explicit width in
    /// "characters" on `key`, or `None` if never explicitly set. `column_widths`
    /// is range-shaped (`(min, max, width)`, like `hidden_columns`), so this scans
    /// for the range containing `col` rather than a direct map lookup.
    pub fn column_width_on_sheet(&self, key: &str, col: u32) -> Option<f64> {
        self.0
            .xl
            .column_widths
            .get(key)?
            .iter()
            .find(|&&(min, max, _)| min <= col && col <= max)
            .map(|&(_, _, width)| width)
    }

    /// Sets 1-based `row`'s explicit height in points on `key`, or clears it
    /// back to the default height with `None`.
    pub fn set_row_height_on_sheet(&mut self, key: &str, row: u32, height: Option<f64>) {
        match height {
            Some(h) => {
                self.0
                    .xl
                    .row_heights
                    .entry(key.to_string())
                    .or_default()
                    .insert(row, h);
            }
            None => {
                if let Some(heights) = self.0.xl.row_heights.get_mut(key) {
                    heights.remove(&row);
                }
            }
        }
    }

    /// Sets the explicit width (in characters) of columns `first..=last` on
    /// `key`, or clears it with `None`. Existing `(min, max, width)` ranges that
    /// overlap are split so the remaining columns keep their widths, and
    /// adjacent ranges with the same width are merged again.
    pub fn set_column_width_on_sheet(
        &mut self,
        key: &str,
        first: u32,
        last: u32,
        width: Option<f64>,
    ) {
        let existing = self.0.xl.column_widths.remove(key).unwrap_or_default();
        let mut ranges: Vec<(u32, u32, f64)> = Vec::with_capacity(existing.len() + 2);
        for (min, max, w) in existing {
            if max < first || min > last {
                ranges.push((min, max, w));
                continue;
            }
            if min < first {
                ranges.push((min, first - 1, w));
            }
            if max > last {
                ranges.push((last + 1, max, w));
            }
        }
        if let Some(w) = width {
            ranges.push((first, last, w));
        }
        ranges.sort_by_key(|&(min, _, _)| min);
        let mut merged: Vec<(u32, u32, f64)> = Vec::with_capacity(ranges.len());
        for range in ranges {
            match merged.last_mut() {
                Some(prev) if prev.1 + 1 == range.0 && prev.2 == range.2 => prev.1 = range.1,
                _ => merged.push(range),
            }
        }
        if !merged.is_empty() {
            self.0.xl.column_widths.insert(key.to_string(), merged);
        }
    }

    /// Sets (`Some`) or removes (`None`) the hyperlink on 1-based `(row, col)`
    /// of `key`. Written on save; see `hyperlink_edits`.
    pub fn set_hyperlink_on_sheet(
        &mut self,
        key: &str,
        row: u32,
        col: u32,
        link: Option<HyperlinkSpec>,
    ) {
        self.0
            .xl
            .hyperlink_edits
            .entry(key.to_string())
            .or_default()
            .insert((row, col), link);
    }

    /// Adds a conditional-format rule to `key`, written on save after any rules
    /// the sheet already has.
    pub fn add_conditional_format_on_sheet(&mut self, key: &str, rule: ConditionalFormatRule) {
        self.0
            .xl
            .conditional_format_ranges
            .entry(key.to_string())
            .or_default()
            .push(rule.sqref.clone());
        self.0
            .xl
            .new_conditional_formats
            .entry(key.to_string())
            .or_default()
            .push(rule);
    }

    /// Queues a picture anchored at 1-based `(image.row, image.col)` of `key`.
    pub fn add_image_on_sheet(&mut self, key: &str, image: ImageSpec) {
        self.0
            .xl
            .new_images
            .entry(key.to_string())
            .or_default()
            .push(image);
    }

    /// Drops every conditional-format rule on `key`: the loaded file's and any
    /// added with `add_conditional_format_on_sheet`.
    pub fn clear_conditional_formats_on_sheet(&mut self, key: &str) {
        self.0.xl.conditional_format_ranges.remove(key);
        self.0.xl.new_conditional_formats.remove(key);
        self.0
            .xl
            .conditional_formats_cleared
            .insert(key.to_string());
    }

    /// Sets (`Some`) or removes (`None`) the note on 1-based `(row, col)` of
    /// `key`. Written on save; see `comment_edits`.
    pub fn set_comment_on_sheet(
        &mut self,
        key: &str,
        row: u32,
        col: u32,
        note: Option<CommentSpec>,
    ) {
        let cells = self.0.xl.comment_cells.entry(key.to_string()).or_default();
        if note.is_some() {
            cells.insert((row, col));
        } else {
            cells.remove(&(row, col));
        }
        self.0
            .xl
            .comment_edits
            .entry(key.to_string())
            .or_default()
            .insert((row, col), note);
    }

    /// The note currently on 1-based `(row, col)` of `key`, including unsaved
    /// edits.
    pub fn comment_on_sheet(&self, key: &str, row: u32, col: u32) -> Option<CommentSpec> {
        match self
            .0
            .xl
            .comment_edits
            .get(key)
            .and_then(|m| m.get(&(row, col)))
        {
            Some(edit) => edit.clone(),
            None => self
                .0
                .xl
                .source_comments
                .get(key)
                .and_then(|m| m.get(&(row, col)))
                .cloned(),
        }
    }

    /// Every note currently on `key`, sorted by `(row, col)`.
    pub fn comments_on_sheet(&self, key: &str) -> Vec<((u32, u32), CommentSpec)> {
        let mut out: std::collections::BTreeMap<(u32, u32), CommentSpec> = self
            .0
            .xl
            .source_comments
            .get(key)
            .map(|m| m.iter().map(|(k, v)| (*k, v.clone())).collect())
            .unwrap_or_default();
        if let Some(edits) = self.0.xl.comment_edits.get(key) {
            for (pos, edit) in edits {
                match edit {
                    Some(note) => {
                        out.insert(*pos, note.clone());
                    }
                    None => {
                        out.remove(pos);
                    }
                }
            }
        }
        out.into_iter().collect()
    }

    /// Freezes the rows above `row` and the columns left of `col` on `key`
    /// (`(row, col)` is the first scrollable cell, as in Excel's "Freeze
    /// Panes" at that cell). `None`, or `Some((1, 1))`, removes the freeze.
    pub fn set_freeze_panes_on_sheet(&mut self, key: &str, top_left: Option<(u32, u32)>) {
        let top_left = top_left.filter(|&(row, col)| row > 1 || col > 1);
        self.0.xl.freeze_panes.insert(key.to_string(), top_left);
    }

    /// The effective freeze-pane top-left cell on `key`: the value set by
    /// `set_freeze_panes_on_sheet` in this session if any, otherwise the frozen
    /// `<pane>` of the loaded `.xlsx`/`.xlsm` worksheet, otherwise `None`.
    pub fn freeze_panes_on_sheet(&self, key: &str) -> Result<Option<(u32, u32)>, String> {
        if let Some(&value) = self.0.xl.freeze_panes.get(key) {
            return Ok(value);
        }
        let Some(path) = self.0.xl.loaded_workbook_path.as_deref() else {
            return Ok(None);
        };
        let Some(part) = self
            .0
            .xl
            .worksheet_origins
            .get(key)
            .and_then(|origin| origin.original_part_name.as_deref())
        else {
            return Ok(None);
        };
        let Some(bytes) = reader::read_raw_zip_entry_if_present(path, part)? else {
            return Ok(None);
        };
        let Ok(xml) = std::str::from_utf8(&bytes) else {
            return Ok(None);
        };
        let Some(pane) = reader::extract_raw_element(xml, "sheetViews")
            .and_then(|views| reader::extract_raw_element(&views, "pane"))
        else {
            return Ok(None);
        };
        if !matches!(
            xml_attr_value(&pane, "state").as_deref(),
            Some("frozen") | Some("frozenSplit")
        ) {
            return Ok(None);
        }
        let split = |name: &str| -> u32 {
            xml_attr_value(&pane, name)
                .and_then(|v| v.parse::<f64>().ok())
                .filter(|v| v.is_finite() && *v >= 0.0)
                .map(|v| v as u32)
                .unwrap_or(0)
        };
        let (rows, cols) = (split("ySplit"), split("xSplit"));
        Ok((rows > 0 || cols > 0).then_some((rows + 1, cols + 1)))
    }

    /// The freeze-pane top-left cell set by `set_freeze_panes_on_sheet` in
    /// this session: `Some(Some((row, col)))` frozen, `Some(None)` explicitly
    /// unfrozen, `None` when not set here (the loaded file's own view is kept).
    pub fn freeze_panes_override(&self, key: &str) -> Option<Option<(u32, u32)>> {
        self.0.xl.freeze_panes.get(key).copied()
    }

    /// Hides or unhides a single row on `key`. Hiding an already-hidden row
    /// is a no-op (does not push a duplicate single-unit interval alongside
    /// the interval that already covers it). Unhiding splits the covering
    /// interval as needed (dropped entirely, shrunk from one end, or split
    /// into two) via `remove_unit_from_intervals`; unhiding an already-
    /// visible row, or a row on a sheet with no `sheet_visibility` entry at
    /// all, is a no-op that does **not** create a stray empty entry --
    /// matches `merge_cells`' own "validate/check before mutating the map"
    /// convention.
    pub fn set_row_hidden_on_sheet(&mut self, key: &str, row: u32, hidden: bool) {
        let was_hidden = self
            .0
            .xl
            .sheet_visibility
            .get(key)
            .is_some_and(|vis| interval_list_contains(&vis.hidden_rows, row));
        if was_hidden == hidden {
            return;
        }
        if hidden {
            let vis = self
                .0
                .xl
                .sheet_visibility
                .entry(key.to_string())
                .or_default();
            vis.hidden_rows.push(Interval {
                start: row,
                end: row,
            });
        } else if let Some(vis) = self.0.xl.sheet_visibility.get_mut(key) {
            vis.hidden_rows = remove_unit_from_intervals(&vis.hidden_rows, row);
        }
        // SUBTOTAL and AGGREGATE read hidden rows, so every formula must be
        // evaluated again on the next recalculation.
        self.invalidate_formula_results();
    }

    /// Forgets every incremental-recalculation plan, so the next
    /// recalculation evaluates every formula again.
    pub(crate) fn invalidate_formula_results(&mut self) {
        self.0.xl.formula_plan.clear();
        self.0.xl.formula_dirty_cells.clear();
        self.0.xl.workbook_formula_tracking_valid = false;
        self.0
            .xl
            .recalc_pending
            .extend(self.0.xl.sheet_order.iter().cloned());
    }

    /// Before a macro reads a cell: in automatic calculation, recalculates
    /// the sheets edited since the last calculation, as Excel would have
    /// done after each edit. Only cancellation is reported; any other
    /// recalculation failure leaves the cached values, as before.
    pub(super) fn refresh_formulas_for_read(&mut self) -> Result<(), String> {
        if self.0.xl.recalc_pending.is_empty() {
            return Ok(());
        }
        if !self.0.xl.formula_cells_present || self.0.calc_mode != CalculationMode::Automatic {
            if !self.0.xl.formula_cells_present {
                self.0.xl.recalc_pending.clear();
            }
            return Ok(());
        }
        let mut pending: Vec<String> = self.0.xl.recalc_pending.drain().collect();
        pending.sort();
        let mut timed_out = Vec::new();
        for (index, sheet) in pending.iter().enumerate() {
            if !self.0.xl.sheets.contains_key(sheet) {
                continue;
            }
            match self.with_active_sheet(sheet, |vm| vm.recalculate_all()) {
                Err(error) if error.starts_with("CANCELED") => {
                    // Neither this sheet nor the rest is up to date yet.
                    self.0.xl.recalc_pending.extend(timed_out);
                    self.0
                        .xl
                        .recalc_pending
                        .extend(pending[index..].iter().cloned());
                    return Err(error);
                }
                Err(error) if error.starts_with("TIMEOUT") => timed_out.push(sheet.clone()),
                _ => {}
            }
        }
        self.0.xl.recalc_pending.clear();
        self.0.xl.recalc_pending.extend(timed_out);
        Ok(())
    }

    /// The hidden rows of every sheet for SUBTOTAL/AGGREGATE, with `host` as
    /// the sheet a single-sheet evaluation reads, kept until the guard drops.
    pub(crate) fn hidden_rows_guard(&self, host: &str) -> formula::HiddenRowsGuard {
        formula::HiddenRowsGuard::set(self.hidden_rows_context(host))
    }

    pub(super) fn hidden_rows_context(
        &self,
        host: &str,
    ) -> Option<std::rc::Rc<formula::HiddenRows>> {
        let mut sheets = HashMap::new();
        for (key, vis) in &self.0.xl.sheet_visibility {
            if vis.hidden_rows.is_empty() {
                continue;
            }
            let mut filter_spans = Vec::new();
            if let Some(af) = self.0.xl.autofilters.get(key)
                && !af.columns.is_empty()
            {
                let ((r1, _), (r2, _)) = af.ref_range;
                filter_spans.push((r1 + 1, r2));
            }
            if let Some(&((r1, _), (r2, _))) = self.0.xl.advanced_filters.get(key) {
                filter_spans.push((r1 + 1, r2));
            }
            for table in self.0.xl.tables.get(key).into_iter().flatten() {
                if let Some(((r1, _), (r2, _))) = table.auto_filter_ref
                    && !table.autofilter_columns.is_empty()
                {
                    filter_spans.push((r1 + 1, r2));
                }
            }
            sheets.insert(
                key.to_ascii_lowercase(),
                formula::SheetHiddenRows {
                    hidden: vis.hidden_rows.iter().map(|i| (i.start, i.end)).collect(),
                    filter_spans,
                },
            );
        }
        if sheets.is_empty() {
            return None;
        }
        Some(std::rc::Rc::new(formula::HiddenRows {
            host: host.to_ascii_lowercase(),
            sheets,
        }))
    }

    /// Column-axis mirror of `set_row_hidden_on_sheet`.
    pub fn set_column_hidden_on_sheet(&mut self, key: &str, col: u32, hidden: bool) {
        if hidden {
            let vis = self
                .0
                .xl
                .sheet_visibility
                .entry(key.to_string())
                .or_default();
            if !interval_list_contains(&vis.hidden_columns, col) {
                vis.hidden_columns.push(Interval {
                    start: col,
                    end: col,
                });
            }
        } else if let Some(vis) = self.0.xl.sheet_visibility.get_mut(key) {
            vis.hidden_columns = remove_unit_from_intervals(&vis.hidden_columns, col);
        }
    }

    /// `true` iff `requested` identifies the one workbook `load_workbook_file`
    /// loaded (by name, case-insensitively, or by the numeric index `1` —
    /// elixcee never has more than one workbook open, so any other index is
    /// always a mismatch). No workbook loaded yet is never a match.
    pub(super) fn workbook_matches(&self, requested: &Variant) -> bool {
        match requested {
            Variant::Integer(1) => self.0.xl.loaded_workbook_name.is_some(),
            Variant::Integer(_) => false,
            other => {
                let name = vba_to_str(other).to_lowercase();
                self.0
                    .xl
                    .loaded_workbook_name
                    .as_deref()
                    .is_some_and(|n| n.to_lowercase() == name)
            }
        }
    }

    // ── Runtime With stack (see `WithValue`) ────────────────────────────────
}

/// The cells of a rectangle, for reserving map room up front instead of
/// growing it several times. Bounded so a huge address cannot reserve memory
/// the loop may never fill.
fn rect_room(r1: u32, c1: u32, r2: u32, c2: u32) -> usize {
    let side = |a: u32, b: u32| u64::from(b.saturating_sub(a)) + 1;
    (side(r1, r2) * side(c1, c2)).min(2_000_000) as usize
}
