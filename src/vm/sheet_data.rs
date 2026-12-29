//! Sheet lookup and bulk cell reads and writes.

use super::*;

impl Vm {
    /// Refuses a write to more cells than the workbook may hold, before the
    /// cell-by-cell loop starts.
    pub(super) fn check_area_cells(&self, area: Rect) -> Result<(), String> {
        let cells = u64::from(area.rows()) * u64::from(area.cols());
        match self.0.max_cells {
            Some(limit) if cells > limit as u64 => Err(format!(
                "BUDGET: VBA cell limit exceeded ({cells} cells in one range; maximum is {limit})"
            )),
            _ => Ok(()),
        }
    }

    pub(crate) fn check_cell_budget(&self) -> Result<(), String> {
        if let Some(limit) = self.0.max_cells {
            let count: usize = self.0.xl.sheets.values().map(CellMap::len).sum();
            if count > limit {
                return Err(format!(
                    "BUDGET: VBA cell count limit exceeded ({}; maximum is {})",
                    count, limit
                ));
            }
        }
        Ok(())
    }

    /// Sheet names as the workbook shows them (original casing), in tab order.
    pub fn sheet_titles(&self) -> Vec<String> {
        self.0
            .xl
            .sheet_order
            .iter()
            .map(|key| self.sheet_display_name(key))
            .collect()
    }

    pub fn sheet_names(&self) -> Vec<String> {
        let mut names: Vec<String> = self
            .0
            .xl
            .sheets
            .keys()
            .filter(|key| self.host_of_key(key).is_none())
            .cloned()
            .collect();
        names.sort();
        names
    }

    pub fn ensure_sheet(&mut self, name: &str) {
        self.ensure_sheet_at(name, None);
    }

    /// `ensure_sheet`, with an optional insertion position (GitHub #3) -- `None` keeps
    /// `ensure_sheet`'s existing append-at-the-end behavior; `Some(i)` inserts the new
    /// sheet at 0-based position `i` in `sheet_order` (clamped to the current length, so
    /// an out-of-range index appends rather than panicking). Ignored if `name` already
    /// exists -- this only controls where a *newly created* sheet lands, not reordering
    /// an existing one; use `move_sheet` to reposition a sheet that already exists.
    pub fn ensure_sheet_at(&mut self, name: &str, index: Option<usize>) {
        let key = name.to_lowercase();
        if !self.0.xl.sheets.contains_key(&key) {
            self.0.xl.next_append_rows.remove(&key);
            match index {
                Some(i) => self
                    .0
                    .xl
                    .sheet_order
                    .insert(i.min(self.0.xl.sheet_order.len()), key.clone()),
                None => self.0.xl.sheet_order.push(key.clone()),
            }
            // A sheet inserted inside a 3D span joins it.
            self.0.xl.workbook_formula_structure_dirty = true;
            // GitHub #2: a sheet created here (via `Sheets.Add`, or Python's
            // `set_sheet()`) has no `WorksheetOrigin` from a loaded file, so
            // `save_xlsx_impl`'s display-name fallback used the lowercased `key`
            // itself -- silently lowercasing any ASCII name on save (non-ASCII names
            // were never affected: `to_lowercase()` is a no-op on e.g. Japanese,
            // which is exactly why this went unnoticed until a plain ASCII name was
            // tried). Recording the caller's real casing here is what that fallback
            // needs to find instead.
            self.0.xl.worksheet_origins.insert(
                key.clone(),
                WorksheetOrigin {
                    original_display_name: Some(name.to_string()),
                    ..Default::default()
                },
            );
        }
        self.0.xl.sheets.entry(key).or_default();
    }

    pub fn set_active_sheet(&mut self, name: &str) -> Result<(), String> {
        let key = name.to_lowercase();
        if !self.0.xl.sheets.contains_key(&key) {
            return Err(format!("Sheet '{}' not found", name));
        }
        if key != self.0.active_sheet {
            let from = self.0.active_sheet.clone();
            self.note_active_sheet_change(&from, &key);
        }
        self.0.active_sheet = key;
        Ok(())
    }

    /// Load worksheet code names from the source OOXML package. The reader's
    /// cell model intentionally does not expose this VBA-facing metadata, so
    /// keep it as a small VM-side projection and leave the source XML opaque
    /// for round-trip preservation.
    pub(crate) fn load_sheet_code_names(&mut self, path: &str) -> Result<(), String> {
        self.0.xl.sheet_code_names.clear();
        self.0.xl.sheet_code_names_loaded = true;
        if reader::lacks_ooxml_parts(path) {
            return Ok(());
        }
        let parts: Vec<(String, String)> = self
            .0
            .xl
            .worksheet_origins
            .iter()
            .filter_map(|(sheet, origin)| {
                origin
                    .original_part_name
                    .clone()
                    .map(|part| (sheet.clone(), part))
            })
            .collect();
        let names: Vec<&str> = parts.iter().map(|(_, part)| part.as_str()).collect();
        // `<sheetPr>` is the first child of `<worksheet>`, so a short prefix
        // holds it without inflating the whole sheet.
        let prefixes = reader::read_raw_zip_entry_prefixes(path, &names, 64 * 1024)?;
        for ((sheet, _), bytes) in parts.iter().zip(prefixes) {
            let Some(bytes) = bytes else {
                continue;
            };
            let xml = match std::str::from_utf8(&bytes) {
                Ok(xml) => xml,
                Err(err) => match std::str::from_utf8(&bytes[..err.valid_up_to()]) {
                    Ok(xml) => xml,
                    Err(_) => continue,
                },
            };
            let Some(sheet_pr) = reader::extract_raw_element(xml, "sheetPr").or_else(|| {
                // A non-self-closing `<sheetPr>` whose end tag lies past the
                // prefix: the start tag alone carries `codeName`.
                let start = xml.find("<sheetPr")?;
                let end = start + xml[start..].find('>')?;
                Some(xml[start..=end].to_string())
            }) else {
                continue;
            };
            let code_name = xml_attr_value(&sheet_pr, "codeName").or_else(|| {
                reader::extract_raw_element(&sheet_pr, "codeName")
                    .and_then(|element| xml_attr_value(&element, "val"))
            });
            if let Some(code_name) = code_name.filter(|value| !value.is_empty()) {
                self.0.xl.sheet_code_names.insert(sheet.clone(), code_name);
            }
        }
        Ok(())
    }

    /// Load code names from the source workbook once per loaded file. Kept
    /// lazy so plain workbook editing never reopens the package for them.
    pub(super) fn ensure_sheet_code_names_loaded(&mut self) -> Result<(), String> {
        if self.0.xl.sheet_code_names_loaded {
            return Ok(());
        }
        match self.0.xl.loaded_workbook_path.clone() {
            Some(path) => self.load_sheet_code_names(&path),
            None => {
                self.0.xl.sheet_code_names_loaded = true;
                Ok(())
            }
        }
    }

    /// Resolve a VBA sheet code name (`Sheet1` in `Sheet1.Range("A1")`) to
    /// the worksheet's lowercase key. Code names come from
    /// `<sheetPr codeName=...>` (kept across renames) and from
    /// `Worksheets.Add`. A workbook without any code names (e.g. one built by
    /// elixcee or saved without a VBA project) falls back to Excel's default
    /// only when it is unambiguous: a tab literally named `SheetN`.
    pub(crate) fn sheet_key_for_code_name(&self, name: &str) -> Option<String> {
        if let Some((key, _)) = self.0.xl.sheet_code_names.iter().find(|(key, code_name)| {
            code_name.eq_ignore_ascii_case(name) && self.0.xl.sheets.contains_key(*key)
        }) {
            return Some(key.clone());
        }
        // Only `SheetN` can be a default code name; say no without a copy.
        if !name
            .as_bytes()
            .get(..5)
            .is_some_and(|head| head.eq_ignore_ascii_case(b"sheet"))
        {
            return None;
        }
        let lower = name.to_ascii_lowercase();
        let is_default_shape = lower
            .strip_prefix("sheet")
            .is_some_and(|digits| !digits.is_empty() && digits.bytes().all(|b| b.is_ascii_digit()));
        if is_default_shape
            && self.0.xl.sheets.contains_key(&lower)
            && !self.0.xl.sheet_code_names.contains_key(&lower)
            && !self
                .0
                .xl
                .sheet_code_names
                .values()
                .any(|code_name| code_name.eq_ignore_ascii_case(name))
        {
            return Some(lower);
        }
        None
    }

    /// A sheet's `CodeName`: its recorded code name, or the tab name when it
    /// has the default `SheetN` shape and no code name is recorded, else "".
    pub(crate) fn sheet_code_name(&self, key: &str) -> String {
        if let Some(code_name) = self.0.xl.sheet_code_names.get(key) {
            return code_name.clone();
        }
        let display = self.sheet_display_name(key);
        if self.sheet_key_for_code_name(&display).as_deref() == Some(key) {
            format!("Sheet{}", &display["sheet".len()..])
        } else {
            String::new()
        }
    }

    /// The code name for a sheet created by `Worksheets.Add`: Excel's
    /// `SheetN` with the smallest N not already used as a code name.
    pub(super) fn assign_new_sheet_code_name(&mut self, key: &str) {
        let _ = self.ensure_sheet_code_names_loaded();
        if self.0.xl.sheet_code_names.contains_key(key) {
            return;
        }
        let taken = |n: usize, vm: &Self| {
            let candidate = format!("Sheet{n}");
            vm.0.xl
                .sheet_code_names
                .values()
                .any(|code_name| code_name.eq_ignore_ascii_case(&candidate))
                || (vm.0.xl.sheets.contains_key(&candidate.to_ascii_lowercase())
                    && candidate.to_ascii_lowercase() != key
                    && !vm
                        .0
                        .xl
                        .sheet_code_names
                        .contains_key(&candidate.to_ascii_lowercase()))
        };
        let mut n = 1;
        while taken(n, self) {
            n += 1;
        }
        self.0
            .xl
            .sheet_code_names
            .insert(key.to_string(), format!("Sheet{n}"));
    }

    pub fn get_sheet_cells(&self, name: &str) -> Option<&CellMap> {
        self.0.xl.sheets.get(&name.to_lowercase())
    }

    /// Resolve a simple chart formula into cached source values. Named and
    /// external references intentionally remain uncached; Excel can resolve
    /// those formulas after opening the workbook.
    pub(crate) fn chart_cache_values(&self, formula: &str) -> Vec<Variant> {
        let Some((sheet, address)) = formula.rsplit_once('!') else {
            return Vec::new();
        };
        let sheet = sheet.trim_matches('\'').replace("''", "'");
        let address = address.replace('$', "");
        let Some(((row1, col1), (row2, col2))) = parse_range_addr(&address) else {
            return Vec::new();
        };
        let Some(cells) = self.get_sheet_cells(&sheet) else {
            return Vec::new();
        };
        (row1.min(row2)..=row1.max(row2))
            .flat_map(|row| {
                (col1.min(col2)..=col1.max(col2)).map(move |col| {
                    cells
                        .get(&(row, col))
                        .map(|content| content.value.clone())
                        .unwrap_or(Variant::Empty)
                })
            })
            .collect()
    }

    #[cfg(feature = "python")]
    pub(crate) fn sheets(&self) -> &HashMap<String, CellMap> {
        &self.0.xl.sheets
    }

    /// Resolves `sheet` (`None` = active sheet) to its internal lowercase key,
    /// for the Python-binding bulk range/row API (`get_range`/`set_range`/
    /// `append_row`/`iter_rows`/`max_row`/`max_column`/`calculate_dimension`).
    /// Deliberately does not reuse `require_sheet_exists` (used by
    /// `delete_sheet`/VBA sheet resolution): that one is `&mut self` and
    /// records `last_resolution_failure` for the `diagnose` subcommand's
    /// VBA-side diagnostics -- a side channel Python callers never read.
    /// `get_sheet_cells` alone isn't enough either: it returns `None` silently
    /// on an unknown name, and every caller here needs an explicit error.
    pub fn resolve_sheet_key(&self, sheet: Option<&str>) -> Result<String, String> {
        match sheet {
            None => Ok(self.0.active_sheet.clone()),
            Some(name) => {
                let key = name.to_lowercase();
                if self.0.xl.sheets.contains_key(&key) {
                    Ok(key)
                } else {
                    Err(format!("Sheet '{name}' not found"))
                }
            }
        }
    }

    /// The 1-based inclusive bounding box of every non-`Empty` cell in `key`
    /// (an already-resolved, lowercased sheet key) -- `None` if the sheet has
    /// no non-empty cells at all. Follows `cells()`/`get_sheet()`'s
    /// Empty-exclusion convention (the one actually surfaced to Python via
    /// `get_range`/`iter_rows`/`max_row`/`max_column`/`calculate_dimension`),
    /// not `cells_df`'s divergent one (`src/lib.rs`'s `cells_df` includes
    /// `Variant::Empty` map entries in its own max) -- a pre-existing,
    /// disclosed inconsistency this doesn't reconcile; see
    /// docs/openpyxl-gap-audit.md.
    ///
    /// NOTE: this excludes `Variant::Empty` only, not `Variant::Null` -- a
    /// `Null`-valued cell (VBA `Null`, distinct from an uninitialized
    /// `Empty`) counts as "non-empty" here and inflates the bounding box,
    /// even though it also crosses into Python as `None` (see
    /// `variant_to_py`). This exactly matches `cells()`/`get_sheet()`'s
    /// existing behavior; it is not a new inconsistency introduced here, but
    /// it is a real, disclosed surprise -- see the gap-audit doc.
    pub fn sheet_used_range(&self, key: &str) -> Option<((u32, u32), (u32, u32))> {
        self.get_sheet_cells(key)?.value_bounds()
    }

    /// The last row of `sheet_used_range`, without scanning the whole sheet.
    pub fn sheet_max_row(&self, key: &str) -> Option<u32> {
        self.get_sheet_cells(key)?
            .last_row_where(|content| !matches!(content.value, Variant::Empty))
    }

    /// The 1-based row `append_row` should write to: one past the sheet's
    /// current max used row, or row 1 if the sheet is empty/all-empty. Uses
    /// `sheet_used_range`'s real max, not a populated-row count -- correct on
    /// a sparse sheet (data only at row 50 appends at row 51).
    pub fn next_append_row(&mut self, key: &str) -> u32 {
        if let Some(&row) = self.0.xl.next_append_rows.get(key) {
            return row;
        }
        let row = self.sheet_max_row(key).map_or(1, |max_r| max_r + 1);
        self.0.xl.next_append_rows.insert(key.to_string(), row);
        row
    }

    /// Reads a rectangular region (1-based inclusive `r1..=r2`, `c1..=c2`) of
    /// `key` as a row-major grid, `Variant::Empty` for any cell with no
    /// `CellContent` entry. No validation of `key`'s existence (callers
    /// resolve via `resolve_sheet_key` first) or of the rect's shape (callers
    /// guarantee `r1<=r2`, `c1<=c2`, both >=1) -- a pure mechanical read,
    /// matching the established inline-nested-loop style used throughout this
    /// file and `src/formula/eval.rs` rather than a new range-iteration
    /// abstraction.
    pub fn read_rect(&self, key: &str, r1: u32, c1: u32, r2: u32, c2: u32) -> Vec<Vec<Variant>> {
        let height = r2.saturating_sub(r1).saturating_add(1);
        let width = c2.saturating_sub(c1).saturating_add(1);
        let sheet_key = key.to_lowercase();
        if height.saturating_mul(width) >= CELL_TILE_SIZE * CELL_TILE_SIZE {
            let first_tile_row = (r1 - 1) / CELL_TILE_SIZE;
            let last_tile_row = (r2 - 1) / CELL_TILE_SIZE;
            let first_tile_col = (c1 - 1) / CELL_TILE_SIZE;
            let last_tile_col = (c2 - 1) / CELL_TILE_SIZE;
            let tile_count = (last_tile_row - first_tile_row + 1)
                .saturating_mul(last_tile_col - first_tile_col + 1);
            if tile_count > MAX_CELL_TILES_PER_SHEET as u32 {
                // A one-off very large read would churn the bounded cache and
                // evict useful hot tiles; use the canonical sparse lookup path.
                return self.read_rect_uncached(key, r1, c1, r2, c2);
            }
            let mut missing = Vec::new();
            {
                let cache = self
                    .0
                    .xl
                    .cell_tile_cache
                    .lock()
                    .expect("cell tile cache mutex poisoned");
                let sheet_cache = cache.get(&sheet_key);
                for tile_row in first_tile_row..=last_tile_row {
                    for tile_col in first_tile_col..=last_tile_col {
                        if sheet_cache
                            .is_none_or(|tiles| !tiles.contains_key(&(tile_row, tile_col)))
                        {
                            missing.push((tile_row, tile_col));
                        }
                    }
                }
            }
            if !missing.is_empty() {
                let empty = CellMap::new();
                let cells = self.get_sheet_cells(&sheet_key).unwrap_or(&empty);
                let mut cache = self
                    .0
                    .xl
                    .cell_tile_cache
                    .lock()
                    .expect("cell tile cache mutex poisoned");
                let sheet_cache = cache.entry(sheet_key.clone()).or_default();
                for (tile_row, tile_col) in missing {
                    let mut populated = Vec::new();
                    let row_start = tile_row * CELL_TILE_SIZE + 1;
                    let col_start = tile_col * CELL_TILE_SIZE + 1;
                    for row in 0..CELL_TILE_SIZE {
                        for col in 0..CELL_TILE_SIZE {
                            if let Some(content) = cells.get(&(row_start + row, col_start + col)) {
                                populated.push((
                                    (row * CELL_TILE_SIZE + col) as usize,
                                    content.value.clone(),
                                ));
                            }
                        }
                    }
                    let tile = if populated.is_empty() {
                        None
                    } else if populated.len() > DENSE_TILE_CELL_THRESHOLD {
                        let mut values =
                            vec![Variant::Empty; (CELL_TILE_SIZE * CELL_TILE_SIZE) as usize];
                        for (position, value) in populated {
                            values[position] = value;
                        }
                        Some(CellTileValues::Dense(values))
                    } else {
                        Some(CellTileValues::Sparse(populated.into_iter().collect()))
                    };
                    let stamp = self
                        .0
                        .xl
                        .cell_tile_cache_clock
                        .fetch_add(1, Ordering::Relaxed);
                    sheet_cache.insert((tile_row, tile_col), (tile, stamp));
                    if sheet_cache.len() > MAX_CELL_TILES_PER_SHEET
                        && let Some(oldest) = sheet_cache
                            .iter()
                            .min_by_key(|(_, (_, used))| *used)
                            .map(|(position, _)| *position)
                    {
                        sheet_cache.remove(&oldest);
                    }
                }
            }
            let mut cache = self
                .0
                .xl
                .cell_tile_cache
                .lock()
                .expect("cell tile cache mutex poisoned");
            let stamp = self
                .0
                .xl
                .cell_tile_cache_clock
                .fetch_add(1, Ordering::Relaxed);
            if let Some(sheet_cache) = cache.get_mut(&sheet_key) {
                for tile_row in first_tile_row..=last_tile_row {
                    for tile_col in first_tile_col..=last_tile_col {
                        if let Some((_, used)) = sheet_cache.get_mut(&(tile_row, tile_col)) {
                            *used = stamp;
                        }
                    }
                }
            }
            let sheet_cache = cache
                .get(&sheet_key)
                .expect("large read populated its cell tiles");
            return (r1..=r2)
                .map(|row| {
                    (c1..=c2)
                        .map(|col| {
                            let tile = sheet_cache
                                .get(&((row - 1) / CELL_TILE_SIZE, (col - 1) / CELL_TILE_SIZE));
                            let position = ((row - 1) % CELL_TILE_SIZE * CELL_TILE_SIZE
                                + (col - 1) % CELL_TILE_SIZE)
                                as usize;
                            match tile.and_then(|(values, _)| values.as_ref()) {
                                Some(CellTileValues::Dense(values)) => values[position].clone(),
                                Some(CellTileValues::Sparse(values)) => {
                                    values.get(&position).cloned().unwrap_or(Variant::Empty)
                                }
                                None => Variant::Empty,
                            }
                        })
                        .collect()
                })
                .collect();
        }
        self.read_rect_uncached(key, r1, c1, r2, c2)
    }

    /// Reads only the stored formula text for a rectangular region. Empty or
    /// value-only cells return `None`; calculated values are deliberately not
    /// duplicated here. This keeps formula-preservation checks independent of
    /// the value read path and avoids exposing internal `CellContent` maps.
    pub fn read_formula_rect(
        &self,
        key: &str,
        r1: u32,
        c1: u32,
        r2: u32,
        c2: u32,
    ) -> Vec<Vec<Option<String>>> {
        let empty = CellMap::new();
        let cells = self.get_sheet_cells(&key.to_lowercase()).unwrap_or(&empty);
        (r1..=r2)
            .map(|row| {
                (c1..=c2)
                    .map(|col| {
                        cells
                            .get(&(row, col))
                            .and_then(|content| content.formula.clone())
                    })
                    .collect()
            })
            .collect()
    }

    pub(super) fn read_rect_uncached(
        &self,
        key: &str,
        r1: u32,
        c1: u32,
        r2: u32,
        c2: u32,
    ) -> Vec<Vec<Variant>> {
        let empty = CellMap::new();
        let cells = self.get_sheet_cells(key).unwrap_or(&empty);
        (r1..=r2)
            .map(|r| {
                (c1..=c2)
                    .map(|c| {
                        cells
                            .get(&(r, c))
                            .map(|ct| ct.value.clone())
                            .unwrap_or(Variant::Empty)
                    })
                    .collect()
            })
            .collect()
    }

    /// Writes `values` (already validated by the caller: rectangular, exact
    /// target shape, every element already a `Variant`) at `top_left` in
    /// `key`. No shape check here -- the PyO3 glue (`set_range`/`append_row`
    /// in `src/lib.rs`) validates the *entire* input against the target shape
    /// and converts every value before calling this, so by the time this runs
    /// there is nothing left that can fail partway through.
    ///
    /// Deliberately does NOT call `check_sheet_not_protected` and does NOT
    /// consult `merged_ranges` -- matches `PyVm::set_cell`'s existing,
    /// equally unchecked behavior. Sheet protection is a VBA-statement
    /// concept today (14 call sites, all inside this file's statement
    /// handlers; `protected_sheets` isn't even reachable from `src/lib.rs`).
    /// Merge-conflict checking (`check_merge_conflicts`) exists only on the
    /// VBA Copy/Paste path, matching real Excel's own distinction between
    /// Paste's stricter semantics and plain `.Value=` assignment, which
    /// really does store a value on a non-anchor merged cell (just never
    /// displays it). Adding either restriction here would be a new
    /// Python-only behavior with no VBA-side precedent -- see
    /// docs/openpyxl-gap-audit.md.
    ///
    /// Never touches `self.0.active_sheet`.
    pub fn write_rect(&mut self, key: &str, top_left: (u32, u32), values: &[Vec<Variant>]) {
        /// Above this many cells, a write is not tracked cell by cell for the
        /// workbook-wide incremental recalculation.
        const BULK_WRITE_DIRTY_CELLS: usize = 1 << 16;
        let (r1, c1) = top_left;
        let sheet_key = key.to_lowercase();
        let width = values.iter().map(Vec::len).max().unwrap_or(0) as u32;
        if values.is_empty() || width == 0 {
            self.record_edit_history();
        } else {
            self.record_cell_edit_history(
                &sheet_key,
                Rect {
                    start_row: r1,
                    start_col: c1,
                    end_row: r1.saturating_add(values.len() as u32 - 1),
                    end_col: c1.saturating_add(width - 1),
                },
            );
        }
        if width > 0 {
            self.drop_rich_text_in(
                &sheet_key,
                (r1, c1),
                (
                    r1.saturating_add(values.len() as u32 - 1),
                    c1.saturating_add(width - 1),
                ),
            );
        }
        let mut changed = values
            .iter()
            .enumerate()
            .flat_map(|(row_offset, row)| {
                row.iter()
                    .enumerate()
                    .map(move |(col_offset, _)| (r1 + row_offset as u32, c1 + col_offset as u32))
            })
            .collect::<Vec<_>>();
        self.clear_spills_overlapping_changes(&sheet_key, &mut changed);
        let formula_structure_changed =
            self.0.xl.sheets.get(&sheet_key).is_some_and(|cells| {
                changed.iter().any(|position| {
                    cells
                        .get(position)
                        .is_some_and(|content| content.formula.is_some())
                })
            }) || self.0.xl.formula_plan.get(&sheet_key).is_some_and(|plan| {
                changed
                    .iter()
                    .any(|cell| plan.cells.iter().any(|(row, col, _)| (*row, *col) == *cell))
            });
        self.0.xl.next_append_rows.remove(&sheet_key);
        {
            let Some(cells) = self.0.xl.sheets.get_mut(&sheet_key) else {
                return;
            };
            let incoming = values.iter().map(Vec::len).sum::<usize>();
            cells.reserve(incoming);
            for (i, row) in values.iter().enumerate() {
                for (j, v) in row.iter().enumerate() {
                    cells.insert(
                        (r1 + i as u32, c1 + j as u32),
                        CellContent {
                            formula: None,
                            value: v.clone(),
                        },
                    );
                }
            }
        }
        if changed.len() > BULK_WRITE_DIRTY_CELLS {
            // Remembering a million written cells one by one costs more than
            // the full workbook recalculation it would save: the next
            // recalculation rebuilds instead.
            self.0.xl.workbook_formula_dirty.clear();
            self.0.xl.workbook_formula_tracking_valid = false;
        } else {
            self.0
                .xl
                .workbook_formula_dirty
                .entry(sheet_key.clone())
                .or_default()
                .extend(changed.iter().copied());
            self.0.xl.workbook_formula_tracking_valid = true;
        }
        self.0.xl.workbook_formula_structure_dirty |= formula_structure_changed;
        self.update_cached_tiles_for_rect(&sheet_key, (r1, c1), values);
        if formula_structure_changed {
            self.0.xl.formula_plan.remove(&sheet_key);
            self.0.xl.recalc_pending.insert(sheet_key.to_string());
            self.0.xl.formula_dirty_cells.remove(&sheet_key);
        } else {
            self.mark_formula_dependents(&sheet_key, &changed);
        }
    }

    pub(super) fn clear_spills_overlapping_changes(
        &mut self,
        sheet_key: &str,
        changed: &mut Vec<(u32, u32)>,
    ) {
        let anchors = self
            .0
            .xl
            .spill_rects
            .get(sheet_key)
            .map(|rects| {
                rects
                    .iter()
                    .filter(|(_, rect)| changed.iter().any(|position| rect.contains(*position)))
                    .map(|(anchor, _)| *anchor)
                    .collect::<Vec<_>>()
            })
            .unwrap_or_default();
        for anchor in anchors {
            self.clear_spill_for_anchor(sheet_key, anchor, changed);
        }
    }

    pub(super) fn clear_spill_for_anchor(
        &mut self,
        sheet_key: &str,
        anchor: (u32, u32),
        changed: &mut Vec<(u32, u32)>,
    ) {
        let Some(rect) = self
            .0
            .xl
            .spill_rects
            .get_mut(sheet_key)
            .and_then(|rects| rects.remove(&anchor))
        else {
            return;
        };
        if let Some(cells) = self.0.xl.sheets.get_mut(sheet_key) {
            for row_offset in 0..rect.shape.rows {
                for col_offset in 0..rect.shape.cols {
                    let Some(position) = rect.cell_at(row_offset, col_offset) else {
                        continue;
                    };
                    if position != anchor && cells.remove(&position).is_some() {
                        changed.push(position);
                    }
                }
            }
        }
        self.0
            .xl
            .cell_tile_cache
            .lock()
            .expect("cell tile cache mutex poisoned")
            .remove(sheet_key);
    }

    pub(super) fn mark_formula_dependents(&mut self, sheet_key: &str, changed: &[(u32, u32)]) {
        let Some(plan) = self.0.xl.formula_plan.get(sheet_key) else {
            return;
        };
        let mut dirty = self
            .0
            .xl
            .formula_dirty_cells
            .remove(sheet_key)
            .unwrap_or_default();
        enum DirtyWork {
            Input((u32, u32)),
            Formula(usize),
        }
        let mut queue = changed
            .iter()
            .copied()
            .map(DirtyWork::Input)
            .collect::<Vec<_>>();
        let mut seen_inputs = HashSet::with_capacity(changed.len());
        let mut seen_formula = vec![false; plan.cells.len()];
        while let Some(work) = queue.pop() {
            let cell = match work {
                DirtyWork::Input(cell) => {
                    if !seen_inputs.insert(cell) {
                        continue;
                    }
                    cell
                }
                DirtyWork::Formula(index) => {
                    if seen_formula[index] {
                        continue;
                    }
                    seen_formula[index] = true;
                    (plan.cells[index].0, plan.cells[index].1)
                }
            };
            if let Some(indices) = plan.reverse.get(&cell) {
                for &index in indices {
                    let position = (plan.cells[index].0, plan.cells[index].1);
                    if dirty.insert(position) {
                        queue.push(DirtyWork::Formula(index));
                    }
                }
            }
            // Keep ranges compact instead of expanding every covered cell into
            // the reverse index. A changed cell only dirties ranges containing
            // that coordinate.
            for &((r1, c1, r2, c2), index) in &plan.range_dependents {
                if r1 <= cell.0 && cell.0 <= r2 && c1 <= cell.1 && cell.1 <= c2 {
                    let position = (plan.cells[index].0, plan.cells[index].1);
                    if dirty.insert(position) {
                        queue.push(DirtyWork::Formula(index));
                    }
                }
            }
        }
        self.0
            .xl
            .formula_dirty_cells
            .insert(sheet_key.to_string(), dirty);
    }

    pub(super) fn update_cached_tiles_for_rect(
        &self,
        sheet_key: &str,
        (r1, c1): (u32, u32),
        values: &[Vec<Variant>],
    ) {
        let written_cells = values.iter().map(Vec::len).sum::<usize>();
        if written_cells > INCREMENTAL_TILE_UPDATE_MAX_CELLS {
            self.invalidate_cached_tiles_for_rect(sheet_key, (r1, c1), values);
            return;
        }
        let mut cache = self
            .0
            .xl
            .cell_tile_cache
            .lock()
            .expect("cell tile cache mutex poisoned");
        let Some(sheet_cache) = cache.get_mut(sheet_key) else {
            return;
        };
        for (row_offset, row) in values.iter().enumerate() {
            for (col_offset, value) in row.iter().enumerate() {
                let row = r1 + row_offset as u32;
                let col = c1 + col_offset as u32;
                let tile_key = ((row - 1) / CELL_TILE_SIZE, (col - 1) / CELL_TILE_SIZE);
                let Some((tile, used)) = sheet_cache.get_mut(&tile_key) else {
                    continue;
                };
                let position = (((row - 1) % CELL_TILE_SIZE) * CELL_TILE_SIZE
                    + (col - 1) % CELL_TILE_SIZE) as usize;
                if matches!(value, Variant::Empty) {
                    match tile {
                        Some(CellTileValues::Dense(values)) => values[position] = Variant::Empty,
                        Some(CellTileValues::Sparse(values)) => {
                            values.remove(&position);
                            if values.is_empty() {
                                *tile = None;
                            }
                        }
                        None => {}
                    }
                } else {
                    match tile {
                        Some(CellTileValues::Dense(values)) => values[position] = value.clone(),
                        Some(CellTileValues::Sparse(values)) => {
                            values.insert(position, value.clone());
                            if values.len() > DENSE_TILE_CELL_THRESHOLD {
                                let mut dense = vec![
                                    Variant::Empty;
                                    (CELL_TILE_SIZE * CELL_TILE_SIZE) as usize
                                ];
                                for (position, value) in values.drain() {
                                    dense[position] = value;
                                }
                                *tile = Some(CellTileValues::Dense(dense));
                            }
                        }
                        None => {
                            let mut sparse = HashMap::new();
                            sparse.insert(position, value.clone());
                            *tile = Some(CellTileValues::Sparse(sparse));
                        }
                    }
                }
                *used = self
                    .0
                    .xl
                    .cell_tile_cache_clock
                    .fetch_add(1, Ordering::Relaxed);
            }
        }
    }

    pub(super) fn invalidate_cached_tiles_for_rect(
        &self,
        sheet_key: &str,
        (r1, c1): (u32, u32),
        values: &[Vec<Variant>],
    ) {
        let Some(last_row) = values.len().checked_sub(1).map(|offset| r1 + offset as u32) else {
            return;
        };
        let last_col = values
            .iter()
            .map(Vec::len)
            .max()
            .and_then(|width| width.checked_sub(1))
            .map(|offset| c1 + offset as u32);
        let Some(last_col) = last_col else {
            return;
        };
        let first_tile_row = (r1 - 1) / CELL_TILE_SIZE;
        let last_tile_row = (last_row - 1) / CELL_TILE_SIZE;
        let first_tile_col = (c1 - 1) / CELL_TILE_SIZE;
        let last_tile_col = (last_col - 1) / CELL_TILE_SIZE;
        let mut cache = self
            .0
            .xl
            .cell_tile_cache
            .lock()
            .expect("cell tile cache mutex poisoned");
        let Some(sheet_cache) = cache.get_mut(sheet_key) else {
            return;
        };
        for tile_row in first_tile_row..=last_tile_row {
            for tile_col in first_tile_col..=last_tile_col {
                let tile_key = (tile_row, tile_col);
                sheet_cache.remove(&tile_key);
            }
        }
    }

    /// Append one already-converted row while preserving `sheet_used_range`'s
    /// Empty-exclusion semantics. The first call after an arbitrary mutation
    /// scans the sheet; subsequent calls reuse and advance the cached row.
    pub fn append_row_values(&mut self, key: &str, values: Vec<Variant>) -> u32 {
        let target_row = self.next_append_row(key);
        let advances_used_range = values.iter().any(|value| !matches!(value, Variant::Empty));
        self.write_rect(key, (target_row, 1), &[values]);
        self.0.xl.next_append_rows.insert(
            key.to_string(),
            if advances_used_range {
                target_row + 1
            } else {
                target_row
            },
        );
        target_row
    }

    /// Core of the Python `iter_rows` API: `max_row`/`max_col` of `None` mean
    /// "default to the sheet's used range." If the sheet has NO non-empty
    /// cells at all and the caller didn't pin `max_row` down explicitly,
    /// there is no used range to iterate -- returns zero rows, not one row of
    /// `Empty`s. Only `max_row`'s explicitness matters for this
    /// short-circuit, not `max_col`'s. An explicit `max_row` is always
    /// honored even on an empty sheet (an explicit ask for N rows of Emptys
    /// is not the ambiguous case this guards against).
    pub fn iter_rows_values(
        &self,
        key: &str,
        min_row: u32,
        max_row: Option<u32>,
        min_col: u32,
        max_col: Option<u32>,
    ) -> Vec<Vec<Variant>> {
        let bounds = self.sheet_used_range(key);
        let resolved_max_row = match max_row {
            Some(r) => r,
            None => match bounds {
                Some((_, (r2, _))) => r2,
                None => return Vec::new(),
            },
        };
        let resolved_max_col = max_col.unwrap_or_else(|| bounds.map_or(min_col, |(_, (_, c2))| c2));
        if resolved_max_row < min_row || resolved_max_col < min_col {
            return Vec::new();
        }
        self.read_rect(key, min_row, min_col, resolved_max_row, resolved_max_col)
    }

    /// Core of the Python `iter_cols` API: the column-major transpose of
    /// `iter_rows_values`. Same short-circuit shape, but keyed off
    /// `max_col`'s explicitness instead of `max_row`'s -- an empty sheet with
    /// no explicit `max_col` returns zero columns, while an explicit
    /// `max_col` always forces N columns even on an empty sheet.
    pub fn iter_cols_values(
        &self,
        key: &str,
        min_row: u32,
        max_row: Option<u32>,
        min_col: u32,
        max_col: Option<u32>,
    ) -> Vec<Vec<Variant>> {
        let bounds = self.sheet_used_range(key);
        let resolved_max_col = match max_col {
            Some(c) => c,
            None => match bounds {
                Some((_, (_, c2))) => c2,
                None => return Vec::new(),
            },
        };
        let resolved_max_row = max_row.unwrap_or_else(|| bounds.map_or(min_row, |(_, (r2, _))| r2));
        if resolved_max_row < min_row || resolved_max_col < min_col {
            return Vec::new();
        }
        let grid = self.read_rect(key, min_row, min_col, resolved_max_row, resolved_max_col);
        let num_cols = (resolved_max_col - min_col + 1) as usize;
        (0..num_cols)
            .map(|ci| grid.iter().map(|row| row[ci].clone()).collect())
            .collect()
    }
}
