//! Loading workbooks into the VM.

use super::*;

impl Vm {
    /// Computes the `RANGE_CONTAINS_HIDDEN_CELLS` observation (Milestone
    /// B7b) for the range last `.Copy`'d, intersected with the copied
    /// sheet's hidden row/column metadata. Read-only and idempotent — not
    /// a "drain" like `take_resolution_failure` — callable any time after
    /// a run regardless of success/failure. `None` when: nothing has been
    /// copied (or `Application.CutCopyMode = False` cleared it since — the
    /// same "last surviving Copy" limitation `PASTE_WITHOUT_COPY` already
    /// has on the failure side); the copy spanned more than one area
    /// (multi-area sources are deferred, see the B7b plan's design
    /// decisions); the copied sheet has no registered hidden rows/columns;
    /// or none of those hidden rows/columns actually overlap the copied
    /// range.
    pub fn hidden_cells_observation(&self) -> Option<HiddenCellsObservation> {
        let clip = self.0.xl.clipboard.as_ref()?;
        if clip.areas.len() != 1 {
            return None;
        }
        let rect = clip.areas[0];
        let visibility = self.0.xl.sheet_visibility.get(&clip.src_sheet)?;

        let hidden_rows: Vec<Interval> = visibility
            .hidden_rows
            .iter()
            .filter_map(|iv| iv.clip(rect.start_row, rect.end_row))
            .collect();
        let hidden_columns: Vec<Interval> = visibility
            .hidden_columns
            .iter()
            .filter_map(|iv| iv.clip(rect.start_col, rect.end_col))
            .collect();
        if hidden_rows.is_empty() && hidden_columns.is_empty() {
            return None;
        }

        // Assumes hidden row/column intervals for a sheet don't overlap
        // each other (true for any real XLSX: rows are scanned in
        // increasing order, columns come from non-overlapping <col>
        // spans) — `saturating_sub` is just arithmetic hygiene against a
        // malformed input, not validation of a case this milestone models.
        let hidden_row_count: u64 = hidden_rows
            .iter()
            .map(|iv| (iv.end - iv.start + 1) as u64)
            .sum();
        let hidden_col_count: u64 = hidden_columns
            .iter()
            .map(|iv| (iv.end - iv.start + 1) as u64)
            .sum();
        let rows = rect.rows() as u64;
        let cols = rect.cols() as u64;
        let total_cells = rows * cols;
        let visible_cells =
            rows.saturating_sub(hidden_row_count) * cols.saturating_sub(hidden_col_count);

        Some(HiddenCellsObservation {
            sheet: clip.src_sheet.clone(),
            address: clip.source_addr.clone(),
            rows: rect.rows(),
            columns: rect.cols(),
            hidden_rows,
            hidden_columns,
            total_cells,
            visible_cells,
        })
    }

    /// Loads a `.xlsx`/`.xlsm`/`.ods` file's sheets and cells into this `Vm`
    /// and sets the active sheet to the first one loaded. Returns the
    /// loaded sheet names (lowercase, in file order) on success. Extracted
    /// from `main.rs`'s run-mode `--file` handling (Milestone B5a) so the
    /// new `test-workbook` subcommand can reuse it instead of duplicating
    /// the loop.
    ///
    /// Two failure messages are preserved exactly so CLI callers can keep
    /// classifying them the way `--file` already does (`E3001`/`io_error`
    /// vs `E3002`/`sheet_setup_error`): a literal `"workbook has no sheets"`
    /// for an empty workbook, the reader's deterministic unsupported-extension
    /// error unchanged, or `"cannot read '<path>': <reader error>"` for any
    /// other read failure.
    pub fn load_workbook_file(&mut self, path: &str) -> Result<Vec<String>, String> {
        self.load_workbook_file_with_options(path, &reader::ReadOptions::default())
    }

    /// Load a workbook using explicit reader resource and cancellation controls.
    pub fn load_workbook_file_with_options(
        &mut self,
        path: &str,
        options: &reader::ReadOptions,
    ) -> Result<Vec<String>, String> {
        self.0.xl.loaded_workbook_name = std::path::Path::new(path)
            .file_name()
            .map(|n| n.to_string_lossy().to_string());
        self.0.xl.loaded_workbook_path = Some(path.to_string());
        self.0.xl.loaded_sheet_shells.clear();
        self.0.xl.sheet_code_names_loaded = false;
        self.0.xl.external_links_policy = options.external_links;
        let workbook = reader::read_workbook_for_vm(path, options).map_err(|error| {
            if error.starts_with("unsupported input extension") {
                error
            } else {
                format!("cannot read '{}': {}", path, error)
            }
        })?;
        let (sheets, date1904, defined_names) =
            (workbook.sheets, workbook.date1904, workbook.defined_names);
        self.0.xl.loaded_sheet_shells = workbook.sheet_shells;
        self.set_loaded_outlines(workbook.sheet_outlines);
        if sheets.is_empty() {
            return Err("workbook has no sheets".to_string());
        }
        self.0.xl.workbook_date1904 = date1904;
        let names = self.populate_from_loaded(sheets);
        self.set_loaded_rich_strings(workbook.sheet_rich_strings);
        self.set_loaded_opaque_errors(workbook.opaque_errors);
        self.set_loaded_array_formulas(workbook.array_formulas);
        if reader::lacks_ooxml_parts(path) {
            self.queue_loaded_number_formats_for_save();
        }
        if reader::lacks_ooxml_parts(path) {
            self.0.xl.binary_source_defined_names = defined_names.clone();
            self.0.xl.binary_source_sheet_order = self.0.xl.sheet_order.clone();
        }
        self.load_simple_defined_names_from_decls(&defined_names)?;
        if reader::lacks_cached_values(path) {
            // A formula this engine cannot evaluate just stays without a value.
            let _ = self.recalculate_all();
        }
        Ok(names)
    }

    pub(crate) fn set_loaded_array_formulas(
        &mut self,
        sheets: Vec<(String, std::collections::HashSet<(u32, u32)>)>,
    ) {
        for (key, positions) in sheets {
            if let Some(cells) = self.0.xl.sheets.get_mut(&key) {
                cells.implicit_intersection = true;
                cells.array_formulas = positions;
            }
        }
    }

    pub(crate) fn set_loaded_opaque_errors(&mut self, sheets: reader::SheetErrorCells) {
        for (key, positions) in sheets {
            if let Some(cells) = self.0.xl.sheets.get_mut(&key) {
                cells.opaque_errors = positions;
            }
        }
    }

    #[cfg(feature = "python")]
    pub(crate) fn opaque_error_cells(&self, sheet: &str) -> Vec<(u32, u32)> {
        self.0.xl.sheets.get(sheet).map_or_else(Vec::new, |cells| {
            cells.opaque_errors.iter().copied().collect()
        })
    }

    /// Saves the text at `position` as an error value (`t="e"`), the way
    /// openpyxl stores a string that names one.
    #[cfg(feature = "python")]
    pub(crate) fn mark_error_cell(&mut self, sheet: &str, position: (u32, u32)) {
        if let Some(cells) = self.0.xl.sheets.get_mut(sheet) {
            cells.opaque_errors.insert(position);
        }
    }

    /// Whether the loaded workbook declares Excel's 1904 date system.
    /// `false` is the default for new VMs and 1900-system workbooks.
    pub fn workbook_date1904(&self) -> bool {
        self.0.xl.workbook_date1904
    }

    #[cfg_attr(not(feature = "python"), allow(dead_code))]
    pub(crate) fn set_workbook_date1904(&mut self, value: bool) {
        self.0.xl.workbook_date1904 = value;
    }

    /// Import the deliberately small, address-only subset of OOXML defined
    /// names that the workbook formula engine can evaluate today. Qualified,
    /// dynamic, table, and external references remain available through
    /// `defined_names()` but are not silently converted into a wrong address.
    #[allow(dead_code)]
    pub(crate) fn load_simple_defined_names(&mut self, path: &str) -> Result<(), String> {
        self.0.xl.loaded_named_ranges.clear();
        self.0.xl.scoped_named_ranges.clear();
        if reader::lacks_ooxml_parts(path) {
            let declarations = reader::binary_defined_names(path)?;
            self.0.xl.binary_source_defined_names = declarations.clone();
            self.0.xl.binary_source_sheet_order = self.0.xl.sheet_order.clone();
            return self.load_simple_defined_names_from_decls(&declarations);
        }
        let Some(bytes) = reader::read_raw_zip_entry_if_present(path, "xl/workbook.xml")
            .map_err(|e| format!("cannot read '{}': {}", path, e))?
        else {
            return Ok(());
        };
        let Ok(xml) = reader::decode_xml_part(bytes) else {
            return Ok(());
        };
        let mut declarations = reader::xlsx_defined_name_decls(&xml)?;
        if declarations.iter().any(|d| d.local_sheet_id.is_some())
            && let Ok(Some(rels)) =
                reader::read_raw_zip_entry_if_present(path, "xl/_rels/workbook.xml.rels")
            && let Ok(rels) = String::from_utf8(rels)
        {
            declarations = reader::remap_local_sheet_ids(declarations, &xml, &rels);
        }
        self.load_simple_defined_names_from_decls(&declarations)
    }

    pub(super) fn load_simple_defined_names_from_decls(
        &mut self,
        declarations: &[reader::XlsxDefinedName],
    ) -> Result<(), String> {
        self.0.xl.loaded_named_ranges.clear();
        self.0.xl.scoped_named_ranges.clear();
        self.0.xl.loaded_local_names = declarations
            .iter()
            .filter(|decl| !decl.name.starts_with("_xlnm."))
            .filter_map(|decl| {
                let sheet = self.0.xl.sheet_order.get(decl.local_sheet_id?)?;
                Some((sheet.clone(), decl.name.clone(), decl.raw_text.clone()))
            })
            .collect();
        for decl in declarations {
            let address = decl.raw_text.trim().trim_start_matches('=').trim();
            let valid_address =
                if address.contains('!') || crate::types::parse_range_addr(address).is_none() {
                    formula::parse(address)
                        // Several areas (`Data!A1:A3,Data!C1:C3`) parse as a union.
                        .or_else(|_| formula::parse(&format!("({address})")))
                        // A text constant (`="hello"`) is a name too; other text is not.
                        .is_ok_and(|expr| {
                            !matches!(expr, crate::formula::ast::FormulaExpr::Str(_))
                                || address.starts_with('"')
                        })
                } else {
                    true
                };
            if address.is_empty()
                || address.contains('(')
                || address.contains(')')
                || address.contains('#')
                || !valid_address
            {
                continue;
            }
            let name = decl.name.to_ascii_lowercase();
            if name.is_empty() {
                continue;
            }
            if let Some(local_sheet_id) = decl.local_sheet_id {
                let Some(sheet) = self.0.xl.sheet_order.get(local_sheet_id) else {
                    continue;
                };
                self.0
                    .xl
                    .scoped_named_ranges
                    .entry(sheet.clone())
                    .or_default()
                    .insert(name, address.to_string());
            } else {
                self.0
                    .xl
                    .loaded_named_ranges
                    .insert(name, address.to_string());
            }
        }
        Ok(())
    }

    /// Every `<definedName name="...">TEXT</definedName>` in the loaded
    /// workbook's `xl/workbook.xml`, as `{name: raw_text}` (e.g.
    /// `{"MyRange": "Sheet1!$A$1:$A$3"}`). `raw_text` is the exact
    /// formula-text content, NOT resolved into a sheet+address -- elixcee's
    /// formula engine has no cross-sheet reference syntax (`=Sheet2!A1`) to
    /// resolve it against today, and real XLSX also allows a sheet-scoped
    /// (`localSheetId="N"`) name to shadow a workbook-scoped one of the same
    /// name, which a flat map can't represent either.
    ///
    /// Re-reads `loaded_workbook_path`'s ZIP on every call (the same way
    /// `save_xlsx_impl`'s own passthrough re-reads it at save time) rather
    /// than caching at load time -- this is a pure reporting view of what
    /// the ORIGINALLY-LOADED file on disk currently says, independent of
    /// `named_ranges` (a completely separate table, populated only by VBA's
    /// `Range(addr).Name = "x"` statement, never from a loaded file).
    ///
    /// `loaded_workbook_path` is set once, at load time, and never updated
    /// by a save -- so after `save_workbook(new_path)`, this still reads
    /// the original source file, not `new_path`, and will not reflect
    /// edits made since loading (including a `move_sheet` or row insert that
    /// changed a later save's `<definedNames>`, or a `rename_sheet` that caused a later
    /// save to rewrite some names' sheet-qualifiers and drop others -- this
    /// method has no way to know any of that happened and keeps reporting
    /// the original, pre-edit names from the source).
    ///
    /// Sheet-scoped and workbook-scoped names are not distinguished --
    /// both flatten into the same map under their own `name` attribute,
    /// with whichever the reader encounters LAST in document order winning
    /// on a collision. Disclosed, not resolved (see
    /// docs/openpyxl-gap-audit.md).
    ///
    /// Returns an empty map if no workbook is loaded (`Vm::new()`'s own
    /// provisional state) -- NOT an error, which is reserved for a
    /// workbook that WAS loaded but whose source file is no longer
    /// readable.
    pub fn defined_names(&self) -> Result<HashMap<String, String>, String> {
        let mut names = self.loaded_defined_names()?;
        for removed in &self.0.xl.removed_names {
            names.retain(|name, _| !name.eq_ignore_ascii_case(&removed.name));
        }
        for added in &self.0.xl.added_names {
            names.retain(|name, _| !name.eq_ignore_ascii_case(&added.name));
            names.insert(added.name.clone(), added.refers_to.clone());
        }
        Ok(names)
    }

    /// The names local to the sheet with key `sheet`, as `{name: formula}`.
    #[cfg(feature = "python")]
    pub(crate) fn local_defined_names(&self, sheet: &str) -> HashMap<String, String> {
        let mut names: HashMap<String, String> = self
            .0
            .xl
            .loaded_local_names
            .iter()
            .filter(|(key, ..)| key == sheet)
            .map(|(_, name, text)| (name.clone(), text.clone()))
            .collect();
        let here = |n: &&page_setup::AddedName| n.local_sheet.as_deref() == Some(sheet);
        for removed in self.0.xl.removed_names.iter().filter(here) {
            names.retain(|name, _| !name.eq_ignore_ascii_case(&removed.name));
        }
        for added in self.0.xl.added_names.iter().filter(here) {
            names.retain(|name, _| !name.eq_ignore_ascii_case(&added.name));
            names.insert(added.name.clone(), added.refers_to.clone());
        }
        names
    }

    pub(super) fn loaded_defined_names(&self) -> Result<HashMap<String, String>, String> {
        let Some(path) = self.0.xl.loaded_workbook_path.as_deref() else {
            return Ok(HashMap::new());
        };
        let Some(bytes) = reader::read_raw_zip_entry_if_present(path, "xl/workbook.xml")
            .map_err(|e| format!("cannot read '{}': {}", path, e))?
        else {
            return Ok(HashMap::new());
        };
        let Ok(xml) = reader::decode_xml_part(bytes) else {
            return Ok(HashMap::new());
        };
        Ok(reader::xlsx_defined_names(&xml)?.into_iter().collect())
    }

    /// Populates this `Vm` from already-read sheet data and sets the active
    /// sheet to the first one. Split out from `load_workbook_file` so the
    /// mixed-case-sheet-name fix (see below) is unit-testable without going
    /// through a real file, since `save_workbook`-built fixtures always
    /// lowercase sheet names and would never exercise it.
    ///
    /// Clears `self.sheets` first: `Vm::new()` pre-seeds an empty `"sheet1"`
    /// so a macro that writes cells before any workbook is loaded has a
    /// valid `active_sheet` to land in. Without this clear, that default
    /// survives untouched into any loaded workbook whose sheets are never
    /// named `"Sheet1"`, and `sheet_names()`/the writer would carry it
    /// through as a genuine extra empty sheet on save (found via a
    /// synthetic two-sheet fixture named "First"/"Second" — the output
    /// gained a third, unrequested "sheet1"). `populate_from_sheets` is
    /// only ever called once per `Vm` (right after `Vm::new()`, before any
    /// macro runs — see `load_workbook_file` and `lib.rs`'s `load_workbook`
    /// PyO3 binding), so this is a full replace, not a data-losing merge.
    #[cfg(test)]
    pub(crate) fn populate_from_sheets(&mut self, sheets: Vec<WorkbookSheet>) -> Vec<String> {
        self.populate_from_loaded(sheets.into_iter().map(|sheet| (sheet, None)).collect())
    }

    /// `populate_from_sheets` for `reader::read_workbook_for_vm`'s output: a
    /// sheet whose cells came as a list (unique keys) is copied from it.
    pub(crate) fn populate_from_loaded(
        &mut self,
        sheets: Vec<(WorkbookSheet, Option<reader::CellList>)>,
    ) -> Vec<String> {
        self.0.xl.sheets.clear();
        self.0.xl.sheet_order.clear();
        self.0.xl.next_append_rows.clear();
        self.0.xl.formula_ast_cache.clear();
        self.0.xl.loaded_named_ranges.clear();
        self.0.xl.scoped_named_ranges.clear();
        let mut names = Vec::with_capacity(sheets.len());
        for (mut sheet_data, cell_list) in sheets {
            self.ensure_sheet(&sheet_data.name);
            let prev = self.0.active_sheet.clone();
            // Lowercased, matching `active_sheet`'s documented invariant —
            // `ensure_sheet` already lowercases the stored key, so leaving
            // this un-lowercased (as the pre-extraction code did) meant
            // `cells_mut()` couldn't find the sheet for any file with a
            // non-lowercase sheet name (found and fixed during extraction:
            // confirmed via a hand-crafted .xlsx with a sheet named "Input"
            // that panicked with "active sheet must exist" before this fix).
            let key = sheet_data.name.to_lowercase();
            self.0.active_sheet = key.clone();
            let mut formulas = std::mem::take(&mut sheet_data.formulas);
            let source_cells = std::mem::take(&mut sheet_data.cells);
            let target_cells = self
                .0
                .xl
                .sheets
                .get_mut(&key)
                .expect("just-inserted sheet must exist");
            let formulas_present = !formulas.is_empty();
            let mut content = |(row, col): (u32, u32), cell: SheetCell| {
                let value = match cell {
                    SheetCell::Integer(n) => Variant::Integer(n),
                    SheetCell::Float(f) => Variant::Float(f),
                    SheetCell::Str(s) => Variant::Str(s),
                    SheetCell::Bool(b) => Variant::Boolean(b),
                    SheetCell::Error(e) => Variant::Error(e),
                };
                let cell = CellContent {
                    // Numeric/text-only sheets are the dominant bulk-data
                    // path. Avoid a map lookup for every cell when the
                    // parser found no formulas at all.
                    formula: if formulas_present {
                        formulas.remove(&(row, col))
                    } else {
                        None
                    },
                    value,
                };
                ((row, col), cell)
            };
            match cell_list {
                // The scanner's list is in document order, which is row then
                // column order for every sheet Excel writes: appended as is.
                Some(list) => target_cells.extend_sorted(
                    list.into_cells()
                        .map(|(position, cell)| content(position, cell)),
                ),
                None => {
                    let mut cells: Vec<_> = source_cells
                        .into_iter()
                        .map(|(position, cell)| content(position, cell))
                        .collect();
                    cells.sort_unstable_by_key(|&(position, _)| position);
                    target_cells.extend_sorted(cells);
                }
            }
            // A formula cell with no cached value at all -- `<c r="A1"><f>1+1</f></c>`,
            // no `<v>` sibling (a freshly-typed/not-yet-recalculated cell, or one
            // `xlsx_cell_xml` now writes for a formula whose value is `Variant::Empty`,
            // see its own doc comment) -- never gets an entry in `sheet_data.cells`
            // (`xlsx_sheet_cells` only inserts there from `<v>`/inline-string content),
            // so the loop above skips it entirely: `sheet_data.formulas` still has the
            // text, but nothing ever reads `formulas` for a `(row, col)` `cells` doesn't
            // already have. Without this, such a formula silently vanished on load, even
            // though its text was successfully parsed one line up in `xlsx_sheet_cells`.
            for ((row, col), formula) in formulas {
                target_cells.insert(
                    (row, col),
                    CellContent {
                        formula: Some(formula),
                        value: Variant::Empty,
                    },
                );
            }
            self.0.active_sheet = prev;
            if !sheet_data.merged_ranges.is_empty() {
                self.0
                    .xl
                    .merged_ranges
                    .insert(key.clone(), sheet_data.merged_ranges);
            }
            if !sheet_data.raw_style_indices.is_empty() {
                self.0
                    .xl
                    .cell_style_indices
                    .insert(key.clone(), sheet_data.raw_style_indices);
            }
            if !sheet_data.cell_number_formats.is_empty() {
                self.0
                    .xl
                    .cell_number_formats
                    .insert(key.clone(), sheet_data.cell_number_formats);
            }
            if !sheet_data.hidden_rows.is_empty() || !sheet_data.hidden_columns.is_empty() {
                self.0.xl.sheet_visibility.insert(
                    key.clone(),
                    SheetVisibility {
                        hidden_rows: sheet_data
                            .hidden_rows
                            .into_iter()
                            .map(|(start, end)| Interval { start, end })
                            .collect(),
                        hidden_columns: sheet_data
                            .hidden_columns
                            .into_iter()
                            .map(|(start, end)| Interval { start, end })
                            .collect(),
                    },
                );
            }
            let state = SheetState::from_attr(sheet_data.sheet_state.as_deref());
            if state != SheetState::Visible {
                self.0.xl.sheet_states.insert(key.clone(), state);
            }
            if !sheet_data.row_heights.is_empty() {
                self.0
                    .xl
                    .row_heights
                    .insert(key.clone(), sheet_data.row_heights);
            }
            if !sheet_data.column_widths.is_empty() {
                self.0
                    .xl
                    .column_widths
                    .insert(key.clone(), sheet_data.column_widths);
            }
            if !sheet_data.row_styles.is_empty() {
                self.0
                    .xl
                    .row_styles
                    .insert(key.clone(), sheet_data.row_styles);
            }
            if !sheet_data.column_styles.is_empty() {
                self.0
                    .xl
                    .column_styles
                    .insert(key.clone(), sheet_data.column_styles);
            }
            if !sheet_data.tables.is_empty() {
                self.0.xl.tables.insert(key.clone(), sheet_data.tables);
            }
            if !sheet_data.data_validations.is_empty() {
                self.0
                    .xl
                    .data_validations
                    .insert(key.clone(), sheet_data.data_validations);
            }
            if !sheet_data.conditional_format_ranges.is_empty() {
                self.0
                    .xl
                    .conditional_format_ranges
                    .insert(key.clone(), sheet_data.conditional_format_ranges);
            }
            if !sheet_data.comment_cells.is_empty() {
                self.0
                    .xl
                    .comment_cells
                    .insert(key.clone(), sheet_data.comment_cells.into_iter().collect());
            }
            if !sheet_data.comment_notes.is_empty() {
                self.0.xl.source_comments.insert(
                    key.clone(),
                    sheet_data
                        .comment_notes
                        .into_iter()
                        .map(|note| {
                            (
                                note.cell,
                                CommentSpec {
                                    text: note.text,
                                    author: note.author,
                                },
                            )
                        })
                        .collect(),
                );
            }
            if let Some(af) = sheet_data.autofilter {
                self.0.xl.autofilters.insert(key.clone(), af);
            }
            self.0.xl.worksheet_origins.insert(
                key.clone(),
                WorksheetOrigin {
                    original_sheet_id: sheet_data.sheet_id,
                    original_workbook_rel_id: sheet_data.workbook_rel_id,
                    original_part_name: sheet_data.source_part_name,
                    original_display_name: Some(sheet_data.name),
                },
            );
            names.push(key);
        }
        let first = names[0].clone();
        self.set_active_sheet(&first)
            .expect("just-inserted sheet must exist");
        names
    }

    pub(super) fn sheet_cells_mut(&mut self, name: &str) -> Option<&mut CellMap> {
        // Sheet keys are lowercase already in the common case; don't allocate
        // on every single-cell write just to find that out.
        let key: std::borrow::Cow<'_, str> = if name
            .bytes()
            .all(|b| b.is_ascii() && !b.is_ascii_uppercase())
        {
            name.into()
        } else {
            name.to_lowercase().into()
        };
        let key: &str = &key;
        if !self.0.xl.recalc_pending.contains(key) {
            self.0.xl.recalc_pending.insert(key.to_string());
        }
        self.0
            .xl
            .cell_tile_cache
            .lock()
            .expect("cell tile cache mutex poisoned")
            .remove(key);
        self.0.xl.next_append_rows.remove(key);
        self.0.xl.sheets.get_mut(key)
    }
}
