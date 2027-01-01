//! Object expression evaluation, Find, SpecialCells, copy and paste.

use super::*;

struct PasteBlock<'a> {
    values: &'a [Vec<Variant>],
    metadata: &'a CopiedCells,
    dest: Rect,
    fill_one: bool,
    sparse: bool,
}

fn replace_pasted_style<T>(
    styles: &mut HashMap<String, HashMap<(u32, u32), T>>,
    sheet: &str,
    at: (u32, u32),
    value: Option<T>,
) {
    if let Some(value) = value {
        styles
            .entry(sheet.to_string())
            .or_default()
            .insert(at, value);
    } else if !styles.is_empty()
        && let Some(styles) = styles.get_mut(sheet)
    {
        styles.remove(&at);
    }
}

fn pasted_arithmetic(dest: &Variant, source: &Variant, operation: PasteOperation) -> Variant {
    if let Variant::Error(error) = source {
        return Variant::Error(error.clone());
    }
    if let Variant::Error(error) = dest {
        return Variant::Error(error.clone());
    }
    let (Ok(dest), Ok(src)) = (to_f64(dest), to_f64(source)) else {
        return source.clone();
    };
    let value = match operation {
        PasteOperation::Add => dest + src,
        PasteOperation::Subtract => dest - src,
        PasteOperation::Multiply => dest * src,
        PasteOperation::Divide if src == 0.0 => return Variant::Error(ExcelError::DivZero),
        PasteOperation::Divide => dest / src,
        PasteOperation::None => src,
    };
    if value.is_finite() {
        Variant::Float(value)
    } else {
        Variant::Error(ExcelError::Num)
    }
}

impl Vm {
    /// `Set r = Application.InputBox(..., Type:=8)`: the answer (or the
    /// Default) is a reference such as `B2:C5`, `$A$1` or `Data!A1:A9`.
    /// Cancel, or no answer and no Default, is Excel's "Object required".
    pub(super) fn eval_input_box_range(&mut self, args: &[Expr]) -> Result<ObjectRef, String> {
        let (request, answer) = self.input_box_answer(args, true)?;
        if request.input_type & 8 == 0 {
            return Err(
                "Object required: Application.InputBox returns a Range only with Type:=8"
                    .to_string(),
            );
        }
        let text = match answer {
            InputBoxAnswer::Text(text) => text,
            InputBoxAnswer::Value(value) => vba_to_str(&value),
            InputBoxAnswer::Cancel => {
                return Err("Object required: Application.InputBox was cancelled".to_string());
            }
        };
        self.input_box_range_ref(&text).map(ObjectRef::Range)
    }

    /// Parses `[Sheet!]A1[:B2][,C3]` (sheet optionally quoted) against the
    /// active sheet.
    pub(super) fn input_box_range_ref(&mut self, text: &str) -> Result<RangeRef, String> {
        let text = text.trim().trim_start_matches('=');
        let (sheet, addr) = match text.rfind('!') {
            Some(index) => {
                let sheet = text[..index].trim();
                let sheet = sheet
                    .strip_prefix('\'')
                    .and_then(|s| s.strip_suffix('\''))
                    .map(|s| s.replace("''", "'"))
                    .unwrap_or_else(|| sheet.to_string());
                let key = sheet.to_lowercase();
                self.require_sheet_exists(&sheet, &key)?;
                (key, &text[index + 1..])
            }
            None => (self.0.active_sheet.clone(), text),
        };
        let addr = addr.replace('$', "");
        let areas = parse_multi_area_addr(&addr)
            .or_else(|| whole_line_areas(&addr))
            .ok_or_else(|| {
                format!("Application.InputBox: '{text}' is not a valid range reference")
            })?;
        Ok(RangeRef { sheet, areas })
    }

    /// `Selection` / `ActiveCell` on the active sheet.
    pub(super) fn selection_object(&self, name: &str) -> Option<ObjectRef> {
        let selection = || {
            self.0
                .xl
                .selections
                .get(&self.0.active_sheet)
                .cloned()
                .unwrap_or_else(|| {
                    RangeRef::single(
                        self.0.active_sheet.clone(),
                        Rect {
                            start_row: 1,
                            start_col: 1,
                            end_row: 1,
                            end_col: 1,
                        },
                    )
                })
        };
        match name {
            "selection" => Some(ObjectRef::Range(selection())),
            "activecell" => {
                let range = selection();
                let first = *range.areas.first()?;
                Some(ObjectRef::Range(RangeRef::single(
                    range.sheet,
                    Rect {
                        end_row: first.start_row,
                        end_col: first.start_col,
                        ..first
                    },
                )))
            }
            _ => None,
        }
    }

    /// `Range.Select` / `Range.Activate`: activates the range's sheet and
    /// makes the range its selection.
    pub(super) fn select_range(&mut self, range: RangeRef) -> Result<(), String> {
        self.exec_stmt_inner(&Stmt::SheetActivate {
            sheet: Vm::sheet_key_expr(&range.sheet),
        })?;
        self.0.xl.selections.insert(range.sheet.clone(), range);
        Ok(())
    }

    /// Resolves a `.Cells(r, c)` / `.Range("addr")` qualifier inside a With
    /// body to the `(sheet_key, row, col)` it addresses.
    ///
    /// For a Worksheet target these are that sheet's own cells — the fix
    /// for `With ws` + `.Cells(i, 1)`, which used to silently write to the
    /// *active* sheet instead. For a Range target they keep their
    /// pre-existing meaning (an independent reference on the active sheet,
    /// pinned by `with_range_nested_range_reference_still_works`); real
    /// VBA's `Range.Range`/`Range.Cells` are relative to the base range's
    /// top-left, which elixcee does not model — see this project's
    /// disclosure list.
    pub(super) fn resolve_with_qualified_range(
        &mut self,
        member: &WithMember,
    ) -> Result<Option<RangeRef>, String> {
        let with_value = self.current_with()?;
        let sheet = match &with_value {
            WithValue::Sheet(key) => key.clone(),
            // Every non-Worksheet target keeps the pre-existing behavior: a
            // `.Cells(...)`/`.Range(...)` qualifier inside a With body was
            // always an independent, absolute reference on the active sheet
            // (that's what the parse-time rewrite emitted for it, whatever
            // the target was). Notably that includes `With Sheet1`, where
            // `Sheet1` is a worksheet *code name* elixcee doesn't model —
            // the active sheet is the closest available reading.
            WithValue::Range(_)
            | WithValue::Format(..)
            | WithValue::Collection(_)
            | WithValue::Dictionary(_)
            | WithValue::Class(_, _)
            | WithValue::Record(_)
            | WithValue::Object(_)
            | WithValue::Unmodeled => self.0.active_sheet.clone(),
        };
        Ok(match member {
            WithMember::Cells { row, col, .. } => {
                if let WithValue::Range(base) = &with_value {
                    Some(self.relative_cell_ref(base, row, col)?)
                } else {
                    let r = to_cell_index(self.eval_expr(row)?, "row")?;
                    let c = to_cell_index(self.eval_expr(col)?, "col")?;
                    Some(RangeRef::single(
                        sheet,
                        Rect {
                            start_row: r,
                            start_col: c,
                            end_row: r,
                            end_col: c,
                        },
                    ))
                }
            }
            WithMember::Range { addr, .. } => {
                if let WithValue::Range(base) = &with_value {
                    Some(self.relative_address_ref(base, addr)?)
                } else {
                    let ((start_row, start_col), (end_row, end_col)) = parse_range_addr(addr)
                        .ok_or_else(|| format!("Invalid range address '{}'", addr))?;
                    Some(RangeRef::single(
                        sheet,
                        Rect {
                            start_row,
                            start_col,
                            end_row,
                            end_col,
                        },
                    ))
                }
            }
            WithMember::Fields(_) => None,
        })
    }

    /// Duplicates `source_name`'s cells, merges, hidden-row/col state, cell
    /// styles, cell number formats, whole-tab visibility state, and row
    /// heights/column widths into a brand-new sheet named `new_name`, appended
    /// at the end of `sheet_order`. Copying every one of these (rather than
    /// leaving the copy at its defaults) matches the "copy everything else"
    /// precedent every other field here already sets, absent any concrete
    /// signal pointing the other way. Deliberately
    /// appends rather than inserting immediately after the source (unlike
    /// openpyxl's own `copy_worksheet`) -- an append never changes any
    /// EXISTING sheet's index in `sheet_order`, sidestepping the same
    /// positional-`<definedName localSheetId="N">`-staleness risk
    /// `move_sheet` itself guards against. Use `move_sheet` afterward if
    /// exact placement next to the source matters.
    ///
    /// The copy gets a brand-new `WorksheetOrigin` with only
    /// `original_display_name` set -- mirroring `ensure_sheet`'s own shape
    /// for a sheet with no loaded-file origin, since the copy has no real
    /// source part of its own to preserve. `save_xlsx_impl`'s existing
    /// from-scratch-sheet code path (already exercised by every
    /// `Sheets.Add`/`set_sheet()`-created sheet) handles this with zero new
    /// writer logic.
    ///
    /// Does NOT copy `protected_sheets` membership -- the copy is always
    /// unprotected, a deliberate simplification absent any fixture evidence
    /// or concrete signal for what "copying a protected sheet" should mean.
    /// Does NOT change `active_sheet`.
    pub fn copy_sheet(&mut self, source_name: &str, new_name: &str) -> Result<(), String> {
        let source_key = source_name.to_lowercase();
        if !self.0.xl.sheets.contains_key(&source_key) {
            return Err(format!("Sheet '{}' not found", source_name));
        }
        if new_name.trim().is_empty() {
            return Err("Sheet name must not be empty".to_string());
        }
        let new_key = new_name.to_lowercase();
        if self.0.xl.sheets.contains_key(&new_key) {
            return Err(format!("Sheet '{}' already exists", new_name));
        }

        let cells = self
            .0
            .xl
            .sheets
            .get(&source_key)
            .cloned()
            .unwrap_or_default();
        self.0.xl.sheets.insert(new_key.clone(), cells);
        if let Some(&row) = self.0.xl.next_append_rows.get(&source_key) {
            self.0.xl.next_append_rows.insert(new_key.clone(), row);
        }
        if let Some(cache) = self.0.xl.formula_ast_cache.get(&source_key).cloned() {
            self.0.xl.formula_ast_cache.insert(new_key.clone(), cache);
        }
        self.0.xl.sheet_order.push(new_key.clone());
        self.0.xl.workbook_formula_structure_dirty = true;

        if let Some(v) = self.0.xl.merged_ranges.get(&source_key).cloned() {
            self.0.xl.merged_ranges.insert(new_key.clone(), v);
        }
        if let Some(v) = self.0.xl.sheet_visibility.get(&source_key).cloned() {
            self.0.xl.sheet_visibility.insert(new_key.clone(), v);
        }
        if let Some(v) = self.0.xl.cell_style_indices.get(&source_key).cloned() {
            self.0.xl.cell_style_indices.insert(new_key.clone(), v);
        }
        if let Some(v) = self.0.xl.cell_number_formats.get(&source_key).cloned() {
            self.0.xl.cell_number_formats.insert(new_key.clone(), v);
        }
        if let Some(v) = self.0.xl.pending_number_formats.get(&source_key).cloned() {
            self.0.xl.pending_number_formats.insert(new_key.clone(), v);
        }
        if let Some(v) = self.0.xl.pending_style_attrs.get(&source_key).cloned() {
            self.0.xl.pending_style_attrs.insert(new_key.clone(), v);
        }
        if let Some(v) = self.0.xl.pending_style_copies.get(&source_key).cloned() {
            self.0.xl.pending_style_copies.insert(new_key.clone(), v);
        }
        if let Some(v) = self.0.xl.pending_row_styles.get(&source_key).cloned() {
            self.0.xl.pending_row_styles.insert(new_key.clone(), v);
        }
        if let Some(v) = self.0.xl.pending_column_styles.get(&source_key).cloned() {
            self.0.xl.pending_column_styles.insert(new_key.clone(), v);
        }
        if let Some(&v) = self.0.xl.sheet_states.get(&source_key) {
            self.0.xl.sheet_states.insert(new_key.clone(), v);
        }
        if let Some(v) = self.0.xl.row_heights.get(&source_key).cloned() {
            self.0.xl.row_heights.insert(new_key.clone(), v);
        }
        if let Some(v) = self.0.xl.sheet_view_edits.get(&source_key).cloned() {
            self.0.xl.sheet_view_edits.insert(new_key.clone(), v);
        }
        if let Ok(breaks) = self.page_breaks_on_sheet(&source_key) {
            self.0.xl.page_breaks.insert(new_key.clone(), breaks);
        }
        // The copy has no source XML of its own, so its outline is copied now.
        if self.ensure_outline_loaded(&source_key).is_ok()
            && let Some(v) = self.0.xl.outlines.get(&source_key).cloned()
        {
            self.0.xl.outlines.insert(new_key.clone(), v);
        }
        if let Some(v) = self.0.xl.column_widths.get(&source_key).cloned() {
            self.0.xl.column_widths.insert(new_key.clone(), v);
        }
        if let Some(&v) = self.0.xl.freeze_panes.get(&source_key) {
            self.0.xl.freeze_panes.insert(new_key.clone(), v);
        }
        if let Some(v) = self.0.xl.hyperlink_edits.get(&source_key).cloned() {
            self.0.xl.hyperlink_edits.insert(new_key.clone(), v);
        }
        if let Some(v) = self.0.xl.rich_text_cells.get(&source_key).cloned() {
            self.0.xl.rich_text_cells.insert(new_key.clone(), v);
        }
        // Only rules created through the API travel with a copy; the source
        // sheet's own `<conditionalFormatting>` XML does not (unchanged).
        if let Some(v) = self.0.xl.new_conditional_formats.get(&source_key).cloned() {
            self.0.xl.new_conditional_formats.insert(new_key.clone(), v);
        }
        if let Some(v) = self.0.xl.new_images.get(&source_key).cloned() {
            self.0.xl.new_images.insert(new_key.clone(), v);
        }
        if let Some(v) = self.0.xl.new_charts.get(&source_key).cloned() {
            self.0.xl.new_charts.insert(new_key.clone(), v);
        }
        // The copy has no comments part of its own, so every visible note of
        // the source sheet becomes a pending creation on the copy.
        let copied_notes = self.comments_on_sheet(&source_key);
        if !copied_notes.is_empty() {
            self.0.xl.comment_edits.insert(
                new_key.clone(),
                copied_notes
                    .into_iter()
                    .map(|(pos, note)| (pos, Some(note)))
                    .collect(),
            );
        }
        if let Some(v) = self.0.xl.row_styles.get(&source_key).cloned() {
            self.0.xl.row_styles.insert(new_key.clone(), v);
        }
        if let Some(v) = self.0.xl.column_styles.get(&source_key).cloned() {
            self.0.xl.column_styles.insert(new_key.clone(), v);
        }
        if let Some(v) = self.0.xl.tables.get(&source_key).cloned() {
            self.0.xl.tables.insert(new_key.clone(), v);
        }
        if let Some(v) = self.0.xl.data_validations.get(&source_key).cloned() {
            // The copy is a brand-new sheet with no original worksheet XML of its own to
            // fall back to -- mark it touched unconditionally so `build_xlsx_sheet`
            // regenerates `<dataValidations>` from this copied `Vm` state rather than
            // looking for a (nonexistent) source fragment, which would silently drop it.
            self.0.xl.data_validations.insert(new_key.clone(), v);
            self.0.xl.data_validations_touched.insert(new_key.clone());
        }
        if let Some(v) = self
            .0
            .xl
            .conditional_format_ranges
            .get(&source_key)
            .cloned()
        {
            self.0
                .xl
                .conditional_format_ranges
                .insert(new_key.clone(), v);
        }
        if let Some(v) = self.0.xl.comment_cells.get(&source_key).cloned() {
            self.0.xl.comment_cells.insert(new_key.clone(), v);
        }
        if let Some(v) = self.0.xl.autofilters.get(&source_key).cloned() {
            // Same reasoning as data_validations just above: the copy has no original
            // worksheet XML of its own, so it must be marked touched unconditionally.
            self.0.xl.autofilters.insert(new_key.clone(), v);
            self.0.xl.autofilters_touched.insert(new_key.clone());
        }
        self.0.xl.worksheet_origins.insert(
            new_key,
            WorksheetOrigin {
                original_display_name: Some(new_name.to_string()),
                ..Default::default()
            },
        );
        Ok(())
    }

    /// Repositions an EXISTING sheet in `sheet_order` -- the missing complement to
    /// `ensure_sheet_at` (which only positions a NEWLY created sheet; no primitive
    /// reorders an existing one). Touches ONLY `sheet_order`: no other per-sheet map
    /// is keyed by position, so unlike `rename_sheet` this needs no re-keying
    /// anywhere else.
    ///
    /// `new_index` is an ABSOLUTE 0-based target position (matching `set_sheet`'s
    /// existing `index` convention), not a relative offset like openpyxl's
    /// `Worksheet.move_sheet(offset)`. Clamped to `0..=sheet_order.len()`
    /// post-removal, matching `ensure_sheet_at`'s own clamp -- an out-of-range index
    /// moves to the nearest end rather than erroring.
    ///
    /// Deliberately does NOT check `protected_sheets`: real Excel's per-sheet
    /// "Protect Sheet" does not gate tab reordering (that's the entirely separate,
    /// unimplemented "Protect Workbook" structure flag) -- no precedent in this
    /// codebase to check anything here.
    ///
    /// A `<definedName localSheetId="N">` is positional; `save_xlsx_impl`
    /// recomputes it from each sheet's new position.
    pub fn move_sheet(&mut self, name: &str, new_index: usize) -> Result<(), String> {
        let key = name.to_lowercase();
        if !self.0.xl.sheets.contains_key(&key) {
            return Err(format!("Sheet '{}' not found", name));
        }
        self.0.xl.ooxml_structural_edit_dirty = true;
        self.0.xl.sheet_rename_only = false;
        self.0.xl.sheet_order.retain(|k| k != &key);
        let idx = new_index.min(self.0.xl.sheet_order.len());
        self.0.xl.sheet_order.insert(idx, key);
        // Tab order decides which sheets a 3D span (`SUM(Jan:Mar!A1)`) covers.
        self.0.xl.workbook_formula_structure_dirty = true;
        Ok(())
    }

    /// `name`'s whole-tab visibility (P2) -- `Visible` for a sheet with no
    /// `sheet_states` entry (the sparse-map default), matching what an omitted
    /// `state="..."` attribute means in the source file. Name-addressed like
    /// `rename_sheet`/`copy_sheet`/`delete_sheet` (not "current sheet"-defaulted
    /// like `hidden_rows_on_sheet`) since visibility is inherently a question
    /// about a specific, often non-active, sheet. Errors on an unknown name
    /// rather than silently returning `Visible` -- openpyxl's own `ws.sheet_state`
    /// can't make this distinction at all (it's a plain attribute on an already-
    /// resolved `Worksheet` object), but this project's own "explicit error over
    /// silent wrong behavior" convention (`sort_range`'s `key_col`, `merge_cells`'
    /// address bounds) applies here too.
    ///
    /// Read-only: no `set_sheet_state` yet -- see `sheet_states`' own doc comment
    /// for why (no real fixture evidence for the writer shape).
    pub fn sheet_state(&self, name: &str) -> Result<SheetState, String> {
        let key = name.to_lowercase();
        if !self.0.xl.sheets.contains_key(&key) {
            return Err(format!("Sheet '{}' not found", name));
        }
        Ok(self
            .0
            .xl
            .sheet_states
            .get(&key)
            .copied()
            .unwrap_or_default())
    }

    /// Return the source XLSX `sheetId` for `name`, if this sheet came from an
    /// XLSX/XLSM workbook. This identity is separate from the lowercase VM
    /// lookup key and from tab position; new and ODS sheets return `None`.
    pub fn sheet_id(&self, name: &str) -> Result<Option<String>, String> {
        let key = name.to_lowercase();
        if !self.0.xl.sheets.contains_key(&key) {
            return Err(format!("Sheet '{name}' not found"));
        }
        Ok(self
            .0
            .xl
            .worksheet_origins
            .get(&key)
            .and_then(|origin| origin.original_sheet_id.clone()))
    }

    /// Resolve an XLSX `sheetId` to the current sheet lookup key. The mapping
    /// follows a sheet through rename and tab reordering, while rejecting
    /// missing or duplicate identities instead of falling back to position.
    pub fn sheet_name_for_id(&self, sheet_id: &str) -> Result<String, String> {
        if sheet_id.trim().is_empty() {
            return Err("sheetId must not be empty".to_string());
        }
        let mut matches = self
            .0
            .xl
            .worksheet_origins
            .iter()
            .filter(|(key, origin)| {
                self.0.xl.sheets.contains_key(*key)
                    && origin.original_sheet_id.as_deref() == Some(sheet_id)
            })
            .map(|(key, _)| key.clone());
        let Some(key) = matches.next() else {
            return Err(format!("sheetId '{sheet_id}' not found"));
        };
        if matches.next().is_some() {
            return Err(format!("sheetId '{sheet_id}' is duplicated"));
        }
        Ok(key)
    }

    /// Evaluates an `ObjectExpr` to the `ObjectRef` it names (Milestone
    /// B7c) — the object-typed sibling of `eval_expr`. `Range("...")`
    /// resolves against `self.0.active_sheet` *now* (fixed into the returned
    /// `RangeRef` from this point on — real VBA captures a Range object's
    /// parent worksheet at creation, not at each later `.Value` access).
    pub(super) fn eval_object_expr(&mut self, expr: &ObjectExpr) -> Result<ObjectRef, String> {
        match expr {
            ObjectExpr::NewCollection => {
                let id = self.0.vba.next_collection_id;
                self.0.vba.next_collection_id = self
                    .0
                    .vba
                    .next_collection_id
                    .checked_add(1)
                    .ok_or_else(|| "Collection identity space exhausted".to_string())?;
                self.0.vba.collections.insert(id, VbaCollection::default());
                Ok(ObjectRef::Collection(id))
            }
            ObjectExpr::NewDictionary => {
                let id = self.0.vba.next_dictionary_id;
                self.0.vba.next_dictionary_id = self
                    .0
                    .vba
                    .next_dictionary_id
                    .checked_add(1)
                    .ok_or_else(|| "Dictionary identity space exhausted".to_string())?;
                self.0.vba.dictionaries.insert(id, VbaDictionary::default());
                Ok(ObjectRef::Dictionary(id))
            }
            ObjectExpr::NewClass(class_name) => {
                let definition = self
                    .0
                    .vba
                    .class_defs
                    .get(class_name)
                    .cloned()
                    .ok_or_else(|| format!("Class '{}' is not registered", class_name))?;
                let id = self.0.vba.next_class_instance_id;
                self.0.vba.next_class_instance_id = self
                    .0
                    .vba
                    .next_class_instance_id
                    .checked_add(1)
                    .ok_or_else(|| "Class instance identity space exhausted".to_string())?;
                self.0.vba.class_instances.insert(
                    id,
                    ClassInstance {
                        class_name: class_name.clone(),
                        fields: definition
                            .fields
                            .iter()
                            .filter(|(_, field)| {
                                !self.is_object_type_name(field.type_name.as_deref())
                            })
                            .map(|(name, _)| (name.clone(), Variant::Empty))
                            .collect(),
                        object_fields: definition
                            .fields
                            .iter()
                            .filter(|(_, field)| {
                                self.is_object_type_name(field.type_name.as_deref())
                            })
                            .map(|(name, _)| (name.clone(), ObjectRef::Nothing))
                            .collect(),
                    },
                );
                if definition.methods.contains_key("class_initialize")
                    && let Err(error) = self.call_class_sub(id, "class_initialize", &[])
                {
                    self.0.vba.class_instances.remove(&id);
                    return Err(error);
                }
                Ok(ObjectRef::Class(id))
            }
            ObjectExpr::CollectionItem { target, index } => {
                if let CollectionTarget::Variable(name) = target
                    && self.0.vba.object_arrays.contains_key(name)
                {
                    return self.object_array_item(name, std::slice::from_ref(index));
                }
                if let CollectionTarget::Variable(name) = target
                    && let Some(function) = self.0.vba.user_funcs.get(name).cloned()
                    && self.object_variable_ref(name).is_none()
                    && self.is_object_type_name(function.return_type.as_deref())
                {
                    return self.call_func_object_expr(&function, std::slice::from_ref(index));
                }
                if let CollectionTarget::Variable(name) = target
                    && let Some(id) = self.host_variable(name)
                {
                    return self.host_nav(id, "item", std::slice::from_ref(index.as_ref()));
                }
                if let Some(range) = self.collection_target_range_ref(target)? {
                    return self
                        .range_default_item(&range, std::slice::from_ref(index.as_ref()))
                        .map(ObjectRef::Range);
                }
                if let Some(id) = self.collection_target_class_id(target)? {
                    let static_type = self.collection_target_static_type(target);
                    return self.call_property_get_object(
                        id,
                        "item",
                        std::slice::from_ref(index.as_ref()),
                        static_type.as_deref(),
                    );
                }
                let id = self.collection_target_id(target)?;
                let index = self.eval_expr(index)?;
                self.collection_object_value(id, &index)
            }
            ObjectExpr::ObjectArrayItem { name, indices } => {
                if let Some(id) = self.host_variable(name) {
                    return self.host_nav(id, "item", indices);
                }
                if let Some(ObjectRef::Range(range)) = self.object_variable_ref(name) {
                    return self
                        .range_default_item(&range, indices)
                        .map(ObjectRef::Range);
                }
                if !self.0.vba.object_arrays.contains_key(name)
                    && self.object_variable_ref(name).is_none()
                    && let Some(function) = self.0.vba.user_funcs.get(name).cloned()
                    && self.is_object_type_name(function.return_type.as_deref())
                {
                    return self.call_func_object_expr(&function, indices);
                }
                self.object_array_item(name, indices)
            }
            ObjectExpr::Nav { base, member, args } => {
                let base = self.eval_object_expr(base)?;
                // `holder.App.ActivePage`: a step through a class instance.
                if let ObjectRef::Class(id) = base
                    && host_id(&base).is_none()
                {
                    return if self.class_func_for(id, member, None).is_ok() {
                        self.call_class_object_func_expr(id, member, args, None)
                    } else if self
                        .class_property_for(id, member, PropertyKind::Get, None)
                        .is_ok()
                    {
                        self.call_property_get_object(id, member, args, None)
                    } else {
                        let field = self
                            .class_field_def(id, member)
                            .map(|field| field.access)
                            .ok_or_else(|| format!("Class member '{member}' not found"))?;
                        self.enforce_access(id, member, field)?;
                        self.class_object_field(id, member)
                            .ok_or_else(|| format!("Class member '{member}' is not object-valued"))
                    };
                }
                self.object_nav(base, member, args)
            }
            ObjectExpr::Intersect(parts) => self.intersect_objects(parts),
            ObjectExpr::SheetsAdd(args) => self.sheets_add(args),
            ObjectExpr::WorkbooksItem(item) => {
                let requested = self.eval_expr(item)?;
                self.workbook_by_item(&requested)
            }
            ObjectExpr::WorkbooksOpen(args) => self.workbooks_open(args),
            ObjectExpr::RangeLit(addr) => {
                let areas = self
                    .resolve_multi_area_addr(addr)
                    .or_else(|| whole_line_areas(addr))
                    .ok_or_else(|| format!("Range: invalid address '{}'", addr))?;
                Ok(ObjectRef::Range(RangeRef {
                    sheet: self.0.active_sheet.clone(),
                    areas,
                }))
            }
            ObjectExpr::Var(name) => {
                if name == "nothing" {
                    return Ok(ObjectRef::Nothing);
                }
                if name == "me"
                    && let Some(id) = self.current_class_instance_id()
                {
                    return Ok(ObjectRef::Class(id));
                }
                // `Set p = Pg` / `Pg.Shapes`, where `Pg` is a Function
                // without arguments that returns an object.
                if self.object_variable_ref(name).is_none()
                    && let Some(function) = self.0.vba.user_funcs.get(name).cloned()
                    && self.is_object_type_name(function.return_type.as_deref())
                {
                    return self.call_func_object_expr(&function, &[]);
                }
                self.resolve_object_name(name)
            }
            ObjectExpr::Member { target, member } => {
                let reference = self
                    .object_target_ref(target)?
                    .ok_or_else(|| format!("Object member '{}' requires an object", member))?;
                if let Some(id) = host_id(&reference) {
                    return self.host_nav(id, member, &[]);
                }
                if let ObjectRef::Worksheet(key) = &reference
                    && member == "usedrange"
                {
                    let ((start_row, start_col), (end_row, end_col)) =
                        self.sheet_used_range(key).unwrap_or(((1, 1), (1, 1)));
                    return Ok(ObjectRef::Range(RangeRef::single(
                        key.clone(),
                        Rect {
                            start_row,
                            start_col,
                            end_row,
                            end_col,
                        },
                    )));
                }
                if reference == ObjectRef::Workbook && member == "activesheet" {
                    let key = match self.active_scope() {
                        WorkbookScope::This => self.0.active_sheet.clone(),
                        WorkbookScope::Host(_) => self
                            .0
                            .xl
                            .this_active_sheet
                            .clone()
                            .unwrap_or_else(|| self.0.active_sheet.clone()),
                    };
                    return Ok(ObjectRef::Worksheet(key));
                }
                if reference == ObjectRef::Workbook && member == "names" {
                    return Ok(ObjectRef::Rule(RuleRef::Names(None)));
                }
                if let ObjectRef::HostWorkbook(index) = reference
                    && member == "activesheet"
                {
                    return Ok(ObjectRef::Worksheet(
                        self.0.xl.host_workbooks[index].active_sheet.clone(),
                    ));
                }
                if matches!(
                    reference,
                    ObjectRef::Range(_)
                        | ObjectRef::Worksheet(_)
                        | ObjectRef::Table(_)
                        | ObjectRef::Sort(_)
                ) && NAV_MEMBERS.contains(&member.as_str())
                {
                    return self.object_nav(reference, member, &[]);
                }
                let ObjectRef::Class(id) = reference else {
                    return Err(format!(
                        "Object member '{}' requires a class instance",
                        member
                    ));
                };
                let static_type = self.object_target_static_type(target);
                if let Ok((property, _)) =
                    self.class_property_for(id, member, PropertyKind::Get, static_type.as_deref())
                {
                    if !self.is_object_type_name(property.return_type.as_deref()) {
                        return Err(format!(
                            "Property Get '{}' does not return an object",
                            member
                        ));
                    }
                    self.call_property_get_object(id, member, &[], static_type.as_deref())
                } else {
                    let field = self
                        .class_field_def(id, member)
                        .cloned()
                        .ok_or_else(|| format!("Class member '{}' not found", member))?;
                    self.enforce_access(id, member, field.access)?;
                    self.class_object_field(id, member)
                        .ok_or_else(|| format!("Class member '{}' is not object-valued", member))
                }
            }
            ObjectExpr::MethodCall {
                target,
                method,
                args,
            } => {
                if method == "inputbox"
                    && matches!(target, ObjectTarget::Variable(name) if name == "application")
                    && self.object_variable_ref("application").is_none()
                {
                    // `Set r = Application.InputBox(..., Type:=8)`.
                    return self.eval_input_box_range(args);
                }
                let reference = self
                    .object_target_ref(target)?
                    .ok_or_else(|| format!("Object method '{}' requires an object", method))?;
                if let Some(id) = host_id(&reference) {
                    return self.host_nav(id, method, args);
                }
                if let ObjectRef::Worksheet(key) = &reference {
                    return match method.as_str() {
                        "range" => {
                            let key = key.clone();
                            let addr = self.range_args_addr(args, "Worksheet.Range")?;
                            let areas = parse_multi_area_addr(&addr)
                                .or_else(|| whole_line_areas(&addr))
                                .ok_or_else(|| {
                                    format!("Worksheet.Range: invalid address '{}'", addr)
                                })?;
                            Ok(ObjectRef::Range(RangeRef { sheet: key, areas }))
                        }
                        "cells" | "item" => match args.as_slice() {
                            [_, _] => self.object_nav(reference.clone(), "cells", args),
                            _ => Err(format!("Worksheet.{} requires row and column", method)),
                        },
                        // `ws.Columns("A:E")`, `ws.Rows(1)`, `ws.ListObjects("T")`.
                        "rows" | "columns" | "listobjects" => {
                            self.object_nav(reference.clone(), method, args)
                        }
                        _ => Err(format!(
                            "Worksheet method '{}' does not return an object",
                            method
                        )),
                    };
                }
                if let ObjectRef::Range(range) = reference {
                    return match method.as_str() {
                        "cells" | "item" => {
                            self.range_default_item(&range, args).map(ObjectRef::Range)
                        }
                        "range" => {
                            let addr = self.range_args_addr(args, "Range.Range")?;
                            self.relative_address_ref(&range, &addr)
                                .map(ObjectRef::Range)
                        }
                        _ if NAV_MEMBERS.contains(&method.as_str()) => {
                            self.object_nav(ObjectRef::Range(range), method, args)
                        }
                        _ => Err(format!("Range method '{}' is not implemented", method)),
                    };
                }
                if matches!(reference, ObjectRef::Workbook | ObjectRef::HostWorkbook(_)) {
                    if !matches!(method.as_str(), "worksheets" | "sheets") || args.len() != 1 {
                        return Err(format!("Workbook method '{}' is not implemented", method));
                    }
                    return self.workbook_sheet(&reference, &args[0]);
                }
                let ObjectRef::Class(id) = reference else {
                    return Err(format!(
                        "Object method '{}' requires a class instance",
                        method
                    ));
                };
                let static_type = self.object_target_static_type(target);
                if self
                    .class_func_for(id, method, static_type.as_deref())
                    .is_ok()
                {
                    self.call_class_object_func_expr(id, method, args, static_type.as_deref())
                } else {
                    self.call_property_get_object(id, method, args, static_type.as_deref())
                }
            }
            ObjectExpr::Union(parts) => {
                let mut areas: Vec<Rect> = Vec::new();
                let mut sheet: Option<String> = None;
                for p in parts {
                    let r = expect_range_ref(self.eval_object_expr(p)?, "Union")?;
                    match &sheet {
                        None => sheet = Some(r.sheet.clone()),
                        Some(s) if *s != r.sheet => {
                            return Err("Union: all ranges must be on the same sheet".to_string());
                        }
                        Some(_) => {}
                    }
                    areas.extend(r.areas);
                }
                Ok(ObjectRef::Range(RangeRef {
                    sheet: sheet.unwrap_or_else(|| self.0.active_sheet.clone()),
                    areas,
                }))
            }
            ObjectExpr::Area(base, index) => {
                let r = expect_range_ref(self.eval_object_expr(base)?, "Areas")?;
                let i = to_f64(&self.eval_expr(index)?)? as i64;
                if i < 1 || i as usize > r.areas.len() {
                    return Err(format!(
                        "Areas: index {} out of range (range has {} area{})",
                        i,
                        r.areas.len(),
                        if r.areas.len() == 1 { "" } else { "s" }
                    ));
                }
                Ok(ObjectRef::Range(RangeRef::single(
                    r.sheet.clone(),
                    r.areas[(i - 1) as usize],
                )))
            }
            ObjectExpr::Find {
                base,
                what,
                after,
                options,
            } => {
                let range = expect_range_ref(self.eval_object_expr(base)?, "Find")?;
                let what = self.eval_expr(what)?;
                let setting = |vm: &mut Vm, expr: &Option<Box<Expr>>| {
                    expr.as_deref().map(|expr| vm.eval_expr(expr)).transpose()
                };
                let look_in = setting(self, &options.look_in)?;
                let look_at = setting(self, &options.look_at)?;
                let order = setting(self, &options.search_order)?;
                let direction = setting(self, &options.search_direction)?;
                let match_case = setting(self, &options.match_case)?;
                let as_int = |value: Option<Variant>| -> Result<Option<i64>, String> {
                    value.map(|v| to_f64(&v).map(|n| n as i64)).transpose()
                };
                let settings = FindSettings {
                    what: vba_to_str(&what),
                    // XlLookIn: xlFormulas = -4123 searches formula text.
                    formulas: as_int(look_in)? == Some(-4123),
                    // XlLookAt: xlWhole = 1, xlPart = 2 (the default).
                    whole: as_int(look_at)? == Some(1),
                    // XlSearchOrder: xlByColumns = 2.
                    by_columns: as_int(order)? == Some(2),
                    match_case: match_case.as_ref().is_some_and(is_truthy),
                };
                // XlSearchDirection: xlPrevious = 2.
                let previous = as_int(direction)? == Some(2);
                let after = self.find_after_cell(after.as_deref())?;
                let found = self.find_in_range(&range, &settings, after, previous);
                self.0.xl.last_find = Some(settings);
                Ok(found)
            }
            ObjectExpr::FindNext {
                base,
                after,
                previous,
            } => {
                let range = expect_range_ref(self.eval_object_expr(base)?, "FindNext")?;
                let settings = self
                    .0
                    .xl
                    .last_find
                    .clone()
                    .ok_or_else(|| "FindNext: call Find first".to_string())?;
                let after = self.find_after_cell(after.as_deref())?;
                Ok(self.find_in_range(&range, &settings, after, *previous))
            }
            ObjectExpr::SpecialCells {
                base,
                cell_type,
                value,
            } => {
                let r = expect_range_ref(self.eval_object_expr(base)?, "SpecialCells")?;
                let cell_type = to_f64(&self.eval_expr(cell_type)?)? as i64;
                let value = value
                    .as_deref()
                    .map(|expr| self.eval_expr(expr))
                    .transpose()?
                    .map(|value| to_f64(&value).map(|n| n as i64))
                    .transpose()?;
                let areas = self.special_cells_areas(&r, cell_type, value)?;
                if areas.is_empty() {
                    return Err("SpecialCells: no cells were found (Error 1004)".to_string());
                }
                Ok(ObjectRef::Range(RangeRef {
                    sheet: r.sheet,
                    areas,
                }))
            }
        }
    }

    /// The top-left cell of `Find`'s `After` argument, if given.
    pub(super) fn find_after_cell(
        &mut self,
        after: Option<&ObjectExpr>,
    ) -> Result<Option<(u32, u32)>, String> {
        let Some(after) = after else {
            return Ok(None);
        };
        let after = expect_range_ref(self.eval_object_expr(after)?, "Find After")?;
        Ok(after
            .areas
            .first()
            .map(|area| (area.start_row, area.start_col)))
    }

    /// Excel's `Range.Find` search: the cells of `range` that match, in
    /// row (or column) order starting just after `after` (by default the
    /// range's first cell, which is then searched last) and wrapping around.
    /// Only non-empty cells can match, so a whole-sheet search stays cheap.
    pub(super) fn find_in_range(
        &self,
        range: &RangeRef,
        settings: &FindSettings,
        after: Option<(u32, u32)>,
        previous: bool,
    ) -> ObjectRef {
        let Some(cells) = self.0.xl.sheets.get(&range.sheet) else {
            return ObjectRef::Nothing;
        };
        let order_key = |(row, col): (u32, u32)| {
            if settings.by_columns {
                (col, row)
            } else {
                (row, col)
            }
        };
        let mut matches = settings.matcher();
        let single = |(row, col): (u32, u32)| {
            ObjectRef::Range(RangeRef::single(
                range.sheet.clone(),
                Rect {
                    start_row: row,
                    start_col: col,
                    end_row: row,
                    end_col: col,
                },
            ))
        };
        // A macro that searches one range again and again gets an index.
        if let [area] = range.areas.as_slice()
            && !settings.by_columns
            && let Some(wanted) = settings.index_text()
        {
            let key = formula::range_cache::FindKey {
                area: (area.start_row, area.start_col, area.end_row, area.end_col),
                formulas: settings.formulas,
                match_case: settings.match_case,
            };
            let index = cells.cache.find_index(key, || {
                let mut index = formula::range_cache::FindIndex::new();
                for (&cell, content) in cells.iter_in(
                    (area.start_row, area.start_col),
                    (area.end_row, area.end_col),
                ) {
                    if let Some(text) = settings.indexed_text(content) {
                        index.entry(text).or_default().push(cell);
                    }
                }
                index
            });
            if let Some(index) = index {
                let hits = index.get(&wanted).map_or(&[][..], Vec::as_slice);
                let start = after.unwrap_or((area.start_row, area.start_col));
                let found = if previous {
                    let before = hits.partition_point(|&cell| cell < start);
                    before
                        .checked_sub(1)
                        .map(|i| &hits[i])
                        .or_else(|| hits.last())
                } else {
                    let past = hits.partition_point(|&cell| cell <= start);
                    hits.get(past).or_else(|| hits.first())
                };
                return found.map_or(ObjectRef::Nothing, |&cell| single(cell));
            }
        }
        // Cells come in row order, so a forward search by rows over one area
        // is over at the first hit past `after`.
        if let [area] = range.areas.as_slice()
            && !settings.by_columns
            && !previous
        {
            let start = after.unwrap_or((area.start_row, area.start_col));
            let mut first = None;
            for (&cell, content) in cells.iter_in(
                (area.start_row, area.start_col),
                (area.end_row, area.end_col),
            ) {
                // Before the start only the first hit is of any use.
                if (cell <= start && first.is_some()) || !matches(content) {
                    continue;
                }
                if cell > start {
                    return single(cell);
                }
                first = Some(cell);
            }
            return first.map_or(ObjectRef::Nothing, single);
        }
        let mut hits: Vec<(u32, u32)> = Vec::new();
        // Only the rows of each area are visited; overlapping areas list a
        // cell once after the sort and dedup below.
        for area in &range.areas {
            hits.extend(
                cells
                    .iter_in(
                        (area.start_row, area.start_col),
                        (area.end_row, area.end_col),
                    )
                    .filter(|(_, content)| matches(content))
                    .map(|(&cell, _)| cell),
            );
        }
        if hits.is_empty() {
            return ObjectRef::Nothing;
        }
        hits.sort_by_key(|&cell| order_key(cell));
        hits.dedup();
        let start = after.unwrap_or_else(|| {
            range
                .areas
                .first()
                .map(|area| (area.start_row, area.start_col))
                .unwrap_or((1, 1))
        });
        let start = order_key(start);
        let found = if previous {
            hits.iter()
                .rev()
                .find(|&&cell| order_key(cell) < start)
                .or_else(|| hits.last())
        } else {
            hits.iter()
                .find(|&&cell| order_key(cell) > start)
                .or_else(|| hits.first())
        };
        single(*found.expect("hits is not empty"))
    }

    /// Implements Excel's `Range.SpecialCells(Type, Value)` selection over
    /// the receiver's captured sheet and areas. Cell-materializing variants
    /// are bounded before iteration so a full-sheet blank query cannot turn
    /// into an unbounded scan or multi-million-area allocation.
    pub(super) fn special_cells_areas(
        &self,
        range: &RangeRef,
        cell_type: i64,
        value_mask: Option<i64>,
    ) -> Result<Vec<Rect>, String> {
        const XL_CELL_TYPE_ALL_FORMAT_CONDITIONS: i64 = -4172;
        const XL_CELL_TYPE_SAME_FORMAT_CONDITIONS: i64 = -4173;
        const XL_CELL_TYPE_ALL_VALIDATION: i64 = -4174;
        const XL_CELL_TYPE_SAME_VALIDATION: i64 = -4175;
        const XL_CELL_TYPE_COMMENTS: i64 = -4144;
        const XL_CELL_TYPE_FORMULAS: i64 = -4123;
        const XL_CELL_TYPE_CONSTANTS: i64 = 2;
        const XL_CELL_TYPE_BLANKS: i64 = 4;
        const XL_CELL_TYPE_LAST_CELL: i64 = 11;
        const XL_CELL_TYPE_VISIBLE: i64 = 12;

        if cell_type == XL_CELL_TYPE_VISIBLE {
            return Ok(self.visible_areas(&range.sheet, &range.areas));
        }
        if cell_type == XL_CELL_TYPE_LAST_CELL {
            let Some(((_, _), (row, col))) = self.sheet_used_range(&range.sheet) else {
                return Ok(Vec::new());
            };
            return Ok(
                if range
                    .areas
                    .iter()
                    .any(|area| rect_has_cell(*area, row, col))
                {
                    vec![Rect {
                        start_row: row,
                        start_col: col,
                        end_row: row,
                        end_col: col,
                    }]
                } else {
                    Vec::new()
                },
            );
        }
        if !matches!(
            cell_type,
            XL_CELL_TYPE_ALL_FORMAT_CONDITIONS
                | XL_CELL_TYPE_SAME_FORMAT_CONDITIONS
                | XL_CELL_TYPE_ALL_VALIDATION
                | XL_CELL_TYPE_SAME_VALIDATION
                | XL_CELL_TYPE_COMMENTS
                | XL_CELL_TYPE_FORMULAS
                | XL_CELL_TYPE_CONSTANTS
                | XL_CELL_TYPE_BLANKS
        ) {
            return Err(format!(
                "SpecialCells: unsupported cell type {} (Error 1004)",
                cell_type
            ));
        }

        let mut scan_count = 0_u64;
        for area in &range.areas {
            let count = u64::from(area.rows())
                .checked_mul(u64::from(area.cols()))
                .ok_or_else(|| "BUDGET: SpecialCells range size overflowed".to_string())?;
            scan_count = scan_count
                .checked_add(count)
                .ok_or_else(|| "BUDGET: SpecialCells range size overflowed".to_string())?;
        }
        if let Some(limit) = self.0.max_cells
            && scan_count > limit as u64
        {
            return Err(format!(
                "BUDGET: SpecialCells scan limit exceeded ({}; maximum is {})",
                scan_count, limit
            ));
        }

        let cells = self.0.xl.sheets.get(&range.sheet);
        let validations = self.0.xl.data_validations.get(&range.sheet);
        let format_groups = self.0.xl.conditional_format_ranges.get(&range.sheet);
        let comments = self.0.xl.comment_cells.get(&range.sheet);
        let anchor = range.areas.first().map(|a| (a.start_row, a.start_col));
        let anchor_validation = anchor.and_then(|(row, col)| {
            validations.and_then(|rules| {
                rules
                    .iter()
                    .find(|rule| merge_rects_have_cell(&rule.sqref, row, col))
            })
        });
        let anchor_formats: Vec<usize> = anchor
            .map(|(row, col)| format_group_ids(format_groups, row, col))
            .unwrap_or_default();
        let mask = value_mask.unwrap_or(1 | 2 | 4 | 16);
        let mut selected = Vec::new();
        for area in &range.areas {
            // Only stored cells can be constants or formulas.
            if matches!(cell_type, XL_CELL_TYPE_CONSTANTS | XL_CELL_TYPE_FORMULAS) {
                let formulas = cell_type == XL_CELL_TYPE_FORMULAS;
                if let Some(sheet) = cells {
                    let found = sheet
                        .iter_in(
                            (area.start_row, area.start_col),
                            (area.end_row, area.end_col),
                        )
                        .filter(|(_, cell)| {
                            cell.formula.is_some() == formulas
                                && (formulas || !matches!(cell.value, Variant::Empty))
                                && special_value_matches(&cell.value, mask)
                        });
                    selected.extend(found.map(|(&key, _)| key));
                }
                continue;
            }
            for row in area.start_row..=area.end_row {
                for col in area.start_col..=area.end_col {
                    let content = cells.and_then(|sheet| sheet.get(&(row, col)));
                    let matches = match cell_type {
                        XL_CELL_TYPE_BLANKS => content.is_none_or(|cell| {
                            cell.formula.is_none() && matches!(cell.value, Variant::Empty)
                        }),
                        XL_CELL_TYPE_COMMENTS => {
                            comments.is_some_and(|set| set.contains(&(row, col)))
                        }
                        XL_CELL_TYPE_ALL_VALIDATION => validations.is_some_and(|rules| {
                            rules
                                .iter()
                                .any(|rule| merge_rects_have_cell(&rule.sqref, row, col))
                        }),
                        XL_CELL_TYPE_SAME_VALIDATION => {
                            anchor_validation.is_some_and(|anchor_rule| {
                                validations.is_some_and(|rules| {
                                    rules.iter().any(|rule| {
                                        merge_rects_have_cell(&rule.sqref, row, col)
                                            && same_validation_criteria(rule, anchor_rule)
                                    })
                                })
                            })
                        }
                        XL_CELL_TYPE_ALL_FORMAT_CONDITIONS => {
                            !format_group_ids(format_groups, row, col).is_empty()
                        }
                        XL_CELL_TYPE_SAME_FORMAT_CONDITIONS => {
                            !anchor_formats.is_empty()
                                && format_group_ids(format_groups, row, col) == anchor_formats
                        }
                        _ => unreachable!("validated SpecialCells type"),
                    };
                    if matches {
                        selected.push((row, col));
                    }
                }
            }
        }
        // One area arrives in order already; several may overlap.
        if range.areas.len() > 1 {
            selected.sort_unstable();
            selected.dedup();
        }
        Ok(coalesce_cells_to_rects(&selected))
    }

    /// `SpecialCells(xlCellTypeVisible)`'s geometry (Milestone B7c item 4):
    /// every `area` split along both axes by `sheet`'s hidden row/column
    /// metadata (Milestone B7b's `sheet_visibility`, consumed here rather
    /// than re-read). Since only *whole* rows/columns can be hidden (never
    /// partial cells), each area's visible region decomposes exactly into
    /// the Cartesian product of its maximal visible row-bands and
    /// column-bands — every resulting `Rect` is genuinely all-visible, and
    /// their union is exactly the visible-cell set. This matches real
    /// Excel's own `Areas` grouping when only one axis has hidden spans;
    /// when both axes do, real Excel's own area-merging heuristic can
    /// differ in *how many* Areas it reports for the same visible cells —
    /// unmodeled, since it doesn't change which cells are visible.
    pub(super) fn visible_areas(&self, sheet: &str, areas: &[Rect]) -> Vec<Rect> {
        let empty = SheetVisibility::default();
        let vis = self.0.xl.sheet_visibility.get(sheet).unwrap_or(&empty);
        let mut out = Vec::new();
        for r in areas {
            let row_runs = visible_runs(r.start_row, r.end_row, &vis.hidden_rows);
            let col_runs = visible_runs(r.start_col, r.end_col, &vis.hidden_columns);
            for rr in &row_runs {
                for cc in &col_runs {
                    out.push(Rect {
                        start_row: rr.start,
                        start_col: cc.start,
                        end_row: rr.end,
                        end_col: cc.end,
                    });
                }
            }
        }
        out
    }

    /// Reads `.Value` through an object variable's `RangeRef` (Milestone
    /// B7c) — mirrors `Expr::RangeRead`'s single-cell/array split, but
    /// resolves against the range's own captured `sheet` (fixed at `Set`
    /// time — see `eval_object_expr`) rather than `self.0.active_sheet`,
    /// which may have changed since. A multi-area range has no single
    /// `.Value` in real VBA either (`Areas(n)` first).
    pub(super) fn read_range_ref_value(&mut self, r: &RangeRef) -> Result<Variant, String> {
        let area = *r.single_rect().ok_or_else(|| {
            "Range.Value: multi-area range has no single .Value — read through .Areas(n) instead".to_string()
        })?;
        self.check_array_area(area.rows(), area.cols())?;
        self.settle_formulas_in(&r.sheet, area)?;
        Ok(self.area_value(&r.sheet, area))
    }

    /// The values of `area` on `sheet` as `.Value` returns them: the value
    /// itself for one cell, otherwise a two-dimensional array.
    pub(super) fn area_value(&self, sheet: &str, area: Rect) -> Variant {
        let sheet_cells = self.0.xl.sheets.get(sheet);
        if area.start_row == area.end_row && area.start_col == area.end_col {
            let at = (area.start_row, area.start_col);
            let value = sheet_cells
                .and_then(|s| s.get(&at))
                .map(|c| c.value.clone())
                .unwrap_or(Variant::Empty);
            self.as_formatted(sheet, at, value)
        } else {
            // Only occupied cells are visited; the rest stay Empty.
            let cols = area.cols() as usize;
            let len = area.rows() as usize * cols;
            let mut arr = Vec::with_capacity(len);
            if let Some(cells) = sheet_cells {
                let first = (area.start_row, area.start_col);
                for (&(row, col), cell) in cells.iter_in(first, (area.end_row, area.end_col)) {
                    let index = (row - first.0) as usize * cols + (col - first.1) as usize;
                    arr.resize(index, Variant::Empty);
                    arr.push(cell.value.clone());
                }
            }
            arr.resize(len, Variant::Empty);
            range_value_array(area.rows(), area.cols(), arr)
        }
    }

    /// Writes `.Value`/`.Formula` through an object variable's `RangeRef`
    /// (Milestone B7c) — the write-side twin of `read_range_ref_value`,
    /// mirroring `Stmt::RangeWrite`'s fill-the-whole-rect behavior but
    /// against the range's own captured sheet.
    pub(super) fn write_range_ref_value(
        &mut self,
        r: &RangeRef,
        is_formula: bool,
        v: &Variant,
    ) -> Result<(), String> {
        // `rng.SpecialCells(xlCellTypeBlanks).Value = 0`: a single value is
        // written to every area, as in Excel.
        if r.areas.len() > 1 && !matches!(v, Variant::Array(_) | Variant::VbaArray(_)) {
            for area in r.areas.clone() {
                self.write_range_ref_value(
                    &RangeRef::single(r.sheet.clone(), area),
                    is_formula,
                    v,
                )?;
            }
            return Ok(());
        }
        let area = *r.single_rect().ok_or_else(|| {
            "Range.Value: multi-area range has no single .Value — write through .Areas(n) instead".to_string()
        })?;
        self.check_sheet_not_protected(&r.sheet, &r.sheet)?;
        if is_formula {
            let s = vba_to_str(v);
            self.check_area_cells(area)?;
            let prev = self.0.active_sheet.clone();
            self.0.active_sheet = r.sheet.clone();
            self.0.xl.auto_event_suppression_depth += 1;
            let result = self.fill_formula(area, &s);
            self.0.xl.auto_event_suppression_depth -= 1;
            let notify = result
                .and_then(|()| self.dispatch_worksheet_change_after_range_write(&r.sheet, area));
            self.0.active_sheet = prev;
            notify
        } else {
            self.set_scalar_range_on_sheet(&r.sheet, area, v)?;
            Ok(())
        }
    }

    /// Populates the clipboard from `areas` on `sheet` (Milestone B7c
    /// refactor of what was `Stmt::RangeCopy`'s inline body) — shared by
    /// the literal-address `Stmt::RangeCopy` (`sheet` is always
    /// `self.0.active_sheet`) and the new object-variable
    /// `Stmt::RangeObjectCopy` (`sheet` is the variable's own captured
    /// sheet, which may differ from the currently active one — see
    /// `read_range_ref_value`'s doc for why that's correct VBA behavior).
    /// `cells`'s "first area only, and only when `areas.len() == 1`" shape
    /// is UNCHANGED from Milestone B7a (an existing test asserts it);
    /// `area_cells` is new — every area's cells, always populated, feeding
    /// item 5's multi-area Paste.
    pub(super) fn copy_areas_to_clipboard(
        &mut self,
        sheet: String,
        areas: Vec<Rect>,
        source_addr: String,
    ) {
        // Areas that share their columns and don't overlap (the visible rows
        // of a filtered list, `SpecialCells(xlCellTypeVisible)`) copy as one
        // block with the rows closed up, as in Excel.
        let areas = if areas.len() > 1
            && areas
                .iter()
                .all(|a| a.start_col == areas[0].start_col && a.end_col == areas[0].end_col)
        {
            let mut sorted = areas.clone();
            sorted.sort_by_key(|a| a.start_row);
            let disjoint = sorted
                .windows(2)
                .all(|pair| pair[0].end_row < pair[1].start_row);
            if disjoint {
                return self.copy_stacked_rows_to_clipboard(sheet, sorted, source_addr);
            }
            areas
        } else {
            areas
        };
        let empty = CellMap::new();
        let sheet_cells = self.0.xl.sheets.get(&sheet).unwrap_or(&empty);
        let get = |row: u32, col: u32| -> Variant {
            sheet_cells
                .get(&(row, col))
                .map(|c| c.value.clone())
                .unwrap_or(Variant::Empty)
        };
        let first = areas[0];
        let snapshot = |a: &Rect| -> Vec<Vec<Variant>> {
            // Whole rows or columns are kept only as far as they hold
            // anything: `rows`/`cols` still say how big the copy is.
            let (mut end_row, mut end_col) = (a.end_row, a.end_col);
            if areas.len() == 1 && is_whole_lines(a) {
                (end_row, end_col) = (a.start_row - 1, a.start_col - 1);
                for (&(row, col), _) in
                    sheet_cells.iter_in((a.start_row, a.start_col), (a.end_row, a.end_col))
                {
                    end_row = end_row.max(row);
                    end_col = end_col.max(col);
                }
            }
            (a.start_row..=end_row)
                .map(|r| (a.start_col..=end_col).map(|c| get(r, c)).collect())
                .collect()
        };
        let area_cells: Vec<Vec<Vec<Variant>>> = areas.iter().map(snapshot).collect();
        let cells = if areas.len() == 1 {
            area_cells[0].clone()
        } else {
            Vec::new()
        };
        let metadata = areas
            .iter()
            .map(|&area| self.copy_cell_metadata(&sheet, area))
            .collect();
        let column_widths = (first.start_col..=first.end_col)
            .map(|col| self.column_width_on_sheet(&sheet, col))
            .collect();
        self.0.xl.clipboard = Some(ClipboardState {
            source_addr,
            src_sheet: sheet,
            rows: first.rows(),
            cols: first.cols(),
            cells,
            span: self
                .0
                .vba
                .current_span
                .unwrap_or(SourceSpan { start: 0, end: 0 }),
            areas,
            area_cells,
            metadata,
            column_widths,
        });
    }

    /// `copy_areas_to_clipboard` for row bands sharing their columns: the
    /// clipboard holds one rectangle of every band's rows, top to bottom.
    pub(super) fn copy_stacked_rows_to_clipboard(
        &mut self,
        sheet: String,
        bands: Vec<Rect>,
        source_addr: String,
    ) {
        let empty = CellMap::new();
        let sheet_cells = self.0.xl.sheets.get(&sheet).unwrap_or(&empty);
        let first = bands[0];
        let cells: Vec<Vec<Variant>> = bands
            .iter()
            .flat_map(|band| band.start_row..=band.end_row)
            .map(|row| {
                (first.start_col..=first.end_col)
                    .map(|col| {
                        sheet_cells
                            .get(&(row, col))
                            .map(|c| c.value.clone())
                            .unwrap_or(Variant::Empty)
                    })
                    .collect()
            })
            .collect();
        let rows = cells.len() as u32;
        let block = Rect {
            start_row: first.start_row,
            start_col: first.start_col,
            end_row: first.start_row + rows - 1,
            end_col: first.end_col,
        };
        let mut metadata = CopiedCells::new();
        let mut offset = 0;
        for band in bands {
            metadata.extend(
                self.copy_cell_metadata(&sheet, band)
                    .into_iter()
                    .map(|((r, c), cell)| ((r + offset, c), cell)),
            );
            offset += band.rows();
        }
        let column_widths = (first.start_col..=first.end_col)
            .map(|col| self.column_width_on_sheet(&sheet, col))
            .collect();
        self.0.xl.clipboard = Some(ClipboardState {
            source_addr,
            src_sheet: sheet,
            rows,
            cols: first.cols(),
            cells: cells.clone(),
            span: self
                .0
                .vba
                .current_span
                .unwrap_or(SourceSpan { start: 0, end: 0 }),
            areas: vec![block],
            area_cells: vec![cells],
            metadata: vec![metadata],
            column_widths,
        });
    }

    fn copy_cell_metadata(&self, sheet: &str, area: Rect) -> CopiedCells {
        let mut metadata = CopiedCells::new();
        let local = |(row, col)| {
            rect_has_cell(area, row, col).then(|| (row - area.start_row, col - area.start_col))
        };
        if let Some(cells) = self.0.xl.sheets.get(sheet)
            && (self.0.xl.formula_cells_present || !cells.opaque_errors.is_empty())
        {
            for (&(row, col), cell) in cells.iter_in(
                (area.start_row, area.start_col),
                (area.end_row, area.end_col),
            ) {
                let opaque_error = cells.opaque_errors.contains(&(row, col));
                if cell.formula.is_some() || opaque_error {
                    let target = metadata
                        .entry((row - area.start_row, col - area.start_col))
                        .or_default();
                    target.formula = cell
                        .formula
                        .as_ref()
                        .map(|formula| (row, col, formula.clone()));
                    target.array_formula = cells.array_formulas.contains(&(row, col));
                    target.opaque_error = opaque_error;
                }
            }
        }
        if let Some(styles) = self.0.xl.cell_style_indices.get(sheet) {
            for (&position, &style) in styles {
                if let Some(offset) = local(position) {
                    metadata.entry(offset).or_default().style_index = Some(style);
                }
            }
        }
        if let Some(formats) = self.0.xl.cell_number_formats.get(sheet) {
            for (&position, format) in formats {
                if let Some(offset) = local(position) {
                    metadata.entry(offset).or_default().number_format = Some(format.clone());
                }
            }
        }
        if let Some(formats) = self.0.xl.pending_number_formats.get(sheet) {
            for (&position, format) in formats {
                if let Some(offset) = local(position) {
                    metadata.entry(offset).or_default().pending_number_format =
                        Some(format.clone());
                }
            }
        }
        if let Some(styles) = self.0.xl.pending_style_attrs.get(sheet) {
            for (&position, style) in styles {
                if let Some(offset) = local(position) {
                    metadata.entry(offset).or_default().style_attributes = Some(style.clone());
                }
            }
        }
        if let Some(rich) = self.0.xl.rich_text_cells.get(sheet) {
            for (&position, text) in rich {
                if let Some(offset) = local(position) {
                    metadata.entry(offset).or_default().rich = Some(text.clone());
                }
            }
        }
        metadata
    }

    pub(super) fn paste_options(&mut self, args: &[Expr]) -> Result<PasteOptions, String> {
        let values = self.chain_args(
            args,
            &["paste", "operation", "skipblanks", "transpose"],
            "PasteSpecial",
        )?;
        let number = |value: &Option<Variant>, default| -> Result<f64, String> {
            value
                .as_ref()
                .map(to_f64)
                .transpose()
                .map(|n| n.unwrap_or(default))
        };
        let content = match number(&values[0], -4104.0)? {
            -4104.0 => PasteContent::All,
            -4163.0 => PasteContent::Values,
            -4123.0 => PasteContent::Formulas,
            -4122.0 => PasteContent::Formats,
            8.0 => PasteContent::ColumnWidths,
            11.0 => PasteContent::FormulasAndNumberFormats,
            12.0 => PasteContent::ValuesAndNumberFormats,
            code => return Err(format!("PasteSpecial: unsupported Paste type {code}")),
        };
        let operation = match number(&values[1], -4142.0)? {
            -4142.0 => PasteOperation::None,
            2.0 => PasteOperation::Add,
            3.0 => PasteOperation::Subtract,
            4.0 => PasteOperation::Multiply,
            5.0 => PasteOperation::Divide,
            code => return Err(format!("PasteSpecial: unsupported Operation {code}")),
        };
        Ok(PasteOptions {
            content,
            operation,
            skip_blanks: values[2].as_ref().is_some_and(is_truthy),
            transpose: values[3].as_ref().is_some_and(is_truthy),
        })
    }

    /// Checks the 3 merged-cell-conflict cases for a Paste (Milestone
    /// B6c2), called once from `do_paste` after the destination
    /// anchor/fill dimensions are known — common to both its range- and
    /// single-cell-destination branches. Unconditional in every mode that
    /// executes the macro, same precedent as the shape-mismatch/
    /// protection checks above it.
    #[allow(clippy::too_many_arguments)]
    pub(super) fn check_merge_conflicts(
        &mut self,
        dest_sheet: &str,
        dest_addr: &str,
        anchor_row: u32,
        anchor_col: u32,
        fill_rows: u32,
        fill_cols: u32,
        clip: &ClipboardState,
        transpose: bool,
    ) -> Result<(), String> {
        let dest_rect = (
            (anchor_row, anchor_col),
            (anchor_row + fill_rows - 1, anchor_col + fill_cols - 1),
        );
        let dest_merges: Vec<MergeRect> = self
            .0
            .xl
            .merged_ranges
            .get(dest_sheet)
            .cloned()
            .unwrap_or_default();

        // 1. Anchor cell is a covered (non-top-left) cell of an existing
        // merge — applies regardless of destination shape.
        let anchor_point = ((anchor_row, anchor_col), (anchor_row, anchor_col));
        for &m in &dest_merges {
            if rect_contains(m, anchor_point) && m.0 != (anchor_row, anchor_col) {
                self.0.vba.last_resolution_failure =
                    Some(ResolutionFailureKind::PasteIntoNonAnchorMergedCell {
                        dest_addr: dest_addr.to_string(),
                        dest_sheet: dest_sheet.to_string(),
                        merged_range: m,
                        copy_span: Some(clip.span),
                    });
                return Err(
                    "Paste error: destination cell is inside a merged range but isn't its top-left cell"
                        .to_string(),
                );
            }
        }

        // 2. Destination range partially overlaps one or more merges — a
        // single-cell destination can't "partially" overlap anything (case
        // 1 above already covers landing inside one), so this only applies
        // to a genuinely multi-cell destination.
        if fill_rows > 1 || fill_cols > 1 {
            let conflicts: Vec<_> = dest_merges
                .iter()
                .copied()
                .filter(|&m| rects_overlap(dest_rect, m) && !rect_contains(dest_rect, m))
                .collect();
            if !conflicts.is_empty() {
                self.0.vba.last_resolution_failure =
                    Some(ResolutionFailureKind::PastePartialMergedRange {
                        dest_addr: dest_addr.to_string(),
                        dest_sheet: dest_sheet.to_string(),
                        conflicts,
                        copy_span: Some(clip.span),
                    });
                return Err(
                    "Paste error: destination partially overlaps a merged range".to_string()
                );
            }
        }

        // 3. Source and destination merge layouts differ — only meaningful
        // when the source itself has a real shape to compare against.
        let single_cell_source = clip.rows == 1 && clip.cols == 1;
        if !single_cell_source
            && let Some(src_rect @ ((sr1, sc1), _)) = self.resolve_range_addr(&clip.source_addr)
        {
            let src_merges: Vec<MergeRect> = self
                .0
                .xl
                .merged_ranges
                .get(&clip.src_sheet)
                .cloned()
                .unwrap_or_default();

            let mut src_rel: Vec<MergeRect> = src_merges
                .iter()
                .filter(|&&m| rect_contains(src_rect, m))
                .map(|&((r1, c1), (r2, c2))| ((r1 - sr1, c1 - sc1), (r2 - sr1, c2 - sc1)))
                .collect();
            src_rel.sort();

            let mut dest_rel: Vec<MergeRect> = dest_merges
                .iter()
                .filter(|&&m| rect_contains(dest_rect, m))
                .map(|&((r1, c1), (r2, c2))| {
                    let (rr1, rc1) = (r1 - anchor_row, c1 - anchor_col);
                    let (rr2, rc2) = (r2 - anchor_row, c2 - anchor_col);
                    if transpose {
                        ((rc1, rr1), (rc2, rr2))
                    } else {
                        ((rr1, rc1), (rr2, rc2))
                    }
                })
                .collect();
            dest_rel.sort();

            if src_rel != dest_rel {
                let conflicts: Vec<MergeRect> = dest_merges
                    .iter()
                    .copied()
                    .filter(|&m| rect_contains(dest_rect, m))
                    .collect();
                self.0.vba.last_resolution_failure =
                    Some(ResolutionFailureKind::PasteMergeLayoutMismatch {
                        source_addr: clip.source_addr.clone(),
                        source_sheet: clip.src_sheet.clone(),
                        dest_addr: dest_addr.to_string(),
                        dest_sheet: dest_sheet.to_string(),
                        conflicts,
                        copy_span: Some(clip.span),
                    });
                return Err("Paste error: source and destination merge layouts differ".to_string());
            }
        }

        Ok(())
    }

    /// Pastes the current clipboard into `dest_addr` — shared by
    /// `Stmt::RangePaste`, `Stmt::SheetRangePaste`, and `Stmt::RangeCopy`'s
    /// immediate `Destination:=` form (Milestone B6b). A missing clipboard
    /// (no prior `.Copy`, or `Application.CutCopyMode` cleared since) and a
    /// destination range whose shape doesn't match the clipboard's (after
    /// accounting for `transpose`) are both unconditional hard errors, in
    /// every mode — real Excel raises Error 1004 for these regardless of
    /// any error-handling state, so this is a fidelity improvement, not a
    /// gated diagnostic-only behavior (see the B6b plan's "Key decision").
    /// Two cases are never shape-checked, matching real Excel: a single
    /// destination *cell* (no `:`) auto-expands from the anchor, and a
    /// single-*cell source* fills an explicit destination range of any size
    /// (real Excel's well-known "paste one value into many cells" fill
    /// behavior — a destination range that's an exact multiple of a
    /// multi-cell source, i.e. tiling, is a rarer sibling left unmodeled).
    /// Once the anchor/fill dimensions are settled, `check_merge_conflicts`
    /// (Milestone B6c2) applies the same unconditional-hard-error treatment
    /// to merged-cell conflicts — same reasoning, same precedent.
    pub(super) fn do_paste(
        &mut self,
        dest_addr: &str,
        options: PasteOptions,
    ) -> Result<(), String> {
        let transpose = options.transpose;
        let active = self.0.active_sheet.clone();
        self.check_sheet_not_protected(&active, &active)?;
        let mut clip = match &self.0.xl.clipboard {
            Some(c) => c.clone(),
            None => {
                self.0.vba.last_resolution_failure =
                    Some(ResolutionFailureKind::PasteWithoutCopy {
                        dest_addr: dest_addr.to_string(),
                    });
                return Err("Paste error: Clipboard is empty".to_string());
            }
        };

        let refresh_values = matches!(
            options.content,
            PasteContent::Values | PasteContent::ValuesAndNumberFormats
        ) || options.operation != PasteOperation::None;
        if refresh_values {
            self.refresh_copied_formula_values(&mut clip)?;
        }
        // Milestone B7a: multi-area foundation. Only taken when source or
        // destination unambiguously parses to more than one area; an
        // unparseable destination or a single-area-only paste falls
        // through untouched to the existing logic below.
        let dest_areas_probe = self.resolve_multi_area_addr(dest_addr);
        let is_multi_area =
            clip.areas.len() > 1 || dest_areas_probe.as_ref().is_some_and(|d| d.len() > 1);
        if is_multi_area {
            // Milestone B7c item 5: the one multi-area paste shape that's
            // now actually executed rather than only diagnosed — source
            // and destination both multi-area, with the same `Areas.Count`
            // and matching per-area shapes (pairwise, in order). Every
            // other multi-area shape (count/shape mismatch, or either side
            // single-area) stays diagnose-only exactly as in B7a — see
            // `multi_area_paste_failure`'s doc comment.
            //
            // `transpose` isn't modeled for this shape (real Excel's own
            // per-area transpose semantics aren't obviously well-defined
            // either) — `&& !transpose` below is load-bearing, not
            // cosmetic: without it, a `Transpose:=True` multi-area paste
            // would silently write UN-transposed data instead of either
            // transposing or erroring, trading a loud pre-existing failure
            // for a silently wrong answer. With it, that case still falls
            // through to `multi_area_paste_failure` below, unchanged.
            //
            // This path also skips `check_merge_conflicts` (unlike the
            // single-area path below it) — merged-cell conflicts aren't
            // checked for a multi-area destination. `check_sheet_not_
            // protected` above still applies.
            if let Some(dest_areas) = dest_areas_probe.clone()
                && clip.areas.len() > 1
                && !transpose
                && dest_areas.len() == clip.areas.len()
                && clip
                    .areas
                    .iter()
                    .zip(dest_areas.iter())
                    .all(|(s, d)| s.rows() == d.rows() && s.cols() == d.cols())
            {
                if options.content == PasteContent::ColumnWidths {
                    return Err("PasteSpecial: column widths require a single area".into());
                }
                for (i, &dest) in dest_areas.iter().enumerate() {
                    self.paste_block(
                        PasteBlock {
                            values: &clip.area_cells[i],
                            metadata: &clip.metadata[i],
                            dest,
                            fill_one: false,
                            sparse: false,
                        },
                        options,
                    );
                }
                self.refresh_formulas_for_read()?;
                for area in dest_areas {
                    self.dispatch_worksheet_change_after_range_write(&active, area)?;
                }
                return Ok(());
            }
            return Err(self.multi_area_paste_failure(&clip, dest_addr, dest_areas_probe));
        }

        let single_cell_source = clip.rows == 1 && clip.cols == 1;
        let (expected_rows, expected_cols) = if transpose {
            (clip.cols, clip.rows)
        } else {
            (clip.rows, clip.cols)
        };
        let (anchor_row, anchor_col, fill_rows, fill_cols) = if dest_addr.contains(':') {
            let ((r1, c1), (r2, c2)) = self
                .resolve_range_addr(dest_addr)
                .ok_or_else(|| format!("Paste error: invalid destination range '{}'", dest_addr))?;
            let dest_rows = r2 - r1 + 1;
            let dest_cols = c2 - c1 + 1;
            if !single_cell_source && (dest_rows != expected_rows || dest_cols != expected_cols) {
                self.0.vba.last_resolution_failure =
                    Some(ResolutionFailureKind::PasteShapeMismatch {
                        source_addr: clip.source_addr.clone(),
                        source_rows: clip.rows,
                        source_cols: clip.cols,
                        dest_addr: dest_addr.to_string(),
                        dest_rows,
                        dest_cols,
                        dest_row1: r1,
                        dest_col1: c1,
                        transpose,
                        copy_span: Some(clip.span),
                    });
                return Err(format!(
                    "Paste error: shape mismatch (source {}x{}, destination {}x{})",
                    expected_rows, expected_cols, dest_rows, dest_cols
                ));
            }
            (r1, c1, dest_rows, dest_cols)
        } else {
            let (r, c) = parse_cell_addr(dest_addr).ok_or_else(|| {
                format!("Paste error: invalid destination address '{}'", dest_addr)
            })?;
            (r, c, expected_rows, expected_cols)
        };
        if anchor_row.saturating_add(fill_rows - 1) > MAX_WORKSHEET_ROW
            || anchor_col.saturating_add(fill_cols - 1) > MAX_WORKSHEET_COLUMN
        {
            return Err("Paste error: destination extends beyond the worksheet".into());
        }
        self.check_merge_conflicts(
            &active, dest_addr, anchor_row, anchor_col, fill_rows, fill_cols, &clip, transpose,
        )?;
        let dest = Rect {
            start_row: anchor_row,
            start_col: anchor_col,
            end_row: anchor_row + fill_rows - 1,
            end_col: anchor_col + fill_cols - 1,
        };
        if options.content == PasteContent::ColumnWidths {
            if transpose {
                return Err("PasteSpecial: column widths cannot be transposed".into());
            }
            for col in 0..fill_cols {
                let at = anchor_col + col;
                let src = if single_cell_source { 0 } else { col as usize };
                self.set_column_width_on_sheet(&active, at, at, clip.column_widths[src]);
            }
            return self.dispatch_worksheet_change_after_range_write(&active, dest);
        }
        self.paste_block(
            PasteBlock {
                values: if refresh_values {
                    &clip.area_cells[0]
                } else {
                    &clip.cells
                },
                metadata: &clip.metadata[0],
                dest,
                fill_one: single_cell_source,
                sparse: !single_cell_source && is_whole_lines(&clip.areas[0]),
            },
            options,
        );
        self.refresh_formulas_for_read()?;
        self.dispatch_worksheet_change_after_range_write(&active, dest)
    }

    fn refresh_copied_formula_values(&mut self, clip: &mut ClipboardState) -> Result<(), String> {
        if !clip
            .metadata
            .iter()
            .any(|area| area.values().any(|cell| cell.formula.is_some()))
        {
            return Ok(());
        }
        self.refresh_formulas_for_read()?;
        let Some(cells) = self.0.xl.sheets.get(&clip.src_sheet) else {
            return Ok(());
        };
        for (values, metadata) in clip.area_cells.iter_mut().zip(&clip.metadata) {
            for (&(r, c), source) in metadata {
                let Some((row, col, formula)) = &source.formula else {
                    continue;
                };
                if let Some(cell) = cells.get(&(*row, *col))
                    && cell.formula.as_deref() == Some(formula)
                    && let Some(value) = values
                        .get_mut(r as usize)
                        .and_then(|line| line.get_mut(c as usize))
                {
                    *value = cell.value.clone();
                }
            }
        }
        Ok(())
    }

    fn paste_block(&mut self, block: PasteBlock<'_>, options: PasteOptions) {
        let sheet = self.0.active_sheet.clone();
        let dest = block.dest;
        let (height, width) = (dest.rows(), dest.cols());
        let empty = Variant::Empty;
        let no_meta = CopiedCell::default();
        let source_position = |r, c| {
            if block.fill_one {
                (0, 0)
            } else if options.transpose {
                (c, r)
            } else {
                (r, c)
            }
        };
        let paste = |vm: &mut Self, r: u32, c: u32| {
            let (sr, sc) = source_position(r, c);
            let value = block
                .values
                .get(sr as usize)
                .and_then(|row| row.get(sc as usize))
                .unwrap_or(&empty);
            let meta = block.metadata.get(&(sr, sc)).unwrap_or(&no_meta);
            if options.skip_blanks && matches!(value, Variant::Empty) && meta.formula.is_none() {
                return;
            }
            vm.paste_cell(
                &sheet,
                (dest.start_row + r, dest.start_col + c),
                value,
                meta,
                options,
            );
        };
        if block.sparse {
            // Preserve the sparse whole-row/column path. Include decorated
            // blanks and occupied destination cells that need clearing.
            let mut positions = std::collections::BTreeSet::new();
            for (&position, _) in self.cells().iter_in(
                (dest.start_row, dest.start_col),
                (dest.end_row, dest.end_col),
            ) {
                positions.insert((position.0 - dest.start_row, position.1 - dest.start_col));
            }
            for (r, row) in block.values.iter().enumerate() {
                for (c, value) in row.iter().enumerate() {
                    if !matches!(value, Variant::Empty) {
                        positions.insert(source_position(r as u32, c as u32));
                    }
                }
            }
            positions.extend(block.metadata.keys().map(|&(r, c)| source_position(r, c)));
            for (r, c) in positions {
                if r < height && c < width {
                    paste(self, r, c);
                }
            }
        } else if self.is_plain_paste(&sheet, dest, &block, options) {
            // Values only, with nothing per cell to carry over or clear:
            // write the block with one `cells_mut` instead of cell by cell.
            let cells = self.cells_mut();
            for r in 0..height {
                for c in 0..width {
                    let (sr, sc) = source_position(r, c);
                    let value = block
                        .values
                        .get(sr as usize)
                        .and_then(|row| row.get(sc as usize))
                        .unwrap_or(&empty);
                    if options.skip_blanks && matches!(value, Variant::Empty) {
                        continue;
                    }
                    let at = (dest.start_row + r, dest.start_col + c);
                    cells.insert(
                        at,
                        CellContent {
                            formula: None,
                            value: value.clone(),
                        },
                    );
                }
            }
        } else {
            for r in 0..height {
                for c in 0..width {
                    paste(self, r, c);
                }
            }
        }
        if !matches!(
            options.content,
            PasteContent::Formats | PasteContent::ColumnWidths
        ) {
            self.invalidate_formula_results();
        }
    }

    /// Whether pasting `block` into `dest` only stores values: no formulas,
    /// formats, styles or rich text on either side, and no arithmetic.
    fn is_plain_paste(
        &self,
        sheet: &str,
        dest: Rect,
        block: &PasteBlock<'_>,
        options: PasteOptions,
    ) -> bool {
        fn none_in<T>(map: &HashMap<String, T>, sheet: &str, empty: fn(&T) -> bool) -> bool {
            map.get(sheet).is_none_or(empty)
        }
        let xl = &self.0.xl;
        matches!(options.content, PasteContent::All | PasteContent::Values)
            && options.operation == PasteOperation::None
            && block.metadata.is_empty()
            && xl.sheets.get(sheet).is_some_and(|cells| {
                cells.array_formulas.is_empty() && cells.opaque_errors.is_empty()
            })
            && none_in(&xl.formula_ast_cache, sheet, |m| m.is_empty())
            && none_in(&xl.rich_text_cells, sheet, |m| m.is_empty())
            // `Values` leaves the destination's formatting alone.
            && (options.content == PasteContent::Values
                || (none_in(&xl.cell_style_indices, sheet, |m| m.is_empty())
                    && none_in(&xl.pending_style_attrs, sheet, |m| m.is_empty())
                    && none_in(&xl.pending_style_copies, sheet, |m| m.is_empty())
                    && none_in(&xl.cell_number_formats, sheet, |m| m.is_empty())
                    && none_in(&xl.pending_number_formats, sheet, |m| m.is_empty())))
            && dest.rows() > 1
    }

    fn paste_cell(
        &mut self,
        sheet: &str,
        at: (u32, u32),
        value: &Variant,
        meta: &CopiedCell,
        options: PasteOptions,
    ) {
        use PasteContent::*;
        let (row, col) = at;
        if matches!(options.content, All | Formats) {
            replace_pasted_style(
                &mut self.0.xl.cell_style_indices,
                sheet,
                at,
                meta.style_index,
            );
            replace_pasted_style(
                &mut self.0.xl.pending_style_attrs,
                sheet,
                at,
                meta.style_attributes.clone(),
            );
            replace_pasted_style(&mut self.0.xl.pending_style_copies, sheet, at, None);
            replace_pasted_style(
                &mut self.0.xl.cell_number_formats,
                sheet,
                at,
                meta.number_format.clone(),
            );
            replace_pasted_style(
                &mut self.0.xl.pending_number_formats,
                sheet,
                at,
                meta.pending_number_format.clone(),
            );
        } else if matches!(
            options.content,
            ValuesAndNumberFormats | FormulasAndNumberFormats
        ) {
            let source_format = meta.number_format.as_deref().unwrap_or("General");
            let target_format = self
                .sheet_cell_number_format(sheet, row, col)
                .unwrap_or("General");
            if source_format != target_format {
                self.set_number_format_on_sheet(sheet, row, col, row, col, source_format);
            }
        }
        if matches!(options.content, Formats | ColumnWidths) {
            return;
        }
        let (value, formula) = if options.operation != PasteOperation::None {
            let current = self
                .cells()
                .get(&at)
                .map(|cell| &cell.value)
                .unwrap_or(&Variant::Empty);
            (pasted_arithmetic(current, value, options.operation), None)
        } else {
            let formula = if matches!(options.content, All | Formulas | FormulasAndNumberFormats) {
                meta.formula.as_ref().map(|(source_row, source_col, text)| {
                    let rewritten = if options.transpose {
                        formula::transpose_formula_for_paste(text, (*source_row, *source_col), at)
                    } else {
                        formula::offset_relative_references(
                            text,
                            i64::from(row) - i64::from(*source_row),
                            i64::from(col) - i64::from(*source_col),
                        )
                    };
                    rewritten.ok().flatten().unwrap_or_else(|| text.clone())
                })
            } else {
                None
            };
            (value.clone(), formula)
        };
        self.0.xl.formula_cells_present |= formula.is_some();
        let array_formula = formula.is_some() && meta.array_formula;
        let cells = self.cells_mut();
        cells.insert(at, CellContent { formula, value });
        if array_formula {
            cells.array_formulas.insert(at);
        } else {
            cells.array_formulas.remove(&at);
        }
        if meta.opaque_error && options.operation == PasteOperation::None {
            cells.opaque_errors.insert(at);
        }
        let rich = if options.content == All && options.operation == PasteOperation::None {
            meta.rich.clone()
        } else {
            None
        };
        replace_pasted_style(&mut self.0.xl.rich_text_cells, sheet, at, rich);
        if let Some(cache) = self.0.xl.formula_ast_cache.get_mut(sheet) {
            cache.remove(&at);
        }
    }

    /// Classifies a multi-area Copy/Paste and returns the matching error
    /// message — never returns success. Called only once `do_paste` has
    /// already established that source or destination has more than one
    /// area *and* (Milestone B7c item 5) that the shape isn't the one
    /// matching-`Areas.Count`-and-per-area-shape case `do_paste` now
    /// executes directly instead of calling this.
    ///
    /// `dest_areas` is `None` when the destination address itself didn't
    /// resolve (malformed, or a named-range miss) — that's a plain invalid-
    /// address error, same message pre-B7a callers already saw, not a
    /// multi-area classification.
    pub(super) fn multi_area_paste_failure(
        &mut self,
        clip: &ClipboardState,
        dest_addr: &str,
        dest_areas: Option<Vec<Rect>>,
    ) -> String {
        let source_areas = clip.areas.clone();
        let dest_areas = match dest_areas {
            Some(d) => d,
            None => {
                return format!("Paste error: invalid destination range '{}'", dest_addr);
            }
        };

        if source_areas.len() > 1 && dest_areas.len() == 1 {
            let count = source_areas.len();
            self.0.vba.last_resolution_failure =
                Some(ResolutionFailureKind::MultiAreaToSingleAreaPaste {
                    source_areas,
                    destination_areas: dest_areas,
                });
            return format!(
                "Paste error: source has {} disjoint areas but the destination is a single area",
                count
            );
        }

        if source_areas.len() > 1 && dest_areas.len() > 1 {
            if source_areas.len() != dest_areas.len() {
                let (src_count, dst_count) = (source_areas.len(), dest_areas.len());
                self.0.vba.last_resolution_failure =
                    Some(ResolutionFailureKind::MultiAreaCountMismatch {
                        source_areas,
                        destination_areas: dest_areas,
                    });
                return format!(
                    "Paste error: source has {} areas but destination has {} areas",
                    src_count, dst_count
                );
            }
            for (i, (s, d)) in source_areas.iter().zip(dest_areas.iter()).enumerate() {
                if s.rows() != d.rows() || s.cols() != d.cols() {
                    let (area_index, source_area, destination_area) = (i + 1, *s, *d);
                    let (sr, sc, dr, dc) = (s.rows(), s.cols(), d.rows(), d.cols());
                    self.0.vba.last_resolution_failure =
                        Some(ResolutionFailureKind::MultiAreaShapeMismatch {
                            area_index,
                            source_area,
                            destination_area,
                        });
                    return format!(
                        "Paste error: area {} shape mismatch (source {}x{}, destination {}x{})",
                        area_index, sr, sc, dr, dc
                    );
                }
            }
        }

        // Nothing structurally wrong, but not the one shape `do_paste`
        // executes directly (a single-area source into a multi-area
        // destination, or the reverse) — see `MultiAreaPasteUnsupported`'s
        // doc comment.
        self.0.vba.last_resolution_failure =
            Some(ResolutionFailureKind::MultiAreaPasteUnsupported {
                source_areas,
                destination_areas: dest_areas,
            });
        "Paste error: multi-area paste is not yet supported by elixcee (diagnosed, not executed)"
            .to_string()
    }
}

/// Whether `area` is whole rows or whole columns (`Rows(2)`, `Columns("A:C")`).
fn is_whole_lines(area: &Rect) -> bool {
    (area.start_col == 1 && area.end_col == MAX_WORKSHEET_COLUMN)
        || (area.start_row == 1 && area.end_row == MAX_WORKSHEET_ROW)
}
