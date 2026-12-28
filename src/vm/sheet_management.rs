//! Worksheet properties, array bounds, remove, delete and rename sheet.

use super::*;

impl Vm {
    /// Resolves a sheet-identifying `Expr` — a string name, a 1-based
    /// numeric index, or a `Workbooks(...).Worksheets(...)` qualifier — to
    /// `(key, display)`: the lowercase key used to index `self.sheets`, and
    /// the human-readable form to show in evidence/error messages (the
    /// as-written name, or the numeric index as a string). Both the
    /// numeric-index and `Workbooks(...)` forms are new in Milestone B6a, so
    /// unlike plain-name lookups there is no pre-B6a lenient behavior to
    /// preserve for them: a workbook mismatch or an out-of-range index is
    /// always a hard error (evidence recorded via `last_resolution_failure`),
    /// in every mode, not just `strict_resolution`.
    ///
    /// The returned key is **not** guaranteed to exist in `self.sheets` for
    /// a plain-name lookup — each of the four sheet-access call sites
    /// (`SheetCellRead`/`SheetRangeRead`/`SheetCellWrite`/`SheetRangeWrite`)
    /// checks that separately via `check_strict_sheet_exists`, since each
    /// has its own pre-B6a fallback (auto-vivify on write, silent `Empty`
    /// on read) that only applies when `strict_resolution` is off.
    pub(super) fn resolve_sheet_expr(
        &mut self,
        sheet_expr: &Expr,
    ) -> Result<(String, String), String> {
        // `ActiveSheet` (Milestone B7c item 6) resolves directly to
        // `self.active_sheet` — it's already exactly the key/display pair
        // every other branch below is working to produce, and (unlike a
        // name/index lookup) it can't fail to resolve.
        if let Expr::ActiveSheetRef = sheet_expr {
            let key = self.active_sheet.clone();
            return Ok((key.clone(), key));
        }
        // `<var>.Range(...)`/`.Cells(...)` where `var` was `Set`-assigned a
        // Worksheet reference (Phase 2C item 7, e.g. `Set ws = ActiveSheet`)
        // — resolved against `object_variables` here, at runtime, since the
        // parser can't tell `ws` apart from an ordinary variable at parse
        // time (see `Expr::ObjectVarSheet`'s doc).
        if let Expr::ObjectVarSheet(name) = sheet_expr {
            return match self.object_variable_ref(name) {
                Some(ObjectRef::Worksheet(key)) => Ok((key.clone(), key)),
                Some(ObjectRef::Workbook | ObjectRef::HostWorkbook(_)) => Err(format!(
                    "'{}' is a Workbook object — use '{}.Worksheets(name)', not '.Range(...)'/'.Cells(...)' directly",
                    name, name
                )),
                Some(ObjectRef::Range(_)) => {
                    Err(format!("'{}' is a Range object, not a Worksheet", name))
                }
                Some(ObjectRef::Table(table)) => Err(format!(
                    "'{}' is a {} object, not a Worksheet",
                    name,
                    tables::table_type_name(&table)
                )),
                Some(ObjectRef::Rule(rule)) => Err(format!(
                    "'{}' is a {} object, not a Worksheet",
                    name,
                    range_rules::rule_type_name(&rule)
                )),
                Some(ObjectRef::AutoFilter(_)) => Err(format!(
                    "'{}' is an AutoFilter object, not a Worksheet",
                    name
                )),
                Some(ObjectRef::Sort(sort)) => Err(format!(
                    "'{}' is a {} object, not a Worksheet",
                    name,
                    range_sort::sort_type_name(&sort)
                )),
                Some(ObjectRef::Collection(_)) => Err(format!(
                    "'{}' is a Collection object, not a Worksheet",
                    name
                )),
                Some(ObjectRef::Dictionary(_)) => Err(format!(
                    "'{}' is a Dictionary object, not a Worksheet",
                    name
                )),
                Some(ObjectRef::Class(_)) => Err(format!(
                    "'{}' is a class-module object, not a Worksheet",
                    name
                )),
                Some(ObjectRef::Nothing) => Err(OBJECT_NOT_SET.to_string()),
                None => Err(format!("'{}' is Nothing — Set was never called", name)),
            };
        }
        if let Expr::Str(text) = sheet_expr
            && let Some(key) = text.strip_prefix(workbooks::SHEET_KEY_MARK)
        {
            return Ok((key.to_string(), self.sheet_display_name(key)));
        }
        if let Expr::WorkbookQualifiedSheet { workbook, sheet } = sheet_expr {
            let scope = match workbook.as_ref() {
                Expr::Var(name) if name == "thisworkbook" => Some(WorkbookScope::This),
                Expr::Var(name) if name == "activeworkbook" => Some(self.active_scope()),
                Expr::Var(name) => match self.object_variable_ref(name) {
                    Some(ObjectRef::Workbook) => Some(WorkbookScope::This),
                    Some(ObjectRef::HostWorkbook(index)) => Some(WorkbookScope::Host(index)),
                    Some(ObjectRef::Nothing) => return Err(OBJECT_NOT_SET.to_string()),
                    _ => None,
                },
                _ => None,
            };
            let scope = match scope {
                Some(scope) => Some(scope),
                None => {
                    let wb_val = self.eval_expr(workbook)?;
                    if self.workbook_matches(&wb_val) {
                        Some(WorkbookScope::This)
                    } else if self.xl.host_workbooks.is_empty() {
                        None
                    } else {
                        match self.workbook_by_item(&wb_val)? {
                            ObjectRef::HostWorkbook(index) => Some(WorkbookScope::Host(index)),
                            _ => Some(WorkbookScope::This),
                        }
                    }
                }
            };
            if let Some(scope) = scope {
                let value = self.eval_expr(sheet)?;
                return self.resolve_sheet_in_scope(scope, value);
            }
        }
        let plain = match sheet_expr {
            Expr::WorkbookQualifiedSheet { workbook, sheet } => {
                let wb_val = self.eval_expr(workbook)?;
                if !self.workbook_matches(&wb_val) {
                    let requested = vba_to_str(&wb_val);
                    let available = match &self.xl.loaded_workbook_name {
                        Some(n) => vec![n.clone()],
                        None => vec![],
                    };
                    let evidence = ResolutionEvidence {
                        expression: format!("Workbooks({})", requested),
                        requested: requested.clone(),
                        suggested: closest_match(&requested, &available),
                        available,
                    };
                    self.vba.last_resolution_failure =
                        Some(ResolutionFailureKind::WorkbookNotFound(evidence));
                    return Err(format!("Workbook '{}' not found", requested));
                }
                sheet.as_ref()
            }
            other => other,
        };

        let value = self.eval_expr(plain)?;
        let scope = self.active_scope();
        self.resolve_sheet_in_scope(scope, value)
    }

    /// A sheet name or 1-based tab index in ThisWorkbook.
    pub(crate) fn resolve_this_sheet_value(
        &mut self,
        value: Variant,
    ) -> Result<(String, String), String> {
        let val = match value {
            // `Worksheets(i)` with a Double loop counter or `CLng(...)`
            // result: a whole number is an index, as in Excel.
            Variant::Float(f) if f.fract() == 0.0 => Variant::Integer(f as i64),
            other => other,
        };
        match val {
            Variant::Integer(n) => {
                // Excel's tab order, not alphabetical order.
                let names = self.xl.sheet_order.clone();
                let idx = n - 1;
                if idx >= 0 && (idx as usize) < names.len() {
                    let key = names[idx as usize].clone();
                    Ok((key, n.to_string()))
                } else {
                    let evidence = ResolutionEvidence {
                        expression: format!("Worksheets({})", n),
                        requested: n.to_string(),
                        available: names,
                        suggested: None,
                    };
                    self.vba.last_resolution_failure =
                        Some(ResolutionFailureKind::WorksheetNotFound(evidence));
                    Err(format!("Sheet index {} not found", n))
                }
            }
            other => {
                let display = vba_to_str(&other);
                let key = display.to_lowercase();
                Ok((key, display))
            }
        }
    }

    pub(crate) fn sheet_display_name(&self, key: &str) -> String {
        self.xl
            .worksheet_origins
            .get(key)
            .and_then(|origin| origin.original_display_name.clone())
            .unwrap_or_else(|| key.to_string())
    }

    pub(super) fn eval_worksheet_property(
        &mut self,
        sheet: &Expr,
        property: &str,
    ) -> Result<Variant, String> {
        let (key, display) = self.resolve_sheet_expr(sheet)?;
        self.require_sheet_exists(&display, &key)?;
        match property {
            "name" => Ok(Variant::Str(self.sheet_display_name(&key).into())),
            "index" => match self.host_of_key(&key) {
                Some(index) => self.xl.host_workbooks[index].sheet_keys.iter(),
                None => self.xl.sheet_order.iter(),
            }
            .position(|candidate| candidate == &key)
            .map(|index| Variant::Integer(index as i64 + 1))
            .ok_or_else(|| format!("Sheet '{}' is missing from workbook order", display)),
            "visible" => Ok(Variant::Integer(
                match self.xl.sheet_states.get(&key).copied().unwrap_or_default() {
                    SheetState::Visible => -1,
                    SheetState::Hidden => 0,
                    SheetState::VeryHidden => 2,
                },
            )),
            "codename" => Ok(Variant::Str(self.sheet_code_name(&key).into())),
            "listobjects_count" => Ok(Variant::Integer(
                self.xl.tables.get(&key).map_or(0, Vec::len) as i64,
            )),
            _ => Err(format!(
                "Worksheet property '{}' is not implemented",
                property
            )),
        }
    }

    pub(super) fn set_worksheet_property(
        &mut self,
        sheet: &Expr,
        property: &str,
        value: &Expr,
    ) -> Result<(), String> {
        let (key, display) = self.resolve_sheet_expr(sheet)?;
        self.require_sheet_exists(&display, &key)?;
        if property == "name" {
            self.reject_host_structure_edit(&key, "renaming a sheet")?;
        }
        match property {
            "name" => {
                let new_name = vba_to_str(&self.eval_expr(value)?);
                self.rename_sheet(&key, &new_name)
            }
            "visible" => {
                let value = self.eval_expr(value)?;
                let state = match value {
                    Variant::Integer(-1) | Variant::Boolean(true) => SheetState::Visible,
                    Variant::Integer(0) | Variant::Boolean(false) => SheetState::Hidden,
                    Variant::Integer(2) => SheetState::VeryHidden,
                    other => {
                        return Err(format!(
                            "Worksheet.Visible requires xlSheetVisible, xlSheetHidden, or xlSheetVeryHidden; got {}",
                            vba_to_str(&other)
                        ));
                    }
                };
                if state != SheetState::Visible
                    && self.xl.sheet_states.get(&key).copied().unwrap_or_default()
                        == SheetState::Visible
                    && self
                        .xl
                        .sheets
                        .keys()
                        .filter(|candidate| {
                            self.xl
                                .sheet_states
                                .get(*candidate)
                                .copied()
                                .unwrap_or_default()
                                == SheetState::Visible
                        })
                        .count()
                        == 1
                {
                    return Err("Workbook must contain at least one visible worksheet".to_string());
                }
                if state != SheetState::Visible && self.active_sheet == key {
                    return Err("Cannot hide the active worksheet".to_string());
                }
                if state == SheetState::Visible {
                    self.xl.sheet_states.remove(&key);
                } else {
                    self.xl.sheet_states.insert(key, state);
                }
                Ok(())
            }
            "autofiltermode" => {
                let value = self.eval_expr(value)?;
                self.set_worksheet_autofilter_mode(&key, &value)
            }
            _ => Err(format!("Worksheet property '{}' is not writable", property)),
        }
    }

    pub(super) fn activate_worksheet(&mut self, sheet: &Expr) -> Result<(), String> {
        let (key, display) = self.resolve_sheet_expr(sheet)?;
        self.require_sheet_exists(&display, &key)?;
        if self.xl.sheet_states.get(&key).copied().unwrap_or_default() != SheetState::Visible {
            return Err(format!("Cannot activate hidden worksheet '{}'", display));
        }
        self.set_active_sheet(&key)
    }

    /// Records `ArrayIndexOutOfBounds` evidence and returns the same
    /// message string every array-access site has always returned — a pure
    /// addition (the error was already unconditionally hard, in every
    /// mode, before Milestone B6a), so existing callers/tests see byte-
    /// identical output. `vba_idx`/`lower` are the VBA-facing values (the
    /// index actually written in source, and the array's real lower bound
    /// — 0 for the UDT-array call sites, which don't track an explicit
    /// bound), so `lower`/`upper` here are elixcee's true bounds, not a
    /// fabricated always-0-based guess.
    pub(super) fn array_oob_error(
        &mut self,
        name: &str,
        vba_idx: i64,
        lower: i64,
        len: usize,
    ) -> String {
        self.vba.last_resolution_failure = Some(ResolutionFailureKind::ArrayIndexOutOfBounds {
            name: name.to_string(),
            index: vba_idx,
            lower,
            upper: lower + len as i64 - 1,
        });
        // Real VBA's runtime error 9 message, verbatim — no array
        // name/index/length embellishment, matching this codebase's own
        // established convention for other runtime errors (e.g. "Division
        // by zero" carries no extra detail either). The rich per-failure
        // detail this used to put inline is not lost: `diagnose`/
        // `diagnose-workbook` already read it from the structured
        // `last_resolution_failure` side channel set just above, not by
        // parsing this string — see docs/agent-contract.md's own note that
        // `message` is free text, not a stable/matchable field.
        "Subscript out of range".to_string()
    }

    /// Same idea as `array_oob_error`, for a real (possibly multi-dim)
    /// `VbaArray` subscript failure: records evidence for the first
    /// dimension whose index is actually out of range, and returns
    /// "Subscript out of range" either way. A wrong subscript *count*
    /// (`arr(1)` on a 2-D array) has no single out-of-range dimension to
    /// report — `ArrayIndexOutOfBounds` evidence has no shape for that
    /// failure mode — so evidence is explicitly cleared for that case
    /// rather than left at whatever an earlier, unrelated operation set;
    /// the returned message is still correct, just without extra evidence.
    pub(super) fn vba_array_oob_error_for(
        &mut self,
        name: &str,
        indices: &[i64],
        bounds: &[ArrayBound],
    ) -> String {
        if indices.len() == bounds.len() {
            for (&sub, bound) in indices.iter().zip(bounds.iter()) {
                if sub < bound.lower || sub > bound.upper {
                    return self.array_oob_error(name, sub, bound.lower, bound.len() as usize);
                }
            }
        }
        self.vba.last_resolution_failure = None;
        "Subscript out of range".to_string()
    }

    /// Evaluates every dimension of a `Dim`/`ReDim` array declarator into
    /// real per-dimension bounds. Each dimension's explicit `lo To hi`
    /// supplies its own lower bound; a bare upper-bound expression defaults
    /// to `Option Base`'s value, independently per dimension (real VBA:
    /// `Option Base 1` followed by `Dim arr(3, 2)` means both dimensions
    /// start at 1, not just the first).
    pub(super) fn eval_array_bounds(
        &mut self,
        dims: &[ArrayDim],
    ) -> Result<Vec<ArrayBound>, String> {
        dims.iter()
            .map(|dim| {
                let lower = match &dim.lower {
                    Some(e) => to_f64(&self.eval_expr(e)?)? as i64,
                    None => self.vba.option_base,
                };
                let upper = to_f64(&self.eval_expr(&dim.upper)?)? as i64;
                Ok(ArrayBound { lower, upper })
            })
            .collect()
    }

    /// Evaluates `arr(i, j, ...)`-style subscript `Expr`s into the `i64`
    /// indices `VbaArray::get`/`set`/`linear_index` take.
    pub(super) fn eval_array_indices(&mut self, indices: &[Expr]) -> Result<Vec<i64>, String> {
        indices
            .iter()
            .map(|e| Ok(to_f64(&self.eval_expr(e)?)? as i64))
            .collect()
    }

    /// Evaluates `LBound`/`UBound`'s optional second (dimension) argument —
    /// 1 if omitted, matching real VBA's own default. Negative results clamp
    /// to 0 rather than erroring here — `VbaArray::lbound`/`ubound` already
    /// reject `dimension == 0` with the same "Subscript out of range" a
    /// too-large dimension gets, so there's no second error shape to keep
    /// consistent with.
    pub(super) fn array_func_dimension(&mut self, expr: Option<&Expr>) -> Result<usize, String> {
        let n = match expr {
            Some(e) => to_f64(&self.eval_expr(e)?)? as i64,
            None => 1,
        };
        Ok(n.max(0) as usize)
    }

    /// If `strict_resolution` is on and `key` doesn't name an existing
    /// sheet, records `WorksheetNotFound` evidence (with a "did you mean"
    /// suggestion, if any) and returns the matching error. Callers only
    /// invoke this when they're about to do something that pre-B6a leniency
    /// (auto-vivify on write / silent `Empty` on read) would otherwise paper
    /// over — see `resolve_sheet_expr`'s doc comment.
    pub(super) fn check_strict_sheet_exists(
        &mut self,
        requested: &str,
        key: &str,
    ) -> Result<(), String> {
        if self.strict_resolution && !self.xl.sheets.contains_key(key) {
            let available = self.sheet_names();
            let evidence = ResolutionEvidence {
                expression: format!("Worksheets(\"{}\")", requested),
                requested: requested.to_string(),
                suggested: closest_match(requested, &available),
                available,
            };
            self.vba.last_resolution_failure =
                Some(ResolutionFailureKind::WorksheetNotFound(evidence));
            return Err(format!("Sheet '{}' not found", requested));
        }
        Ok(())
    }

    /// Unconditional sheet-must-exist check (every mode, not gated behind
    /// `strict_resolution`) — used by `.Protect`/`.Unprotect` (Milestone
    /// B6c), which is a brand-new construct with no pre-existing lenient
    /// behavior to preserve, same reasoning as `WorkbookQualifiedSheet`'s
    /// mismatch check in `resolve_sheet_expr`.
    pub(super) fn require_sheet_exists(
        &mut self,
        requested: &str,
        key: &str,
    ) -> Result<(), String> {
        if !self.xl.sheets.contains_key(key) {
            let available = self.sheet_names();
            let evidence = ResolutionEvidence {
                expression: format!("Worksheets(\"{}\")", requested),
                requested: requested.to_string(),
                suggested: closest_match(requested, &available),
                available,
            };
            self.vba.last_resolution_failure =
                Some(ResolutionFailureKind::WorksheetNotFound(evidence));
            return Err(format!("Sheet '{}' not found", requested));
        }
        Ok(())
    }

    /// If `key` names a `.Protect`ed sheet, records `SheetProtected`
    /// evidence and returns the matching error — unconditional in every
    /// mode (Milestone B6c), since real Excel blocks any cell-content
    /// mutation on a protected sheet regardless of error-handling state,
    /// and nothing pre-existing relied on writes to a "protected" sheet
    /// succeeding (the concept didn't exist before this milestone).
    pub(super) fn check_sheet_not_protected(
        &mut self,
        key: &str,
        display: &str,
    ) -> Result<(), String> {
        if self.xl.protected_sheets.contains(key) {
            self.vba.last_resolution_failure = Some(ResolutionFailureKind::SheetProtected {
                sheet: display.to_string(),
            });
            return Err(format!("Cannot edit: sheet '{}' is protected", display));
        }
        Ok(())
    }

    /// The actual removal, shared by `Stmt::SheetsDelete` (`sheet` already resolved to
    /// `key`/`display` by `resolve_sheet_expr`) and `delete_sheet` below (GitHub #3) --
    /// one removal path so 0.10.0-D4's save-time reachability pruning, which keys off
    /// `self.sheets`/`self.sheet_order`, behaves identically regardless of which
    /// caller removed the sheet. Silently no-ops on `key == self.active_sheet` -- a
    /// pre-existing, deliberate limitation of the VBA path (real Excel allows deleting
    /// the active sheet and re-activates another one; this VM doesn't attempt that),
    /// preserved as-is rather than fixed as a side effect of this refactor.
    /// Deletes `key`'s cell map and cleans every other per-sheet `Vm` map that
    /// would otherwise keep a dead entry under the deleted sheet's old key --
    /// the delete-side counterpart to `rename_sheet`'s re-key list just above.
    /// `protected_sheets` needs no cleanup: `check_sheet_not_protected` above
    /// already rejects the call if `key` is a member, so it's guaranteed
    /// absent here, same reasoning `rename_sheet` uses for the same map.
    ///
    /// Deliberately does NOT clean `worksheet_origins`: unlike every other map
    /// here, it's consulted precisely BECAUSE a sheet is now gone --
    /// `deleted_sheet_prunable_parts` (`src/lib.rs`) diffs it against the
    /// current sheet list to find a deleted sheet's now-orphaned `.rels`
    /// targets, and `no_sheet_was_deleted` (`src/lib.rs`) does the same diff to
    /// decide whether `<definedNames>` must be dropped wholesale. Clearing the
    /// deleted sheet's entry would make both checks blind to the deletion.
    pub(super) fn remove_sheet(&mut self, key: &str, display: &str) -> Result<(), String> {
        self.reject_host_structure_edit(key, "deleting a sheet")?;
        self.check_sheet_not_protected(key, display)?;
        if key == self.active_sheet && self.xl.sheets.contains_key(key) {
            // Excel deletes the active sheet too and activates its right
            // neighbour (the left one for the last tab); a workbook must
            // keep at least one sheet.
            let position = self.xl.sheet_order.iter().position(|name| name == key);
            let neighbour = position.and_then(|index| {
                self.xl
                    .sheet_order
                    .get(index + 1)
                    .or_else(|| {
                        index
                            .checked_sub(1)
                            .and_then(|left| self.xl.sheet_order.get(left))
                    })
                    .cloned()
            });
            let Some(neighbour) = neighbour else {
                return Err("Method 'Delete' of object '_Worksheet' failed: a workbook must contain at least one sheet".to_string());
            };
            self.active_sheet = neighbour;
        }
        if key != self.active_sheet {
            self.xl.ooxml_structural_edit_dirty = true;
            self.xl.sheet_rename_only = false;
            self.xl
                .cell_tile_cache
                .lock()
                .expect("cell tile cache mutex poisoned")
                .remove(key);
            self.xl.sheets.remove(key);
            self.xl.next_append_rows.remove(key);
            self.xl.formula_ast_cache.remove(key);
            self.xl.sheet_order.retain(|n| n != key);
            // A deleted sheet inside a 3D span drops out of it.
            self.xl.workbook_formula_structure_dirty = true;
            self.xl.merged_ranges.remove(key);
            self.xl.sheet_visibility.remove(key);
            self.xl.cell_style_indices.remove(key);
            self.xl.cell_number_formats.remove(key);
            self.xl.pending_number_formats.remove(key);
            self.xl.pending_style_attrs.remove(key);
            self.xl.pending_style_copies.remove(key);
            self.xl.pending_row_styles.remove(key);
            self.xl.pending_column_styles.remove(key);
            self.xl.sheet_states.remove(key);
            self.xl.row_heights.remove(key);
            self.xl.column_widths.remove(key);
            self.xl.freeze_panes.remove(key);
            self.xl.hyperlink_edits.remove(key);
            self.xl.page_setups.remove(key);
            self.xl.tab_colors.remove(key);
            self.xl.sheet_protections.remove(key);
            self.xl.outlines.remove(key);
            self.xl.sheet_view_edits.remove(key);
            self.xl.page_breaks.remove(key);
            self.xl.rich_text_cells.remove(key);
            self.xl
                .added_names
                .retain(|name| name.local_sheet.as_deref() != Some(key));
            self.xl
                .removed_names
                .retain(|name| name.local_sheet.as_deref() != Some(key));
            self.xl.source_comments.remove(key);
            self.xl.comment_edits.remove(key);
            self.xl.new_conditional_formats.remove(key);
            self.xl.conditional_formats_cleared.remove(key);
            self.xl.new_images.remove(key);
            self.xl.new_charts.remove(key);
            self.xl.row_styles.remove(key);
            self.xl.column_styles.remove(key);
            self.xl.tables.remove(key);
            self.xl.sheet_code_names.remove(key);
            self.xl.selections.remove(key);
            self.xl.data_validations.remove(key);
            self.xl.conditional_format_ranges.remove(key);
            self.xl.comment_cells.remove(key);
            self.xl.data_validations_touched.remove(key);
            self.xl.autofilters.remove(key);
            self.xl.autofilters_touched.remove(key);
        }
        Ok(())
    }

    /// Deletes the sheet named `name` -- the direct counterpart to `ensure_sheet`'s
    /// create-on-demand, for a caller (Python's `delete_sheet()`) that isn't going
    /// through a VBA `Sheets(name).Delete` statement. Unlike the VBA path (whose sheet
    /// name comes from `resolve_sheet_expr`, which never validates existence itself --
    /// an existing, separate gap not touched here), this direct entry point DOES
    /// validate `name` exists first: a caller building a structural "delete this sheet"
    /// action wants a clear error on a typo, not `Sheets("Typo").Delete`'s pre-existing
    /// silent no-op. The removal itself is `remove_sheet`, shared with the VBA path.
    pub fn delete_sheet(&mut self, name: &str) -> Result<(), String> {
        let key = name.to_lowercase();
        self.require_sheet_exists(name, &key)?;
        self.remove_sheet(&key, name)
    }

    /// Renames a sheet, atomically re-keying all twenty-three lowercase-keyed per-sheet
    /// `Vm` maps that a rename can touch (`sheets`, `sheet_order`, `active_sheet`,
    /// `merged_ranges`, `sheet_visibility`, `cell_style_indices`,
    /// `cell_number_formats`, `pending_number_formats`, `pending_style_attrs`,
    /// `pending_style_copies` (0.15.0-C1), `pending_row_styles`, `pending_column_styles`
    /// (0.15.0-C2), `sheet_states`, `row_heights`, `column_widths`, `row_styles`,
    /// `column_styles`, `tables` (0.16.0-A1), `data_validations`,
    /// `data_validations_touched` (0.16.0-C), `autofilters`, `autofilters_touched`
    /// (0.16.0-B), `worksheet_origins`). Each gets one explicit
    /// remove+insert line rather than a generic "walk every map" helper: the maps
    /// have different value types, a truly generic helper needs a macro or
    /// trait-object indirection to cross that, and with exactly one call site a
    /// helper would save nothing. `remove_sheet` (just above) cleans the
    /// non-identity maps on delete, for the same reason -- `worksheet_origins` is
    /// the one deliberate exception, see its own doc comment there.
    ///
    /// `protected_sheets` (a `HashSet`) is NOT re-keyed here -- it doesn't need to
    /// be. Renaming a protected sheet is rejected outright below, so `old_key` is
    /// guaranteed absent from `protected_sheets` by the time any re-keying runs; a
    /// re-key step for it would be unreachable dead code, not a defensive one.
    ///
    /// Renaming the ACTIVE sheet is a normal, supported case (updates `active_sheet`
    /// itself) -- NOT rejected, and NOT the silent no-op `remove_sheet` uses for
    /// deleting the active sheet: a real rename request must actually rename.
    /// Skipping `active_sheet` here would leave `cells()`/`cells_mut()`'s
    /// `.expect("active sheet must exist")` pointing at a key no longer present in
    /// `sheets`, panicking on the very next cell access.
    ///
    /// Does not touch `cell_index_dirty`/`col_rows`/`row_cols`: that lazy index is
    /// keyed off `sheets[active_sheet]`'s CONTENTS, which are unchanged by a rename
    /// (same cell map, just re-keyed) -- and `active_sheet` itself is re-pointed in
    /// the same call, so the index still resolves to the same data.
    ///
    /// Renaming to the same name (including a pure-case change, e.g. "Sheet1" ->
    /// "SHEET1") is allowed and updates `original_display_name`'s casing -- this is
    /// NOT a collision with itself; the collision check only fires when `new_key`
    /// names a DIFFERENT existing sheet.
    ///
    /// Known, deliberate non-goals (see ROADMAP.md known gaps): does not validate
    /// Excel's 31-char length limit, illegal characters (`: \ / ? * [ ]`), or
    /// reserved names -- matches `set_sheet`'s pre-existing total lack of name
    /// validation.
    ///
    /// Formula cell-references naming this sheet by its OLD name, workbook-wide,
    /// ARE rewritten to the new one (0.14.0-A2 follow-up --
    /// `rewrite_qualifiers_for_rename`/`formula::rename_sheet_references`) -- e.g.
    /// `='Old Name'!A1` on any sheet becomes `=NewName!A1`. An unqualified
    /// reference is never touched (it's relative to its own host sheet, which a
    /// rename doesn't change). A formula this parser can't parse at all (external
    /// workbook references, 3D references) is left completely untouched, same as
    /// 0.14.0-A's structural-edit rewrite.
    ///
    /// A loaded file's `<definedName>` TEXT that refers to this sheet by its OLD
    /// name is also tracked here (`sheet_renames_since_load`) so `save_xlsx_impl`
    /// can rewrite it at save time instead of dropping the whole `<definedNames>`
    /// passthrough -- see that field's own doc comment for the rewrite-vs-drop
    /// rules (a value `formula::parse_with_refs` can't parse at all, e.g. an
    /// unsupported full-column reference inside a dynamic named range's formula,
    /// is dropped individually rather than left stale or taking the rest of
    /// `<definedNames>` down with it).
    pub fn rename_sheet(&mut self, old_name: &str, new_name: &str) -> Result<(), String> {
        let old_key = old_name.to_lowercase();
        if !self.xl.sheets.contains_key(&old_key) {
            return Err(format!("Sheet '{}' not found", old_name));
        }
        if new_name.trim().is_empty() {
            return Err("Sheet name must not be empty".to_string());
        }
        if self.xl.protected_sheets.contains(&old_key) {
            return Err(format!("Cannot rename: sheet '{}' is protected", old_name));
        }
        let new_key = new_name.to_lowercase();
        if new_key != old_key && self.xl.sheets.contains_key(&new_key) {
            return Err(format!("Sheet '{}' already exists", new_name));
        }
        self.xl.ooxml_structural_edit_dirty = true;
        self.xl.sheet_rename_only = true;

        let mut tile_cache = self
            .xl
            .cell_tile_cache
            .lock()
            .expect("cell tile cache mutex poisoned");
        if let Some(tiles) = tile_cache.remove(&old_key) {
            tile_cache.insert(new_key.clone(), tiles);
        }
        drop(tile_cache);

        self.rewrite_qualifiers_for_rename(&old_key, new_name);
        self.rewrite_loaded_named_ranges_for_rename(&old_key, new_name);

        // 1. `sheets` -- the cell map itself.
        if let Some(cells) = self.xl.sheets.remove(&old_key) {
            self.xl.sheets.insert(new_key.clone(), cells);
        }
        if let Some(row) = self.xl.next_append_rows.remove(&old_key) {
            self.xl.next_append_rows.insert(new_key.clone(), row);
        }
        if let Some(cache) = self.xl.formula_ast_cache.remove(&old_key) {
            self.xl.formula_ast_cache.insert(new_key.clone(), cache);
        }
        // 2. `sheet_order` -- IN-PLACE value swap, not remove+push, so tab position
        //    is preserved.
        if let Some(slot) = self.xl.sheet_order.iter_mut().find(|k| **k == old_key) {
            *slot = new_key.clone();
        }
        // 3. `active_sheet`.
        if self.active_sheet == old_key {
            self.active_sheet = new_key.clone();
        }
        if let Some(code_name) = self.xl.sheet_code_names.remove(&old_key) {
            self.xl.sheet_code_names.insert(new_key.clone(), code_name);
        }
        if let Some(mut selection) = self.xl.selections.remove(&old_key) {
            selection.sheet = new_key.clone();
            self.xl.selections.insert(new_key.clone(), selection);
        }
        // Worksheet and Range objects retain worksheet identity across a tab
        // rename. Their compact representation uses the normalized sheet key,
        // so re-key every live object root alongside the workbook maps.
        for object in self.vba.object_variables.values_mut() {
            retarget_sheet_in_object_ref(object, &old_key, &new_key);
        }
        for array in self.vba.object_arrays.values_mut() {
            for object in &mut array.elements {
                retarget_sheet_in_object_ref(object, &old_key, &new_key);
            }
        }
        for collection in self.vba.collections.values_mut() {
            for entry in &mut collection.items {
                if let CollectionValue::Object(object) = &mut entry.value {
                    retarget_sheet_in_object_ref(object, &old_key, &new_key);
                }
            }
        }
        for instance in self.vba.class_instances.values_mut() {
            for object in instance.object_fields.values_mut() {
                retarget_sheet_in_object_ref(object, &old_key, &new_key);
            }
        }
        for with_value in &mut self.vba.with_stack {
            match with_value {
                WithValue::Range(range) | WithValue::Format(range, _) if range.sheet == old_key => {
                    range.sheet = new_key.clone();
                }
                WithValue::Sheet(sheet) if *sheet == old_key => {
                    *sheet = new_key.clone();
                }
                _ => {}
            }
        }
        // 4-7: merged_ranges / sheet_visibility / cell_style_indices / cell_number_formats.
        if let Some(v) = self.xl.merged_ranges.remove(&old_key) {
            self.xl.merged_ranges.insert(new_key.clone(), v);
        }
        if let Some(v) = self.xl.sheet_visibility.remove(&old_key) {
            self.xl.sheet_visibility.insert(new_key.clone(), v);
        }
        if let Some(v) = self.xl.cell_style_indices.remove(&old_key) {
            self.xl.cell_style_indices.insert(new_key.clone(), v);
        }
        if let Some(v) = self.xl.cell_number_formats.remove(&old_key) {
            self.xl.cell_number_formats.insert(new_key.clone(), v);
        }
        if let Some(v) = self.xl.pending_number_formats.remove(&old_key) {
            self.xl.pending_number_formats.insert(new_key.clone(), v);
        }
        if let Some(v) = self.xl.pending_style_attrs.remove(&old_key) {
            self.xl.pending_style_attrs.insert(new_key.clone(), v);
        }
        if let Some(v) = self.xl.pending_style_copies.remove(&old_key) {
            self.xl.pending_style_copies.insert(new_key.clone(), v);
        }
        if let Some(v) = self.xl.pending_row_styles.remove(&old_key) {
            self.xl.pending_row_styles.insert(new_key.clone(), v);
        }
        if let Some(v) = self.xl.pending_column_styles.remove(&old_key) {
            self.xl.pending_column_styles.insert(new_key.clone(), v);
        }
        // 8. `sheet_states`.
        if let Some(v) = self.xl.sheet_states.remove(&old_key) {
            self.xl.sheet_states.insert(new_key.clone(), v);
        }
        // 9-10: row_heights / column_widths.
        if let Some(v) = self.xl.row_heights.remove(&old_key) {
            self.xl.row_heights.insert(new_key.clone(), v);
        }
        if let Some(v) = self.xl.column_widths.remove(&old_key) {
            self.xl.column_widths.insert(new_key.clone(), v);
        }
        if let Some(v) = self.xl.freeze_panes.remove(&old_key) {
            self.xl.freeze_panes.insert(new_key.clone(), v);
        }
        if let Some(v) = self.xl.hyperlink_edits.remove(&old_key) {
            self.xl.hyperlink_edits.insert(new_key.clone(), v);
        }
        if let Some(v) = self.xl.page_setups.remove(&old_key) {
            self.xl.page_setups.insert(new_key.clone(), v);
        }
        if let Some(v) = self.xl.tab_colors.remove(&old_key) {
            self.xl.tab_colors.insert(new_key.clone(), v);
        }
        if let Some(v) = self.xl.sheet_protections.remove(&old_key) {
            self.xl.sheet_protections.insert(new_key.clone(), v);
        }
        if let Some(v) = self.xl.outlines.remove(&old_key) {
            self.xl.outlines.insert(new_key.clone(), v);
        }
        if let Some(v) = self.xl.sheet_view_edits.remove(&old_key) {
            self.xl.sheet_view_edits.insert(new_key.clone(), v);
        }
        if let Some(v) = self.xl.rich_text_cells.remove(&old_key) {
            self.xl.rich_text_cells.insert(new_key.clone(), v);
        }
        if let Some(v) = self.xl.page_breaks.remove(&old_key) {
            self.xl.page_breaks.insert(new_key.clone(), v);
        }
        for name in self
            .xl
            .added_names
            .iter_mut()
            .chain(self.xl.removed_names.iter_mut())
        {
            if name.local_sheet.as_deref() == Some(old_key.as_str()) {
                name.local_sheet = Some(new_key.clone());
            }
        }
        if let Some(v) = self.xl.source_comments.remove(&old_key) {
            self.xl.source_comments.insert(new_key.clone(), v);
        }
        if let Some(v) = self.xl.comment_edits.remove(&old_key) {
            self.xl.comment_edits.insert(new_key.clone(), v);
        }
        if let Some(v) = self.xl.new_conditional_formats.remove(&old_key) {
            self.xl.new_conditional_formats.insert(new_key.clone(), v);
        }
        if let Some(v) = self.xl.new_images.remove(&old_key) {
            self.xl.new_images.insert(new_key.clone(), v);
        }
        if let Some(v) = self.xl.new_charts.remove(&old_key) {
            self.xl.new_charts.insert(new_key.clone(), v);
        }
        if self.xl.conditional_formats_cleared.remove(&old_key) {
            self.xl.conditional_formats_cleared.insert(new_key.clone());
        }
        if let Some(v) = self.xl.row_styles.remove(&old_key) {
            self.xl.row_styles.insert(new_key.clone(), v);
        }
        if let Some(v) = self.xl.column_styles.remove(&old_key) {
            self.xl.column_styles.insert(new_key.clone(), v);
        }
        if let Some(v) = self.xl.tables.remove(&old_key) {
            self.xl.tables.insert(new_key.clone(), v);
        }
        if let Some(v) = self.xl.data_validations.remove(&old_key) {
            self.xl.data_validations.insert(new_key.clone(), v);
        }
        if let Some(v) = self.xl.conditional_format_ranges.remove(&old_key) {
            self.xl.conditional_format_ranges.insert(new_key.clone(), v);
        }
        if let Some(v) = self.xl.comment_cells.remove(&old_key) {
            self.xl.comment_cells.insert(new_key.clone(), v);
        }
        if self.xl.data_validations_touched.remove(&old_key) {
            self.xl.data_validations_touched.insert(new_key.clone());
        }
        if let Some(v) = self.xl.autofilters.remove(&old_key) {
            self.xl.autofilters.insert(new_key.clone(), v);
        }
        if self.xl.autofilters_touched.remove(&old_key) {
            self.xl.autofilters_touched.insert(new_key.clone());
        }
        // 11. `worksheet_origins` -- re-key AND update `original_display_name` to the
        //    NEW name; `save_xlsx_impl` reads this field (not the lowercased key) to
        //    write `<sheet name="...">` on save.
        for (key, _, _) in &mut self.xl.defined_name_structural_edits {
            if *key == old_key {
                *key = new_key.clone();
            }
        }
        let mut origin = self
            .xl
            .worksheet_origins
            .remove(&old_key)
            .unwrap_or_default();
        origin.original_display_name = Some(new_name.to_string());
        self.xl.worksheet_origins.insert(new_key, origin);
        // `protected_sheets` needs no re-key: the protection check above already
        // rejected this call if `old_key` were a member, so it's guaranteed absent
        // here -- a re-key step would be unreachable dead code, not a defensive one.
        //
        // Track this rename so `save_xlsx_impl` can rewrite any `<definedName>` TEXT
        // that names this sheet (e.g. "Sheet1!$F$5") instead of leaving it stale or
        // dropping the whole `<definedNames>` passthrough. If `old_key` is itself
        // already a rename TARGET from earlier this session (this sheet was renamed
        // more than once), update that original entry in place rather than chaining
        // a second hop -- otherwise the first entry's value would point at a name
        // that no longer exists, and nothing would point at the final one.
        match self
            .xl
            .sheet_renames_since_load
            .values_mut()
            .find(|current| current.to_lowercase() == old_key)
        {
            Some(current) => *current = new_name.to_string(),
            None => {
                self.xl
                    .sheet_renames_since_load
                    .insert(old_key, new_name.to_string());
            }
        }
        Ok(())
    }
}
