//! Shared strings and worksheet cell parsing.

use super::*;

/// Builds the shared-strings table.
pub(super) fn xlsx_shared_strings(xml: &str) -> Vec<Text> {
    let mut strings = vec![];
    xlsx_shared_strings_each(xml, |text| strings.push(Text::from(text)));
    strings
}

/// Each shared string of `xl/sharedStrings.xml`, in order, decoded.
pub(super) fn xlsx_shared_strings_each(xml: &str, mut each: impl FnMut(Cow<'_, str>)) {
    let mut iter = XmlIter::new(xml);
    let mut in_si = false;
    let mut in_t = false;
    // Phonetic (furigana) runs: `<rPh><t>トクイサキ</t></rPh>` is a reading
    // hint Excel never shows in the cell, so its text is not part of the value.
    let mut phonetic_depth = 0usize;
    let mut current = String::new();

    while let Some(ev) = iter.next_ev() {
        match &ev {
            Ev::SelfClose(tag, _) if tag.rsplit(':').next() == Some("si") => {
                each(Cow::Borrowed(""));
            }
            Ev::SelfClose(..) => {}
            Ev::Open(tag, _) => {
                let local = tag.split(':').next_back().unwrap_or(tag);
                match local {
                    "si" => {
                        in_si = true;
                        phonetic_depth = 0;
                        current.clear();
                    }
                    "t" => {
                        in_t = true;
                    }
                    "rPh" => phonetic_depth += 1,
                    _ => {}
                }
            }
            Ev::Close(tag) => {
                let local = tag.split(':').next_back().unwrap_or(tag);
                match local {
                    "si" => {
                        each(decode_xstring(&current));
                        in_si = false;
                    }
                    "t" => {
                        in_t = false;
                    }
                    "rPh" => phonetic_depth = phonetic_depth.saturating_sub(1),
                    _ => {}
                }
            }
            Ev::Text(text) => {
                if in_si && in_t && phonetic_depth == 0 {
                    current.push_str(text);
                }
            }
        }
    }
}

/// Parses a single worksheet XML into a 1-based (row, col) → SheetCell map,
/// plus any `<mergeCells><mergeCell ref="..."/></mergeCells>` ranges
/// (Milestone B6c2) and hidden row/column metadata (Milestone B7b).
/// A small return struct, not a growing bare tuple — B6c2 hit a
/// `clippy::type_complexity` error the first time this function's return
/// type grew, so this sidesteps a repeat of that churn.
pub(crate) struct XlsxSheetData {
    pub(crate) cells: HashMap<(u32, u32), SheetCell>,
    /// The first worksheet row encountered. This is kept separately from `cells`
    /// because a valid `<row r="N"/>` has no cell entries at all.
    #[cfg_attr(not(feature = "python"), allow(dead_code))]
    pub(crate) first_row: Option<u32>,
    pub(super) merged_ranges: Vec<MergeRect>,
    /// Hidden row intervals, 1-based inclusive `(start, end)` — coalesced
    /// from consecutive `<row r=".." hidden="1">` tags (Milestone B7b).
    pub(super) hidden_rows: Vec<(u32, u32)>,
    /// Hidden column intervals, 1-based inclusive `(start, end)` — read
    /// directly from `<col min=".." max=".." hidden="1">` (Milestone
    /// B7b), already interval-shaped in the XML, no coalescing needed.
    pub(super) hidden_columns: Vec<(u32, u32)>,
    /// Per-row explicit height in points (P2), from `<row r=".." ht=".."
    /// customHeight="1">` — `customHeight="1"` is required for `ht` to
    /// actually apply in real Excel, so a bare `ht` without it is not
    /// recorded (matches real Excel's own behavior, confirmed via
    /// ECMA-376's `CT_Row` semantics). Sparse: only rows with an explicit
    /// height get an entry, matching `cell_number_formats`'s sparsity.
    pub(super) row_heights: HashMap<u32, f64>,
    /// Column width ranges in "characters" (P2), 1-based inclusive
    /// `(min, max, width)` — from `<col min=".." max=".." width=".."
    /// customWidth="1"/>`, same `customWidth="1"`-required caveat as
    /// `row_heights`' `customHeight`. Already range-shaped in the XML, no
    /// coalescing needed, same as `hidden_columns`.
    pub(super) column_widths: Vec<(u32, u32, f64)>,
    /// Per-row default style index (0.15.0-C2) — see `WorkbookSheet::row_styles`.
    pub(super) row_styles: HashMap<u32, u32>,
    /// Column default-style ranges (0.15.0-C2) — see `WorkbookSheet::column_styles`.
    pub(super) column_styles: Vec<(u32, u32, u32)>,
    /// Per-cell raw `<f>` formula text — see `BufferSheet::formulas`.
    pub(super) formulas: HashMap<(u32, u32), String>,
    /// The worksheet's declared `<dimension>`, when present and trusted —
    /// see `BufferSheet::dimension` / `parse_dimension_ref`.
    pub(super) dimension: Option<MergeRect>,
    /// Per-cell resolved non-zero numFmtId — see `BufferSheet::style_ids`.
    pub(super) style_ids: HashMap<(u32, u32), u32>,
    /// Per-cell raw `s="N"` index — see `WorkbookSheet::raw_style_indices`.
    pub(super) raw_style_indices: HashMap<(u32, u32), u32>,
    pub(super) opaque_errors: HashSet<(u32, u32)>,
    /// Cells holding an array formula (`<f t="array">`).
    pub(super) array_formulas: HashSet<(u32, u32)>,
}

#[cfg(any(test, feature = "python", not(target_family = "wasm")))]
pub(super) fn xlsx_sheet_cells(
    xml: &str,
    shared: &[Text],
    cell_xfs: &[Option<u32>],
) -> XlsxSheetData {
    xlsx_sheet_cells_impl(xml, shared, cell_xfs, None, None)
        .expect("worksheet parsing without validation cannot fail")
}

pub(super) fn xlsx_sheet_cells_validated(
    name: &str,
    xml: &str,
    shared: &[Text],
    cell_xfs: &[Option<u32>],
    budget: &ReadBudget,
) -> Result<XlsxSheetData, String> {
    xlsx_sheet_cells_impl(xml, shared, cell_xfs, Some(name), Some(budget))
}

pub(super) fn xlsx_sheet_cells_impl(
    xml: &str,
    shared: &[Text],
    cell_xfs: &[Option<u32>],
    validation_name: Option<&str>,
    validation_budget: Option<&ReadBudget>,
) -> Result<XlsxSheetData, String> {
    let mut iter = XmlIter::new(xml);
    let default_limits = ReadLimits::default();
    let mut text_budget =
        SheetTextBudget::new(validation_budget.map_or(&default_limits, |budget| &budget.limits));
    let mut validator = validation_name
        .map(|name| match validation_budget {
            Some(budget) => XmlBudgetValidator::within(name, xml, &budget.limits),
            None => XmlBudgetValidator::new(name, xml),
        })
        .transpose()?;
    let validate_shared_refs = validation_name.is_some();
    let mut cells: HashMap<(u32, u32), SheetCell> = HashMap::new();
    let mut opaque_errors = HashSet::new();
    let mut array_formulas = HashSet::new();
    let mut merged_ranges: Vec<MergeRect> = Vec::new();
    let mut hidden_rows: Vec<(u32, u32)> = Vec::new();
    let mut hidden_columns: Vec<(u32, u32)> = Vec::new();
    let mut pending_hidden_row_run: Option<(u32, u32)> = None;
    let mut row_heights: HashMap<u32, f64> = HashMap::new();
    let mut column_widths: Vec<(u32, u32, f64)> = Vec::new();
    let mut row_styles: HashMap<u32, u32> = HashMap::new();
    let mut column_styles: Vec<(u32, u32, u32)> = Vec::new();
    let mut formulas: HashMap<(u32, u32), String> = HashMap::new();
    let mut dimension: Option<MergeRect> = None;
    let mut style_ids: HashMap<(u32, u32), u32> = HashMap::new();
    let mut raw_style_indices: HashMap<(u32, u32), u32> = HashMap::new();
    let mut first_row: Option<u32> = None;
    let mut cur_row: u32 = 0;
    let mut cur_col: u32 = 0;
    let mut cur_type = String::new();
    let mut in_v = false;
    let mut in_shared_string_value = false;
    let mut shared_string_value = String::new();
    // `<v xml:space="preserve">` marks significant leading/trailing
    // whitespace in a t="str" cell's literal text, same as any XML element
    // — confirmed live against compat/corpus/workbooks/with_text.xlsx's raw
    // sheet1.xml, where cell A3 is `<c t="str"><v xml:space="preserve">
    // padded  </v></c>`. Only `<v>`'s own attribute matters; `<c>` never
    // carries it in that fixture.
    let mut v_preserve_space = false;
    let mut in_f = false;
    let mut cur_formula = String::new();
    let mut in_is_t = false; // inside <is><t>
    let mut has_inline_string = false;
    let mut is_text = String::new();
    // Inside an inline string's `<rPh>` (furigana reading, not part of the value).
    let mut in_phonetic = false;
    let event_checks = validation_budget.is_some_and(ReadBudget::needs_event_checks);

    while let Some(ev) = iter.next_ev() {
        if event_checks && let Some(budget) = validation_budget {
            // Check cancellation/deadline before XML-budget errors so an interrupt
            // remains deterministic even when the input is also close to a structural
            // XML limit. The byte read was already budgeted; this covers the CPU-bound
            // event validation loop itself.
            budget.check()?;
        }
        if let Some(validator) = validator.as_mut() {
            validator.observe(&ev)?;
        }
        match ev {
            Ev::Open(tag, ref attrs) | Ev::SelfClose(tag, ref attrs) => {
                let local = tag.split(':').next_back().unwrap_or(tag);
                match local {
                    "row" => {
                        if let Some(r) = attr_get(attrs, "r") {
                            cur_row = r.parse().unwrap_or(0);
                            if first_row.is_none() && cur_row != 0 {
                                first_row = Some(cur_row);
                            }
                        } else {
                            // `r` is optional: a row without it is the one
                            // after the previous row.
                            cur_row = cur_row.saturating_add(1);
                        }
                        // Cells without `r` count from column A of each row.
                        cur_col = 0;
                        let hidden = attr_is_true(attrs, "hidden");
                        if hidden {
                            pending_hidden_row_run = Some(match pending_hidden_row_run {
                                Some((start, end)) if end + 1 == cur_row => (start, cur_row),
                                _ => {
                                    if let Some(run) = pending_hidden_row_run {
                                        hidden_rows.push(run);
                                    }
                                    (cur_row, cur_row)
                                }
                            });
                        } else if let Some(run) = pending_hidden_row_run.take() {
                            hidden_rows.push(run);
                        }
                        if attr_is_true(attrs, "customHeight")
                            && let Some(ht) = attr_get(attrs, "ht").and_then(|s| s.parse().ok())
                        {
                            row_heights.insert(cur_row, ht);
                        }
                        // `customFormat="1"` is required for `s` to mean "this row's own
                        // default style" (0.15.0-C2), same required-flag convention as
                        // `customHeight`/`ht` above.
                        if attr_is_true(attrs, "customFormat")
                            && let Some(s) = attr_get(attrs, "s").and_then(|s| s.parse().ok())
                        {
                            row_styles.insert(cur_row, s);
                        }
                    }
                    "col" => {
                        if attr_is_true(attrs, "hidden") {
                            let min = attr_get(attrs, "min").and_then(|s| s.parse().ok());
                            let max = attr_get(attrs, "max").and_then(|s| s.parse().ok());
                            if let (Some(min), Some(max)) = (min, max) {
                                hidden_columns.push((min, max));
                            }
                        }
                        if attr_is_true(attrs, "customWidth") {
                            let min = attr_get(attrs, "min").and_then(|s| s.parse().ok());
                            let max = attr_get(attrs, "max").and_then(|s| s.parse().ok());
                            let width = attr_get(attrs, "width").and_then(|s| s.parse().ok());
                            if let (Some(min), Some(max), Some(width)) = (min, max, width) {
                                column_widths.push((min, max, width));
                            }
                        }
                        // `style="N"` (0.15.0-C2) needs no required-flag guard the way
                        // `hidden`/`customWidth` do -- its own presence IS the signal,
                        // matching real Excel's own `<col style>` convention.
                        if let Some(style) = attr_get(attrs, "style").and_then(|s| s.parse().ok()) {
                            let min = attr_get(attrs, "min").and_then(|s| s.parse().ok());
                            let max = attr_get(attrs, "max").and_then(|s| s.parse().ok());
                            if let (Some(min), Some(max)) = (min, max) {
                                column_styles.push((min, max, style));
                            }
                        }
                    }
                    "c" => {
                        cur_type.clear();
                        cur_type.push_str(attr_get(attrs, "t").unwrap_or(""));
                        in_v = false;
                        match attr_get(attrs, "r") {
                            Some(r) => {
                                if let Some((row, col)) = parse_cell_ref(r) {
                                    cur_row = row;
                                    cur_col = col;
                                }
                            }
                            // `r` is optional: a cell without it is the one
                            // after the previous cell of the row.
                            None if cur_row > 0 => cur_col = cur_col.saturating_add(1),
                            None => {}
                        }
                        is_text.clear();
                        has_inline_string = false;
                        in_phonetic = false;
                        in_f = false;
                        cur_formula.clear();
                        // s="N" is a 0-based index into <cellXfs> (Milestone read-item 6)
                        // — mirrors the oracle's own `cf = styles.CellXf[tag.s]` resolution
                        // exactly: an absent/out-of-range index, or an <xf> whose own
                        // numFmtId attribute was absent, all fall back to 0 (General) —
                        // matching the oracle's `fmtid = 0` default — so only a resolved
                        // NON-zero id is worth recording (0 == "no entry" downstream) in
                        // `style_ids`. `raw_style_indices` below keeps the index itself
                        // unconditionally — a style can carry font/fill/border info under
                        // a General number format, which still needs to survive a save
                        // (see `WorkbookSheet::raw_style_indices`).
                        let s_idx = if cur_row > 0 && cur_col > 0 {
                            attr_get(attrs, "s").and_then(|s| s.parse::<usize>().ok())
                        } else {
                            None
                        };
                        if let Some(idx) = s_idx {
                            raw_style_indices.insert((cur_row, cur_col), idx as u32);
                            if let Some(Some(fmt_id)) = cell_xfs.get(idx)
                                && *fmt_id != 0
                            {
                                style_ids.insert((cur_row, cur_col), *fmt_id);
                            }
                        }
                    }
                    "v" => {
                        in_v = true;
                        v_preserve_space = attr_get(attrs, "xml:space") == Some("preserve");
                        if validate_shared_refs && cur_type == "s" {
                            shared_string_value.clear();
                            if matches!(ev, Ev::SelfClose(_, _)) {
                                return Err("shared string cell has an invalid index".to_string());
                            }
                            in_shared_string_value = true;
                        }
                        if matches!(ev, Ev::SelfClose(_, _)) {
                            if cur_row > 0
                                && cur_col > 0
                                && let Some(cell) = xlsx_parse_cell("", &cur_type, shared)
                            {
                                charge_shared_text(&mut text_budget, &cur_type, &cell)?;
                                let pos = (cur_row, cur_col);
                                if cur_type == "e" {
                                    opaque_errors.insert(pos);
                                } else {
                                    opaque_errors.remove(&pos);
                                }
                                cells.insert(pos, cell);
                            }
                            in_v = false;
                        }
                    }
                    "f" => {
                        if attr_get(attrs, "t") == Some("array") {
                            array_formulas.insert((cur_row, cur_col));
                        }
                        // A self-closing <f/> (or a shared-formula follower cell,
                        // <f t="shared" si="N"/>, no inline text) never produces a
                        // matching Close("f") event — nothing to capture, leave in_f
                        // false so no stray Text event gets misattributed to it.
                        if !matches!(ev, Ev::SelfClose(_, _)) {
                            in_f = true;
                            cur_formula.clear();
                        }
                    }
                    "is" if cur_type == "inlineStr" => has_inline_string = true,
                    "t" if !in_phonetic && matches!(ev, Ev::Open(..)) => {
                        // inside <is> for inline strings (rich runs append)
                        in_is_t = true;
                    }
                    "rPh" if matches!(ev, Ev::Open(..)) => in_phonetic = true,
                    "mergeCell" => {
                        if let Some(rect) = attr_get(attrs, "ref").and_then(parse_merge_ref) {
                            merged_ranges.push(rect);
                        }
                    }
                    "dimension" if dimension.is_none() => {
                        dimension = attr_get(attrs, "ref").and_then(parse_dimension_ref);
                    }
                    _ => {}
                }
            }
            Ev::Close(tag) => {
                let local = tag.split(':').next_back().unwrap_or(tag);
                match local {
                    "v" => {
                        if in_shared_string_value {
                            let index = shared_string_value
                                .trim()
                                .parse::<usize>()
                                .ok()
                                .filter(|&index| index < shared.len());
                            if index.is_none() {
                                return Err(
                                    "shared string cell refers to an invalid index".to_string()
                                );
                            }
                            in_shared_string_value = false;
                        }
                        // A zero-character <v></v> never produces an Ev::Text event (there's
                        // no text to emit), so `in_v` is still true here — the Text-event
                        // handler below never ran for this cell. Route the empty string
                        // through the same xlsx_parse_cell used for the non-empty path
                        // (rather than hardcoding a value) so type-specific behavior falls
                        // out for free: t="str"/"e" -> Str(""), numeric -> parse fails -> no
                        // cell, t="s" -> index parse fails -> no cell. Confirmed live: the
                        // oracle's own writer emits exactly this shape for an empty-string
                        // aoa cell (`<c t="str"><v></v></c>`), reporting {t:"s", v:""}.
                        if in_v
                            && cur_row > 0
                            && cur_col > 0
                            && let Some(c) = xlsx_parse_cell("", &cur_type, shared)
                        {
                            charge_shared_text(&mut text_budget, &cur_type, &c)?;
                            let pos = (cur_row, cur_col);
                            if cur_type == "e" {
                                opaque_errors.insert(pos);
                            } else {
                                opaque_errors.remove(&pos);
                            }
                            cells.insert(pos, c);
                        }
                        in_v = false;
                    }
                    "t" => {
                        in_is_t = false;
                    }
                    "rPh" => in_phonetic = false,
                    "f" => {
                        if in_f && cur_row > 0 && cur_col > 0 && !cur_formula.is_empty() {
                            formulas.insert((cur_row, cur_col), cur_formula.clone());
                        }
                        in_f = false;
                    }
                    _ => {}
                }
            }
            Ev::Text(ref text) => {
                if in_shared_string_value {
                    shared_string_value.push_str(text);
                }
                if in_v && cur_row > 0 && cur_col > 0 {
                    // A text formula's cached result keeps its spaces, as in
                    // Excel (`=" padded "`).
                    let raw = if v_preserve_space || cur_type == "str" {
                        text.as_ref()
                    } else {
                        text.trim()
                    };
                    let cell = xlsx_parse_cell(raw, &cur_type, shared);
                    if let Some(c) = cell {
                        charge_shared_text(&mut text_budget, &cur_type, &c)?;
                        let pos = (cur_row, cur_col);
                        if cur_type == "e" && matches!(c, SheetCell::Str(_)) {
                            opaque_errors.insert(pos);
                        } else {
                            opaque_errors.remove(&pos);
                        }
                        cells.insert(pos, c);
                    }
                    in_v = false;
                } else if in_is_t {
                    is_text.push_str(text);
                } else if in_f {
                    cur_formula.push_str(text);
                }
            }
        }

        // Emit inline string on </c>
        if let Ev::Close(tag) = ev
            && tag.split(':').next_back() == Some("c")
        {
            if cur_type == "inlineStr" && has_inline_string && cur_row > 0 && cur_col > 0 {
                opaque_errors.remove(&(cur_row, cur_col));
                cells.insert(
                    (cur_row, cur_col),
                    SheetCell::Str(decode_xstring(&is_text).into_owned().into()),
                );
                is_text.clear();
            }
            cur_type.clear();
            in_shared_string_value = false;
        }
        iter.recycle_attributes(ev);
    }
    if let Some(validator) = validator {
        validator.finish(iter.malformed)?;
    }
    if let Some(run) = pending_hidden_row_run.take() {
        hidden_rows.push(run);
    }
    Ok(XlsxSheetData {
        cells,
        first_row,
        merged_ranges,
        hidden_rows,
        hidden_columns,
        row_heights,
        column_widths,
        row_styles,
        column_styles,
        formulas,
        dimension,
        style_ids,
        raw_style_indices,
        opaque_errors,
        array_formulas,
    })
}

/// Decodes OOXML's `_xHHHH_` escapes (ECMA-376 Part 1, 22.9.2.19 ST_Xstring).
/// Excel writes characters XML cannot carry, such as a carriage return in a
/// cell (`_x000D_`), this way, and a literal `_x` that would look like an
/// escape as `_x005F_`.
pub(crate) fn decode_xstring(s: &str) -> Cow<'_, str> {
    if !s.contains("_x") {
        return Cow::Borrowed(s);
    }
    let bytes = s.as_bytes();
    let mut out = String::with_capacity(s.len());
    let mut i = 0;
    while i < s.len() {
        if bytes[i] == b'_'
            && i + 7 <= s.len()
            && bytes[i + 1] == b'x'
            && bytes[i + 6] == b'_'
            && bytes[i + 2..i + 6].iter().all(u8::is_ascii_hexdigit)
            && let Some(ch) = u32::from_str_radix(&s[i + 2..i + 6], 16)
                .ok()
                .and_then(char::from_u32)
        {
            out.push(ch);
            i += 7;
            continue;
        }
        let ch = s[i..].chars().next().unwrap_or('\0');
        out.push(ch);
        i += ch.len_utf8();
    }
    Cow::Owned(out)
}

/// A shared-string cell's copied text counts against the sheet's text budget.
pub(super) fn charge_shared_text(
    budget: &mut SheetTextBudget,
    cell_type: &str,
    cell: &SheetCell,
) -> Result<(), String> {
    match (cell_type, cell) {
        ("s", SheetCell::Str(text)) => budget.charge(text.len()),
        _ => Ok(()),
    }
}

pub(super) fn xlsx_parse_cell(v: &str, t: &str, shared: &[Text]) -> Option<SheetCell> {
    match t {
        "s" => {
            let idx: usize = v.parse().ok()?;
            Some(SheetCell::Str(shared.get(idx)?.clone()))
        }
        "b" => Some(SheetCell::Bool(v == "1")),
        "str" => Some(SheetCell::Str(decode_xstring(v).into_owned().into())),
        // One of the 7 classic error strings -> a real error-typed cell; anything else
        // (a newer dynamic-array error like #SPILL!, or malformed input) falls back to a
        // plain string rather than guessing -- see ExcelError::from_str's doc comment.
        "e" => Some(match ExcelError::from_str(v) {
            Ok(err) => SheetCell::Error(err),
            Err(()) => SheetCell::Str(v.to_string().into()),
        }),
        _ => match v.parse::<f64>() {
            // Numeric (default, no type attr)
            Ok(f) => Some(num_to_cell(f)),
            // Text in a number cell is invalid, but dropping it would lose
            // data: keep it as text, as other readers do.
            Err(_) if !v.is_empty() && matches!(t, "" | "n") => {
                Some(SheetCell::Str(decode_xstring(v).into_owned().into()))
            }
            Err(_) => None,
        },
    }
}

pub(super) fn num_to_cell(f: f64) -> SheetCell {
    if f.fract() == 0.0 && f >= i64::MIN as f64 && f <= i64::MAX as f64 {
        SheetCell::Integer(f as i64)
    } else {
        SheetCell::Float(f)
    }
}

/// Parse an XLSX cell reference like "A1", "AB12" → (row, col), both 1-based.
pub(super) fn parse_cell_ref(r: &str) -> Option<(u32, u32)> {
    // Worksheet cell references are ASCII by OOXML convention.  The previous
    // implementation uppercased the complete reference, allocating a new
    // `String` for every `<c r="...">` in a large sheet.  Scan the borrowed
    // bytes instead; lowercase input remains accepted without allocation and
    // malformed/non-ASCII input still returns `None` as before.
    let bytes = match r.as_bytes() {
        b @ [first, .., last] if first.is_ascii_graphic() && last.is_ascii_graphic() => b,
        _ => r.trim().as_bytes(),
    };
    let mut split = 0;
    let mut col = 0u32;
    while split < bytes.len() {
        let byte = bytes[split];
        let upper = byte.to_ascii_uppercase();
        if !upper.is_ascii_uppercase() {
            break;
        }
        col = col
            .checked_mul(26)?
            .checked_add((upper - b'A' + 1) as u32)?;
        split += 1;
    }
    if split == 0 || split == bytes.len() {
        return None;
    }
    let mut row = 0u32;
    for &byte in &bytes[split..] {
        if !byte.is_ascii_digit() {
            return None;
        }
        row = row.checked_mul(10)?.checked_add((byte - b'0') as u32)?;
    }
    Some((row, col))
}

/// Parses a worksheet's first frozen `<pane>` into split counts. Unsupported
/// non-frozen panes and invalid/oversized splits are intentionally omitted.
pub(super) fn xlsx_freeze_pane(sheet_xml: &str) -> Option<FreezePane> {
    let pane = extract_raw_element(sheet_xml, "pane")?;
    if span_attr_str(&pane, "state").as_deref() != Some("frozen") {
        return None;
    }
    let rows = span_attr_str(&pane, "ySplit")?.parse::<u32>().ok()?;
    let cols = span_attr_str(&pane, "xSplit")?.parse::<u32>().ok()?;
    if rows > 1_048_575 || cols > 16_383 || (rows == 0 && cols == 0) {
        return None;
    }
    Some(FreezePane { rows, cols })
}

/// Parses an XLSX `<mergeCell ref="A1:C1"/>` address into a 1-based
/// inclusive `(top-left, bottom-right)` pair (Milestone B6c2). Mirrors
/// `vm::parse_range_addr`'s logic locally rather than importing it, since
/// only `vm` depends on `reader` today, not the reverse.
pub(super) fn parse_merge_ref(s: &str) -> Option<MergeRect> {
    let i = s.find(':')?;
    Some((parse_cell_ref(&s[..i])?, parse_cell_ref(&s[i + 1..])?))
}

/// Parses a worksheet's `<dimension ref="A1:C3"/>` into a 1-based inclusive rect — mirrors
/// the oracle's own dimension parsing EXACTLY, including a quirk confirmed by reading
/// xlsx.js directly (not assumed): its `dimregex = /"(\w*:\w*)"/` requires a literal colon
/// inside the quoted ref value, so a single-cell dimension like `ref="A1"` (no colon) never
/// matches at all and is silently NOT trusted — the oracle falls back to its own
/// populated-cell bounding box in that case, same as reader.rs's existing fallback.
/// Delegating to `parse_merge_ref` (which already requires a colon via `s.find(':')?`)
/// replicates this for free rather than needing a second implementation. A
/// degenerate/reversed range (start > end on either axis) is rejected too, matching the
/// oracle's own `parse_ws_xml_dim`'s `d.s.r<=d.e.r && d.s.c<=d.e.c` guard.
pub(super) fn parse_dimension_ref(s: &str) -> Option<MergeRect> {
    let (start, end) = parse_merge_ref(s)?;
    if start.0 <= end.0 && start.1 <= end.1 {
        Some((start, end))
    } else {
        None
    }
}

/// Extracts each `<tablePart r:id="...">`'s relationship id from a worksheet's
/// `<tableParts>` element (0.16.0-A1), in document order. Empty if the sheet has no
/// `<tableParts>` at all.
pub(super) fn xlsx_table_part_rids(sheet_xml: &str) -> Vec<String> {
    let Some(tp) = extract_raw_element(sheet_xml, "tableParts") else {
        return Vec::new();
    };
    let mut iter = XmlIter::new(&tp);
    let mut rids = Vec::new();
    while let Some(ev) = iter.next_ev() {
        if let Ev::SelfClose(tag, ref attrs) = ev
            && tag.split(':').next_back() == Some("tablePart")
            && let Some(rid) = attr_get(attrs, "id")
        {
            rids.push(rid.to_string());
        }
    }
    rids
}

/// Parses one `xl/tables/tableN.xml` part's real content into a `TableDef` (0.16.0-A1).
/// `None` if the document has no `<table ref="...">` with a parseable `ref` -- a
/// malformed table part is simply dropped rather than surfacing an error, matching this
/// reader's existing tolerant convention for every other optional/opaque fragment.
pub(super) fn parse_table_xml(xml: &str) -> Option<TableDef> {
    let mut iter = XmlIter::new(xml);
    let mut table: Option<TableDef> = None;
    let mut cur_column: Option<TableColumn> = None;
    let mut in_calc_formula = false;
    let mut calc_formula_text = String::new();

    while let Some(ev) = iter.next_ev() {
        match ev {
            Ev::Open(tag, ref attrs) | Ev::SelfClose(tag, ref attrs) => {
                let local = tag.split(':').next_back().unwrap_or(tag);
                match local {
                    "table" => {
                        let name = attr_get(attrs, "name").unwrap_or("").to_string();
                        let display_name =
                            attr_get(attrs, "displayName").unwrap_or(&name).to_string();
                        if let Some(ref_range) = attr_get(attrs, "ref").and_then(parse_merge_ref) {
                            table = Some(TableDef {
                                name,
                                display_name,
                                ref_range,
                                header_row_count: attr_get(attrs, "headerRowCount")
                                    .and_then(|s| s.parse().ok())
                                    .unwrap_or(1),
                                totals_row_count: attr_get(attrs, "totalsRowCount")
                                    .and_then(|s| s.parse().ok())
                                    .unwrap_or(0),
                                totals_row_shown: attr_get(attrs, "totalsRowShown")
                                    .map(|v| matches!(v, "1" | "true" | "TRUE"))
                                    .unwrap_or(true),
                                columns: Vec::new(),
                                style_name: None,
                                auto_filter_ref: None,
                                autofilter_columns: Vec::new(),
                                source_part: String::new(),
                                pending_edits: Vec::new(),
                            });
                        }
                    }
                    "tableColumn" => {
                        cur_column = Some(TableColumn {
                            id: attr_get(attrs, "id").map(|s| s.to_string()),
                            name: attr_get(attrs, "name").unwrap_or("").to_string(),
                            totals_row_function: attr_get(attrs, "totalsRowFunction")
                                .map(|s| s.to_string()),
                            totals_row_label: attr_get(attrs, "totalsRowLabel")
                                .map(|s| s.to_string()),
                            calculated_column_formula: None,
                        });
                        if matches!(ev, Ev::SelfClose(_, _))
                            && let (Some(t), Some(c)) = (table.as_mut(), cur_column.take())
                        {
                            t.columns.push(c);
                        }
                    }
                    "calculatedColumnFormula" if !matches!(ev, Ev::SelfClose(_, _)) => {
                        in_calc_formula = true;
                        calc_formula_text.clear();
                    }
                    "tableStyleInfo" => {
                        if let Some(t) = table.as_mut() {
                            t.style_name = attr_get(attrs, "name").map(|s| s.to_string());
                        }
                    }
                    "autoFilter" => {
                        if let Some(t) = table.as_mut() {
                            t.auto_filter_ref = attr_get(attrs, "ref").and_then(parse_merge_ref);
                        }
                    }
                    _ => {}
                }
            }
            Ev::Close(tag) => {
                let local = tag.split(':').next_back().unwrap_or(tag);
                match local {
                    "calculatedColumnFormula" if in_calc_formula => {
                        if let Some(c) = cur_column.as_mut() {
                            c.calculated_column_formula = Some(calc_formula_text.clone());
                        }
                        in_calc_formula = false;
                    }
                    "tableColumn" => {
                        if let (Some(t), Some(c)) = (table.as_mut(), cur_column.take()) {
                            t.columns.push(c);
                        }
                    }
                    _ => {}
                }
            }
            Ev::Text(ref text) => {
                if in_calc_formula {
                    calc_formula_text.push_str(text);
                }
            }
        }
    }
    // 0.16.0-B2: the streaming loop above only ever reads `<autoFilter>`'s own `ref`
    // attribute -- its `<filterColumn>` children are parsed the same way as a
    // standalone `AutoFilterDef`'s (`xlsx_autofilter`), via a second, targeted
    // extraction against the whole document rather than threading state through the
    // streaming iterator above.
    if let Some(t) = table.as_mut()
        && t.auto_filter_ref.is_some()
        && let Some(af_span) = extract_raw_element(xml, "autoFilter")
    {
        t.autofilter_columns = extract_records(&af_span, "autoFilter", "filterColumn")
            .iter()
            .filter_map(|s| parse_filter_column_xml(s))
            .collect();
    }
    table
}

// ── ODS reader ────────────────────────────────────────────────────────────────
