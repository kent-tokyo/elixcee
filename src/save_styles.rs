//! styles.xml updates.

use super::*;

/// Resolves `vm.pending_number_formats` (`set_number_format`, 0.15.0-A) against
/// `starting_styles` -- a loaded file's real `xl/styles.xml` bytes, or `XLSX_STYLES` for a
/// from-scratch `Vm()`; `save_xlsx_impl` picks whichever applies before calling this, the
/// same `.unwrap_or_else(...)` resolution it always used, just no longer assumed to be the
/// final answer. Returns `None` when there's nothing pending, so the caller can write
/// `starting_styles` back byte-for-byte unchanged, exactly as every save did before
/// `set_number_format` existed -- calling this at all, let alone its cost, is entirely
/// skipped in the common case.
///
/// Never mutates an existing `<xf>` record in place: every edited cell gets a fresh or
/// reused index found via `reader::with_num_fmt_id` + a byte-comparison dedup against
/// every `<xf>` seen so far (conservative -- can under-dedupe on attribute-order
/// differences, never over-dedupes two genuinely different records into one), since a
/// `cellXf` index can be shared by cells this call was never asked to touch ("no
/// shared-style mutation", 0.15.0's own safety requirement). `<fonts>`/`<fills>`/
/// `<borders>`/`<cellStyleXfs>` are never parsed or altered; only `<numFmts>` (appended
/// to, never rewritten) and `<cellXfs>` (existing entries copied byte-for-byte, new ones
/// appended) change.
///
/// Returns an effective per-sheet style-index overlay alongside the new document text;
/// only sheets participating in any pending cell-style operation are cloned. Unchanged
/// sheets fall back to `vm.cell_style_indices` during emission. The VM map itself is never
/// mutated here (`save_xlsx_impl` takes `&Vm`, not `&mut Vm`), so repeated saves remain
/// deterministic.
pub(super) fn resolve_pending_number_formats(
    vm: &Vm,
    starting_styles: &[u8],
) -> Option<(String, StyleIndexMap)> {
    if vm.xl.pending_number_formats.values().all(|m| m.is_empty()) {
        return None;
    }
    let xml = String::from_utf8_lossy(starting_styles).into_owned();

    let cell_xfs_container = reader::extract_raw_element(&xml, "cellXfs");
    let mut xfs = reader::extract_cell_xfs(&xml);
    if xfs.is_empty() {
        // No <cellXfs> at all, or an empty/self-closing one -- every cell's `s` still
        // defaults to index 0, so synthesize the same bare record `XLSX_STYLES` itself
        // ships, rather than leaving index 0 with nothing to clone from.
        xfs.push("<xf/>".to_string());
    }

    let mut custom_formats = reader::custom_number_formats(&xml);
    let numfmts_container = reader::extract_raw_element(&xml, "numFmts");
    let mut new_numfmt_entries = String::new();

    let pending_sheets = pending_cell_style_sheets(vm);
    let mut effective =
        clone_pending_cell_style_sheets(vm, &vm.xl.cell_style_indices, &pending_sheets);

    // A range shares one format, so the record for a given starting index and
    // format is worked out once.
    let mut resolved: std::collections::HashMap<(u32, &str), u32> = Default::default();
    for (sheet_key, edits) in &vm.xl.pending_number_formats {
        if edits.is_empty() {
            continue;
        }
        let sheet_indices = effective.entry(sheet_key.clone()).or_default();
        for (&(row, col), format_code) in edits {
            let current = sheet_indices.get(&(row, col)).copied().unwrap_or(0);
            if let Some(&index) = resolved.get(&(current, format_code.as_str())) {
                sheet_indices.insert((row, col), index);
                continue;
            }
            let num_fmt_id = match reader::resolve_number_format_id(format_code, &custom_formats) {
                reader::ResolvedNumFmt::Existing(id) => id,
                reader::ResolvedNumFmt::New(id) => {
                    custom_formats.insert(id, format_code.clone());
                    new_numfmt_entries.push_str(&format!(
                        "<numFmt numFmtId=\"{id}\" formatCode=\"{}\"/>",
                        xml_escape(format_code)
                    ));
                    id
                }
            };
            let current_xf = xfs
                .get(current as usize)
                .cloned()
                .unwrap_or_else(|| "<xf/>".to_string());
            let candidate = reader::with_num_fmt_id(&current_xf, num_fmt_id);
            let new_index = match xfs.iter().position(|xf| xf == &candidate) {
                Some(i) => i as u32,
                None => {
                    xfs.push(candidate);
                    (xfs.len() - 1) as u32
                }
            };
            resolved.insert((current, format_code.as_str()), new_index);
            sheet_indices.insert((row, col), new_index);
        }
    }

    let new_cell_xfs = format!(
        "<cellXfs count=\"{}\">{}</cellXfs>",
        xfs.len(),
        xfs.concat()
    );
    let mut new_xml = match &cell_xfs_container {
        Some(container) => xml.replacen(container.as_str(), &new_cell_xfs, 1),
        // CT_StyleSheet requires <cellXfs> in every real file; defensive fallback only.
        None => xml.replacen("</styleSheet>", &format!("{new_cell_xfs}</styleSheet>"), 1),
    };

    if !new_numfmt_entries.is_empty() {
        // `custom_formats` now holds every pre-existing custom entry plus every one
        // minted this call -- its length is exactly the new <numFmts count="...">.
        let final_count = custom_formats.len();
        new_xml = match &numfmts_container {
            Some(container) => {
                let inner_start = container.find('>').map(|i| i + 1).unwrap_or(0);
                let inner_end = container.rfind("</numFmts>").unwrap_or(container.len());
                let inner = &container[inner_start..inner_end];
                let rebuilt = format!(
                    "<numFmts count=\"{final_count}\">{inner}{new_numfmt_entries}</numFmts>"
                );
                new_xml.replacen(container.as_str(), &rebuilt, 1)
            }
            None => {
                let block =
                    format!("<numFmts count=\"{final_count}\">{new_numfmt_entries}</numFmts>");
                // Schema order: numFmts is the very first child of <styleSheet>, before
                // <fonts> -- inserted right before it rather than appended at the end.
                new_xml.replacen("<fonts", &format!("{block}<fonts"), 1)
            }
        };
    }

    Some((new_xml, effective))
}

/// Resolves `vm.pending_style_attrs` (`set_style`, 0.15.0-B) against `starting_styles` and
/// `starting_indices` -- unlike `resolve_pending_number_formats`, these are NOT always
/// `vm.cell_style_indices`/the raw passthrough bytes: `save_xlsx_impl` chains this call
/// AFTER `resolve_pending_number_formats`, passing that pass's own `(new_xml, effective)`
/// output back in here, so a cell touched by BOTH `set_number_format` and `set_style`
/// before one save gets both changes rather than one silently overwriting the other (an
/// independent second pass starting fresh from the original bytes would only ever see
/// one). Returns `None` when there's nothing pending, so the caller writes
/// `starting_styles` straight through unchanged.
///
/// Same "no shared-style mutation" contract as the number-format pass, now spanning FOUR
/// tables instead of one: `<fonts>`/`<fills>`/`<borders>` are found-or-appended (via
/// `reader::with_font_edit`/`build_solid_fill`/`with_border_edit` + a byte-comparison
/// dedup, same conservative under-dedupe-never-over-dedupe bias), then `<cellXfs>` is
/// found-or-appended pointing at the resulting font/fill/border indices --
/// `<cellStyleXfs>` itself is never mutated, only READ (see the `named_style` case below).
/// Literal RGB/ARGB colors only; a font/fill/border that already carries a theme-relative
/// color (`<color theme="N"/>`) keeps it verbatim when that property isn't the one being
/// edited (0.15.0-C's job to mint a new one).
///
/// A pending `named_style` request (0.15.0-C1) is resolved FIRST in the per-cell loop,
/// before any of the other five fields on the same edit: it looks the name up against
/// `<cellStyles>`, then REPLACES the candidate `<xf>` wholesale with a clone of the
/// referenced `<cellStyleXfs>` entry (plus `xfId` set) -- matching real Excel's own
/// behavior of baking the named style's font/fill/border/numFmt/alignment/protection
/// directly onto the cell's own `<cellXfs>` entry, confirmed against a real fixture (see
/// `StyleAttrEdit::named_style`'s own doc comment). Any font/fill/border/alignment/
/// protection ALSO requested on the same edit then applies on top of that replacement, in
/// the usual order below. Returns `Err` (aborting the whole save) if the requested name
/// isn't in this file's `<cellStyles>` -- no minting fallback, matching 0.15.0-C's
/// decision to exclude named-style CREATE from this phase entirely.
/// Extracts the four style-table lists a `StyleAttrEdit` can touch, with the same
/// single-default-entry fallback `resolve_pending_style_attrs` always used when a table
/// is entirely absent (a from-scratch `Vm()`'s minimal `XLSX_STYLES`, or a genuinely
/// malformed source) -- shared by every resolve pass that mints/reuses font/fill/
/// border/cellXf records (`resolve_pending_style_attrs`,
/// `resolve_pending_row_column_styles`), so both always see identical starting tables.
pub(super) fn extract_style_tables(
    xml: &str,
) -> (Vec<String>, Vec<String>, Vec<String>, Vec<String>) {
    let mut fonts = reader::extract_records(xml, "fonts", "font");
    if fonts.is_empty() {
        fonts.push("<font/>".to_string());
    }
    let mut fills = reader::extract_records(xml, "fills", "fill");
    if fills.is_empty() {
        fills.push("<fill><patternFill patternType=\"none\"/></fill>".to_string());
    }
    let mut borders = reader::extract_records(xml, "borders", "border");
    if borders.is_empty() {
        borders.push("<border><left/><right/><top/><bottom/><diagonal/></border>".to_string());
    }
    let mut xfs = reader::extract_cell_xfs(xml);
    if xfs.is_empty() {
        xfs.push("<xf/>".to_string());
    }
    (fonts, fills, borders, xfs)
}

pub(super) fn style_edit_touches_shared_table(edit: &vm::StyleAttrEdit) -> bool {
    edit.font.is_some() || edit.fill.is_some() || edit.border.is_some()
}

pub(super) fn reserialize_cell_xfs(xml: String, xfs: &[String]) -> String {
    let new_cell_xfs = format!(
        "<cellXfs count=\"{}\">{}</cellXfs>",
        xfs.len(),
        xfs.concat()
    );
    match reader::extract_raw_element(&xml, "cellXfs") {
        Some(old) => xml.replacen(old.as_str(), &new_cell_xfs, 1),
        None => xml.replacen("</styleSheet>", &format!("{new_cell_xfs}</styleSheet>"), 1),
    }
}

/// Re-serializes the four style tables back into `xml`'s `<styleSheet>`, replacing each
/// existing `<fonts>`/`<fills>`/`<borders>`/`<cellXfs>` element wholesale (or inserting
/// one at the correct schema position if the source never had it at all -- defensive
/// fallback only, every real file and `XLSX_STYLES` itself always has all four). Shared
/// by every resolve pass that can grow these tables.
pub(super) fn reserialize_style_tables(
    xml: String,
    fonts: &[String],
    fills: &[String],
    borders: &[String],
    xfs: &[String],
) -> String {
    let mut new_xml = xml;
    let new_fonts = format!(
        "<fonts count=\"{}\">{}</fonts>",
        fonts.len(),
        fonts.concat()
    );
    new_xml = match reader::extract_raw_element(&new_xml, "fonts") {
        Some(old) => new_xml.replacen(old.as_str(), &new_fonts, 1),
        // Schema order: fonts precedes fills. Defensive fallback only -- every real file
        // and XLSX_STYLES itself always has <fonts>.
        None => new_xml.replacen("<fills", &format!("{new_fonts}<fills"), 1),
    };
    let new_fills = format!(
        "<fills count=\"{}\">{}</fills>",
        fills.len(),
        fills.concat()
    );
    new_xml = match reader::extract_raw_element(&new_xml, "fills") {
        Some(old) => new_xml.replacen(old.as_str(), &new_fills, 1),
        None => new_xml.replacen("<borders", &format!("{new_fills}<borders"), 1),
    };
    let new_borders = format!(
        "<borders count=\"{}\">{}</borders>",
        borders.len(),
        borders.concat()
    );
    new_xml = match reader::extract_raw_element(&new_xml, "borders") {
        Some(old) => new_xml.replacen(old.as_str(), &new_borders, 1),
        None => new_xml.replacen("<cellStyleXfs", &format!("{new_borders}<cellStyleXfs"), 1),
    };
    let new_cell_xfs = format!(
        "<cellXfs count=\"{}\">{}</cellXfs>",
        xfs.len(),
        xfs.concat()
    );
    new_xml = match reader::extract_raw_element(&new_xml, "cellXfs") {
        Some(old) => new_xml.replacen(old.as_str(), &new_cell_xfs, 1),
        None => new_xml.replacen("</styleSheet>", &format!("{new_cell_xfs}</styleSheet>"), 1),
    };
    new_xml
}

/// Applies one `StyleAttrEdit` against `current_xf_index`'s existing `<xf>` record --
/// clones it, merges in only the requested font/fill/border/alignment/protection/
/// named-style properties, find-or-appends the result, and returns its index. Shared by
/// `resolve_pending_style_attrs` (per-cell, 0.15.0-B) and
/// `resolve_pending_row_column_styles` (per-row/-column, 0.15.0-C2) -- both need the
/// identical clone-merge-dedup logic; only WHERE the resulting index gets stored
/// afterward differs between the two callers.
#[allow(clippy::too_many_arguments)]
pub(super) fn apply_style_edit_to_xf(
    current_xf_index: usize,
    edit: &vm::StyleAttrEdit,
    xfs: &mut Vec<String>,
    fonts: &mut Vec<String>,
    fills: &mut Vec<String>,
    borders: &mut Vec<String>,
    cell_style_xfs: &[String],
    xml: &str,
) -> Result<u32, String> {
    let mut current_xf = xfs
        .get(current_xf_index)
        .cloned()
        .unwrap_or_else(|| "<xf/>".to_string());

    if let Some(name) = &edit.named_style {
        let xf_id = reader::named_style_xf_id(xml, name)
            .ok_or_else(|| format!("named style '{name}' not found in this file's <cellStyles>"))?;
        let style_xf = cell_style_xfs
            .get(xf_id as usize)
            .cloned()
            .unwrap_or_else(|| "<xf/>".to_string());
        current_xf = reader::with_attr(&style_xf, "xfId", &xf_id.to_string());
    }

    if let Some(font_edit) = &edit.font {
        let font_id = reader::span_attr_u32(&current_xf, "fontId") as usize;
        let current_font = fonts
            .get(font_id)
            .cloned()
            .unwrap_or_else(|| "<font/>".to_string());
        let candidate = reader::with_font_edit(&current_font, font_edit);
        let new_font_id = match fonts.iter().position(|f| f == &candidate) {
            Some(i) => i as u32,
            None => {
                fonts.push(candidate);
                (fonts.len() - 1) as u32
            }
        };
        current_xf = reader::with_attr(&current_xf, "fontId", &new_font_id.to_string());
        current_xf = reader::with_attr(&current_xf, "applyFont", "1");
    }
    if let Some(fill_edit) = &edit.fill {
        let candidate = reader::build_solid_fill(&fill_edit.color_argb);
        let new_fill_id = match fills.iter().position(|f| f == &candidate) {
            Some(i) => i as u32,
            None => {
                fills.push(candidate);
                (fills.len() - 1) as u32
            }
        };
        current_xf = reader::with_attr(&current_xf, "fillId", &new_fill_id.to_string());
        current_xf = reader::with_attr(&current_xf, "applyFill", "1");
    }
    if let Some(border_edit) = &edit.border {
        let border_id = reader::span_attr_u32(&current_xf, "borderId") as usize;
        let current_border = borders.get(border_id).cloned().unwrap_or_else(|| {
            "<border><left/><right/><top/><bottom/><diagonal/></border>".to_string()
        });
        let candidate = reader::with_border_edit(&current_border, border_edit);
        let new_border_id = match borders.iter().position(|b| b == &candidate) {
            Some(i) => i as u32,
            None => {
                borders.push(candidate);
                (borders.len() - 1) as u32
            }
        };
        current_xf = reader::with_attr(&current_xf, "borderId", &new_border_id.to_string());
        current_xf = reader::with_attr(&current_xf, "applyBorder", "1");
    }
    if let Some(alignment_edit) = &edit.alignment {
        let new_alignment = reader::merged_alignment_span(&current_xf, alignment_edit);
        current_xf = reader::with_ordered_child(
            &current_xf,
            "alignment",
            &reader::XF_CHILD_ORDER,
            Some(&new_alignment),
        );
        current_xf = reader::with_attr(&current_xf, "applyAlignment", "1");
    }
    if let Some(protection_edit) = &edit.protection {
        let new_protection = reader::merged_protection_span(&current_xf, protection_edit);
        current_xf = reader::with_ordered_child(
            &current_xf,
            "protection",
            &reader::XF_CHILD_ORDER,
            Some(&new_protection),
        );
        current_xf = reader::with_attr(&current_xf, "applyProtection", "1");
    }

    Ok(match xfs.iter().position(|xf| xf == &current_xf) {
        Some(i) => i as u32,
        None => {
            xfs.push(current_xf);
            (xfs.len() - 1) as u32
        }
    })
}

pub(super) fn resolve_pending_style_attrs(
    vm: &Vm,
    starting_styles: &[u8],
    starting_indices: &StyleIndexMap,
) -> Result<Option<(String, StyleIndexMap)>, String> {
    if vm.xl.pending_style_attrs.values().all(|m| m.is_empty()) {
        return Ok(None);
    }
    let xml = String::from_utf8_lossy(starting_styles).into_owned();
    let touches_shared_tables = vm
        .xl
        .pending_style_attrs
        .values()
        .flatten()
        .any(|(_, edit)| style_edit_touches_shared_table(edit));
    let (mut fonts, mut fills, mut borders, mut xfs) = if touches_shared_tables {
        extract_style_tables(&xml)
    } else {
        (
            Vec::new(),
            Vec::new(),
            Vec::new(),
            reader::extract_cell_xfs(&xml),
        )
    };
    if xfs.is_empty() {
        xfs.push("<xf/>".to_string());
    }
    let cell_style_xfs = reader::extract_records(&xml, "cellStyleXfs", "xf");

    let pending_sheets = pending_cell_style_sheets(vm);
    let mut effective = clone_pending_cell_style_sheets(vm, starting_indices, &pending_sheets);

    // Cells styled together share their starting index and edit; the record
    // for such a pair is built once. Only a few are remembered, so a sheet of
    // all-different edits costs no more than before.
    let mut resolved: Vec<(usize, &vm::StyleAttrEdit, u32)> = Vec::new();
    for (sheet_key, edits) in &vm.xl.pending_style_attrs {
        if edits.is_empty() {
            continue;
        }
        let sheet_indices = effective.entry(sheet_key.clone()).or_default();
        for (&(row, col), edit) in edits {
            let current_index = sheet_indices.get(&(row, col)).copied().unwrap_or(0) as usize;
            let known = resolved
                .iter()
                .find(|&&(index, seen, _)| index == current_index && seen == edit);
            let new_index = match known {
                Some(&(_, _, index)) => index,
                None => {
                    let index = apply_style_edit_to_xf(
                        current_index,
                        edit,
                        &mut xfs,
                        &mut fonts,
                        &mut fills,
                        &mut borders,
                        &cell_style_xfs,
                        &xml,
                    )?;
                    if resolved.len() < 64 {
                        resolved.push((current_index, edit, index));
                    }
                    index
                }
            };
            sheet_indices.insert((row, col), new_index);
        }
    }

    let new_xml = if touches_shared_tables {
        reserialize_style_tables(xml, &fonts, &fills, &borders, &xfs)
    } else {
        reserialize_cell_xfs(xml, &xfs)
    };
    Ok(Some((new_xml, effective)))
}

pub(super) type RowStyleIndexMap =
    std::collections::HashMap<String, std::collections::HashMap<u32, u32>>;
pub(super) type ColumnStyleRangeMap = std::collections::HashMap<String, Vec<(u32, u32, u32)>>;

pub(super) fn pending_row_column_style_sheets(vm: &Vm) -> std::collections::HashSet<String> {
    vm.xl
        .pending_row_styles
        .iter()
        .filter(|(_, edits)| !edits.is_empty())
        .map(|(sheet, _)| sheet.clone())
        .chain(
            vm.xl
                .pending_column_styles
                .iter()
                .filter(|(_, edits)| !edits.is_empty())
                .map(|(sheet, _)| sheet.clone()),
        )
        .collect()
}

/// Resolves `vm.pending_row_styles`/`vm.pending_column_styles` (`set_row_style`/
/// `set_column_style`, 0.15.0-C2) -- chained after `resolve_pending_style_attrs` at save
/// time, sharing the SAME font/fill/border/cellXf tables (both mint into the same
/// `<cellXfs>`, so an independent pass starting fresh here would risk near-duplicate
/// records or index collisions with whatever the cell-level pass just appended -- same
/// "must chain, not run independently" reasoning as `resolve_pending_style_attrs`'s own
/// doc comment against `resolve_pending_number_formats`).
///
/// Row styles resolve like `pending_style_attrs`'s per-cell case (a plain per-row index
/// map). Column styles are range-shaped (`(min, max, style_index)`, like
/// `column_widths`) -- setting ONE column's style splits any existing range that
/// contains it into up to two remaining sub-ranges (before/after), then appends a fresh
/// singleton `(col, col, new_index)` for the touched column, mirroring how real Excel
/// itself fragments a `<cols>` run when an individual column's formatting changes.
pub(super) fn resolve_pending_row_column_styles(
    vm: &Vm,
    starting_styles: &[u8],
    starting_row_styles: &RowStyleIndexMap,
    starting_column_styles: &ColumnStyleRangeMap,
) -> Result<Option<(String, RowStyleIndexMap, ColumnStyleRangeMap)>, String> {
    if vm.xl.pending_row_styles.values().all(|m| m.is_empty())
        && vm.xl.pending_column_styles.values().all(|m| m.is_empty())
    {
        return Ok(None);
    }
    let xml = String::from_utf8_lossy(starting_styles).into_owned();
    let touches_shared_tables = vm
        .xl
        .pending_row_styles
        .values()
        .flatten()
        .chain(vm.xl.pending_column_styles.values().flatten())
        .any(|(_, edit)| style_edit_touches_shared_table(edit));
    let (mut fonts, mut fills, mut borders, mut xfs) = if touches_shared_tables {
        extract_style_tables(&xml)
    } else {
        (
            Vec::new(),
            Vec::new(),
            Vec::new(),
            reader::extract_cell_xfs(&xml),
        )
    };
    if xfs.is_empty() {
        xfs.push("<xf/>".to_string());
    }
    let cell_style_xfs = reader::extract_records(&xml, "cellStyleXfs", "xf");

    let pending_sheets = pending_row_column_style_sheets(vm);
    let mut effective_rows: RowStyleIndexMap = pending_sheets
        .iter()
        .map(|sheet| {
            (
                sheet.clone(),
                starting_row_styles.get(sheet).cloned().unwrap_or_default(),
            )
        })
        .collect();
    let mut effective_cols: ColumnStyleRangeMap = pending_sheets
        .iter()
        .map(|sheet| {
            (
                sheet.clone(),
                starting_column_styles
                    .get(sheet)
                    .cloned()
                    .unwrap_or_default(),
            )
        })
        .collect();

    for (sheet_key, edits) in &vm.xl.pending_row_styles {
        if edits.is_empty() {
            continue;
        }
        let sheet_rows = effective_rows.entry(sheet_key.clone()).or_default();
        for (&row, edit) in edits {
            let current_index = sheet_rows.get(&row).copied().unwrap_or(0) as usize;
            let new_index = apply_style_edit_to_xf(
                current_index,
                edit,
                &mut xfs,
                &mut fonts,
                &mut fills,
                &mut borders,
                &cell_style_xfs,
                &xml,
            )?;
            sheet_rows.insert(row, new_index);
        }
    }

    for (sheet_key, edits) in &vm.xl.pending_column_styles {
        if edits.is_empty() {
            continue;
        }
        let sheet_cols = effective_cols.entry(sheet_key.clone()).or_default();
        for (&col, edit) in edits {
            let current_index = sheet_cols
                .iter()
                .find(|&&(min, max, _)| min <= col && col <= max)
                .map(|&(_, _, s)| s)
                .unwrap_or(0) as usize;
            let new_index = apply_style_edit_to_xf(
                current_index,
                edit,
                &mut xfs,
                &mut fonts,
                &mut fills,
                &mut borders,
                &cell_style_xfs,
                &xml,
            )?;
            let mut remaining: Vec<(u32, u32, u32)> = Vec::with_capacity(sheet_cols.len() + 1);
            for &(min, max, style) in sheet_cols.iter() {
                if col < min || col > max {
                    remaining.push((min, max, style));
                    continue;
                }
                if min < col {
                    remaining.push((min, col - 1, style));
                }
                if col < max {
                    remaining.push((col + 1, max, style));
                }
            }
            remaining.push((col, col, new_index));
            *sheet_cols = remaining;
        }
    }

    let new_xml = if touches_shared_tables {
        reserialize_style_tables(xml, &fonts, &fills, &borders, &xfs)
    } else {
        reserialize_cell_xfs(xml, &xfs)
    };
    Ok(Some((new_xml, effective_rows, effective_cols)))
}

/// Resolves `vm.pending_style_copies` (`copy_style`, 0.15.0-C1) against `starting_indices`
/// -- chained LAST at save time, after BOTH `resolve_pending_number_formats` and
/// `resolve_pending_style_attrs`, so a `copy_style` call picks up whatever the source cell
/// resolved to from either of those passes automatically (see `Vm::pending_style_copies`'s
/// own doc comment). Pure index aliasing: a destination cell is pointed at EXACTLY the
/// same style index the source cell already resolves to -- multiple cells sharing one
/// index is exactly what a style table already supports, so this never mints a new
/// `<xf>`/font/fill/border/numFmt record and never touches the styles.xml bytes
/// themselves. Returns `None` when there's nothing pending, so the caller reuses
/// `starting_indices`/`starting_styles` unchanged.
///
/// Snapshots each sheet's indices before applying any copy in that sheet's batch, rather
/// than reading and writing the same live map -- so if one `copy_style` call's destination
/// happens to be another (same-batch) call's source, resolution isn't order-dependent on
/// `HashMap` iteration order.
pub(super) fn resolve_pending_style_copies(
    vm: &Vm,
    starting_indices: &StyleIndexMap,
) -> Option<StyleIndexMap> {
    if vm.xl.pending_style_copies.values().all(|m| m.is_empty()) {
        return None;
    }
    let pending_sheets = pending_cell_style_sheets(vm);
    let mut effective = clone_pending_cell_style_sheets(vm, starting_indices, &pending_sheets);
    for (sheet_key, copies) in &vm.xl.pending_style_copies {
        if copies.is_empty() {
            continue;
        }
        let source_snapshot = effective.get(sheet_key).cloned().unwrap_or_default();
        let sheet_indices = effective.entry(sheet_key.clone()).or_default();
        for (&dest, &src) in copies {
            let src_index = source_snapshot.get(&src).copied().unwrap_or(0);
            sheet_indices.insert(dest, src_index);
        }
    }
    Some(effective)
}
