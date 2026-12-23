//! Planning which parts a save writes.

use super::*;

/// 0.10.0-D, slice D1: one worksheet's complete set of output identifiers, computed once
/// per save by `plan_worksheet_output` rather than independently re-derived at each of the
/// several places that used to compute `sheet{i+1}.xml`/`sheetId`/`r:id` on their own
/// (`build_xlsx_content_types`, `build_xlsx_workbook`, `build_xlsx_workbook_rels`, and the
/// per-sheet write loop in `save_xlsx_impl`).
///
/// `output_part_name` is the load-bearing field this slice exists for: an EXISTING sheet
/// (one with a `WorksheetOrigin.original_part_name`) keeps that exact part name regardless
/// of its position in this save's `<sheets>` order, rather than being renumbered to
/// `sheet{i+1}.xml` every time. This is what lets a worksheet-level `.rels` file — which
/// already survives keyed by its ORIGINAL part path via the generic passthrough mechanism,
/// untouched by this slice — land back next to the worksheet content it actually belongs
/// to, instead of the two silently drifting apart on any save where sheets aren't in
/// exactly their original left-to-right order. Restoring the `r:id` REFERENCE inside that
/// worksheet content (so `check_source_references()`'s `SOURCE_REFERENCE_LOSS` actually
/// clears) is 0.10.0-D's later slice D2, not this one — D1 only makes sure content and
/// `.rels` land at the same path again.
///
/// A NEW sheet (no origin) gets a freshly allocated `sheetN.xml` that can't collide with
/// any part name that ever existed in the source file, including a deleted sheet's — see
/// `plan_worksheet_output`'s own doc comment for why that matters even before deleted-sheet
/// part cleanup exists (that's a later D slice too).
pub(super) struct WorksheetOutputPlan {
    pub(super) sheet_key: String,
    pub(super) display_name: String,
    pub(super) sheet_id: String,
    /// Positional (`rId{1-based index in this save's sheet order}`) — unrelated to a
    /// sheet's origin identity, purely internal to this writer's own
    /// `workbook.xml`/`workbook.xml.rels` pair (see `build_xlsx_workbook`'s original doc
    /// comment on this point, predating this struct).
    pub(super) workbook_rel_id: String,
    pub(super) output_part_name: String,
    /// The sheet's own `_rels/sheetN.xml.rels` path, derived from `output_part_name`.
    /// `save_xlsx_impl`'s `rels_survived` check uses this to confirm the `.rels` actually
    /// made it into `passthrough` before splicing any relationship-backed element back —
    /// see `OpaqueWorksheetFragments::table_parts`'s doc comment.
    pub(super) output_rels_name: String,
    /// Has a `WorksheetOrigin` with a real `original_part_name` — false for a sheet
    /// created purely in-VBA (`Sheets.Add`), which can never have relationship-backed
    /// content to restore. `D4` will also use this to decide whether a deleted sheet's
    /// exclusively-reachable target parts need cleaning up.
    pub(super) is_existing: bool,
}

/// Extracts `N` from a `xl/worksheets/sheetN.xml`-shaped part name (any prefix that
/// literally matches this pattern; a non-standard worksheet part name, which ECMA-376
/// technically permits but no fixture in this repo has ever shown, simply doesn't
/// contribute a reserved number — safe, since `plan_worksheet_output`'s existing-sheet
/// path never re-derives a number from a name at all, only new-sheet allocation does).
pub(super) fn parse_sheet_part_number(name: &str) -> Option<u32> {
    name.strip_prefix("xl/worksheets/sheet")?
        .strip_suffix(".xml")?
        .parse()
        .ok()
}

/// Same shape as `parse_sheet_part_number`, for `xl/tables/tableN.xml` (0.16.0-A3) —
/// `create_table`'s freshly-minted table parts must never collide with a number that
/// already exists in the source, mirroring the sheet-numbering policy's own "never reuse
/// a number that ever existed" rule (see `plan_worksheet_output`'s own doc comment).
pub(super) fn parse_table_part_number(name: &str) -> Option<u32> {
    name.strip_prefix("xl/tables/table")?
        .strip_suffix(".xml")?
        .parse()
        .ok()
}

/// `part` -> its own `_rels/<file>.rels` sibling path, the fixed relative-path rule every
/// OOXML part's own `.rels` file follows (a `_rels` sibling directory of the part, named
/// `<part-filename>.rels`) -- a `.rels` file is never itself a relationship TARGET, it's
/// discovered by this naming convention. Used both for a worksheet's own output rels name
/// (0.10.0-D1) and, generically, by `deleted_sheet_prunable_parts`'s reachability walk
/// (0.10.0-D4) -- the name predates the second use but the logic needed no change.
pub(super) fn part_rels_name(part_name: &str) -> String {
    match part_name.rsplit_once('/') {
        Some((dir, file)) => format!("{dir}/_rels/{file}.rels"),
        None => format!("_rels/{part_name}.rels"),
    }
}

/// Builds one `WorksheetOutputPlan` per sheet in `sheet_names` (this save's real order,
/// `Vm::sheet_order`). `reserved_part_numbers` is every `sheetN.xml` number that ever
/// existed in the source file (see `save_xlsx_impl`'s own doc comment on
/// `reserved_sheet_part_numbers` for why deleted sheets' numbers must be included too) —
/// empty for a from-scratch `Vm` or an `.ods` source, in which case a new sheet's number
/// is derived from surviving origins' own part names instead (there's no raw source file
/// to scan, but existing sheets can still have origins from an earlier load).
pub(super) fn plan_worksheet_output(
    sheet_names: &[String],
    origins: &std::collections::HashMap<String, WorksheetOrigin>,
    reserved_part_numbers: &[u32],
) -> Vec<WorksheetOutputPlan> {
    let mut reserved: Vec<u32> = reserved_part_numbers.to_vec();
    if reserved.is_empty() {
        reserved.extend(
            origins
                .values()
                .filter_map(|o| o.original_part_name.as_deref())
                .filter_map(parse_sheet_part_number),
        );
    }
    let mut next_fresh_part_n = reserved.into_iter().max().unwrap_or(0);

    let max_original_id: u32 = sheet_names
        .iter()
        .filter_map(|name| origins.get(name))
        .filter_map(|o| o.original_sheet_id.as_deref())
        .filter_map(|id| id.parse::<u32>().ok())
        .max()
        .unwrap_or(0);
    let mut next_fresh_id = max_original_id;

    sheet_names
        .iter()
        .enumerate()
        .map(|(i, sheet_key)| {
            let origin = origins.get(sheet_key);
            let output_part_name = match origin.and_then(|o| o.original_part_name.clone()) {
                Some(part) => part,
                None => {
                    next_fresh_part_n += 1;
                    format!("xl/worksheets/sheet{next_fresh_part_n}.xml")
                }
            };
            let sheet_id = match origin.and_then(|o| o.original_sheet_id.clone()) {
                Some(id) => id,
                None => {
                    next_fresh_id += 1;
                    next_fresh_id.to_string()
                }
            };
            let display_name = origin
                .and_then(|o| o.original_display_name.clone())
                .unwrap_or_else(|| sheet_key.clone());
            WorksheetOutputPlan {
                sheet_key: sheet_key.clone(),
                display_name,
                sheet_id,
                workbook_rel_id: format!("rId{}", i + 1),
                output_rels_name: part_rels_name(&output_part_name),
                is_existing: origin.and_then(|o| o.original_part_name.as_ref()).is_some(),
                output_part_name,
            }
        })
        .collect()
}

/// The directory a `.rels` file's own relative `Target` attributes are resolved against
/// -- e.g. `"xl/worksheets/_rels/sheet1.xml.rels"` -> `"xl/worksheets/"`, `"_rels/.rels"`
/// (the package root's own rels, no owning part) -> `""`. Mirrors
/// `compat/oracle-excel-com/mechanical_check.py`'s `_rels_target_dir`.
pub(super) fn rels_target_dir(rels_name: &str) -> &str {
    match rels_name.rfind("/_rels/") {
        Some(idx) => &rels_name[..idx + 1],
        None => "",
    }
}

/// One-hop internal relationship targets declared by the `.rels` part named `rels_name`,
/// resolved to normalized part paths. Empty if `rels_name` is absent from `raw_entries`
/// or not valid UTF-8. Doesn't filter `TargetMode="External"` (the raw
/// `reader::workbook_rels_decls` parse doesn't carry that attribute at all) -- harmless
/// here, same as in `carry_over_rels`'s existing use of the same parse: an external
/// target (a URL, not a part path) never matches any real `raw_entries` key, so it just
/// never affects set membership against real parts.
pub(super) fn direct_rel_targets(
    raw_entries: &std::collections::HashMap<String, Vec<u8>>,
    rels_name: &str,
) -> std::collections::HashSet<String> {
    let Some(text) = raw_entries
        .get(rels_name)
        .and_then(|bytes| std::str::from_utf8(bytes).ok())
    else {
        return Default::default();
    };
    let base = rels_target_dir(rels_name);
    reader::workbook_rels_decls(text)
        .into_iter()
        .map(|(_, target)| normalize_part_path(&format!("{base}{target}")))
        .collect()
}

/// BFS over `raw_entries`' package relationship graph, starting from `roots` (each
/// reached via its own `part_rels_name()` sibling, per OPC convention). Returns every
/// part transitively reachable, INCLUDING the roots themselves and every `.rels` file
/// walked along the way -- a `.rels` file isn't a relationship target, but "belongs to"
/// the part that owns it for pruning purposes (see `deleted_sheet_prunable_parts`).
///
/// `exclude` is filtered at EVERY hop, not just the roots: a deleted sheet's own
/// worksheet part can be re-discovered via more than one path in the source's graph (its
/// own edge in `xl/_rels/workbook.xml.rels`, but also indirectly via `_rels/.rels` ->
/// `xl/workbook.xml` -> that same unfiltered `.rels`) -- filtering only the seed set
/// stops the first path but not the second, silently reintroducing the deleted sheet (and
/// everything reachable from it) as "reachable elsewhere". Mirrors
/// `compat/oracle-excel-com/mechanical_check.py`'s `_reachable_closure` exactly (verified
/// independently in Python before this was written -- see that file's Case N self-test,
/// which caught this exact bug first).
pub(super) fn reachable_closure(
    raw_entries: &std::collections::HashMap<String, Vec<u8>>,
    roots: impl IntoIterator<Item = String>,
    exclude: &std::collections::HashSet<String>,
) -> std::collections::HashSet<String> {
    let mut seen: std::collections::HashSet<String> =
        roots.into_iter().filter(|p| !exclude.contains(p)).collect();
    let mut queue: Vec<String> = seen.iter().cloned().collect();
    while let Some(part) = queue.pop() {
        let rels_name = part_rels_name(&part);
        if raw_entries.contains_key(&rels_name) {
            seen.insert(rels_name.clone());
            for target in direct_rel_targets(raw_entries, &rels_name) {
                if exclude.contains(&target) || seen.contains(&target) {
                    continue;
                }
                seen.insert(target.clone());
                queue.push(target);
            }
        }
    }
    seen
}

/// 0.10.0-D4: the set of `raw_entries` part names that should be pruned from output
/// because they are reachable ONLY from a sheet no longer present in `sheet_order` --
/// computed purely from the source's own relationship graph, independent of anything
/// already decided about `passthrough`. Empty if no sheet was deleted.
///
/// A part reachable from a deleted sheet AND from anything else (a surviving sheet, or a
/// workbook-level relationship via `xl/_rels/workbook.xml.rels` or the root
/// `_rels/.rels`) is never included -- shared parts must survive regardless of how many
/// referencing sheets are gone. Closes ROADMAP.md Known gaps item 15: before this, a
/// deleted sheet's own `.rels` (and whatever it exclusively pointed at) survived as an
/// orphan, invisible to `mechanical_check.py`'s structural checks alone -- see
/// `compat/oracle-excel-com/mechanical_check.py`'s `check_deleted_sheet_cleanup`, the
/// dedicated checker written and self-test-verified before this function, per this
/// project's fixture/design-doc-recorded hard gate.
pub(super) fn deleted_sheet_prunable_parts(
    raw_entries: &std::collections::HashMap<String, Vec<u8>>,
    worksheet_origins: &std::collections::HashMap<String, WorksheetOrigin>,
    sheet_order: &[String],
) -> std::collections::HashSet<String> {
    let deleted_parts: std::collections::HashSet<String> = worksheet_origins
        .iter()
        .filter(|(key, _)| !sheet_order.iter().any(|s| s == *key))
        .filter_map(|(_, origin)| origin.original_part_name.clone())
        .collect();
    if deleted_parts.is_empty() {
        return Default::default();
    }
    let surviving_parts: std::collections::HashSet<String> = worksheet_origins
        .iter()
        .filter(|(key, _)| sheet_order.iter().any(|s| s == *key))
        .filter_map(|(_, origin)| origin.original_part_name.clone())
        .collect();

    let mut elsewhere_roots: Vec<String> = surviving_parts.into_iter().collect();
    elsewhere_roots.extend(direct_rel_targets(
        raw_entries,
        "xl/_rels/workbook.xml.rels",
    ));
    elsewhere_roots.extend(direct_rel_targets(raw_entries, "_rels/.rels"));
    let reachable_elsewhere = reachable_closure(raw_entries, elsewhere_roots, &deleted_parts);

    let reachable_from_deleted = reachable_closure(
        raw_entries,
        deleted_parts.iter().cloned(),
        &Default::default(),
    );

    reachable_from_deleted
        .difference(&reachable_elsewhere)
        .filter(|p| raw_entries.contains_key(p.as_str()))
        .cloned()
        .collect()
}

/// Parts this writer always regenerates from `Vm` state — everything else read
/// from a passthrough source is copied through byte-for-byte (Milestone: safe
/// round-trip). Pattern-matched rather than checking against `sheet{i+1}.xml`
/// for `i in 0..sheet_names.len()`: a real workbook can have non-sequential
/// worksheet part names (e.g. sheets deleted, leaving `sheet2.xml`/
/// `sheet3.xml` as survivors) — keying exclusion off *this writer's own*
/// sequential naming would leave such a stale original part sitting alongside
/// the freshly-regenerated `sheet1.xml`. See `docs/xlsx-architecture.md`.
pub(super) fn is_writer_owned_part(name: &str) -> bool {
    matches!(
        name,
        "[Content_Types].xml"
            | "_rels/.rels"
            | "xl/workbook.xml"
            | "xl/_rels/workbook.xml.rels"
            | "xl/sharedStrings.xml"
            | "xl/styles.xml"
    ) || (name.starts_with("xl/worksheets/")
        && name.ends_with(".xml")
        && !name["xl/worksheets/".len()..].contains('/'))
}

/// Returns whether a source package contains relationship-backed chart/drawing or
/// pivot content whose references this writer cannot yet rewrite after a structural
/// edit. Failing before the temporary output is created is intentionally conservative:
/// silently dropping an owner element would leave the user's edit looking successful
/// while changing the workbook's visible objects.
pub(super) fn has_unrewritable_structural_ooxml_refs(
    raw_entries: &std::collections::HashMap<String, Vec<u8>>,
    allow_sheet_rename: bool,
) -> bool {
    let has_drawing_owner = raw_entries.iter().any(|(name, bytes)| {
        name.starts_with("xl/worksheets/")
            && name.ends_with(".xml")
            && (bytes.windows(b"<drawing".len()).any(|w| w == b"<drawing")
                || bytes
                    .windows(b"<legacyDrawing".len())
                    .any(|w| w == b"<legacyDrawing"))
    });
    let has_pivot_owner = raw_entries.get("xl/workbook.xml").is_some_and(|bytes| {
        bytes
            .windows(b"<pivotCaches".len())
            .any(|w| w == b"<pivotCaches")
    });
    let has_chart_or_pivot_relationship = raw_entries.iter().any(|(name, bytes)| {
        name.ends_with(".rels")
            && (bytes.windows(b"/chart".len()).any(|w| w == b"/chart")
                || bytes.windows(b"/pivot".len()).any(|w| w == b"/pivot"))
    });
    (has_pivot_owner && !allow_sheet_rename)
        || (has_drawing_owner && has_chart_or_pivot_relationship && !allow_sheet_rename)
}
