//! The xlsx save pipeline.

use super::*;

pub(super) fn save_xlsx_impl(
    vm: &Vm,
    path: &str,
    sync: bool,
    verify_readback: bool,
    // Stored, not compressed: for a temporary package read straight back.
    scratch: bool,
) -> Result<(), String> {
    use std::collections::HashMap;
    use std::io::Read;
    use std::io::Write;

    if vm.cancellation_requested() {
        return Err("CANCELED: workbook save was canceled".to_string());
    }

    // Real tab order, not `vm.sheet_names()`'s alphabetical order — a
    // workbook's physical sheet order (part naming, `<sheets>` order,
    // sheetId assignment) must match the source, not a sort. Found via a
    // synthetic "Zebra"/"Alpha" fixture that round-tripped as "Alpha"/
    // "Zebra". `sheet_order` is `Vm`'s parallel, insertion-ordered sheet
    // list; see its doc comment for how it's kept in sync with `sheets`.
    let sheet_names = vm.xl.sheet_order.clone();

    // Shared strings get their indices as the worksheets are written (sheet
    // by sheet, row-major), so each string cell is looked up once. The
    // index borrows the cells' own strings.
    let mut str_index = StrIndex::default();
    let mut source_shared_strings_xml: Option<String> = None;

    let passthrough_source = vm.xl.loaded_workbook_path.as_deref().filter(|p| {
        let l = p.to_lowercase();
        [".xlsx", ".xlsm", ".xltx", ".xltm"]
            .iter()
            .any(|ext| l.ends_with(ext))
    });
    let lower_path = path.to_lowercase();
    let is_template_output = lower_path.ends_with(".xltx") || lower_path.ends_with(".xltm");
    let is_xlsm_output = lower_path.ends_with(".xlsm") || lower_path.ends_with(".xltm");

    let mut passthrough: Vec<(String, Vec<u8>)> = Vec::new();
    let mut passthrough_source_names: Vec<String> = Vec::new();
    let mut source_archive_for_save: Option<zip::ZipArchive<std::fs::File>> = None;
    let mut defer_source_shared_strings = false;
    let mut has_vba = false;
    let mut carried_overrides: Vec<(String, String)> = Vec::new();
    // Other workbook-level relationships (theme, calcChain, etc.) whose target part
    // survives as a passthrough entry -- see the loop below for why this is needed at
    // all: a part being copied through byte-for-byte does NOT mean anything still
    // references it. Excel found and confirmed this live (a real .xlsm's own
    // theme/theme1.xml, copied through correctly, refused to open at all once its
    // workbook.xml.rels relationship vanished -- an orphaned part, not just a stale
    // one). (Type, Target) pairs; Target is re-relativized against "xl/" by
    // build_xlsx_workbook_rels, matching how workbook.xml.rels' own Target values work.
    let mut carried_rels: Vec<(String, String)> = Vec::new();
    let mut source_workbook_rels_xml: Option<String> = None;
    let mut source_relationship_parts: std::collections::HashMap<String, String> =
        std::collections::HashMap::new();
    let mut original_drawing_relationship_max: std::collections::HashMap<String, u32> =
        std::collections::HashMap::new();
    let mut surviving_source_parts = std::collections::HashSet::new();
    // Same idea as `carried_rels`, but for the root `_rels/.rels` file (docProps/core.xml,
    // docProps/app.xml, ...) -- see `carried_rels`'s own comment below for why this is
    // needed at all.
    let mut carried_root_rels: Vec<(String, String)> = Vec::new();
    // xl/styles.xml is writer-owned (never enters the generic `passthrough` loop
    // below, via `is_writer_owned_part`) but, unlike the other writer-owned parts,
    // its CONTENT is conditionally passed through rather than always regenerated
    // from the hardcoded `XLSX_STYLES` minimal stylesheet -- these raw bytes are the
    // starting point either way, byte-for-byte when nothing touched styles (still true
    // for every VBA statement -- `Range.Interior.Color =`/`.NumberFormat =` remain
    // explicit no-ops), or as `resolve_pending_number_formats`'s input when
    // `set_number_format` (0.15.0-A) has pending edits. See `docs/xlsx-architecture.md`.
    let mut passthrough_styles: Option<Vec<u8>> = None;
    // Original worksheet XML text, keyed by lowercased sheet name (matching
    // `worksheet_origins`'/`sheet_names()`'s own key space) — the source for
    // 0.10.0-B's opaque-fragment passthrough (see `write_xlsx_sheet`'s
    // `root_attrs`/`sheet_views` params). Only populated for sheets with a known
    // `WorksheetOrigin` whose `original_part_name` resolves to a real passthrough
    // entry; a new sheet (no origin) or an .ods source (no `raw_entries` at all)
    // falls back to `write_xlsx_sheet`'s hardcoded minimal defaults.
    // Worksheet source XML is consumed one sheet at a time during output. Keeping
    // ownership here (rather than cloning fragments) lets completed sheets release
    // their full source text before the next sheet is streamed.
    let mut sheet_source_xml: HashMap<String, String> = HashMap::new();
    // Original xl/workbook.xml text -- the source for 0.10.0-C's opaque-fragment
    // passthrough (see `OpaqueWorkbookFragments`), same mechanism as `sheet_source_xml`
    // above but for the single, fixed-path workbook part rather than per-sheet parts.
    let mut workbook_source_xml: Option<String> = None;
    // Every "xl/worksheets/sheetN.xml" part number that ever existed in the SOURCE file
    // -- not just the sheets that survived to this save. A fresh worksheet part name
    // (0.10.0-D's WorksheetOutputPlan, see below) must never collide with one of these,
    // including a deleted sheet's original number -- a deliberate, permanent policy
    // (never reuse a freed number), not merely a stopgap made moot by D4's pruning below:
    // reuse would let a stale, not-yet-understood future reference collide with a
    // brand-new sheet, which pruning's own "reachable elsewhere" analysis cannot rule out
    // for parts this writer has never modeled at all.
    let mut reserved_sheet_part_numbers: Vec<u32> = Vec::new();
    // Same policy as `reserved_sheet_part_numbers`, for `xl/tables/tableN.xml`
    // (0.16.0-A3's `create_table`) -- empty for a from-scratch `Vm` (nothing to reserve).
    let mut reserved_table_part_numbers: Vec<u32> = Vec::new();
    // Every part name in the source package, so freshly created comments/VML
    // parts never reuse a name (even one this save drops).
    let mut source_part_names: std::collections::HashSet<String> = std::collections::HashSet::new();
    let allow_sheet_rename = vm.xl.ooxml_structural_edit_dirty && vm.xl.sheet_rename_only;
    let has_chart_series_edits = !vm.xl.chart_series_edits.is_empty();
    let has_chart_creations = !vm.xl.chart_creations.is_empty();
    let has_chart_series_line_color_edits = !vm.xl.chart_series_line_color_edits.is_empty();
    let has_chart_series_fill_color_edits = !vm.xl.chart_series_fill_color_edits.is_empty();
    let has_chart_title_edits = !vm.xl.chart_title_edits.is_empty();
    let has_chart_legend_position_edits = !vm.xl.chart_legend_position_edits.is_empty();
    let has_chart_style_edits = !vm.xl.chart_style_edits.is_empty();
    let has_chart_axis_title_edits = !vm.xl.chart_axis_title_edits.is_empty();
    let has_chart_legend_overlay_edits = !vm.xl.chart_legend_overlay_edits.is_empty();
    let has_chart_data_labels_edits = !vm.xl.chart_data_labels_edits.is_empty();
    let has_pivot_source_edits = !vm.xl.pivot_source_edits.is_empty();
    let has_drawing_anchor_edits = !vm.xl.drawing_anchor_edits.is_empty();
    let has_drawing_shape_name_edits = !vm.xl.drawing_shape_name_edits.is_empty();
    let has_drawing_shape_description_edits = !vm.xl.drawing_shape_description_edits.is_empty();
    let has_drawing_shape_title_edits = !vm.xl.drawing_shape_title_edits.is_empty();
    let has_drawing_shape_text_edits = !vm.xl.drawing_shape_text_edits.is_empty();
    let has_drawing_shape_text_run_edits = !vm.xl.drawing_shape_text_run_edits.is_empty();
    let has_drawing_shape_hidden_edits = !vm.xl.drawing_shape_hidden_edits.is_empty();
    let has_drawing_shape_rotation_edits = !vm.xl.drawing_shape_rotation_edits.is_empty();
    let has_drawing_shape_flip_edits = !vm.xl.drawing_shape_flip_edits.is_empty();
    let has_drawing_shape_fill_edits = !vm.xl.drawing_shape_fill_edits.is_empty();
    let has_drawing_shape_line_edits = !vm.xl.drawing_shape_line_edits.is_empty();
    let has_drawing_shape_line_width_edits = !vm.xl.drawing_shape_line_width_edits.is_empty();
    let has_drawing_shape_line_dash_edits = !vm.xl.drawing_shape_line_dash_edits.is_empty();
    let has_drawing_shape_geometry_edits = !vm.xl.drawing_shape_geometry_edits.is_empty();
    // Keep writer-owned static package parts regenerated. A source raw copy can
    // carry source-only defaults or relationship-id ordering that is valid in
    // isolation but diverges from the writer's carried relationship contract.
    // The stricter path is also required by the paired ZIP-part gate.
    let defer_source_static_parts = false;

    if let Some(source_path) = passthrough_source {
        let source_file = std::fs::File::open(source_path).map_err(|e| e.to_string())?;
        let mut source_archive = zip::ZipArchive::new(source_file).map_err(|e| e.to_string())?;
        reader::validate_raw_zip_archive(&mut source_archive)?;
        let mut raw_entries = reader::read_raw_zip_entries_with_shells(
            &mut source_archive,
            &vm.xl.loaded_sheet_shells,
        )?;
        source_archive_for_save = Some(source_archive);
        for chart_part in vm.xl.chart_series_edits.keys() {
            if !raw_entries.contains_key(chart_part) {
                return Err(format!(
                    "chart series edit rejected: source workbook has no {chart_part}"
                ));
            }
        }
        for chart in &vm.xl.chart_creations {
            if !raw_entries.contains_key(&chart.drawing_part) {
                return Err(format!(
                    "chart creation rejected: source workbook has no {}",
                    chart.drawing_part
                ));
            }
            let rels = part_rels_name(&chart.drawing_part);
            if !raw_entries.contains_key(&rels) {
                return Err(format!(
                    "chart creation rejected: drawing has no relationship part {}",
                    rels
                ));
            }
        }
        for chart_part in vm.xl.chart_series_line_color_edits.keys() {
            if !raw_entries.contains_key(chart_part) {
                return Err(format!(
                    "chart series line color edit rejected: source workbook has no {chart_part}"
                ));
            }
        }
        for chart_part in vm.xl.chart_series_fill_color_edits.keys() {
            if !raw_entries.contains_key(chart_part) {
                return Err(format!(
                    "chart series fill color edit rejected: source workbook has no {chart_part}"
                ));
            }
        }
        for chart_part in vm.xl.chart_title_edits.keys() {
            if !raw_entries.contains_key(chart_part) {
                return Err(format!(
                    "chart title edit rejected: source workbook has no {chart_part}"
                ));
            }
        }
        for chart_part in vm.xl.chart_legend_position_edits.keys() {
            if !raw_entries.contains_key(chart_part) {
                return Err(format!(
                    "chart legend position edit rejected: source workbook has no {chart_part}"
                ));
            }
        }
        for chart_part in vm.xl.chart_style_edits.keys() {
            if !raw_entries.contains_key(chart_part) {
                return Err(format!(
                    "chart style edit rejected: source workbook has no {chart_part}"
                ));
            }
        }
        for chart_part in vm.xl.chart_axis_title_edits.keys() {
            if !raw_entries.contains_key(chart_part) {
                return Err(format!(
                    "chart axis title edit rejected: source workbook has no {chart_part}"
                ));
            }
        }
        for chart_part in vm.xl.chart_legend_overlay_edits.keys() {
            if !raw_entries.contains_key(chart_part) {
                return Err(format!(
                    "chart legend overlay edit rejected: source workbook has no {chart_part}"
                ));
            }
        }
        for chart_part in vm.xl.chart_data_labels_edits.keys() {
            if !raw_entries.contains_key(chart_part) {
                return Err(format!(
                    "chart data-labels edit rejected: source workbook has no {chart_part}"
                ));
            }
        }
        for cache_part in vm.xl.pivot_source_edits.keys() {
            if !raw_entries.contains_key(cache_part) {
                return Err(format!(
                    "Pivot source edit rejected: source workbook has no {cache_part}"
                ));
            }
        }
        for drawing_part in vm.xl.drawing_anchor_edits.keys() {
            if !raw_entries.contains_key(drawing_part) {
                return Err(format!(
                    "drawing anchor edit rejected: source workbook has no {drawing_part}"
                ));
            }
        }
        for drawing_part in vm.xl.drawing_shape_name_edits.keys() {
            if !raw_entries.contains_key(drawing_part) {
                return Err(format!(
                    "drawing shape edit rejected: source workbook has no {drawing_part}"
                ));
            }
        }
        for drawing_part in vm.xl.drawing_shape_description_edits.keys() {
            if !raw_entries.contains_key(drawing_part) {
                return Err(format!(
                    "drawing shape edit rejected: source workbook has no {drawing_part}"
                ));
            }
        }
        for drawing_part in vm.xl.drawing_shape_title_edits.keys() {
            if !raw_entries.contains_key(drawing_part) {
                return Err(format!(
                    "drawing shape edit rejected: source workbook has no {drawing_part}"
                ));
            }
        }
        for drawing_part in vm.xl.drawing_shape_text_edits.keys() {
            if !raw_entries.contains_key(drawing_part) {
                return Err(format!(
                    "drawing shape text edit rejected: source workbook has no {drawing_part}"
                ));
            }
        }
        for drawing_part in vm.xl.drawing_shape_text_run_edits.keys() {
            if !raw_entries.contains_key(drawing_part) {
                return Err(format!(
                    "drawing shape text run edit rejected: source workbook has no {drawing_part}"
                ));
            }
        }
        for drawing_part in vm.xl.drawing_shape_hidden_edits.keys() {
            if !raw_entries.contains_key(drawing_part) {
                return Err(format!(
                    "drawing hidden edit rejected: source workbook has no {drawing_part}"
                ));
            }
        }
        for drawing_part in vm.xl.drawing_shape_rotation_edits.keys() {
            if !raw_entries.contains_key(drawing_part) {
                return Err(format!(
                    "drawing shape rotation edit rejected: source workbook has no {drawing_part}"
                ));
            }
        }
        for drawing_part in vm.xl.drawing_shape_flip_edits.keys() {
            if !raw_entries.contains_key(drawing_part) {
                return Err(format!(
                    "drawing shape flip edit rejected: source workbook has no {drawing_part}"
                ));
            }
        }
        for drawing_part in vm.xl.drawing_shape_fill_edits.keys() {
            if !raw_entries.contains_key(drawing_part) {
                return Err(format!(
                    "drawing shape fill edit rejected: source workbook has no {drawing_part}"
                ));
            }
        }
        for drawing_part in vm.xl.drawing_shape_line_edits.keys() {
            if !raw_entries.contains_key(drawing_part) {
                return Err(format!(
                    "drawing shape line edit rejected: source workbook has no {drawing_part}"
                ));
            }
        }
        for drawing_part in vm.xl.drawing_shape_line_width_edits.keys() {
            if !raw_entries.contains_key(drawing_part) {
                return Err(format!(
                    "drawing shape line-width edit rejected: source workbook has no {drawing_part}"
                ));
            }
        }
        for drawing_part in vm.xl.drawing_shape_line_dash_edits.keys() {
            if !raw_entries.contains_key(drawing_part) {
                return Err(format!(
                    "drawing shape line-dash edit rejected: source workbook has no {drawing_part}"
                ));
            }
        }
        for drawing_part in vm.xl.drawing_shape_geometry_edits.keys() {
            if !raw_entries.contains_key(drawing_part) {
                return Err(format!(
                    "drawing shape geometry edit rejected: source workbook has no {drawing_part}"
                ));
            }
        }
        if let Some(source_archive) = source_archive_for_save.as_mut()
            && let Ok(mut entry) = source_archive.by_name("xl/sharedStrings.xml")
        {
            // Compared with the new index once the worksheets are written.
            let mut bytes = Vec::new();
            entry.read_to_end(&mut bytes).map_err(|e| e.to_string())?;
            source_shared_strings_xml = Some(reader::decode_xml_part(bytes)?);
        }
        if vm.xl.ooxml_structural_edit_dirty
            && has_unrewritable_structural_ooxml_refs(&raw_entries, allow_sheet_rename)
        {
            return Err(
                "OOXML structural edit rejected: chart/drawing or pivot references cannot yet be rewritten safely; save without the structural edit or use a workbook without these objects".to_string(),
            );
        }
        has_vba = is_xlsm_output && raw_entries.keys().any(|n| n.starts_with("xl/vbaProject"));
        // These parts are writer-owned or parsed into dedicated structures. Move
        // them out of the raw map instead of cloning them while retaining the map.
        passthrough_styles = raw_entries.remove("xl/styles.xml");
        workbook_source_xml = raw_entries
            .remove("xl/workbook.xml")
            .and_then(|bytes| reader::decode_xml_part(bytes).ok());
        reserved_sheet_part_numbers = raw_entries
            .keys()
            .filter_map(|name| parse_sheet_part_number(name))
            .collect();
        reserved_table_part_numbers = raw_entries
            .keys()
            .filter_map(|name| parse_table_part_number(name))
            .collect();
        source_part_names = raw_entries.keys().cloned().collect();

        let (defaults, overrides) = raw_entries
            .remove("[Content_Types].xml")
            .and_then(|b| reader::decode_xml_part(b).ok())
            .map(|xml| reader::content_type_decls(&xml))
            .unwrap_or_default();

        // 0.10.0-D4: a deleted sheet's exclusively-reachable parts (its own worksheet
        // .rels, and whatever THAT points at, transitively) must never enter
        // `passthrough` at all -- computed here, before the loop below, so both this
        // loop's `carried_overrides` and the `carry_over_rels` calls after it (which
        // filter to targets present `&passthrough`) automatically treat a pruned part as
        // gone, with no separate cleanup pass needed.
        let prunable_parts =
            deleted_sheet_prunable_parts(&raw_entries, &vm.xl.worksheet_origins, &sheet_names);

        // Worksheet XML is writer-owned after its opaque fragments have been
        // captured. Move it out only after the deletion graph has consumed the
        // raw entry names, avoiding a second copy while preserving that analysis.
        for (sheet_key, origin) in &vm.xl.worksheet_origins {
            if let Some(part) = &origin.original_part_name
                && let Some(bytes) = raw_entries.remove(part)
                && let Ok(text) = reader::decode_xml_part(bytes)
            {
                sheet_source_xml.insert(sheet_key.clone(), text);
            }
        }

        // 0.16.0-A2: `edit_table`/structural-edit shifts record `TableEditOp`s against
        // the table's own `source_part` rather than mutating `xl/tables/*.xml` directly
        // (surgical patch, not reserialize -- see `TableDef::pending_edits`'s doc
        // comment). Keyed by part path since each table part is 1:1 with one `TableDef`.
        let table_edits: std::collections::HashMap<&str, &[reader::TableEditOp]> = vm
            .xl
            .tables
            .values()
            .flatten()
            .filter(|t| !t.pending_edits.is_empty() && !t.source_part.is_empty())
            .map(|t| (t.source_part.as_str(), t.pending_edits.as_slice()))
            .collect();
        let mut table_source_archive = if table_edits.is_empty() {
            None
        } else {
            let source_file = std::fs::File::open(source_path).map_err(|e| e.to_string())?;
            let mut archive = zip::ZipArchive::new(source_file).map_err(|e| e.to_string())?;
            reader::validate_raw_zip_archive(&mut archive)?;
            Some(archive)
        };
        let drop_external_links = vm.xl.external_links_policy == reader::ExternalLinksPolicy::Drop;
        let passthrough_names: std::collections::HashSet<String> = raw_entries
            .keys()
            .filter(|name| !is_writer_owned_part(name))
            .filter(|name| is_xlsm_output || !name.starts_with("xl/vbaProject"))
            .filter(|name| !prunable_parts.contains(*name))
            .filter(|name| !(drop_external_links && name.starts_with("xl/externalLinks/")))
            .cloned()
            .collect();
        surviving_source_parts.extend(passthrough_names.iter().cloned());
        // Carry relationship metadata before consuming `raw_entries`; the byte payloads
        // themselves are moved into `passthrough` below, avoiding a second in-memory copy.
        carried_rels.extend(carry_over_rels(
            &raw_entries,
            "xl/_rels/workbook.xml.rels",
            "xl/",
            &passthrough_names,
            &[
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings",
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles",
                "http://schemas.microsoft.com/office/2006/relationships/vbaProject",
            ],
        ));
        if drop_external_links {
            carried_rels.retain(|(ty, _)| !ty.ends_with("/externalLink"));
        }
        carried_root_rels.extend(carry_over_rels(
            &raw_entries,
            "_rels/.rels",
            "",
            &passthrough_names,
            &["http://schemas.openxmlformats.org/package/2006/relationships/officeDocument"],
        ));

        // Relationship connectivity and pruning have consumed the source bytes by this
        // point. Move each relationship XML into its dedicated map instead of cloning it;
        // the raw map keeps only an empty marker so the final writer can reopen the source
        // ZIP for every unchanged relationship part.
        for name in passthrough_names
            .iter()
            .filter(|name| name.ends_with(".rels"))
        {
            if let Some(bytes) = raw_entries.get_mut(name) {
                let owned = std::mem::take(bytes);
                if let Ok(xml) = reader::decode_xml_part(owned) {
                    source_relationship_parts.insert(name.clone(), xml);
                }
            }
        }
        source_workbook_rels_xml = raw_entries
            .remove("xl/_rels/workbook.xml.rels")
            .and_then(|bytes| reader::decode_xml_part(bytes).ok());

        for (name, bytes) in raw_entries {
            if is_writer_owned_part(&name) {
                continue;
            }
            // Excel's own "Save As .xlsx" behavior: a macro project never
            // survives into a workbook declared non-macro-enabled.
            if !is_xlsm_output && name.starts_with("xl/vbaProject") {
                continue;
            }
            if prunable_parts.contains(&name) {
                continue;
            }
            if drop_external_links && name.starts_with("xl/externalLinks/") {
                continue;
            }
            let bytes = match table_edits.get(name.as_str()) {
                Some(edits) => {
                    let source_bytes = if bytes.is_empty() {
                        let archive = table_source_archive
                            .as_mut()
                            .expect("table edits have a source archive");
                        let mut source_bytes = Vec::new();
                        reader::copy_raw_zip_entry(archive, &name, &mut source_bytes)?;
                        source_bytes
                    } else {
                        bytes
                    };
                    let xml = String::from_utf8_lossy(&source_bytes);
                    reader::apply_table_edits(&xml, edits).into_bytes()
                }
                None => bytes,
            };
            let bytes = if (allow_sheet_rename
                || has_chart_series_edits
                || has_chart_series_line_color_edits
                || has_chart_series_fill_color_edits
                || has_chart_title_edits
                || has_chart_legend_position_edits
                || has_chart_style_edits
                || has_chart_axis_title_edits
                || has_chart_legend_overlay_edits
                || has_chart_data_labels_edits)
                && name.starts_with("xl/charts/")
            {
                let bytes = if bytes.is_empty() {
                    reader::read_raw_zip_entry_if_present(source_path, &name)?
                        .ok_or_else(|| format!("chart part disappeared from source ZIP: {name}"))?
                } else {
                    bytes
                };
                let mut chart = String::from_utf8(bytes).map_err(|_| {
                    format!("chart part is not UTF-8 and cannot be safely rewritten: {name}")
                })?;
                if allow_sheet_rename {
                    chart = rewrite_chart_sheet_refs(&chart, &vm.xl.sheet_renames_since_load)?;
                }
                if let Some(edits) = vm.xl.chart_series_edits.get(&name) {
                    chart = rewrite_chart_series_formulas(&chart, edits)?;
                    chart = rewrite_chart_series_caches(&chart, edits)?;
                }
                if let Some(edits) = vm.xl.chart_series_line_color_edits.get(&name) {
                    chart = rewrite_chart_series_line_colors(&chart, edits)?;
                }
                if let Some(edits) = vm.xl.chart_series_fill_color_edits.get(&name) {
                    chart = rewrite_chart_series_fill_colors(&chart, edits)?;
                }
                if let Some(edit) = vm.xl.chart_title_edits.get(&name) {
                    chart = rewrite_chart_title(&chart, &edit.text)?;
                }
                if let Some(edit) = vm.xl.chart_legend_position_edits.get(&name) {
                    chart = rewrite_chart_legend_position(&chart, &edit.position)?;
                }
                if let Some(edit) = vm.xl.chart_style_edits.get(&name) {
                    chart = rewrite_chart_style(&chart, edit.style)?;
                }
                if let Some(edits) = vm.xl.chart_axis_title_edits.get(&name) {
                    chart = rewrite_chart_axis_titles(&chart, edits)?;
                }
                if let Some(edit) = vm.xl.chart_legend_overlay_edits.get(&name) {
                    chart = rewrite_chart_legend_overlay(&chart, edit.overlay)?;
                }
                if let Some(edit) = vm.xl.chart_data_labels_edits.get(&name) {
                    if let Some(show_value) = edit.show_value {
                        chart = rewrite_chart_data_labels_show_value(&chart, show_value)?;
                    }
                    if let Some(show_category) = edit.show_category {
                        chart =
                            rewrite_chart_data_labels_flag(&chart, "showCatName", show_category)?;
                    }
                    if let Some(show_series_name) = edit.show_series_name {
                        chart = rewrite_chart_data_labels_flag(
                            &chart,
                            "showSerName",
                            show_series_name,
                        )?;
                    }
                    if let Some(show_percent) = edit.show_percent {
                        chart =
                            rewrite_chart_data_labels_flag(&chart, "showPercent", show_percent)?;
                    }
                    if let Some(show_leader_lines) = edit.show_leader_lines {
                        chart = rewrite_chart_data_labels_flag(
                            &chart,
                            "showLeaderLines",
                            show_leader_lines,
                        )?;
                    }
                    if let Some(show_bubble_size) = edit.show_bubble_size {
                        chart = rewrite_chart_data_labels_flag(
                            &chart,
                            "showBubbleSize",
                            show_bubble_size,
                        )?;
                    }
                    if let Some(show_legend_key) = edit.show_legend_key {
                        chart = rewrite_chart_data_labels_flag(
                            &chart,
                            "showLegendKey",
                            show_legend_key,
                        )?;
                    }
                    if let Some(position) = edit.position.as_deref() {
                        chart = rewrite_chart_data_labels_position(&chart, position)?;
                    }
                    if let Some(number_format) = edit.number_format.as_deref() {
                        chart = rewrite_chart_data_labels_number_format(&chart, number_format)?;
                    }
                    if let Some(separator) = edit.separator.as_deref() {
                        chart = rewrite_chart_data_labels_separator(&chart, separator)?;
                    }
                }
                chart.into_bytes()
            } else if (allow_sheet_rename || has_pivot_source_edits)
                && name.starts_with("xl/pivotCache/")
            {
                let bytes = if bytes.is_empty() {
                    reader::read_raw_zip_entry_if_present(source_path, &name)?.ok_or_else(|| {
                        format!("pivot cache part disappeared from source ZIP: {name}")
                    })?
                } else {
                    bytes
                };
                let mut pivot = String::from_utf8(bytes).map_err(|_| {
                    format!("pivot cache part is not UTF-8 and cannot be safely rewritten: {name}")
                })?;
                if allow_sheet_rename {
                    pivot =
                        rewrite_pivot_cache_sheet_refs(&pivot, &vm.xl.sheet_renames_since_load)?;
                }
                if let Some(edit) = vm.xl.pivot_source_edits.get(&name) {
                    if edit.sheet.is_some() || edit.reference.is_some() {
                        pivot = rewrite_pivot_worksheet_source(&pivot, edit)?;
                    }
                    if let Some(enabled) = edit.refresh_on_load {
                        pivot = rewrite_pivot_cache_refresh_on_load(&pivot, enabled)?;
                    }
                    if !edit.field_captions.is_empty() {
                        pivot = rewrite_pivot_cache_field_captions(&pivot, &edit.field_captions)?;
                    }
                }
                pivot.into_bytes()
            } else if (has_chart_creations
                || has_drawing_anchor_edits
                || has_drawing_shape_name_edits
                || has_drawing_shape_description_edits
                || has_drawing_shape_title_edits
                || has_drawing_shape_text_edits
                || has_drawing_shape_text_run_edits
                || has_drawing_shape_hidden_edits
                || has_drawing_shape_rotation_edits
                || has_drawing_shape_flip_edits
                || has_drawing_shape_fill_edits
                || has_drawing_shape_line_edits
                || has_drawing_shape_line_width_edits
                || has_drawing_shape_line_dash_edits
                || has_drawing_shape_geometry_edits)
                && (vm
                    .xl
                    .chart_creations
                    .iter()
                    .any(|chart| chart.drawing_part == name)
                    || vm.xl.drawing_anchor_edits.contains_key(&name)
                    || vm.xl.drawing_shape_name_edits.contains_key(&name)
                    || vm.xl.drawing_shape_description_edits.contains_key(&name)
                    || vm.xl.drawing_shape_title_edits.contains_key(&name)
                    || vm.xl.drawing_shape_text_edits.contains_key(&name)
                    || vm.xl.drawing_shape_text_run_edits.contains_key(&name)
                    || vm.xl.drawing_shape_hidden_edits.contains_key(&name)
                    || vm.xl.drawing_shape_rotation_edits.contains_key(&name)
                    || vm.xl.drawing_shape_flip_edits.contains_key(&name)
                    || vm.xl.drawing_shape_fill_edits.contains_key(&name)
                    || vm.xl.drawing_shape_line_edits.contains_key(&name)
                    || vm.xl.drawing_shape_line_width_edits.contains_key(&name)
                    || vm.xl.drawing_shape_line_dash_edits.contains_key(&name)
                    || vm.xl.drawing_shape_geometry_edits.contains_key(&name))
                && name.starts_with("xl/drawings/")
                && name.ends_with(".xml")
                && !name.contains("/_rels/")
            {
                let bytes = if bytes.is_empty() {
                    reader::read_raw_zip_entry_if_present(source_path, &name)?.ok_or_else(|| {
                        format!("drawing part disappeared from source ZIP: {name}")
                    })?
                } else {
                    bytes
                };
                let drawing = String::from_utf8(bytes).map_err(|_| {
                    format!("drawing part is not UTF-8 and cannot be safely rewritten: {name}")
                })?;
                let drawing = if let Some(edits) = vm.xl.drawing_anchor_edits.get(&name) {
                    rewrite_drawing_anchors(&drawing, edits)?
                } else {
                    drawing
                };
                let drawing = if let Some(edits) = vm.xl.drawing_shape_name_edits.get(&name) {
                    rewrite_drawing_shape_attribute(&drawing, edits, "name")?
                } else {
                    drawing
                };
                let drawing = if let Some(edits) = vm.xl.drawing_shape_description_edits.get(&name)
                {
                    rewrite_drawing_shape_attribute(&drawing, edits, "descr")?
                } else {
                    drawing
                };
                let drawing = if let Some(edits) = vm.xl.drawing_shape_title_edits.get(&name) {
                    rewrite_drawing_shape_attribute(&drawing, edits, "title")?
                } else {
                    drawing
                };
                let drawing = if let Some(edits) = vm.xl.drawing_shape_text_edits.get(&name) {
                    rewrite_drawing_shape_text(&drawing, edits)?
                } else {
                    drawing
                };
                let drawing = if let Some(edits) = vm.xl.drawing_shape_text_run_edits.get(&name) {
                    rewrite_drawing_shape_text_runs(&drawing, edits)?
                } else {
                    drawing
                };
                let drawing = if let Some(edits) = vm.xl.drawing_shape_hidden_edits.get(&name) {
                    let edits = edits
                        .iter()
                        .map(|(&index, &hidden)| {
                            (index, if hidden { "1" } else { "0" }.to_string())
                        })
                        .collect();
                    rewrite_drawing_shape_attribute(&drawing, &edits, "hidden")?
                } else {
                    drawing
                };
                let drawing = if let Some(edits) = vm.xl.drawing_shape_rotation_edits.get(&name) {
                    rewrite_drawing_shape_rotation(&drawing, edits)?
                } else {
                    drawing
                };
                let drawing = if let Some(edits) = vm.xl.drawing_shape_flip_edits.get(&name) {
                    rewrite_drawing_shape_flip(&drawing, edits)?
                } else {
                    drawing
                };
                let drawing = if let Some(edits) = vm.xl.drawing_shape_fill_edits.get(&name) {
                    rewrite_drawing_shape_fill(&drawing, edits)?
                } else {
                    drawing
                };
                let drawing = if let Some(edits) = vm.xl.drawing_shape_line_edits.get(&name) {
                    rewrite_drawing_shape_line_color(&drawing, edits)?
                } else {
                    drawing
                };
                let drawing = if let Some(edits) = vm.xl.drawing_shape_line_width_edits.get(&name) {
                    rewrite_drawing_shape_line_width(&drawing, edits)?
                } else {
                    drawing
                };
                let drawing = if let Some(edits) = vm.xl.drawing_shape_line_dash_edits.get(&name) {
                    rewrite_drawing_shape_line_dash(&drawing, edits)?
                } else {
                    drawing
                };
                let drawing = if let Some(edits) = vm.xl.drawing_shape_geometry_edits.get(&name) {
                    rewrite_drawing_shape_geometry(&drawing, edits)?
                } else {
                    drawing
                };
                let mut drawing = drawing;
                for (global_index, chart) in vm
                    .xl
                    .chart_creations
                    .iter()
                    .enumerate()
                    .filter(|(_, chart)| chart.drawing_part == name)
                {
                    let chart_part = format!("xl/charts/chart-new-{}.xml", global_index + 1);
                    let rels_name = part_rels_name(&name);
                    let rels = source_relationship_parts
                        .get(&rels_name)
                        .ok_or_else(|| format!("drawing relationships are missing: {rels_name}"))?;
                    let same_drawing_before = vm.xl.chart_creations[..global_index]
                        .iter()
                        .filter(|previous| previous.drawing_part == chart.drawing_part)
                        .count();
                    let base_max = *original_drawing_relationship_max
                        .entry(rels_name.clone())
                        .or_insert_with(|| {
                            reader::relationship_ids(rels)
                                .iter()
                                .filter_map(|id| {
                                    id.strip_prefix("rId").and_then(|n| n.parse::<u32>().ok())
                                })
                                .max()
                                .unwrap_or(0)
                        });
                    let next_id = base_max + same_drawing_before as u32 + 1;
                    drawing = append_created_chart_to_drawing(
                        &drawing,
                        &format!("rId{next_id}"),
                        &chart_part,
                        chart,
                        global_index,
                    )?;
                }
                drawing.into_bytes()
            } else {
                bytes
            };
            // Analysis/structural XML remains in memory. Other parts are copied
            // on demand from the source ZIP at the final output stage, avoiding
            // a second resident payload.
            let needed_for_save = name == "[Content_Types].xml"
                || name == "xl/workbook.xml"
                || name == "xl/styles.xml"
                || (allow_sheet_rename
                    && ((name.starts_with("xl/charts/") && name.ends_with(".xml"))
                        || (name.starts_with("xl/pivotCache/") && name.ends_with(".xml"))))
                || ((has_chart_series_edits
                    || has_chart_series_line_color_edits
                    || has_chart_series_fill_color_edits
                    || has_chart_title_edits
                    || has_chart_legend_position_edits
                    || has_chart_style_edits
                    || has_chart_axis_title_edits
                    || has_chart_legend_overlay_edits
                    || has_chart_data_labels_edits)
                    && name.starts_with("xl/charts/")
                    && name.ends_with(".xml"))
                || (has_pivot_source_edits
                    && name.starts_with("xl/pivotCache/")
                    && name.ends_with(".xml"))
                || ((has_chart_creations
                    || has_drawing_anchor_edits
                    || has_drawing_shape_name_edits
                    || has_drawing_shape_description_edits
                    || has_drawing_shape_title_edits
                    || has_drawing_shape_text_edits
                    || has_drawing_shape_text_run_edits
                    || has_drawing_shape_hidden_edits
                    || has_drawing_shape_rotation_edits
                    || has_drawing_shape_flip_edits
                    || has_drawing_shape_fill_edits
                    || has_drawing_shape_line_edits
                    || has_drawing_shape_line_width_edits
                    || has_drawing_shape_line_dash_edits
                    || has_drawing_shape_geometry_edits)
                    && (vm.xl.chart_creations.iter().any(|chart| chart.drawing_part == name)
                        || vm.xl.drawing_anchor_edits.contains_key(&name)
                        || vm.xl.drawing_shape_name_edits.contains_key(&name)
                        || vm.xl.drawing_shape_description_edits.contains_key(&name)
                        || vm.xl.drawing_shape_title_edits.contains_key(&name)
                        || vm.xl.drawing_shape_text_edits.contains_key(&name)
                        || vm.xl.drawing_shape_text_run_edits.contains_key(&name)
                        || vm.xl.drawing_shape_hidden_edits.contains_key(&name)
                        || vm.xl.drawing_shape_rotation_edits.contains_key(&name)
                        || vm.xl.drawing_shape_flip_edits.contains_key(&name)
                        || vm.xl.drawing_shape_fill_edits.contains_key(&name)
                        || vm.xl.drawing_shape_line_edits.contains_key(&name)
                        || vm.xl.drawing_shape_line_width_edits.contains_key(&name)
                        || vm.xl.drawing_shape_line_dash_edits.contains_key(&name))
                    && name.starts_with("xl/drawings/")
                    && name.ends_with(".xml"))
                || (name.starts_with("xl/worksheets/") && !name.contains("/_rels/"))
                // An untouched table can be copied directly from the source ZIP;
                // retain its XML only when a surgical TableEditOp needs to patch it.
                || (name.starts_with("xl/tables/") && table_edits.contains_key(name.as_str()));
            if needed_for_save {
                passthrough.push((name.clone(), bytes));
            } else {
                passthrough_source_names.push(name.clone());
            }

            // Resolve this part's real declared content type from the source's
            // own [Content_Types].xml — exact Override first, then extension
            // Default — instead of guessing. xml/rels extensions are already
            // covered by this writer's own baseline <Default> entries below.
            let part_name = format!("/{}", name);
            let resolved = overrides
                .iter()
                .find(|(p, _)| p == &part_name)
                .map(|(_, ct)| ct.clone())
                .or_else(|| {
                    let ext = name.rsplit('.').next().unwrap_or("");
                    if ext == "xml" || ext == "rels" {
                        None
                    } else {
                        defaults
                            .iter()
                            .find(|(e, _)| e == ext)
                            .map(|(_, ct)| ct.clone())
                    }
                })
                .or_else(|| {
                    // Defensive fallback for a malformed/incomplete source —
                    // an Override, not a blanket <Default Extension="bin">,
                    // which would also mis-declare a sibling part like
                    // xl/printerSettings/printerSettings1.bin.
                    if name.starts_with("xl/vbaProject") {
                        Some("application/vnd.ms-office.vbaProject".to_string())
                    } else {
                        None
                    }
                });
            if let Some(ct) = resolved {
                carried_overrides.push((part_name, ct));
            }
        }

        // Add newly-created charts after the source pass so their parts and the
        // patched Drawing relationship XML are written through the same
        // passthrough channel as other surgical OOXML edits.
        for (index, chart) in vm.xl.chart_creations.iter().enumerate() {
            let chart_part = format!("xl/charts/chart-new-{}.xml", index + 1);
            passthrough.push((
                chart_part.clone(),
                render_created_chart_xml(chart, index).into_bytes(),
            ));
            if surviving_source_parts.contains("xl/charts/style1.xml")
                && surviving_source_parts.contains("xl/charts/colors1.xml")
            {
                let chart_rels_name = format!("xl/charts/_rels/chart-new-{}.xml.rels", index + 1);
                let chart_rels = render_created_chart_relationships();
                source_relationship_parts.insert(chart_rels_name.clone(), chart_rels.clone());
                passthrough.push((chart_rels_name, chart_rels.into_bytes()));
            }
            // The created chart is part of this output, so the worksheet's `<drawing>`
            // owner check below must see it as a surviving target. Without this the
            // Drawing's new chart relationship looks dangling and the sheet loses its
            // `<drawing r:id>` element, hiding every chart and image in that Drawing.
            surviving_source_parts.insert(chart_part.clone());
            carried_overrides.push((
                format!("/{chart_part}"),
                "application/vnd.openxmlformats-officedocument.drawingml.chart+xml".to_string(),
            ));
            let rels_name = part_rels_name(&chart.drawing_part);
            let rels = source_relationship_parts
                .get(&rels_name)
                .ok_or_else(|| format!("drawing relationships are missing: {rels_name}"))?;
            let same_drawing_before = vm.xl.chart_creations[..index]
                .iter()
                .filter(|previous| previous.drawing_part == chart.drawing_part)
                .count();
            let base_max = *original_drawing_relationship_max
                .entry(rels_name.clone())
                .or_insert_with(|| {
                    reader::relationship_ids(rels)
                        .iter()
                        .filter_map(|id| id.strip_prefix("rId").and_then(|n| n.parse::<u32>().ok()))
                        .max()
                        .unwrap_or(0)
                });
            let next_id = base_max + same_drawing_before as u32 + 1;
            let updated_rels =
                append_created_chart_relationship(rels, &format!("rId{next_id}"), &chart_part)?;
            source_relationship_parts.insert(rels_name.clone(), updated_rels.clone());
            passthrough_source_names.retain(|name| name != &rels_name);
            passthrough.retain(|(name, _)| name != &rels_name);
            passthrough.push((rels_name, updated_rels.into_bytes()));
        }

        // Any OTHER relationship (theme, calcChain, docProps, ...) whose target survived
        // as a passthrough part -- skip the types this writer already emits its own
        // relationship for, or every passthrough part would get a duplicate, conflicting
        // relationship pointing at the same target. Applied to BOTH rels files that
        // matter here: xl/_rels/workbook.xml.rels (targets relative to "xl/") and
        // _rels/.rels (targets relative to the package root, no prefix) -- the root rels
        // file is just as writer-owned/hardcoded as the workbook one (XLSX_ROOT_RELS),
        // and orphaned docProps/core.xml + docProps/app.xml relationships were found
        // missing the exact same way theme/calcChain were.
        // Deterministic, reviewable output order.
        passthrough.sort_by(|a, b| a.0.cmp(&b.0));
        passthrough_source_names.sort();
        carried_overrides.sort_by(|a, b| a.0.cmp(&b.0));
        carried_rels.sort_by(|a, b| a.1.cmp(&b.1));
        carried_root_rels.sort_by(|a, b| a.1.cmp(&b.1));
    }

    // Document properties set through the API: regenerate docProps/core.xml
    // from the source's values plus the edits, and make sure the package
    // declares it.
    if !vm.xl.document_property_edits.is_empty() {
        const CORE: &str = "docProps/core.xml";
        let source_core = match passthrough.iter().position(|(name, _)| name == CORE) {
            Some(i) => Some(passthrough.remove(i).1),
            None => match passthrough_source {
                Some(source) if passthrough_source_names.iter().any(|name| name == CORE) => {
                    passthrough_source_names.retain(|name| name != CORE);
                    reader::read_raw_zip_entry_if_present(source, CORE)?
                }
                _ => None,
            },
        };
        let mut props = source_core
            .map(|bytes| vm::doc_props::parse_core_properties(&String::from_utf8_lossy(&bytes)))
            .unwrap_or_default();
        vm::doc_props::apply_edits(&mut props, &vm.xl.document_property_edits);
        passthrough.push((
            CORE.to_string(),
            vm::doc_props::core_properties_xml(&props).into_bytes(),
        ));
        passthrough.sort_by(|a, b| a.0.cmp(&b.0));
        if !carried_overrides
            .iter()
            .any(|(part, _)| part == "/docProps/core.xml")
        {
            carried_overrides.push((
                "/docProps/core.xml".to_string(),
                vm::doc_props::CORE_PROPERTIES_CONTENT_TYPE.to_string(),
            ));
            carried_overrides.sort_by(|a, b| a.0.cmp(&b.0));
        }
        if !carried_root_rels
            .iter()
            .any(|(ty, _)| ty == vm::doc_props::CORE_PROPERTIES_REL_TYPE)
        {
            carried_root_rels.push((
                vm::doc_props::CORE_PROPERTIES_REL_TYPE.to_string(),
                CORE.to_string(),
            ));
        }
    }

    let mut worksheet_plans = plan_worksheet_output(
        &sheet_names,
        &vm.xl.worksheet_origins,
        &reserved_sheet_part_numbers,
    );
    // Part names match without regard to case: some writers store
    // `Sheet1.xml` next to `_rels/sheet1.xml.rels`.
    for plan in &mut worksheet_plans {
        if !source_relationship_parts.contains_key(&plan.output_rels_name)
            && let Some(name) = source_relationship_parts
                .keys()
                .find(|name| name.eq_ignore_ascii_case(&plan.output_rels_name))
        {
            plan.output_rels_name = name.clone();
        }
    }

    // Snapshot of which `.rels` parts genuinely survived from the SOURCE, taken before
    // 0.16.0-A3's new-table synthesis below mutates `passthrough` -- `rels_survived`
    // (below, per sheet) must consult this, not live `passthrough`, or synthesizing a
    // worksheet's FIRST-EVER `.rels` for a brand-new table would also flip on
    // `drawing`/`legacyDrawing`/pre-existing-`tableParts` restoration for that same sheet
    // even when the ORIGINAL source had no `.rels` for those to safely reference (a
    // malformed-source edge case, but exactly the dangling-`r:id` failure mode
    // `rels_survived`'s own gate exists to prevent).
    // 0.16.0-A3: `create_table` leaves a new `TableDef` with `source_part` empty -- the
    // signal 0.16.0-A2 already established for "no raw bytes to patch". Assign each one a
    // fresh `xl/tables/tableN.xml` part number here (walking `worksheet_plans`' own stable
    // order, then each sheet's table `Vec` in order -- deterministic, same policy as sheet
    // numbering), synthesize its full XML from scratch (`reader::render_table_xml` -- safe
    // only because a brand-new table has no existing unknown bytes to lose), register its
    // content type, and wire up its owning sheet's worksheet `.rels`/`<tableParts>` -- two
    // genuinely new code paths (no worksheet-level `.rels` WRITE path existed anywhere in
    // this project before; `<tableParts>` previously only ever passed an EXISTING block
    // through unconditionally, never synthesized or merged one).
    let mut next_fresh_table_n = reserved_table_part_numbers.into_iter().max().unwrap_or(0);
    let mut new_table_parts_by_sheet: HashMap<String, Vec<String>> = HashMap::new();
    for plan in &worksheet_plans {
        let Some(tables) = vm.xl.tables.get(&plan.sheet_key) else {
            continue;
        };
        for table in tables.iter().filter(|t| t.source_part.is_empty()) {
            next_fresh_table_n += 1;
            let table_part_name = format!("xl/tables/table{next_fresh_table_n}.xml");
            passthrough.push((
                table_part_name.clone(),
                reader::render_table_xml(table, next_fresh_table_n).into_bytes(),
            ));
            carried_overrides.push((
                format!("/{table_part_name}"),
                "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml".to_string(),
            ));

            // Relative to the `.rels` file's own directory (`xl/worksheets/_rels/`),
            // matching this project's existing convention for every other relationship
            // this writer emits (`build_xlsx_workbook_rels`, `plan_worksheet_output`) --
            // not `openpyxl`'s own absolute-path convention (`/xl/tables/tableN.xml`),
            // which is equally valid OPC but inconsistent with what's already here.
            let target = format!("../tables/table{next_fresh_table_n}.xml");
            let next_rid = append_worksheet_relationship(
                &mut passthrough,
                &mut passthrough_source_names,
                &source_relationship_parts,
                &plan.output_rels_name,
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/table",
                &target,
                false,
            );

            new_table_parts_by_sheet
                .entry(plan.sheet_key.clone())
                .or_default()
                .push(format!(
                    "<tablePart xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/\
                     2006/relationships\" r:id=\"rId{next_rid}\"/>"
                ));
        }
    }
    // Hyperlinks created by `set_hyperlink` with an external URL each need their
    // own `TargetMode="External"` relationship in the owning sheet's `.rels`,
    // minted the same way as a new table's above. Location-only links need none.
    let mut new_hyperlinks_by_sheet: HashMap<String, Vec<String>> = HashMap::new();
    for plan in &worksheet_plans {
        let Some(edits) = vm.xl.hyperlink_edits.get(&plan.sheet_key) else {
            continue;
        };
        let mut cells: Vec<_> = edits.iter().collect();
        cells.sort_unstable_by_key(|(pos, _)| **pos);
        for (&(row, col), edit) in cells {
            let Some(link) = edit else {
                continue;
            };
            let mut buffer = [0u8; 17];
            let cell = xlsx_cell_ref(row, col, &mut buffer).to_string();
            let mut element = format!("<hyperlink ref=\"{cell}\"");
            match &link.target {
                vm::HyperlinkTarget::Url(url) => {
                    let rid = append_worksheet_relationship(
                        &mut passthrough,
                        &mut passthrough_source_names,
                        &source_relationship_parts,
                        &plan.output_rels_name,
                        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
                        url,
                        true,
                    );
                    element.push_str(&format!(
                        " xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"rId{rid}\""
                    ));
                }
                vm::HyperlinkTarget::Location(location) => {
                    element.push_str(&format!(" location=\"{}\"", xml_escape(location)));
                }
            }
            if let Some(tooltip) = &link.tooltip {
                element.push_str(&format!(" tooltip=\"{}\"", xml_attr_text_escape(tooltip)));
            }
            if let Some(display) = &link.display {
                element.push_str(&format!(" display=\"{}\"", xml_attr_text_escape(display)));
            }
            element.push_str("/>");
            new_hyperlinks_by_sheet
                .entry(plan.sheet_key.clone())
                .or_default()
                .push(element);
        }
    }
    // Notes (`set_comment`). A sheet whose source has no comments part gets a
    // fresh `xl/commentsN.xml` + `xl/drawings/vmlDrawingN.vml` pair wired up
    // through its `.rels` and a new `<legacyDrawing>`. A sheet that already has
    // notes keeps both parts: edited cells' `<comment>`/`<v:shape>` entries are
    // replaced and everything else is kept byte for byte.
    let mut new_legacy_drawing_by_sheet: HashMap<String, String> = HashMap::new();
    let mut comment_sheets_merged: std::collections::HashSet<String> =
        std::collections::HashSet::new();
    // VML shape ids are `idmap data * 1024 + k` and must not collide across the
    // workbook's drawings, so a new drawing's idmap block starts after every
    // block an existing VML part already claims.
    let mut next_vml_idmap: Option<u32> = None;
    let mut claim_vml_idmap = |passthrough: &[(String, Vec<u8>)]| -> u32 {
        let next = next_vml_idmap.get_or_insert_with(|| {
            let mut texts: Vec<String> = passthrough
                .iter()
                .filter(|(name, _)| name.ends_with(".vml"))
                .map(|(_, bytes)| String::from_utf8_lossy(bytes).into_owned())
                .collect();
            if let Some(source) = passthrough_source {
                for name in source_part_names.iter().filter(|n| n.ends_with(".vml")) {
                    if let Ok(Some(bytes)) = reader::read_raw_zip_entry_if_present(source, name) {
                        texts.push(String::from_utf8_lossy(&bytes).into_owned());
                    }
                }
            }
            texts
                .iter()
                .flat_map(|xml| vml_idmap_blocks(xml))
                .max()
                .unwrap_or(0)
                + 1
        });
        let claimed = *next;
        *next += 1;
        claimed
    };
    let fresh_part_number = |prefix: &str, suffix: &str, passthrough: &[(String, Vec<u8>)]| {
        (1u32..)
            .find(|n| {
                let name = format!("{prefix}{n}{suffix}");
                !source_part_names.contains(&name)
                    && !passthrough.iter().any(|(existing, _)| *existing == name)
            })
            .expect("unbounded range")
    };
    for plan in &worksheet_plans {
        let Some(edits) = vm.xl.comment_edits.get(&plan.sheet_key) else {
            continue;
        };
        if edits.is_empty() {
            continue;
        }
        let mut edits: Vec<((u32, u32), Option<&vm::CommentSpec>)> = edits
            .iter()
            .map(|(pos, note)| (*pos, note.as_ref()))
            .collect();
        edits.sort_unstable_by_key(|(pos, _)| *pos);
        let rels_xml = source_relationship_parts.get(&plan.output_rels_name);
        let source_has_legacy_drawing = sheet_source_xml
            .get(&plan.sheet_key)
            .is_some_and(|xml| reader::extract_raw_element(xml, "legacyDrawing").is_some());
        let existing_pair = rels_xml.and_then(|rels| {
            let base = rels_target_dir(&plan.output_rels_name).to_string();
            let comments = reader::xlsx_rels(rels, "/comments").into_values().next()?;
            let vml = reader::xlsx_rels(rels, "/vmlDrawing")
                .into_values()
                .next()?;
            Some((
                reader::resolve_part_target(&base, &comments),
                reader::resolve_part_target(&base, &vml),
            ))
        });
        match (plan.is_existing && source_has_legacy_drawing, existing_pair) {
            (true, Some((comments_part, vml_part))) => {
                let read_part = |name: &str| -> Result<String, String> {
                    if let Some((_, bytes)) = passthrough.iter().find(|(n, _)| n == name) {
                        return Ok(String::from_utf8_lossy(bytes).into_owned());
                    }
                    let source = passthrough_source.ok_or_else(|| {
                        format!("cannot edit notes: source part {name} is unavailable")
                    })?;
                    let bytes =
                        reader::read_raw_zip_entry_if_present(source, name)?.ok_or_else(|| {
                            format!("cannot edit notes: source part {name} is missing")
                        })?;
                    Ok(String::from_utf8_lossy(&bytes).into_owned())
                };
                let comments_xml = merge_comments_xml(&read_part(&comments_part)?, &edits)?;
                let vml_xml = merge_vml_drawing(&read_part(&vml_part)?, &edits);
                for (name, bytes) in [
                    (comments_part, comments_xml.into_bytes()),
                    (vml_part, vml_xml.into_bytes()),
                ] {
                    passthrough_source_names.retain(|n| *n != name);
                    match passthrough.iter_mut().find(|(n, _)| *n == name) {
                        Some(entry) => entry.1 = bytes,
                        None => passthrough.push((name, bytes)),
                    }
                }
                comment_sheets_merged.insert(plan.sheet_key.clone());
            }
            (true, None) => {
                return Err(format!(
                    "cannot add notes to sheet '{}': it already has a legacy VML drawing \
                     (form controls) without a comments part",
                    vm.sheet_display_name(&plan.sheet_key)
                ));
            }
            (false, _) => {
                if edits.iter().all(|(_, note)| note.is_none()) {
                    continue;
                }
                let comments_n = fresh_part_number("xl/comments", ".xml", &passthrough);
                let comments_part = format!("xl/comments{comments_n}.xml");
                passthrough.push((
                    comments_part.clone(),
                    render_comments_xml(&edits).into_bytes(),
                ));
                let vml_n = fresh_part_number("xl/drawings/vmlDrawing", ".vml", &passthrough);
                let vml_part = format!("xl/drawings/vmlDrawing{vml_n}.vml");
                passthrough.push((
                    vml_part.clone(),
                    render_vml_drawing(claim_vml_idmap(&passthrough), &edits).into_bytes(),
                ));
                carried_overrides.push((
                    format!("/{comments_part}"),
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"
                        .to_string(),
                ));
                carried_overrides.push((
                    format!("/{vml_part}"),
                    "application/vnd.openxmlformats-officedocument.vmlDrawing".to_string(),
                ));
                append_worksheet_relationship(
                    &mut passthrough,
                    &mut passthrough_source_names,
                    &source_relationship_parts,
                    &plan.output_rels_name,
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments",
                    &format!("../comments{comments_n}.xml"),
                    false,
                );
                let vml_rid = append_worksheet_relationship(
                    &mut passthrough,
                    &mut passthrough_source_names,
                    &source_relationship_parts,
                    &plan.output_rels_name,
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing",
                    &format!("../drawings/vmlDrawing{vml_n}.vml"),
                    false,
                );
                new_legacy_drawing_by_sheet.insert(
                    plan.sheet_key.clone(),
                    format!(
                        "<legacyDrawing xmlns:r=\"http://schemas.openxmlformats.org/\
                         officeDocument/2006/relationships\" r:id=\"rId{vml_rid}\"/>"
                    ),
                );
            }
        }
    }
    // Pictures (`add_image`). Each image becomes `xl/media/imageN.<ext>`. A sheet
    // without a drawing gets a new `xl/drawings/drawingN.xml` (+ rels) and a
    // `<drawing>` element; a sheet that has one gets the anchors appended to
    // it, keeping its charts and shapes as they are.
    let mut new_drawing_by_sheet: HashMap<String, String> = HashMap::new();
    let mut image_sheets_merged: std::collections::HashSet<String> =
        std::collections::HashSet::new();
    let mut sheet_chart_count = 0;
    for plan in &worksheet_plans {
        let images = vm
            .xl
            .new_images
            .get(&plan.sheet_key)
            .map_or(&[][..], Vec::as_slice);
        let charts = vm
            .xl
            .new_charts
            .get(&plan.sheet_key)
            .map_or(&[][..], Vec::as_slice);
        if images.is_empty() && charts.is_empty() {
            continue;
        }
        let rels_xml = source_relationship_parts.get(&plan.output_rels_name);
        let source_has_drawing = sheet_source_xml
            .get(&plan.sheet_key)
            .is_some_and(|xml| reader::extract_raw_element(xml, "drawing").is_some());
        let existing_drawing = rels_xml
            .and_then(|rels| reader::xlsx_rels(rels, "/drawing").into_values().next())
            .map(|target| {
                reader::resolve_part_target(rels_target_dir(&plan.output_rels_name), &target)
            })
            .filter(|_| plan.is_existing && source_has_drawing);
        let (drawing_part, drawing_xml) = match &existing_drawing {
            Some(part) => {
                let xml = match passthrough.iter().find(|(n, _)| n == part) {
                    Some((_, bytes)) => String::from_utf8_lossy(bytes).into_owned(),
                    None => {
                        let source = passthrough_source.ok_or_else(|| {
                            format!("cannot add images or charts: {part} is unavailable")
                        })?;
                        let bytes = reader::read_raw_zip_entry_if_present(source, part)?
                            .ok_or_else(|| {
                                format!("cannot add images or charts: {part} is missing")
                            })?;
                        String::from_utf8_lossy(&bytes).into_owned()
                    }
                };
                (part.clone(), xml)
            }
            None => {
                let n = fresh_part_number("xl/drawings/drawing", ".xml", &passthrough);
                (
                    format!("xl/drawings/drawing{n}.xml"),
                    concat!(
                        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n",
                        "<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" ",
                        "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"></xdr:wsDr>\n"
                    )
                    .to_string(),
                )
            }
        };
        let drawing_rels_name = part_rels_name(&drawing_part);
        let mut anchors = String::new();
        for (shape_id, image) in (drawing_shape_max_id(&drawing_xml) + 1..).zip(images) {
            let ext = image.format;
            // One number across extensions, like Excel (image1.png, image2.gif).
            let media_n = (1u32..)
                .find(|n| {
                    let stem = format!("xl/media/image{n}.");
                    !source_part_names.iter().any(|name| name.starts_with(&stem))
                        && !passthrough.iter().any(|(name, _)| name.starts_with(&stem))
                })
                .expect("unbounded range");
            let media_part = format!("xl/media/image{media_n}.{ext}");
            passthrough.push((media_part.clone(), image.data.as_ref().clone()));
            surviving_source_parts.insert(media_part.clone());
            carried_overrides.push((format!("/{media_part}"), format!("image/{}", image.format)));
            let rid = append_worksheet_relationship(
                &mut passthrough,
                &mut passthrough_source_names,
                &source_relationship_parts,
                &drawing_rels_name,
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
                &format!("../media/image{media_n}.{ext}"),
                false,
            );
            anchors.push_str(&image_anchor_xml(image, shape_id, rid));
        }
        let first_chart_id = drawing_shape_max_id(&drawing_xml) + images.len() as u32 + 1;
        for (shape_id, chart) in (first_chart_id..).zip(charts) {
            let chart_n = fresh_part_number("xl/charts/chart", ".xml", &passthrough);
            let chart_part = format!("xl/charts/chart{chart_n}.xml");
            // Axis ids only need to differ within one chart part.
            sheet_chart_count += 1;
            passthrough.push((
                chart_part.clone(),
                render_created_chart_xml(chart, sheet_chart_count).into_bytes(),
            ));
            surviving_source_parts.insert(chart_part.clone());
            carried_overrides.push((
                format!("/{chart_part}"),
                "application/vnd.openxmlformats-officedocument.drawingml.chart+xml".to_string(),
            ));
            let rid = append_worksheet_relationship(
                &mut passthrough,
                &mut passthrough_source_names,
                &source_relationship_parts,
                &drawing_rels_name,
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart",
                &format!("../charts/chart{chart_n}.xml"),
                false,
            );
            anchors.push_str(&sheet_chart_anchor_xml(chart, shape_id, rid));
        }
        let drawing_xml = insert_before_root_close(&drawing_xml, &anchors).ok_or_else(|| {
            format!("cannot add images or charts: {drawing_part} has no wsDr root")
        })?;
        passthrough_source_names.retain(|n| *n != drawing_part);
        match passthrough.iter_mut().find(|(n, _)| *n == drawing_part) {
            Some(entry) => entry.1 = drawing_xml.into_bytes(),
            None => passthrough.push((drawing_part.clone(), drawing_xml.into_bytes())),
        }
        if existing_drawing.is_some() {
            image_sheets_merged.insert(plan.sheet_key.clone());
        } else if source_has_drawing {
            return Err(format!(
                "cannot add images or charts to sheet '{}': its existing drawing could not be found",
                vm.sheet_display_name(&plan.sheet_key)
            ));
        } else {
            surviving_source_parts.insert(drawing_part.clone());
            carried_overrides.push((
                format!("/{drawing_part}"),
                "application/vnd.openxmlformats-officedocument.drawing+xml".to_string(),
            ));
            let rid = append_worksheet_relationship(
                &mut passthrough,
                &mut passthrough_source_names,
                &source_relationship_parts,
                &plan.output_rels_name,
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing",
                &format!("../{}", drawing_part.trim_start_matches("xl/")),
                false,
            );
            new_drawing_by_sheet.insert(
                plan.sheet_key.clone(),
                format!(
                    "<drawing xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/\
                     2006/relationships\" r:id=\"rId{rid}\"/>"
                ),
            );
        }
    }
    // A new table only patches the rels of its owning sheet. Once those rels are
    // known, defer every other worksheet rels payload even when the workbook has
    // a new table elsewhere.
    let rels_needing_patch: std::collections::HashSet<&str> = worksheet_plans
        .iter()
        .filter(|plan| {
            new_table_parts_by_sheet.contains_key(&plan.sheet_key)
                || new_legacy_drawing_by_sheet.contains_key(&plan.sheet_key)
                || new_drawing_by_sheet.contains_key(&plan.sheet_key)
                || vm
                    .xl
                    .hyperlink_edits
                    .get(&plan.sheet_key)
                    .is_some_and(|edits| {
                        edits
                            .values()
                            .flatten()
                            .any(|link| matches!(link.target, vm::HyperlinkTarget::Url(_)))
                    })
        })
        .map(|plan| plan.output_rels_name.as_str())
        .collect();
    let mut retained_passthrough = Vec::with_capacity(passthrough.len());
    for (name, bytes) in passthrough.drain(..) {
        let defer = name.starts_with("xl/worksheets/_rels/")
            && name.ends_with(".rels")
            && !rels_needing_patch.contains(name.as_str());
        if defer {
            passthrough_source_names.push(name);
        } else {
            retained_passthrough.push((name, bytes));
        }
    }
    passthrough = retained_passthrough;
    let mut originally_survived_rels: std::collections::HashSet<String> =
        passthrough.iter().map(|(name, _)| name.clone()).collect();
    originally_survived_rels.extend(
        passthrough_source_names
            .iter()
            .filter(|name| name.ends_with(".rels"))
            .cloned(),
    );
    // Re-sort: new/patched entries above were appended, not inserted in order.
    passthrough.sort_by(|a, b| a.0.cmp(&b.0));
    carried_overrides.sort_by(|a, b| a.0.cmp(&b.0));

    let (temporary, file) = create_atomic_output_temp(path)?;
    let mut temporary_guard = TemporaryOutputGuard::new(temporary.clone());
    // ZIP headers and streamed XML produce many small writes. Bound the buffer
    // independently of workbook size and flush it before syncing/publishing.
    // Data descriptors avoid seeking back to patch each local header, which
    // would otherwise flush BufWriter before the buffer is full.
    let mut zip = zip_out::ZipOut::new(std::io::BufWriter::with_capacity(64 * 1024, file));
    // Level 2: with zlib-rs, level 1 (its "quick" strategy) costs nearly the
    // same CPU but writes about 50% more bytes. Large worksheets use level 3
    // on helper threads (below).
    let deflated = zip_out::Method::Deflated(if scratch { 0 } else { 2 });

    if !defer_source_static_parts {
        zip.start_file("[Content_Types].xml", deflated)
            .map_err(|e| e.to_string())?;
        zip.write_all(
            build_xlsx_content_types(
                &worksheet_plans,
                is_xlsm_output,
                is_template_output,
                &carried_overrides,
            )
            .as_bytes(),
        )
        .map_err(|e| e.to_string())?;
    }

    if !defer_source_static_parts {
        zip.start_file("_rels/.rels", deflated)
            .map_err(|e| e.to_string())?;
        zip.write_all(build_xlsx_root_rels(&carried_root_rels).as_bytes())
            .map_err(|e| e.to_string())?;
    }

    // .and_then(ensure_r_prefix_bound): a source is free to bind the relationships
    // namespace to any prefix (e.g. `xmlns:rel="..."` + `rel:id="..."`, equally valid
    // OOXML) -- but build_xlsx_workbook's <sheet r:id="..."> below always hardcodes the
    // literal `r:` prefix. Carrying such a source's root attrs through unchanged would
    // leave `r:` unbound in the output, an XML error every strict consumer rejects. See
    // ensure_r_prefix_bound's own doc comment for the real report this fixes.
    let workbook_root_attrs = workbook_source_xml
        .as_deref()
        .and_then(|xml| reader::extract_root_attrs(xml, "workbook"))
        .map(|attrs| {
            reader::ensure_r_prefix_bound(&attrs)
                .map(reader::ensure_default_ns_bound)
                .unwrap_or_else(|| reader::transitional_root_attrs(&attrs))
        });
    let workbook_pr = workbook_source_xml
        .as_deref()
        .and_then(|xml| reader::extract_raw_element(xml, "workbookPr"))
        // A source with no workbook.xml (.xlsb, .xls) still keeps its date system.
        .or_else(|| {
            (workbook_source_xml.is_none() && vm.workbook_date1904())
                .then(|| r#"<workbookPr date1904="1"/>"#.to_string())
        });
    let book_views = workbook_source_xml
        .as_deref()
        .and_then(|xml| reader::extract_raw_element(xml, "bookViews"));
    let workbook_protection = match &vm.xl.workbook_protection {
        Some(spec) => spec.as_ref().map(|spec| spec.to_xml()),
        None => workbook_source_xml
            .as_deref()
            .and_then(|xml| reader::extract_raw_element(xml, "workbookProtection")),
    };
    let calc_pr = workbook_source_xml
        .as_deref()
        .and_then(|xml| reader::extract_raw_element(xml, "calcPr"));
    let external_references = if vm.xl.external_links_policy == reader::ExternalLinksPolicy::Drop {
        None
    } else {
        workbook_source_xml
            .as_deref()
            .and_then(|xml| reader::extract_raw_element(xml, "externalReferences"))
            .and_then(|owner| {
                let rels = source_workbook_rels_xml.as_deref()?;
                let first_carried_id = worksheet_plans.len() + 3 + usize::from(has_vba);
                rewrite_external_references_xml(&owner, rels, &carried_rels, first_carried_id)
            })
    };
    let pivot_caches = workbook_source_xml
        .as_deref()
        .and_then(|xml| reader::extract_raw_element(xml, "pivotCaches"))
        .and_then(|owner| {
            if vm.xl.ooxml_structural_edit_dirty && !allow_sheet_rename {
                return None;
            }
            let rels = source_workbook_rels_xml.as_deref()?;
            let first_carried_id = worksheet_plans.len() + 3 + usize::from(has_vba);
            if !relationship_owner_graph_is_connected(
                &owner,
                rels,
                "xl/_rels/workbook.xml.rels",
                &source_relationship_parts,
                &surviving_source_parts,
            ) {
                return None;
            }
            rewrite_external_references_xml(&owner, rels, &carried_rels, first_carried_id)
        });
    let ext_lst = workbook_source_xml
        .as_deref()
        .and_then(|xml| reader::extract_raw_element(xml, "extLst"));
    // Source names pass through, with sheet renames applied to their text and
    // then `remap_defined_names_xml` replaying row/column edits, pointing each
    // positional `localSheetId` at its sheet's new tab position, dropping a
    // deleted sheet's own names and turning references to it into `#REF!`.
    let defined_names_raw = match workbook_source_xml.as_deref() {
        Some(xml) => reader::extract_raw_element(xml, "definedNames").map(|xml| xml.to_owned()),
        // An .xls source: write the names it was loaded with.
        None => binary_source_defined_names_xml(&vm.xl.binary_source_defined_names),
    };
    let defined_names = if vm.xl.sheet_renames_since_load.is_empty() {
        defined_names_raw
    } else {
        defined_names_raw
            .as_deref()
            .and_then(|xml| rewrite_defined_names_xml(xml, &vm.xl.sheet_renames_since_load))
    };
    // Chart sheets, dialog sheets and Excel 4.0 macro sheets are not loaded
    // into the Vm, but their parts are carried through: put their `<sheet>`
    // entries back where they were so tab order, `localSheetId` and
    // `activeTab` keep pointing at the same sheets.
    let other_sheets = match (
        workbook_source_xml.as_deref(),
        source_workbook_rels_xml.as_deref(),
    ) {
        (Some(wb), Some(rels)) => source_non_worksheet_sheets(
            wb,
            rels,
            &worksheet_plans,
            &vm.xl.worksheet_origins,
            &carried_rels,
            worksheet_plans.len() + 3 + usize::from(has_vba),
        ),
        _ => Vec::new(),
    };
    let sheet_order_out = merged_sheet_order(worksheet_plans.len(), &other_sheets);
    let defined_names = defined_names.and_then(|xml| {
        let source_keys: Vec<String> = match workbook_source_xml.as_deref() {
            Some(wb) => reader::xlsx_workbook_sheet_names(wb)
                .into_iter()
                .map(|name| {
                    let key = name.to_lowercase();
                    match vm.xl.sheet_renames_since_load.get(&key) {
                        Some(current) => current.to_lowercase(),
                        None => key,
                    }
                })
                .collect(),
            None => vm.xl.binary_source_sheet_order.clone(),
        };
        // Positions in the written `<sheets>`, which counts the carried
        // chart, dialog and macro sheets.
        let new_positions: HashMap<&str, usize> = sheet_order_out
            .iter()
            .enumerate()
            .map(|(position, entry)| match *entry {
                SheetsEntry::Worksheet(i) => (worksheet_plans[i].sheet_key.as_str(), position),
                SheetsEntry::Other(i) => (other_sheets[i].key.as_str(), position),
            })
            .collect();
        let deleted: Vec<&str> = vm
            .xl
            .worksheet_origins
            .keys()
            .filter(|key| !vm.xl.sheet_order.contains(*key))
            .map(String::as_str)
            .collect();
        remap_defined_names_xml(
            &xml,
            &source_keys,
            &new_positions,
            &deleted,
            &vm.xl.defined_name_structural_edits,
        )
    });
    // Names a macro added (`Names.Add`, `Range.Name`) and `PageSetup.PrintArea`
    // / `PrintTitleRows` replace a source name of the same name and scope.
    let sheet_index = |key: &str| {
        let plan = worksheet_plans.iter().position(|p| p.sheet_key == key)?;
        sheet_order_out
            .iter()
            .position(|entry| *entry == SheetsEntry::Worksheet(plan))
    };
    let mut name_edits: Vec<(String, Option<usize>, Option<String>)> = Vec::new();
    for added in &vm.xl.added_names {
        let local = match &added.local_sheet {
            Some(key) => match sheet_index(key) {
                Some(i) => Some(i),
                None => continue,
            },
            None => None,
        };
        name_edits.push((added.name.clone(), local, Some(added.refers_to.clone())));
    }
    for removed in &vm.xl.removed_names {
        let local = match &removed.local_sheet {
            Some(key) => match sheet_index(key) {
                Some(i) => Some(i),
                None => continue,
            },
            None => None,
        };
        name_edits.push((removed.name.clone(), local, None));
    }
    for (key, name, text) in vm.print_defined_names() {
        if let Some(i) = sheet_index(&key) {
            name_edits.push((name, Some(i), text));
        }
    }
    let defined_names = if name_edits.is_empty() {
        defined_names
    } else {
        merge_defined_names(defined_names.as_deref(), &name_edits)
    };
    let workbook_fragments = OpaqueWorkbookFragments {
        root_attrs: workbook_root_attrs.as_deref(),
        sheet_states: Some(&vm.xl.sheet_states),
        workbook_pr: workbook_pr.as_deref(),
        workbook_protection: workbook_protection.as_deref(),
        book_views: book_views.as_deref(),
        pivot_caches: pivot_caches.as_deref(),
        external_references: external_references.as_deref(),
        defined_names: defined_names.as_deref(),
        calc_pr: calc_pr.as_deref(),
        ext_lst: ext_lst.as_deref(),
    };

    zip.start_file("xl/workbook.xml", deflated)
        .map_err(|e| e.to_string())?;
    zip.write_all(
        build_xlsx_workbook(&worksheet_plans, &other_sheets, &workbook_fragments).as_bytes(),
    )
    .map_err(|e| e.to_string())?;
    // Every workbook fragment now owns its own extracted text; the original
    // workbook XML no longer needs to remain resident while sheets are written.
    drop(workbook_source_xml);

    zip.start_file("xl/_rels/workbook.xml.rels", deflated)
        .map_err(|e| e.to_string())?;
    zip.write_all(build_xlsx_workbook_rels(&worksheet_plans, has_vba, &carried_rels).as_bytes())
        .map_err(|e| e.to_string())?;

    // `set_number_format` (0.15.0-A) resolution -- see `resolve_pending_number_formats`'s
    // own doc comment. `styles_source` is exactly the same starting document the final
    // `xl/styles.xml` write below always used; resolving here (before the per-sheet loop)
    // rather than at that write site is what lets each sheet's own `<c s="N">` emission
    // below see the EFFECTIVE (possibly-edited) index instead of `vm.cell_style_indices`'
    // original one.
    let mut cf_dxf_slots: Vec<(String, usize)> = Vec::new();
    let mut cf_dxf_base = 0u32;
    let (new_styles_bytes, effective_style_indices, effective_row_styles, effective_column_styles) = {
        let styles_source = passthrough_styles
            .as_deref()
            .unwrap_or_else(|| XLSX_STYLES.as_bytes());
        let mut new_styles_bytes: Option<Vec<u8>> = None;
        let mut effective_style_indices: Option<StyleIndexMap> = None;
        if let Some((new_xml, indices)) = resolve_pending_number_formats(vm, styles_source) {
            new_styles_bytes = Some(new_xml.into_bytes());
            effective_style_indices = Some(indices);
        }
        // `set_style` (0.15.0-B) resolution, CHAINED after the number-format pass above (see
        // `resolve_pending_style_attrs`'s own doc comment for why an independent second pass
        // starting fresh from `styles_source` would silently discard whichever of the two
        // features ran first on a cell touched by both).
        {
            let chained_source: &[u8] = new_styles_bytes.as_deref().unwrap_or(styles_source);
            let chained_indices: &StyleIndexMap = effective_style_indices
                .as_ref()
                .unwrap_or(&vm.xl.cell_style_indices);
            if let Some((new_xml, indices)) =
                resolve_pending_style_attrs(vm, chained_source, chained_indices)?
            {
                new_styles_bytes = Some(new_xml.into_bytes());
                effective_style_indices = Some(indices);
            }
        }
        // `copy_style` (0.15.0-C1) resolution, CHAINED after the two passes above -- pure
        // index aliasing (see `resolve_pending_style_copies`'s own doc comment). Never
        // produces new styles.xml bytes, so `new_styles_bytes` is deliberately left
        // untouched here.
        {
            let chained_indices: &StyleIndexMap = effective_style_indices
                .as_ref()
                .unwrap_or(&vm.xl.cell_style_indices);
            if let Some(indices) = resolve_pending_style_copies(vm, chained_indices) {
                effective_style_indices = Some(indices);
            }
        }
        // `set_row_style`/`set_column_style` (0.15.0-C2) resolution, CHAINED LAST -- shares
        // the same font/fill/border/cellXf tables `resolve_pending_style_attrs` may have
        // already grown above (see `resolve_pending_row_column_styles`'s own doc comment).
        let mut effective_row_styles: Option<RowStyleIndexMap> = None;
        let mut effective_column_styles: Option<ColumnStyleRangeMap> = None;
        {
            let chained_source: &[u8] = new_styles_bytes.as_deref().unwrap_or(styles_source);
            if let Some((new_xml, rows, cols)) = resolve_pending_row_column_styles(
                vm,
                chained_source,
                &vm.xl.row_styles,
                &vm.xl.column_styles,
            )? {
                new_styles_bytes = Some(new_xml.into_bytes());
                effective_row_styles = Some(rows);
                effective_column_styles = Some(cols);
            }
        }

        // `add_conditional_format`: each new rule with a style gets a fresh
        // `<dxf>` appended to `<dxfs>`, so existing `dxfId`s stay valid.
        let mut dxfs = Vec::new();
        for plan in &worksheet_plans {
            for (i, rule) in vm
                .xl
                .new_conditional_formats
                .get(&plan.sheet_key)
                .into_iter()
                .flatten()
                .enumerate()
            {
                if let Some(style) = &rule.style {
                    cf_dxf_slots.push((plan.sheet_key.clone(), i));
                    dxfs.push(render_dxf(style));
                }
            }
        }
        if !dxfs.is_empty() {
            let chained_source: &[u8] = new_styles_bytes.as_deref().unwrap_or(styles_source);
            let (new_xml, base) = append_dxfs(&String::from_utf8_lossy(chained_source), &dxfs)?;
            new_styles_bytes = Some(new_xml.into_bytes());
            cf_dxf_base = base;
        }

        (
            new_styles_bytes,
            effective_style_indices,
            effective_row_styles,
            effective_column_styles,
        )
    };
    let cf_dxf_ids: HashMap<(String, usize), u32> = cf_dxf_slots
        .into_iter()
        .enumerate()
        .map(|(n, slot)| (slot, cf_dxf_base + n as u32))
        .collect();
    let defer_source_styles =
        new_styles_bytes.is_none() && passthrough_source.is_some() && passthrough_styles.is_some();
    if defer_source_styles {
        // Style resolution has completed; avoid retaining the source stylesheet
        // while the worksheet XML is being streamed.
        drop(passthrough_styles);
    }

    for plan in &worksheet_plans {
        let sheet_name = &plan.sheet_key;
        let source_xml_owned = sheet_source_xml.remove(&sheet_name.to_lowercase());
        let source_xml = source_xml_owned.as_deref();
        let style_override = effective_style_indices
            .as_ref()
            .and_then(|m| m.get(&sheet_name.to_lowercase()));
        let row_style_override = effective_row_styles
            .as_ref()
            .and_then(|m| m.get(&sheet_name.to_lowercase()));
        let column_style_override = effective_column_styles
            .as_ref()
            .and_then(|m| m.get(&sheet_name.to_lowercase()))
            .map(|v| v.as_slice());
        // .and_then(ensure_r_prefix_bound): same reasoning as workbook_root_attrs above --
        // this sheet's own tableParts/drawing/legacyDrawing/hyperlinks r:id restoration
        // below always hardcodes the literal `r:` prefix, so the source's root attrs must
        // guarantee that prefix is actually bound before being reused verbatim.
        let root_attrs = source_xml
            .and_then(|xml| reader::extract_root_attrs(xml, "worksheet"))
            .map(|attrs| {
                reader::ensure_r_prefix_bound(&attrs)
                    .map(reader::ensure_default_ns_bound)
                    .unwrap_or_else(|| reader::transitional_root_attrs(&attrs))
            });
        let sheet_pr = source_xml.and_then(|xml| reader::extract_raw_element(xml, "sheetPr"));
        let sheet_views = source_xml.and_then(|xml| reader::extract_raw_element(xml, "sheetViews"));
        let sheet_views = match vm.freeze_panes_override(&sheet_name.to_lowercase()) {
            Some(top_left) => sheet_views_with_freeze(sheet_views.as_deref(), top_left),
            None => sheet_views,
        };
        let sheet_views = match vm.xl.sheet_view_edits.get(&plan.sheet_key) {
            Some(edits) if !edits.is_empty() => Some(vm::sheet_view::sheet_views_with(
                sheet_views.as_deref(),
                edits,
            )),
            _ => sheet_views,
        };
        let mut sheet_format_pr =
            source_xml.and_then(|xml| reader::extract_raw_element(xml, "sheetFormatPr"));
        // Outline levels: the Vm's when it holds them (it read or edited them),
        // else the source's own, re-read from its XML.
        let source_outline;
        let outline: Option<&vm::outline::SheetOutline> = match vm.xl.outlines.get(&plan.sheet_key)
        {
            Some(outline) => {
                // `outlineLevelRow/Col` size Excel's outline bar; keep them in step.
                if !outline.is_empty() || sheet_format_pr.is_some() {
                    let mut xml = sheet_format_pr
                        .take()
                        .unwrap_or_else(|| "<sheetFormatPr defaultRowHeight=\"15\"/>".to_string());
                    for (attr, level) in [
                        ("outlineLevelRow", outline.max_row_level()),
                        ("outlineLevelCol", outline.max_col_level()),
                    ] {
                        xml = if level > 0 {
                            vm::page_setup::set_attr(&xml, attr, &level.to_string())
                        } else {
                            remove_xml_attr(&xml, attr)
                        };
                    }
                    sheet_format_pr = Some(xml);
                }
                Some(outline)
            }
            None => {
                source_outline = source_xml.and_then(vm::outline::SheetOutline::from_sheet_xml);
                source_outline.as_ref()
            }
        };
        let auto_filter = source_xml.and_then(|xml| reader::extract_raw_element(xml, "autoFilter"));
        let sheet_protection = match vm.xl.sheet_protections.get(&plan.sheet_key) {
            Some(spec) => spec.as_ref().map(|spec| spec.to_xml()),
            None => source_xml.and_then(|xml| reader::extract_raw_element(xml, "sheetProtection")),
        };
        let phonetic_pr = source_xml.and_then(|xml| reader::extract_raw_element(xml, "phoneticPr"));
        let mut conditional_formatting =
            if vm.xl.conditional_formats_cleared.contains(&plan.sheet_key) {
                Vec::new()
            } else {
                source_xml
                    .map(|xml| reader::extract_all_raw_elements(xml, "conditionalFormatting"))
                    .unwrap_or_default()
                    .into_iter()
                    .filter_map(|block| {
                        shift_conditional_formatting(
                            &block,
                            &plan.sheet_key,
                            &vm.xl.defined_name_structural_edits,
                        )
                    })
                    .collect()
            };
        if let Some(rules) = vm.xl.new_conditional_formats.get(&plan.sheet_key) {
            let mut priority = conditional_formatting
                .iter()
                .flat_map(|block| attr_values(block, "priority"))
                .filter_map(|p| p.parse::<u32>().ok())
                .max()
                .unwrap_or(0);
            for (i, rule) in rules.iter().enumerate() {
                priority += 1;
                let dxf_id = cf_dxf_ids.get(&(plan.sheet_key.clone(), i)).copied();
                conditional_formatting.push(render_conditional_formatting(rule, priority, dxf_id));
            }
        }
        let data_validations =
            source_xml.and_then(|xml| reader::extract_raw_element(xml, "dataValidations"));
        let page_margins =
            source_xml.and_then(|xml| reader::extract_raw_element(xml, "pageMargins"));
        let print_options =
            source_xml.and_then(|xml| reader::extract_raw_element(xml, "printOptions"));
        let header_footer =
            source_xml.and_then(|xml| reader::extract_raw_element(xml, "headerFooter"));
        let (row_breaks, col_breaks) = match vm.xl.page_breaks.get(&plan.sheet_key) {
            Some(breaks) => (breaks.to_xml(false), breaks.to_xml(true)),
            None => (
                source_xml.and_then(|xml| reader::extract_raw_element(xml, "rowBreaks")),
                source_xml.and_then(|xml| reader::extract_raw_element(xml, "colBreaks")),
            ),
        };
        // A relationship-backed element may only be restored when this sheet's own
        // .rels genuinely survived into THIS output -- `is_existing` alone only means
        // the sheet HAD an origin, not that its `.rels` specifically made it into
        // `passthrough` (worksheet-level `.rels` files are ordinary passthrough parts,
        // not writer-owned -- see `is_writer_owned_part`'s own doc comment). Splicing a
        // relationship-backed element back over a `.rels` that didn't survive would emit
        // a dangling `r:id`, a real Excel repair warning.
        let rels_survived =
            plan.is_existing && originally_survived_rels.contains(&plan.output_rels_name);
        let relationship_owners_safe =
            rels_survived && (!vm.xl.ooxml_structural_edit_dirty || allow_sheet_rename);
        // <pageSetup> can name a printerSettings part by r:id (Excel writes it
        // for most printed sheets), so that form needs the sheet's .rels too.
        let page_setup = source_xml
            .and_then(|xml| reader::extract_raw_element(xml, "pageSetup"))
            .filter(|el| rels_survived || !reader::root_tag_has_rid(el));
        // `ws.PageSetup.X = v` / `ws.Tab.Color = v` merge over the source's own.
        let (page_margins, page_setup, print_options, header_footer, fit_to_page) = match vm
            .page_setup_xml(
                &plan.sheet_key,
                page_margins.as_deref(),
                page_setup.as_deref(),
                print_options.as_deref(),
                header_footer.as_deref(),
            ) {
            Some(edited) => (
                edited.page_margins,
                edited.page_setup,
                edited.print_options,
                edited.header_footer,
                edited.fit_to_page,
            ),
            None => (page_margins, page_setup, print_options, header_footer, None),
        };
        let sheet_pr = vm::page_setup::sheet_pr_with(
            sheet_pr.as_deref(),
            fit_to_page,
            vm.xl
                .tab_colors
                .get(&plan.sheet_key)
                .map(|color| color.as_deref()),
        );
        let rels_xml = source_relationship_parts.get(&plan.output_rels_name);
        // Location-only hyperlinks are always kept; r:id-bearing ones only when
        // rels_survived (see extract_hyperlinks' own doc comment).
        let mut hyperlinks = source_xml
            .map(|xml| reader::extract_hyperlinks(xml, rels_survived))
            .unwrap_or_default();
        if let Some(edits) = vm.xl.hyperlink_edits.get(&plan.sheet_key) {
            // A cell touched by `set_hyperlink`/`remove_hyperlink` drops every
            // source link whose `ref` range contains it.
            hyperlinks.retain(|element| {
                let Some(r) = reader::span_attr_str(element, "ref") else {
                    return true;
                };
                let Ok(((r1, c1), (r2, c2))) = validate_range_addr(&r) else {
                    return true;
                };
                !edits
                    .keys()
                    .any(|&(row, col)| r1 <= row && row <= r2 && c1 <= col && col <= c2)
            });
            if let Some(created) = new_hyperlinks_by_sheet.get(&plan.sheet_key) {
                hyperlinks.extend(created.iter().cloned());
            }
        }
        let (existing_table_parts, drawing, legacy_drawing) = if rels_survived {
            (
                source_xml.and_then(|xml| reader::extract_raw_element(xml, "tableParts")),
                source_xml
                    .and_then(|xml| reader::extract_raw_element(xml, "drawing"))
                    .filter(|owner| {
                        relationship_owners_safe && {
                            rels_xml.is_some_and(|rels| {
                                relationship_owner_graph_is_connected(
                                    owner,
                                    rels,
                                    &plan.output_rels_name,
                                    &source_relationship_parts,
                                    &surviving_source_parts,
                                )
                            })
                        }
                    }),
                source_xml
                    .and_then(|xml| reader::extract_raw_element(xml, "legacyDrawing"))
                    .filter(|owner| {
                        relationship_owners_safe && {
                            rels_xml.is_some_and(|rels| {
                                relationship_owner_graph_is_connected(
                                    owner,
                                    rels,
                                    &plan.output_rels_name,
                                    &source_relationship_parts,
                                    &surviving_source_parts,
                                )
                            })
                        }
                    }),
            )
        } else {
            (None, None, None)
        };
        if comment_sheets_merged.contains(&plan.sheet_key) && legacy_drawing.is_none() {
            return Err(format!(
                "cannot save note edits on sheet '{}': its existing notes cannot be kept \
                 after this workbook's structural edits",
                vm.sheet_display_name(&plan.sheet_key)
            ));
        }
        if image_sheets_merged.contains(&plan.sheet_key) && drawing.is_none() {
            return Err(format!(
                "cannot save images on sheet '{}': its existing drawing cannot be kept \
                 after this workbook's structural edits",
                vm.sheet_display_name(&plan.sheet_key)
            ));
        }
        let drawing = match new_drawing_by_sheet.remove(&plan.sheet_key) {
            Some(created) => Some(created),
            None => drawing,
        };
        let legacy_drawing = match new_legacy_drawing_by_sheet.remove(&plan.sheet_key) {
            Some(created) => Some(created),
            None => legacy_drawing,
        };
        // 0.16.0-A3: merge in any freshly-created table's `<tablePart>` regardless of
        // `rels_survived` -- that gate protects restoring EXISTING relationship-backed
        // content whose `.rels` didn't survive; a newly-created table's `.rels` entry was
        // just synthesized above specifically to back it, so there's nothing dangling.
        let new_table_parts = new_table_parts_by_sheet
            .get(&plan.sheet_key)
            .map(|v| v.as_slice())
            .unwrap_or_default();
        let merged_table_parts = if new_table_parts.is_empty() {
            existing_table_parts.clone()
        } else {
            let mut children = existing_table_parts
                .as_deref()
                .map(|x| reader::extract_records(x, "tableParts", "tablePart"))
                .unwrap_or_default();
            children.extend(new_table_parts.iter().cloned());
            Some(format!(
                "<tableParts count=\"{}\">{}</tableParts>",
                children.len(),
                children.concat()
            ))
        };
        let table_parts = merged_table_parts;
        // Buttons and embedded objects draw through the sheet's own legacy
        // drawing, so they stay only while that does.
        let objects: String = source_xml
            .filter(|_| relationship_owners_safe && legacy_drawing.is_some())
            .map(|xml| {
                ["oleObjects", "controls"]
                    .iter()
                    .filter_map(|name| reader::worksheet_objects(xml, name))
                    .filter(|owner| {
                        rels_xml.is_some_and(|rels| {
                            relationship_owner_graph_is_connected(
                                owner,
                                rels,
                                &plan.output_rels_name,
                                &source_relationship_parts,
                                &surviving_source_parts,
                            )
                        })
                    })
                    .collect()
            })
            .unwrap_or_default();
        // The sheet's own <extLst>. Its ranges aren't moved by row/column
        // edits, so an edited workbook drops it, and x14 rules the macro
        // cleared or replaced don't come back.
        let sheet_ext_lst = source_xml
            .filter(|_| !vm.xl.ooxml_structural_edit_dirty)
            .and_then(reader::worksheet_ext_list)
            .filter(|ext| rels_survived || !ext.contains("r:id="))
            .and_then(|mut ext| {
                if vm.xl.conditional_formats_cleared.contains(&plan.sheet_key) {
                    ext = reader::without_ext(&ext, "conditionalFormattings");
                }
                if vm.xl.data_validations_touched.contains(&plan.sheet_key) {
                    ext = reader::without_ext(&ext, "dataValidations");
                }
                reader::has_extension(&ext).then_some(ext)
            });
        let fragments = OpaqueWorksheetFragments {
            root_attrs: root_attrs.as_deref(),
            sheet_pr: sheet_pr.as_deref(),
            sheet_views: sheet_views.as_deref(),
            sheet_format_pr: sheet_format_pr.as_deref(),
            outline,
            sheet_protection: sheet_protection.as_deref(),
            auto_filter: auto_filter.as_deref(),
            phonetic_pr: phonetic_pr.as_deref(),
            conditional_formatting: &conditional_formatting,
            data_validations: data_validations.as_deref(),
            hyperlinks: &hyperlinks,
            page_margins: page_margins.as_deref(),
            page_setup: page_setup.as_deref(),
            print_options: print_options.as_deref(),
            header_footer: header_footer.as_deref(),
            row_breaks: row_breaks.as_deref(),
            col_breaks: col_breaks.as_deref(),
            table_parts: table_parts.as_deref(),
            drawing: drawing.as_deref(),
            legacy_drawing: legacy_drawing.as_deref(),
            ext_lst: sheet_ext_lst.as_deref(),
            objects: (!objects.is_empty()).then_some(objects.as_str()),
        };

        // Large worksheets are compressed on helper threads while their XML
        // is generated (see `zip_out::ParallelEntry`), so they can afford a
        // stronger level: level 3 roughly halves the output of level 1.
        let large = !cfg!(target_family = "wasm")
            && vm
                .get_sheet_cells(sheet_name)
                .is_some_and(|cells| cells.len() >= PIPELINED_SHEET_MIN_CELLS);
        let mut write_sheet = |sink: &mut dyn std::io::Write| -> std::io::Result<()> {
            // Batch XML fragments before compression as well as compressed
            // bytes before filesystem writes. Memory remains bounded.
            let sheet_writer = CancellableWriter {
                cancellation: vm.cancellation_flag(),
                inner: std::io::BufWriter::with_capacity(64 * 1024, sink),
            };
            let mut sheet_sink = ZipXmlSink(sheet_writer);
            write_xlsx_sheet(
                vm,
                sheet_name,
                &mut str_index,
                &fragments,
                style_override,
                row_style_override,
                column_style_override,
                &mut sheet_sink,
            )?;
            // Unlike flush(), into_inner() drains our buffer without forcing
            // a compressor sync-flush.
            sheet_sink
                .0
                .inner
                .into_inner()
                .map_err(|e| e.into_error())?;
            Ok(())
        };
        if large {
            let mut entry = zip
                .start_parallel(
                    plan.output_part_name.as_str(),
                    if scratch { 0 } else { 3 },
                    zip_out::deflate_threads(),
                    zip_out::SHEET_CHUNK_BYTES,
                )
                .map_err(|e| e.to_string())?;
            write_sheet(&mut entry).map_err(|e| e.to_string())?;
            zip = entry.finish().map_err(|e| e.to_string())?;
        } else {
            zip.start_file(plan.output_part_name.as_str(), deflated)
                .map_err(|e| e.to_string())?;
            write_sheet(&mut zip).map_err(|e| e.to_string())?;
        }
    }

    if let Some(xml) = source_shared_strings_xml.take() {
        defer_source_shared_strings = !xml.contains("<r")
            && shared_string_table_matches_index(
                &reader::xlsx_shared_strings_for_stream(&xml),
                &str_index,
            );
    }
    if !defer_source_shared_strings {
        zip.start_file("xl/sharedStrings.xml", deflated)
            .map_err(|e| e.to_string())?;
        let strings_writer = CancellableWriter {
            cancellation: vm.cancellation_flag(),
            inner: std::io::BufWriter::with_capacity(64 * 1024, &mut zip),
        };
        let mut strings_sink = strings_writer;
        write_xlsx_shared_strings_from_index(&mut strings_sink, &str_index)
            .map_err(|e| e.to_string())?;
        strings_sink.inner.into_inner().map_err(|e| e.to_string())?;
    }

    if let Some(bytes) = new_styles_bytes.as_deref() {
        zip.start_file("xl/styles.xml", deflated)
            .map_err(|e| e.to_string())?;
        zip.write_all(bytes).map_err(|e| e.to_string())?;
    } else if defer_source_styles {
        // Deferred into the single source archive pass below, together with the
        // other untouched entries. ZIP entry order is not semantically relevant.
    } else {
        zip.start_file("xl/styles.xml", deflated)
            .map_err(|e| e.to_string())?;
        zip.write_all(XLSX_STYLES.as_bytes())
            .map_err(|e| e.to_string())?;
    }

    // Consume retained passthrough XML as it is written. This keeps the save-time
    // tail from holding every analysis payload after the worksheet stream is done.
    for (name, bytes) in passthrough.drain(..) {
        zip.start_file(name.as_str(), deflated)
            .map_err(|e| e.to_string())?;
        zip.write_all(&bytes).map_err(|e| e.to_string())?;
    }

    // Untouched passthrough payloads are copied from the already validated source
    // archive as complete ZIP entries. This avoids both allocation and
    // decompression/recompression CPU while preserving exact bytes and metadata.
    // Entries that need rewriting remain in the loop above.
    if (defer_source_static_parts
        || defer_source_shared_strings
        || defer_source_styles
        || !passthrough_source_names.is_empty())
        && let Some(source_archive) = source_archive_for_save.as_mut()
    {
        if defer_source_static_parts {
            let source_entry = source_archive
                .by_name_raw(b"[Content_Types].xml")
                .map_err(|e| e.to_string())?;
            zip.raw_copy_file(source_entry).map_err(|e| e.to_string())?;
            let source_entry = source_archive
                .by_name_raw(b"_rels/.rels")
                .map_err(|e| e.to_string())?;
            zip.raw_copy_file(source_entry).map_err(|e| e.to_string())?;
        }
        if defer_source_shared_strings {
            let source_entry = source_archive
                .by_name_raw(b"xl/sharedStrings.xml")
                .map_err(|e| e.to_string())?;
            zip.raw_copy_file(source_entry).map_err(|e| e.to_string())?;
        }
        if defer_source_styles {
            let source_entry = source_archive
                .by_name_raw(b"xl/styles.xml")
                .map_err(|e| e.to_string())?;
            zip.raw_copy_file(source_entry).map_err(|e| e.to_string())?;
        }
        for name in &passthrough_source_names {
            let source_entry = source_archive
                .by_name_raw(name.as_bytes())
                .map_err(|e| e.to_string())?;
            zip.raw_copy_file(source_entry).map_err(|e| e.to_string())?;
        }
    }

    // Release the source handle before publishing the destination. This is
    // required for in-place saves on platforms that do not allow renaming over
    // an open source file (notably Windows).
    drop(source_archive_for_save);
    let mut file = zip.finish().map_err(|e| e.to_string())?;
    file.flush().map_err(|e| e.to_string())?;
    if sync {
        file.get_ref().sync_all().map_err(|e| e.to_string())?;
    }
    drop(file);
    if vm.cancellation_requested() {
        let _ = std::fs::remove_file(&temporary);
        return Err("CANCELED: workbook save was canceled before publish".to_string());
    }
    if let Err(error) = validate_xlsx_archive_before_publish(&temporary) {
        let _ = std::fs::remove_file(&temporary);
        return Err(format!("output validation failed: {error}"));
    }
    if verify_readback {
        let mut verifier = Vm::new();
        if let Err(error) = verifier.load_workbook_file(temporary.to_string_lossy().as_ref()) {
            let _ = std::fs::remove_file(&temporary);
            return Err(format!("output readback validation failed: {error}"));
        }
    }
    publish_atomic_output(path, &temporary)?;
    temporary_guard.disarm();
    Ok(())
}
