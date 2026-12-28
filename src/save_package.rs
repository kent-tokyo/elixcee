//! Package parts: content types, rels, workbook.xml.

use super::*;

/// Validate the closed temporary OOXML package before atomic publication. This is
/// deliberately a structural gate, not an Excel compatibility oracle: it verifies
/// that the ZIP central directory and the package's required roots are readable, while
/// the existing reader/oracle suites remain responsible for semantic validation.
pub(super) fn validate_xlsx_archive_before_publish(path: &std::path::Path) -> Result<(), String> {
    use std::io::Read;

    let file = std::fs::File::open(path).map_err(|error| error.to_string())?;
    let mut archive = zip::ZipArchive::new(file).map_err(|error| error.to_string())?;
    for required in ["[Content_Types].xml", "xl/workbook.xml"] {
        let mut entry = archive
            .by_name(required)
            .map_err(|error| format!("missing {required}: {error}"))?;
        let mut bytes = Vec::new();
        entry
            .read_to_end(&mut bytes)
            .map_err(|error| format!("cannot read {required}: {error}"))?;
        if bytes.is_empty() {
            return Err(format!("required part {required} is empty"));
        }
    }
    Ok(())
}

pub(super) fn build_xlsx_root_rels(carried_root_rels: &[(String, String)]) -> String {
    let mut out = String::from(concat!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n",
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">\n",
        "<Relationship Id=\"rId1\" ",
        "Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" ",
        "Target=\"xl/workbook.xml\"/>\n",
    ));
    for (i, (ty, target)) in carried_root_rels.iter().enumerate() {
        out.push_str(&format!(
            "<Relationship Id=\"rId{}\" Type=\"{}\" Target=\"{}\"/>\n",
            i + 2,
            xml_escape(ty),
            xml_escape(target)
        ));
    }
    out.push_str("</Relationships>\n");
    out
}

// `<cellStyles>`'s presence and its "Normal" entry match real `openpyxl.Workbook()`'s own
// from-scratch default `xl/styles.xml` byte-for-byte (verified directly against a real
// openpyxl-authored file, not assumed) -- schema position is after `<cellXfs>`, matching
// `CT_Stylesheet`'s real child sequence (`cellStyleXfs, cellXfs, cellStyles, dxfs, ...`).
// Without it, `openpyxl.load_workbook()` raises `UserWarning: Workbook contains no default
// style` on reopen (known gap 30) -- schema-legal, non-fatal, but a spurious warning for
// every from-scratch `Vm()` save with no style edits at all.
pub(crate) const XLSX_STYLES: &str = concat!(
    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n",
    "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">\n",
    "<fonts><font/></fonts>\n",
    "<fills><fill><patternFill/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills>\n",
    "<borders><border/></borders>\n",
    "<cellStyleXfs><xf/></cellStyleXfs>\n",
    "<cellXfs><xf/></cellXfs>\n",
    "<cellStyles><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles>\n",
    "</styleSheet>\n",
);

pub(super) fn build_xlsx_content_types(
    worksheet_plans: &[WorksheetOutputPlan],
    is_xlsm_output: bool,
    is_template_output: bool,
    carried_overrides: &[(String, String)],
) -> String {
    let mut out = String::from(concat!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n",
        "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">\n",
        "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>\n",
        "<Default Extension=\"xml\" ContentType=\"application/xml\"/>\n",
    ));
    // The macro-enabled content type is a property of the FILE FORMAT (.xlsm), not of
    // whether a VBA project happens to be present right now -- confirmed live against a
    // real Excel-authored .xlsm fixture with zero VBA content, which still declares
    // macroEnabled.main+xml for workbook.xml. Using has_vba here instead (as this
    // function did originally) declares the WRONG content type for the very common case
    // of an .xlsm workbook with no macros, which Excel treats as a fatal extension/format
    // mismatch and refuses to open at all -- not even a repair prompt.
    let workbook_ct = match (is_template_output, is_xlsm_output) {
        (false, false) => {
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
        }
        (false, true) => "application/vnd.ms-excel.sheet.macroEnabled.main+xml",
        (true, false) => {
            "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml"
        }
        (true, true) => "application/vnd.ms-excel.template.macroEnabled.main+xml",
    };
    out.push_str(&format!(
        "<Override PartName=\"/xl/workbook.xml\" ContentType=\"{}\"/>\n",
        workbook_ct
    ));
    for plan in worksheet_plans {
        out.push_str(&format!(
            "<Override PartName=\"/{}\" \
             ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>\n",
            plan.output_part_name
        ));
    }
    out.push_str(concat!(
        "<Override PartName=\"/xl/sharedStrings.xml\" ",
          "ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml\"/>\n",
        "<Override PartName=\"/xl/styles.xml\" ",
          "ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>\n",
    ));
    for (part_name, ct) in carried_overrides {
        out.push_str(&format!(
            "<Override PartName=\"{}\" ContentType=\"{}\"/>\n",
            xml_escape(part_name),
            xml_escape(ct)
        ));
    }
    out.push_str("</Types>\n");
    out
}

/// `origins` (0.10.0-A, `Vm::worksheet_origins`) lets a surviving sheet keep its
/// original `sheetId` across a save instead of always renumbering by current position --
/// see `vm::WorksheetOrigin`'s own doc comment for why (it's the one identifier
/// `snapshot.rs`'s `stable_id` already treats as cross-save-stable, and this writer was
/// the reason that promise didn't actually hold). `r:id="rIdN"` numbering stays purely
/// positional either way -- it's entirely internal to this writer's own
/// workbook.xml/workbook.xml.rels pair (see `build_xlsx_workbook_rels`), unrelated to a
/// sheet's `sheetId` identity, so it doesn't need to track a sheet's origin at all.
/// 0.10.0-C's opaque-fragment passthrough bundle for `xl/workbook.xml`, slices C1+C2:
/// raw text captured from the SOURCE workbook XML (see `save_xlsx_impl`'s
/// `workbook_source_xml`), re-emitted verbatim at the correct `CT_Workbook` schema
/// position (§8) rather than reconstructed. `None` for every field when there's no
/// passthrough source (new-from-scratch `Vm`, or an `.ods` source).
///
/// `book_views`'s `<workbookView>` can carry `activeTab`/`firstSheet` (sheet-position
/// indices) in principle, but every real fixture checked before adding this field
/// omits both (XSD default 0) -- a verbatim copy is correct against all currently
/// known evidence. See `check_workbook_elements()`'s docstring in
/// `compat/oracle-excel-com/mechanical_check.py` for the full reasoning on why no
/// gating logic was built for the unevidenced case.
///
/// `defined_names` is `None` whenever ANY sheet present at load time is no longer in
/// `ExcelState::sheets` (i.e. `Sheets(...).Delete` ran) -- a `<definedName>`'s `localSheetId` is
/// a 0-based index into `<sheets>`, so a deletion can leave every remaining
/// `localSheetId` pointing at a different sheet than it originally meant. Caller
/// (`save_xlsx_impl`) computes this gate, not `build_xlsx_workbook` itself, since it
/// needs direct access to `Vm::worksheet_origins`/`ExcelState::sheets`. Dropping the whole
/// element rather than remapping or pruning individual names is a deliberate
/// simplification -- see docs/xlsx-worksheet-preservation-0.10.0-design.md §10's C3
/// entry for why partial remapping is future work, not this slice's scope.
#[derive(Default)]
pub(super) struct OpaqueWorkbookFragments<'a> {
    /// Source's root `<workbook ...>` tag's raw attribute string (namespace
    /// declarations, `mc:Ignorable`, ...) — replaces the hardcoded minimal
    /// `xmlns=".."`/`xmlns:r=".."` root tag when available. The caller
    /// (`save_xlsx_impl`) runs this through `reader::ensure_r_prefix_bound` before
    /// storing it here, which is what actually guarantees `r:` resolves correctly for
    /// the writer's own `r:id` emission below — a source binding the relationships
    /// namespace to some OTHER prefix (fully valid OOXML) is not, on its own, enough to
    /// guarantee that; see that function's own doc comment for the real report this
    /// fixed.
    pub(super) root_attrs: Option<&'a str>,
    /// Hidden / very hidden sheets by sheet key, written as `<sheet state>`.
    pub(super) sheet_states: Option<&'a std::collections::HashMap<String, vm::SheetState>>,
    pub(super) workbook_pr: Option<&'a str>,
    pub(super) workbook_protection: Option<&'a str>,
    pub(super) book_views: Option<&'a str>,
    pub(super) pivot_caches: Option<&'a str>,
    pub(super) external_references: Option<&'a str>,
    pub(super) defined_names: Option<&'a str>,
    pub(super) calc_pr: Option<&'a str>,
    pub(super) ext_lst: Option<&'a str>,
}

/// A chart sheet, dialog sheet or Excel 4.0 macro sheet of the source
/// workbook, carried through a save untouched.
pub(super) struct OtherSheet {
    /// The sheet's name, lowercased: its key among the source sheets.
    pub(super) key: String,
    /// Index into the worksheet plans of the worksheet it follows in the
    /// source `<sheets>` (the nearest one still present), or `None` to put it
    /// first.
    pub(super) after: Option<usize>,
    /// The `<sheet .../>` element to write, with its new relationship id.
    pub(super) element: String,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum SheetsEntry {
    Worksheet(usize),
    Other(usize),
}

/// The output `<sheets>` order: the worksheets in plan order, each
/// non-worksheet sheet right after the worksheet it followed in the source.
pub(super) fn merged_sheet_order(worksheets: usize, others: &[OtherSheet]) -> Vec<SheetsEntry> {
    let mut order: Vec<SheetsEntry> = others
        .iter()
        .enumerate()
        .filter(|(_, o)| o.after.is_none())
        .map(|(i, _)| SheetsEntry::Other(i))
        .collect();
    for plan in 0..worksheets {
        order.push(SheetsEntry::Worksheet(plan));
        order.extend(
            others
                .iter()
                .enumerate()
                .filter(|(_, o)| o.after == Some(plan))
                .map(|(i, _)| SheetsEntry::Other(i)),
        );
    }
    order
}

/// The source workbook's chart, dialog and macro sheets whose parts and
/// relationships survive this save (see `carried_rels`), each with the id its
/// relationship gets in the new `workbook.xml.rels`.
pub(super) fn source_non_worksheet_sheets(
    workbook_xml: &str,
    rels_xml: &str,
    plans: &[WorksheetOutputPlan],
    origins: &std::collections::HashMap<String, WorksheetOrigin>,
    carried_rels: &[(String, String)],
    first_carried_id: usize,
) -> Vec<OtherSheet> {
    let others = reader::xlsx_non_worksheet_sheet_rels(rels_xml);
    if others.is_empty() {
        return Vec::new();
    }
    let source_rels = reader::workbook_rels_decls_with_ids(rels_xml);
    let plan_for_rel = |rid: &str| {
        plans.iter().position(|plan| {
            origins
                .get(&plan.sheet_key)
                .and_then(|o| o.original_workbook_rel_id.as_deref())
                == Some(rid)
        })
    };
    let mut used_ids: std::collections::HashSet<String> =
        plans.iter().map(|p| p.sheet_id.clone()).collect();
    let mut used_names: std::collections::HashSet<String> = plans
        .iter()
        .map(|p| p.display_name.to_lowercase())
        .collect();
    let mut next_id = plans
        .iter()
        .filter_map(|p| p.sheet_id.parse::<u32>().ok())
        .max()
        .unwrap_or(0);
    let mut after = None;
    let mut result = Vec::new();
    for (name, rid, sheet_id, state) in reader::xlsx_workbook_sheets(workbook_xml) {
        if !others.contains(&rid) {
            if let Some(plan) = plan_for_rel(&rid) {
                after = Some(plan);
            }
            continue;
        }
        let Some((_, ty, target)) = source_rels.iter().find(|(id, ..)| *id == rid) else {
            continue;
        };
        let Some(index) = carried_rels
            .iter()
            .position(|(t, tg)| t == ty && tg == target)
        else {
            continue;
        };
        // A sheet a macro added under the same name wins.
        if !used_names.insert(name.to_lowercase()) {
            continue;
        }
        let sheet_id = match sheet_id.filter(|id| !used_ids.contains(id)) {
            Some(id) => id,
            None => {
                next_id += 1;
                while used_ids.contains(&next_id.to_string()) {
                    next_id += 1;
                }
                next_id.to_string()
            }
        };
        used_ids.insert(sheet_id.clone());
        if let Ok(n) = sheet_id.parse::<u32>() {
            next_id = next_id.max(n);
        }
        let state = state
            .map(|state| format!(" state=\"{}\"", xml_escape(&state)))
            .unwrap_or_default();
        result.push(OtherSheet {
            key: name.to_lowercase(),
            after,
            element: format!(
                "<sheet name=\"{}\" sheetId=\"{}\"{} r:id=\"rId{}\"/>",
                xml_escape(&name),
                sheet_id,
                state,
                first_carried_id + index
            ),
        });
    }
    result
}

pub(super) fn build_xlsx_workbook(
    worksheet_plans: &[WorksheetOutputPlan],
    other_sheets: &[OtherSheet],
    fragments: &OpaqueWorkbookFragments,
) -> String {
    let mut out = String::new();
    match fragments.root_attrs {
        Some(attrs) => {
            out.push_str("<workbook ");
            out.push_str(attrs);
            out.push_str(">\n");
        }
        None => out.push_str(concat!(
            "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" ",
            "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">\n",
        )),
    }
    // CT_Workbook order (§8): fileVersion, fileSharing, workbookPr, workbookProtection,
    // bookViews, sheets, functionGroups, externalReferences, definedNames, calcPr, ...
    for fragment in [
        fragments.workbook_pr,
        fragments.workbook_protection,
        fragments.book_views,
    ]
    .into_iter()
    .flatten()
    {
        out.push_str(fragment);
        out.push('\n');
    }
    out.push_str("<sheets>\n");
    for slot in merged_sheet_order(worksheet_plans.len(), other_sheets) {
        match slot {
            SheetsEntry::Worksheet(i) => {
                let plan = &worksheet_plans[i];
                let state = fragments
                    .sheet_states
                    .and_then(|states| states.get(&plan.sheet_key))
                    .and_then(|state| state.as_xml_attr())
                    .map(|state| format!(" state=\"{state}\""))
                    .unwrap_or_default();
                out.push_str(&format!(
                    "<sheet name=\"{}\" sheetId=\"{}\"{} r:id=\"{}\"/>\n",
                    xml_escape(&plan.display_name),
                    plan.sheet_id,
                    state,
                    plan.workbook_rel_id
                ));
            }
            SheetsEntry::Other(i) => {
                out.push_str(&other_sheets[i].element);
                out.push('\n');
            }
        }
    }
    out.push_str("</sheets>\n");
    // CT_Workbook order (§8): ... sheets, functionGroups, externalReferences,
    // definedNames, calcPr, oleSize, customWorkbookViews, pivotCaches, ...
    for fragment in [
        fragments.external_references,
        fragments.defined_names,
        fragments.calc_pr,
        fragments.pivot_caches,
        fragments.ext_lst,
    ]
    .into_iter()
    .flatten()
    {
        out.push_str(fragment);
        out.push('\n');
    }
    out.push_str("</workbook>\n");
    out
}

/// Resolves a relationship `Target` (as written in some `.rels` file, e.g.
/// `"theme/theme1.xml"` or `"../customXml/item1.xml"`) against a zip-entry path,
/// collapsing `.`/`..` segments -- mirrors OOXML's own "relative to the part's own
/// directory" resolution rule (the same rule `compat/oracle-excel-com/
/// mechanical_check.py`'s `_normalize_part_path` implements independently, for the same
/// reason: a target can legitimately climb out of `xl/`).
pub(super) fn normalize_part_path(joined: &str) -> String {
    let mut parts: Vec<&str> = Vec::new();
    for seg in joined.split('/') {
        match seg {
            "" | "." => {}
            ".." => {
                parts.pop();
            }
            _ => parts.push(seg),
        }
    }
    parts.join("/")
}

pub(super) fn build_xlsx_workbook_rels(
    worksheet_plans: &[WorksheetOutputPlan],
    has_vba: bool,
    carried_rels: &[(String, String)],
) -> String {
    let mut out = String::from(concat!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n",
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">\n",
    ));
    for plan in worksheet_plans {
        // Target is relative to xl/ (this rels file's own part is xl/_rels/workbook.xml.rels),
        // matching how every other target below is already written relative to xl/.
        let target = plan
            .output_part_name
            .strip_prefix("xl/")
            .unwrap_or(&plan.output_part_name);
        out.push_str(&format!(
            "<Relationship Id=\"{}\" \
             Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" \
             Target=\"{}\"/>\n",
            plan.workbook_rel_id, target
        ));
    }
    let ss_id = worksheet_plans.len() + 1;
    let styles_id = worksheet_plans.len() + 2;
    out.push_str(&format!(
        "<Relationship Id=\"rId{}\" \
         Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings\" \
         Target=\"sharedStrings.xml\"/>\n",
        ss_id
    ));
    out.push_str(&format!(
        "<Relationship Id=\"rId{}\" \
         Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" \
         Target=\"styles.xml\"/>\n",
        styles_id
    ));
    let mut next_id = worksheet_plans.len() + 3;
    if has_vba {
        out.push_str(&format!(
            "<Relationship Id=\"rId{}\" \
             Type=\"http://schemas.microsoft.com/office/2006/relationships/vbaProject\" \
             Target=\"vbaProject.bin\"/>\n",
            next_id
        ));
        next_id += 1;
    }
    for (ty, target) in carried_rels {
        out.push_str(&format!(
            "<Relationship Id=\"rId{}\" Type=\"{}\" Target=\"{}\"/>\n",
            next_id,
            xml_escape(ty),
            xml_escape(target)
        ));
        next_id += 1;
    }
    out.push_str("</Relationships>\n");
    out
}

/// 0.10.0-B's opaque-fragment passthrough bundle for one worksheet: raw text captured
/// from the SOURCE worksheet XML (see `save_xlsx_impl`'s `sheet_source_xml`), re-emitted
/// verbatim at the correct `CT_Worksheet` schema position (§8) rather than reconstructed.
/// Every field is `None` for a sheet with no known `WorksheetOrigin` (new sheet, or an
/// `.ods` source), in which case `write_xlsx_sheet`'s behavior is unchanged from before
/// 0.10.0-B.
#[derive(Default)]
pub(super) struct OpaqueWorksheetFragments<'a> {
    /// Source's root `<worksheet ...>` tag's raw attribute string (namespace
    /// declarations, `mc:Ignorable`, `xr:uid`, ...) — replaces the hardcoded minimal
    /// `xmlns=".."` root tag when available. See
    /// docs/xlsx-worksheet-preservation-0.10.0-design.md §8.
    pub(super) root_attrs: Option<&'a str>,
    pub(super) sheet_pr: Option<&'a str>,
    /// `<sheetViews>` (freeze panes via `<pane>`, active-cell `<selection>`).
    pub(super) sheet_views: Option<&'a str>,
    pub(super) sheet_format_pr: Option<&'a str>,
    /// Row/column outline levels to write on `<row>` / `<col>`.
    pub(super) outline: Option<&'a vm::outline::SheetOutline>,
    /// `<sheetProtection>`: the source's own, or the one set through the API.
    pub(super) sheet_protection: Option<&'a str>,
    /// `<autoFilter ref="..."><filterColumn .../>...</autoFilter>` -- unlike
    /// `table_parts`/`drawing`/`legacy_drawing` below, `CT_AutoFilter` has no `r:id` at
    /// all (confirmed against openpyxl's own writer, `worksheet/_writer.py`'s
    /// `write_tail` schema-order docstring and `write_filter`), so it needs no
    /// `rels_survived` gate -- same unconditional-passthrough treatment as
    /// `data_validations` below. Byte-preservation only: no structured `Vm` state, no
    /// create/remove/filter-type API (that's `0.16.0`, see ROADMAP.md's known gap 28).
    pub(super) auto_filter: Option<&'a str>,
    pub(super) phonetic_pr: Option<&'a str>,
    /// Every top-level `<conditionalFormatting sqref="...">...</conditionalFormatting>`
    /// block, in document order (`CT_Worksheet` allows more than one — one per distinct
    /// range/rule-set is the common real shape, see `fixture3`/`fixture4`). Unconditional,
    /// non-relationship-backed passthrough, same treatment as `data_validations` below —
    /// a `dxfId` a rule references stays valid regardless of any style mutation, since
    /// nothing in this codebase's `<cellXfs>`/`<fonts>`/`<fills>`/`<borders>` resolve
    /// passes ever touches `xl/styles.xml`'s `<dxfs>` (verified: no `dxf` reference
    /// anywhere in `resolve_pending_*`). Byte-preservation only: no structured `Vm`
    /// state, no create/edit API (that's `0.16.0`, a separate, much larger effort).
    pub(super) conditional_formatting: &'a [String],
    pub(super) data_validations: Option<&'a str>,
    /// Raw `<hyperlink .../>` spans (see `reader::extract_hyperlinks`) — NOT the whole
    /// source `<hyperlinks>` container. Location-only children are always included;
    /// r:id-bearing ones only when the caller passed `rels_survived` to
    /// `extract_hyperlinks`. `write_xlsx_sheet` synthesizes the `<hyperlinks>`/
    /// `</hyperlinks>` wrapper itself, based on whether this list is empty:
    /// `CT_Hyperlinks`' `<hyperlink>` child is `minOccurs="1"` (confirmed against the real
    /// XSD), so an empty container is invalid XML and must be omitted entirely rather
    /// than emitted as `<hyperlinks/>`.
    pub(super) hyperlinks: &'a [String],
    pub(super) page_margins: Option<&'a str>,
    /// A `<pageSetup>` with an `r:id` (a printerSettings part) is only passed
    /// when the sheet's `.rels` survived, like the elements further down.
    pub(super) page_setup: Option<&'a str>,
    /// `<printOptions>`, `<headerFooter>`, `<rowBreaks>`, `<colBreaks>`: no
    /// relationship, restored verbatim (or as `PageSetup` edits rewrote them).
    pub(super) print_options: Option<&'a str>,
    pub(super) header_footer: Option<&'a str>,
    pub(super) row_breaks: Option<&'a str>,
    pub(super) col_breaks: Option<&'a str>,
    /// `<tableParts><tablePart r:id="..."/></tableParts>`, `<drawing r:id="..."/>`, and
    /// `<legacyDrawing r:id="..."/>` -- 0.10.0-D relationship-backed elements. Unlike every
    /// fragment above, the caller must only pass `Some` for these when the sheet's own
    /// `xl/worksheets/_rels/sheetN.xml.rels` genuinely survived into THIS save's output
    /// (see `save_xlsx_impl`'s `rels_survived` check) -- splicing one back over a `.rels`
    /// that didn't pass through would emit a dangling `r:id` reference, a real Excel
    /// repair warning and strictly worse than the prior silent inertness
    /// `check_source_references()`'s `SOURCE_REFERENCE_LOSS` was built to catch.
    pub(super) table_parts: Option<&'a str>,
    pub(super) drawing: Option<&'a str>,
    pub(super) legacy_drawing: Option<&'a str>,
    /// `<oleObjects>` and `<controls>` (form buttons, embedded files), kept
    /// on the same terms as `legacy_drawing`, whose shapes they use.
    pub(super) objects: Option<&'a str>,
    /// The worksheet's own `<extLst>`: x14 conditional formats and data
    /// validations, sparklines, slicer lists.
    pub(super) ext_lst: Option<&'a str>,
}
