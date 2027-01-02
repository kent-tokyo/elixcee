//! Workbook-level parts: relationships, sheet list, defined names, loading.

use super::*;

/// `xl/_rels/workbook.xml.rels`'s own `<Relationship Type=".." Target=".."/>` entries —
/// `(Type, Target)` pairs, `Target` exactly as written (relative to `xl/`, no leading `/`).
/// Ids are dropped: callers assign fresh ones when carrying a relationship into a
/// regenerated rels file (see `save_xlsx_impl`'s `carried_rels`), since the writer's own
/// sequential-id scheme for worksheets/sharedStrings/styles/vbaProject would otherwise
/// collide with whatever ids the source happened to use.
pub(crate) fn workbook_rels_decls(xml: &str) -> Vec<(String, String)> {
    let mut rels = vec![];
    let mut iter = XmlIter::new(xml);
    while let Some(ev) = iter.next_ev() {
        if let Ev::Open(tag, ref attrs) | Ev::SelfClose(tag, ref attrs) = ev {
            let local = tag.split(':').next_back().unwrap_or(tag);
            if local == "Relationship"
                && let (Some(ty), Some(target)) =
                    (attr_get(attrs, "Type"), attr_get(attrs, "Target"))
            {
                rels.push((ty.to_string(), target.to_string()));
            }
        }
    }
    rels
}

/// Same relationship declarations as workbook_rels_decls, retaining the source Id.
/// Writer-owned relationship files are regenerated with fresh ids, so owner XML that
/// carries an r:id needs this three-field view to be safely rewritten.
pub(crate) fn workbook_rels_decls_with_ids(xml: &str) -> Vec<(String, String, String)> {
    let mut rels = vec![];
    let mut iter = XmlIter::new(xml);
    while let Some(ev) = iter.next_ev() {
        if let Ev::Open(tag, ref attrs) | Ev::SelfClose(tag, ref attrs) = ev {
            let local = tag.split(':').next_back().unwrap_or(tag);
            if local == "Relationship"
                && let (Some(id), Some(ty), Some(target)) = (
                    attr_get(attrs, "Id"),
                    attr_get(attrs, "Type"),
                    attr_get(attrs, "Target"),
                )
            {
                rels.push((id.to_string(), ty.to_string(), target.to_string()));
            }
        }
    }
    rels
}

/// Ids of the relationships in `xml` that point outside the package.
pub(crate) fn external_relationship_ids(xml: &str) -> std::collections::HashSet<String> {
    let mut ids = std::collections::HashSet::new();
    let mut iter = XmlIter::new(xml);
    while let Some(ev) = iter.next_ev() {
        if let Ev::Open(_, ref attrs) | Ev::SelfClose(_, ref attrs) = ev
            && attr_get(attrs, "TargetMode") == Some("External")
            && let Some(id) = attr_get(attrs, "Id")
        {
            ids.insert(id.to_string());
        }
    }
    ids
}

// ── XLSX reader ───────────────────────────────────────────────────────────────

/// Resolves a worksheet relationship target relative to `xl/` and rejects targets that
/// escape the ZIP package root. Relationship targets are package paths, not filesystem
/// paths; keeping this validation here makes the normal and streaming readers share the
/// same boundary.
pub(crate) fn resolve_xlsx_target(target: &str) -> Result<String, String> {
    let base = if target.starts_with('/') {
        target.trim_start_matches('/').to_string()
    } else {
        format!("xl/{target}")
    };
    let mut parts = Vec::new();
    for part in base.split('/') {
        match part {
            "" | "." => {}
            ".." => {
                if parts.pop().is_none() {
                    return Err(format!("worksheet relationship escapes ZIP root: {target}"));
                }
            }
            part => parts.push(part),
        }
    }
    if parts.is_empty() {
        return Err(format!(
            "worksheet relationship has an empty target: {target}"
        ));
    }
    Ok(parts.join("/"))
}

/// Returns the sheets and whether the workbook uses the 1904 date system.
pub(super) fn read_xlsx(
    source: &Source<'_>,
    options: &ReadOptions,
) -> Result<(Vec<WorkbookSheet>, bool), String> {
    ReadBudget::new(options)?.check()?;
    let archive = ZipArchive::new(source.open()?).map_err(|e| e.to_string())?;
    // Path-based read_workbook doesn't expose formulas/!ref/style ids (see BufferSheet's
    // doc comment) — discard that half here rather than changing WorkbookSheet itself.
    let workbook = read_workbook_from_archive(archive, options)?;
    let sheets = workbook.sheets.into_iter().map(|bs| bs.sheet).collect();
    Ok((sheets, workbook.date1904))
}

/// The body of the XLSX reader, generalized over any `R: Read + Seek` archive source
/// (a `std::fs::File` for path-based reads, a `Cursor<&[u8]>` for `read_workbook_from_bytes`)
/// — see `docs/xlsx-architecture.md`'s "reader.rs buffer-API resolution". Shared extraction
/// from the former `read_xlsx`, preserving errors from malformed present parts.
pub(super) fn read_workbook_from_archive<R: Read + Seek>(
    archive: ZipArchive<R>,
    options: &ReadOptions,
) -> Result<BufferWorkbook, String> {
    Ok(read_workbook_from_archive_impl(archive, options, false)?.0)
}

pub(crate) use fast_values::CellList;

/// What the VM load path needs from a workbook file in one pass.
pub(crate) struct VmWorkbook {
    /// Each sheet, with its cells either in `WorkbookSheet::cells` (`None`)
    /// or in the list (then `cells` is empty).
    pub(crate) sheets: Vec<(WorkbookSheet, Option<CellList>)>,
    pub(crate) date1904: bool,
    pub(crate) defined_names: Vec<XlsxDefinedName>,
    /// Large worksheets' XML without their cells, for a later save.
    pub(crate) sheet_shells: SheetShells,
    /// Row/column outline levels by sheet name, for every `.xlsx`/`.xlsm`
    /// sheet (empty when it has none). The save path reads worksheets
    /// without their `<sheetData>`, where row levels live.
    pub(crate) sheet_outlines: Vec<(String, crate::vm::outline::SheetOutline)>,
    /// Rich or phonetic strings by sheet and 1-based `(row, col)`, both
    /// inline strings and exact entries from the shared string table.
    pub(crate) sheet_rich_strings: Vec<(String, CellRichStrings)>,
    pub(crate) opaque_errors: SheetErrorCells,
    /// The array formula cells of every `.xlsx`/`.xlsm` sheet (an entry even
    /// when it has none): its other formulas intersect implicitly.
    pub(crate) array_formulas: SheetErrorCells,
}

/// Cells explicitly marked as errors whose codes are opaque to the VM.
pub(crate) type SheetErrorCells = Vec<(String, HashSet<(u32, u32)>)>;

/// Rich strings by cell, each keyed by a NUL followed by its source `<si>`.
/// Cells referring to the same shared-string entry reuse the same allocation.
pub(crate) type CellRichStrings = HashMap<(u32, u32), std::sync::Arc<str>>;
type RichSharedStrings = HashMap<usize, std::sync::Arc<str>>;

/// The rich inline strings of worksheet `xml`, as `<si>` elements.
pub(crate) fn inline_rich_strings(xml: &str) -> CellRichStrings {
    let mut out = HashMap::new();
    if !xml.contains("inlineStr") || !xml.contains("<rPr") {
        return out;
    }
    let mut rest = xml;
    while let Some(i) = rest.find("<c ") {
        let tail = &rest[i..];
        let Some(open_end) = tail.find('>') else {
            break;
        };
        let attrs = &tail[3..open_end];
        if tail.as_bytes()[open_end - 1] == b'/' || !attrs.contains("inlineStr") {
            rest = &tail[open_end + 1..];
            continue;
        }
        let Some(close) = tail.find("</c>") else {
            break;
        };
        let body = &tail[open_end + 1..close];
        rest = &tail[close + "</c>".len()..];
        let is_inline = attrs
            .split_whitespace()
            .any(|a| a == "t=\"inlineStr\"" || a == "t='inlineStr'");
        if !is_inline || !body.contains("<rPr") {
            continue;
        }
        let (Some(start), Some(end)) = (body.find("<is>"), body.rfind("</is>")) else {
            continue;
        };
        let reference = attrs.split_whitespace().find_map(|a| {
            a.strip_prefix("r=")
                .map(|v| v.trim_matches(|c| c == '"' || c == '\''))
        });
        if let Some(cell) = reference.and_then(parse_cell_ref) {
            out.insert(cell, format!("\0<si>{}</si>", &body[start + 4..end]).into());
        }
    }
    out
}

/// Rich and phonetic entries by their original index, including empty
/// entries in the count. Indexing by visible text would collapse different
/// run boundaries, fonts or readings.
pub(super) fn rich_shared_strings(xml: &str) -> RichSharedStrings {
    let mut strings = HashMap::new();
    if !xml.contains("<r") {
        return strings;
    }
    let mut input = XmlIter::new(xml);
    let mut index = 0;
    let mut start = None;
    let mut rich = false;
    while let Some(event) = input.next_ev() {
        match &event {
            Ev::Open("si", _) => {
                let consumed = xml.len() - input.s.len();
                start = xml[..consumed].rfind('<');
                rich = false;
            }
            Ev::Open("r" | "rPh", _) if start.is_some() => rich = true,
            Ev::Close(tag) if tag.rsplit(':').next() == Some("si") => {
                if let Some(start) = start.take().filter(|_| rich) {
                    let end = xml.len() - input.s.len();
                    strings.insert(index, format!("\0{}", &xml[start..end]).into());
                }
                index += 1;
            }
            Ev::SelfClose(tag, _) if tag.rsplit(':').next() == Some("si") => index += 1,
            _ => {}
        }
        input.recycle_attributes(event);
    }
    strings
}

/// Keeps the rich entry selected by each shared-string cell. The worksheet
/// has already passed the normal reader's worksheet and text limits.
fn attach_shared_rich_strings(
    xml: &str,
    shared: &RichSharedStrings,
    cells: &mut CellRichStrings,
    budget: &ReadBudget,
) -> Result<(), String> {
    if shared.is_empty() {
        return Ok(());
    }
    let mut input = XmlIter::new(xml);
    let mut in_data = false;
    let mut cell = None;
    let mut in_value = false;
    let mut value = String::new();
    let mut events = 0usize;
    while let Some(event) = input.next_ev() {
        events += 1;
        if events.is_multiple_of(4096) {
            budget.check()?;
        }
        match &event {
            Ev::Open(tag, attrs) => match tag.rsplit(':').next() {
                Some("sheetData") => in_data = true,
                Some("c") if in_data => {
                    cell = (attr_get(attrs, "t") == Some("s"))
                        .then(|| attr_get(attrs, "r").and_then(parse_cell_ref))
                        .flatten();
                    value.clear();
                }
                Some("f") => cell = None,
                Some("v") if cell.is_some() => in_value = true,
                _ => {}
            },
            Ev::SelfClose(tag, _) if tag.rsplit(':').next() == Some("f") => cell = None,
            Ev::Text(text) if in_value => value.push_str(text),
            Ev::Close(tag) => match tag.rsplit(':').next() {
                Some("v") => in_value = false,
                Some("c") => {
                    if let Some(cell) = cell.take()
                        && let Ok(index) = value.trim().parse::<usize>()
                        && let Some(si) = shared.get(&index)
                    {
                        cells.insert(cell, std::sync::Arc::clone(si));
                    }
                }
                Some("sheetData") => break,
                _ => {}
            },
            _ => {}
        }
        input.recycle_attributes(event);
    }
    Ok(())
}

/// A large worksheet's XML with its `<sheetData>` body dropped, exactly as
/// [`read_xml_without_sheet_data`] returns it, kept from loading so that a
/// save from the same, unchanged part need not decompress every cell again.
/// The entry's CRC-32 and sizes identify the part it was taken from.
#[derive(Clone, Debug)]
pub(crate) struct SheetShell {
    pub(super) crc32: u32,
    pub(super) size: u64,
    pub(super) compressed_size: u64,
    pub(super) xml: Vec<u8>,
}

/// Sheet shells by ZIP part name.
pub(crate) type SheetShells = HashMap<String, SheetShell>;

/// Worksheets smaller than this are cheap to decompress again at save.
pub(super) const SHEET_SHELL_MIN_BYTES: u64 = 1 << 20;

/// Whether the first `<sheetData` tag of `xml` closes itself (or is cut
/// off). [`read_xml_without_sheet_data`] returns such a worksheet whole.
pub(super) fn sheet_data_tag_self_closes(xml: &str) -> bool {
    let Some(open) = xml.find("<sheetData") else {
        return true;
    };
    xml[open..]
        .find('>')
        .is_none_or(|gt| xml.as_bytes()[open + gt - 1] == b'/')
}

/// Read a workbook for `Vm` loading. The VM copies every cell into its own
/// map, so plain worksheets hand their cells over as a list instead of
/// filling an intermediate `HashMap` that would be dropped right after.
/// Same values, metadata and errors as `read_workbook_with_options` (and,
/// for `.xlsx`/`.xlsm`, the workbook's date1904 flag and defined names).
pub(crate) fn read_workbook_for_vm(
    path: &str,
    options: &ReadOptions,
) -> Result<VmWorkbook, String> {
    ReadBudget::new(options)?.check()?;
    if !has_ooxml_extension(path) || !foreign::starts_like_zip(&Source::path(path))? {
        // Any other format, an unsupported extension (same error), or an
        // .xlsx that is not a ZIP package (judged by its content).
        let (sheets, date1904) = read_named_path(path, options)?;
        let binary = is_binary_path(path);
        let defined_names = if binary {
            binary_defined_names(path)?
        } else {
            Vec::new()
        };
        return Ok(VmWorkbook {
            sheets: sheets.into_iter().map(|sheet| (sheet, None)).collect(),
            date1904,
            defined_names,
            sheet_shells: SheetShells::new(),
            sheet_outlines: Vec::new(),
            sheet_rich_strings: Vec::new(),
            opaque_errors: Vec::new(),
            array_formulas: Vec::new(),
        });
    }
    let file = std::fs::File::open(path).map_err(|e| e.to_string())?;
    let archive = ZipArchive::new(file).map_err(|e| e.to_string())?;
    let (workbook, lists, sheet_shells, sheet_outlines, sheet_rich_strings, cell_marks) =
        read_workbook_from_archive_impl(archive, options, true)?;
    Ok(VmWorkbook {
        sheets: workbook
            .sheets
            .into_iter()
            .map(|sheet| sheet.sheet)
            .zip(lists)
            .collect(),
        date1904: workbook.date1904,
        defined_names: workbook.defined_names,
        sheet_shells,
        sheet_outlines,
        sheet_rich_strings,
        opaque_errors: cell_marks.0,
        array_formulas: cell_marks.1,
    })
}

/// What `read_workbook_from_archive_impl` returns: the workbook, fast-path
/// cell lists, sheet shells and outline levels.
pub(super) type ArchiveRead = (
    BufferWorkbook,
    Vec<Option<CellList>>,
    SheetShells,
    Vec<(String, crate::vm::outline::SheetOutline)>,
    Vec<(String, CellRichStrings)>,
    (SheetErrorCells, SheetErrorCells),
);

/// `read_workbook_from_archive`, optionally returning fast-path cells as
/// lists (`list_cells`), one entry per sheet.
pub(super) fn read_workbook_from_archive_impl<R: Read + Seek>(
    mut archive: ZipArchive<R>,
    options: &ReadOptions,
    list_cells: bool,
) -> Result<ArchiveRead, String> {
    let mut lists = Vec::new();
    let mut sheet_shells = SheetShells::new();
    let mut sheet_outlines = Vec::new();
    let mut sheet_rich_strings = Vec::new();
    let mut opaque_errors = Vec::new();
    let mut array_formulas = Vec::new();
    let mut budget = ReadBudget::new(options)?;
    validate_zip_archive_with_budget(&mut archive, &mut budget)?;
    budget.check()?;
    let wb_xml = zip_read_text_with_budget(&mut archive, "xl/workbook.xml", &budget)?;
    budget.check()?;
    validate_workbook_sheet_elements(&wb_xml)?;
    let sheet_refs = xlsx_workbook_sheets(&wb_xml);
    validate_workbook_sheets(&sheet_refs)?;
    validate_workbook_model_count(sheet_refs.len())?;
    let date1904 = xlsx_workbook_date1904(&wb_xml);

    let rels_xml = zip_read_text_with_budget(&mut archive, "xl/_rels/workbook.xml.rels", &budget)?;
    budget.check()?;
    if options.external_links == ExternalLinksPolicy::Reject
        && workbook_has_external_link_relationship(&rels_xml)
    {
        return Err(
            "external workbook links are present and external_links policy is reject".to_string(),
        );
    }
    let rels = xlsx_worksheet_rels(&rels_xml)?;
    let other_sheets = xlsx_non_worksheet_sheet_rels(&rels_xml);
    let sheet_refs: Vec<_> = sheet_refs
        .into_iter()
        .filter(|(_, rid, ..)| rels.contains_key(rid) || !other_sheets.contains(rid))
        .collect();

    let (shared, rich_shared) = if zip_part_name(&archive, "xl/sharedStrings.xml").is_some() {
        let xml = zip_read_text_with_budget(&mut archive, "xl/sharedStrings.xml", &budget)?;
        budget.check()?;
        let strings = xlsx_shared_strings(&xml);
        validate_shared_strings_within(&strings, &budget.limits)?;
        let rich = if list_cells {
            rich_shared_strings(&xml)
        } else {
            RichSharedStrings::new()
        };
        (strings, rich)
    } else {
        (Vec::new(), RichSharedStrings::new())
    };

    let styles = if zip_part_name(&archive, "xl/styles.xml").is_some() {
        let xml = zip_read_text_with_budget(&mut archive, "xl/styles.xml", &budget)?;
        budget.check()?;
        xlsx_styles(&xml)
    } else {
        XlsxStyles::default()
    };

    let mut sheets = vec![];
    for (name, rid, sheet_id, sheet_state) in sheet_refs {
        let target = rels
            .get(&rid)
            .ok_or_else(|| format!("worksheet relationship is missing for {name} ({rid})"))?;
        let zip_path = resolve_xlsx_target(target)?;
        let Some(zip_path) = zip_part_name(&archive, &zip_path) else {
            return Err(format!("worksheet part is missing: {zip_path}"));
        };
        // Large worksheets are scanned in chunks while they decompress.
        let (sheet_xml, prescan, entry_id) = {
            let entry = zip_entry_by_part_name(&mut archive, &zip_path)?;
            let size = entry.size();
            let entry_id = (entry.crc32(), size, entry.compressed_size());
            let setup = fast_values::ScanSetup {
                shared_len: shared.len(),
                date_xfs: &[],
                cell_xfs: Some(&styles.cell_xfs),
            };
            let (xml, prescan) = fast_values::read_worksheet_scanning(entry, size, &budget, setup)?;
            (xml, prescan, entry_id)
        };
        let keep_shell = list_cells
            && entry_id.1 >= SHEET_SHELL_MIN_BYTES
            && !sheet_data_tag_self_closes(&sheet_xml);
        budget.check()?;
        // Plain worksheets go through the byte scanner; anything it does not
        // handle is parsed by the full event reader with the same result.
        // The scanner also hands back the worksheet without its
        // <sheetData> body: every optional-feature parser below reads
        // elements outside <sheetData>, so they scan that instead of
        // rescanning a large data body several times.
        // Outline levels and rich inline strings are read from the whole
        // worksheet, which the scanner lets us skip for plain sheets.
        let mut fast_outline = None;
        let mut rich = CellRichStrings::new();
        if list_cells {
            attach_shared_rich_strings(&sheet_xml, &rich_shared, &mut rich, &budget)?;
        }
        let (sheet_data, sheet_xml, list) = match fast_values::sheet_cells_fast(
            &zip_path,
            &sheet_xml,
            prescan,
            &shared,
            &styles.cell_xfs,
            &budget,
            list_cells,
        )? {
            Some(fast_values::FastSheet {
                data,
                outer,
                list,
                row_outline,
            }) => {
                if list_cells {
                    let source = if row_outline { &sheet_xml } else { &outer };
                    fast_outline = Some(
                        crate::vm::outline::SheetOutline::from_sheet_xml(source)
                            .unwrap_or_default(),
                    );
                }
                // The scanner's outer XML is the same bytes the save path
                // reads back (one `<sheetData>`, its body and attributes
                // dropped); a self-closing tag is the one difference.
                if keep_shell {
                    let (crc32, size, compressed_size) = entry_id;
                    sheet_shells.insert(
                        zip_path.clone(),
                        SheetShell {
                            crc32,
                            size,
                            compressed_size,
                            xml: outer.as_bytes().to_vec(),
                        },
                    );
                }
                (data, outer, list)
            }
            None => {
                let data = xlsx_sheet_cells_validated(
                    &zip_path,
                    &sheet_xml,
                    &shared,
                    &styles.cell_xfs,
                    &budget,
                )?;
                if list_cells {
                    fast_outline = Some(
                        crate::vm::outline::SheetOutline::from_sheet_xml(&sheet_xml)
                            .unwrap_or_default(),
                    );
                    rich.extend(inline_rich_strings(&sheet_xml));
                }
                (data, sheet_xml, None)
            }
        };
        if !rich.is_empty() {
            sheet_rich_strings.push((name.clone(), rich));
        }
        if let Some(outline) = fast_outline {
            sheet_outlines.push((name.clone(), outline));
        }
        validate_sheet_model_within(
            &name,
            list.as_ref().map_or(sheet_data.cells.len(), CellList::len),
            sheet_data.merged_ranges.len(),
            &budget.limits,
        )?;
        // GitHub #4: resolved from the same style_ids BufferSheet::style_ids already
        // carries -- see WorkbookSheet::cell_number_formats' doc comment.
        let cell_number_formats: HashMap<(u32, u32), String> = sheet_data
            .style_ids
            .iter()
            .filter_map(|(&pos, &fmt_id)| {
                resolve_number_format(fmt_id, &styles.number_formats).map(|code| (pos, code))
            })
            .collect();
        // Tables (0.16.0-A1): resolved via the sheet's OWN `.rels` file, not the
        // workbook-level `rels` map above -- a `<tablePart r:id="...">` is scoped to
        // this one sheet, same OPC convention as hyperlinks/drawings. Tolerant of a
        // missing `.rels`/unresolvable target/unparseable table part -- each just
        // contributes nothing, matching this reader's convention elsewhere.
        let sheet_rels_name = crate::part_rels_name(&zip_path);
        let has_sheet_rels = zip_part_name(&archive, &sheet_rels_name).is_some();
        let sheet_rels_xml = if has_sheet_rels {
            Some(zip_read_text_with_budget(
                &mut archive,
                &sheet_rels_name,
                &budget,
            )?)
        } else {
            None
        };
        let sheet_rels_base = crate::rels_target_dir(&sheet_rels_name).to_string();
        let mut tables = Vec::new();
        let table_rids = if sheet_xml.contains("tableParts") {
            xlsx_table_part_rids(&sheet_xml)
        } else {
            Vec::new()
        };
        if !table_rids.is_empty()
            && let Some(sheet_rels_xml) = &sheet_rels_xml
        {
            budget.check()?;
            let table_rels = xlsx_rels(sheet_rels_xml, "/table");
            for rid in &table_rids {
                let Some(target) = table_rels.get(rid) else {
                    continue;
                };
                let resolved = resolve_part_target(&sheet_rels_base, target);
                if let Ok(table_xml) = zip_read_text_with_budget(&mut archive, &resolved, &budget)
                    && let Some(mut t) = parse_table_xml(&table_xml)
                {
                    t.source_part = resolved;
                    tables.push(t);
                }
            }
        }
        // Optional-feature parsers each walk the worksheet XML independently.
        // Skip those full rescans when a bulk-data sheet has no matching
        // container; the substring checks also accept namespace-prefixed tags.
        let data_validations = if sheet_xml.contains("dataValidations") {
            xlsx_data_validations(&sheet_xml)
        } else {
            Vec::new()
        };
        let conditional_format_ranges = if sheet_xml.contains("conditionalFormatting") {
            xlsx_conditional_format_ranges(&sheet_xml)
        } else {
            Vec::new()
        };
        let mut conditional_formats = if sheet_xml.contains("conditionalFormatting") {
            xlsx_conditional_formats(&sheet_xml)
        } else {
            Vec::new()
        };
        for rule in &mut conditional_formats {
            rule.dxf = rule
                .dxf_id
                .and_then(|id| styles.dxf_styles.get(id as usize).cloned());
        }
        let cell_styles = sheet_data
            .raw_style_indices
            .iter()
            .filter_map(|(position, index)| {
                styles
                    .cell_styles
                    .get(*index as usize)
                    .cloned()
                    .map(|style| (*position, style))
            })
            .collect();
        let mut comment_cells = HashSet::new();
        let mut comment_notes = Vec::new();
        if let Some(sheet_rels_xml) = &sheet_rels_xml {
            for target in xlsx_rels(sheet_rels_xml, "/comments").into_values() {
                let resolved = resolve_part_target(&sheet_rels_base, &target);
                let exists = zip_part_name(&archive, &resolved).is_some();
                if exists {
                    let comments_xml = zip_read_text_with_budget(&mut archive, &resolved, &budget)?;
                    comment_cells.extend(xlsx_comment_cells(&comments_xml));
                    comment_notes.extend(xlsx_comment_notes(&comments_xml));
                }
            }
        }
        let mut comment_cells: Vec<_> = comment_cells.into_iter().collect();
        comment_cells.sort_unstable();
        let mut charts = Vec::new();
        if let Some(sheet_rels_xml) = &sheet_rels_xml {
            let drawing_rels = xlsx_rels(sheet_rels_xml, "/drawing");
            for drawing_target in drawing_rels.into_values() {
                let drawing_path = resolve_part_target(&sheet_rels_base, &drawing_target);
                let drawing_xml =
                    match zip_read_text_with_budget(&mut archive, &drawing_path, &budget) {
                        Ok(xml) => xml,
                        Err(_) => continue,
                    };
                let drawing_rels_path = crate::part_rels_name(&drawing_path);
                let drawing_rels_xml =
                    match zip_read_text_with_budget(&mut archive, &drawing_rels_path, &budget) {
                        Ok(xml) => xml,
                        Err(_) => continue,
                    };
                let chart_targets = xlsx_rels(&drawing_rels_xml, "/chart");
                let chart_base = crate::rels_target_dir(&drawing_rels_path).to_string();
                for (rid, width_cols, height_rows) in drawing_chart_anchors(&drawing_xml) {
                    let Some(target) = chart_targets.get(&rid) else {
                        continue;
                    };
                    let chart_path = resolve_part_target(&chart_base, target);
                    let Ok(chart_xml) =
                        zip_read_text_with_budget(&mut archive, &chart_path, &budget)
                    else {
                        continue;
                    };
                    let Some(mut chart) = parse_chart_xml(&chart_xml) else {
                        continue;
                    };
                    chart.width_cols = width_cols;
                    chart.height_rows = height_rows;
                    charts.push(chart);
                }
            }
        }
        let autofilter = if sheet_xml.contains("autoFilter") {
            xlsx_autofilter(&sheet_xml)
        } else {
            None
        };
        let freeze_pane = xlsx_freeze_pane(&sheet_xml);
        if list_cells && !sheet_data.opaque_errors.is_empty() {
            opaque_errors.push((name.to_lowercase(), sheet_data.opaque_errors));
        }
        if list_cells {
            array_formulas.push((name.to_lowercase(), sheet_data.array_formulas));
        }
        sheets.push(BufferSheet {
            sheet: WorkbookSheet {
                name,
                cells: sheet_data.cells,
                sheet_id,
                workbook_rel_id: Some(rid),
                source_part_name: Some(zip_path.clone()),
                merged_ranges: sheet_data.merged_ranges,
                hidden_rows: sheet_data.hidden_rows,
                hidden_columns: sheet_data.hidden_columns,
                raw_style_indices: sheet_data.raw_style_indices,
                formulas: sheet_data.formulas.clone(),
                cell_number_formats,
                sheet_state,
                row_heights: sheet_data.row_heights,
                column_widths: sheet_data.column_widths,
                row_styles: sheet_data.row_styles,
                column_styles: sheet_data.column_styles,
                tables,
                data_validations,
                conditional_format_ranges,
                comment_cells,
                comment_notes: comment_notes.clone(),
                autofilter,
            },
            formulas: sheet_data.formulas,
            dimension: sheet_data.dimension,
            style_ids: sheet_data.style_ids,
            charts,
            comment_notes,
            conditional_formats,
            cell_styles,
            freeze_pane,
        });
        lists.push(list);
    }
    let workbook = BufferWorkbook {
        sheets,
        number_formats: styles.number_formats,
        date1904,
        // Most workbooks do not declare names. Avoid a second XML event walk in
        // that common case; named workbooks retain the exact existing parser and
        // validation path.
        defined_names: if wb_xml.contains("definedName") {
            remap_local_sheet_ids(xlsx_defined_name_decls(&wb_xml)?, &wb_xml, &rels_xml)
        } else {
            Vec::new()
        },
    };
    Ok((
        workbook,
        lists,
        sheet_shells,
        sheet_outlines,
        sheet_rich_strings,
        (opaque_errors, array_formulas),
    ))
}

/// Whether `xl/workbook.xml` declares `<workbookPr date1904="1"/>` (the 1904 date
/// system) — mirrors the oracle's own `parsexmlbool`-based check on this exact attribute
/// (confirmed by reading xlsx.js's WBPropsDef/date1904 handling directly), via
/// `attr_is_true`'s same xsd:boolean lexical space.
pub(super) fn xlsx_workbook_date1904(xml: &str) -> bool {
    let mut iter = XmlIter::new(xml);
    while let Some(ev) = iter.next_ev() {
        if let Ev::Open(tag, ref attrs) | Ev::SelfClose(tag, ref attrs) = ev
            && tag.split(':').next_back() == Some("workbookPr")
        {
            return attr_is_true(attrs, "date1904");
        }
    }
    false
}

/// Whether the source keeps formulas without their results (Gnumeric), so a
/// loaded workbook has to be recalculated to have any.
#[doc(hidden)]
pub fn lacks_cached_values(path: &str) -> bool {
    lacks_ooxml_parts(path)
        && matches!(
            foreign::detect(&Source::path(path)),
            Ok(foreign::SourceFormat::Gnumeric)
        )
}

/// Read the workbook-level date system without exposing the internal XML
/// parser to the VM. ODS and missing workbook parts use the 1900 default.
#[allow(dead_code)]
pub(crate) fn xlsx_date1904_for_path(path: &str) -> Result<bool, String> {
    if super::has_table_extension(path) {
        return Ok(false);
    }
    if lacks_ooxml_parts(path) {
        return match foreign::detect(&Source::path(path))? {
            foreign::SourceFormat::Xlsb => xlsb::date1904_for_path(path),
            foreign::SourceFormat::Xls => xls::date1904_for_path(path),
            _ => Ok(false),
        };
    }
    let Some(bytes) = read_raw_zip_entry_if_present(path, "xl/workbook.xml")? else {
        return Ok(false);
    };
    let Ok(xml) = decode_xml_part(bytes) else {
        return Ok(false);
    };
    Ok(xlsx_workbook_date1904(&xml))
}

/// Returns `[(sheet_name, rId, sheetId, state)]` in document order. `state` is the
/// `<sheet state="...">` attribute's raw value (`None` when absent, the default
/// meaning visible) -- see `WorkbookSheet::sheet_state`'s doc comment for why this
/// stays a raw string here rather than a resolved type.
/// The `name` of every `<sheet>` in `workbook.xml`, in tab order -- the
/// positions a `<definedName localSheetId>` counts.
pub(crate) fn xlsx_workbook_sheet_names(xml: &str) -> Vec<String> {
    xlsx_workbook_sheets(xml)
        .into_iter()
        .map(|(name, ..)| name)
        .collect()
}

pub(crate) fn xlsx_workbook_sheets(
    xml: &str,
) -> Vec<(String, String, Option<String>, Option<String>)> {
    let mut iter = XmlIter::new(xml);
    let mut result = vec![];
    while let Some(ev) = iter.next_ev() {
        if let Ev::SelfClose(tag, ref attrs) = ev {
            let local = tag.split(':').next_back().unwrap_or(tag);
            if local == "sheet"
                && let (Some(name), Some(rid)) = (attr_get(attrs, "name"), attr_get(attrs, "id"))
            {
                let sheet_id = attr_get(attrs, "sheetId").map(|s| s.to_string());
                let state = attr_get(attrs, "state").map(|s| s.to_string());
                result.push((name.to_string(), rid.to_string(), sheet_id, state));
            }
        }
    }
    result
}

pub(super) fn validate_workbook_sheet_elements(xml: &str) -> Result<(), String> {
    let mut iter = XmlIter::new(xml);
    while let Some(ev) = iter.next_ev() {
        match ev {
            Ev::SelfClose(tag, attrs) if tag.split(':').next_back() == Some("sheet") => {
                if attr_get(&attrs, "name").is_none() {
                    return Err("worksheet is missing its name attribute".to_string());
                }
                if attr_get(&attrs, "id").is_none() {
                    return Err("worksheet is missing its relationship id".to_string());
                }
            }
            Ev::Open(tag, _) if tag.split(':').next_back() == Some("sheet") => {
                return Err("worksheet element must be self-closing".to_string());
            }
            _ => {}
        }
    }
    Ok(())
}

pub(super) fn validate_workbook_sheets(
    sheets: &[(String, String, Option<String>, Option<String>)],
) -> Result<(), String> {
    validate_workbook_sheets_with(sheets, true)
}

/// [`validate_workbook_sheets`]; with `fold_case` false, names that differ
/// only in case (`Data` and `data`, which Excel never writes) are allowed
/// and only exact duplicates are rejected. The streaming row reader reads
/// such workbooks; the editable workbook keys sheets by folded name, so the
/// other readers keep rejecting them.
pub(super) fn validate_workbook_sheets_with(
    sheets: &[(String, String, Option<String>, Option<String>)],
    fold_case: bool,
) -> Result<(), String> {
    let mut names = HashSet::new();
    let mut relationship_ids = HashSet::new();
    let mut sheet_ids = HashSet::new();
    for (name, relationship_id, sheet_id, state) in sheets {
        if name.trim().is_empty() {
            return Err("worksheet name must not be empty".to_string());
        }
        if name.chars().count() > 31 {
            return Err(format!(
                "worksheet name exceeds the 31-character limit: {name}"
            ));
        }
        if name
            .chars()
            .any(|ch| matches!(ch, ':' | '\\' | '/' | '?' | '*' | '[' | ']'))
        {
            return Err(format!(
                "worksheet name contains a forbidden character: {name}"
            ));
        }
        if relationship_id.trim().is_empty() {
            return Err("worksheet relationship id must not be empty".to_string());
        }
        let folded_name = if fold_case {
            name.to_lowercase()
        } else {
            name.clone()
        };
        if !names.insert(folded_name) {
            return Err(format!("duplicate worksheet name is not allowed: {name}"));
        }
        if !relationship_ids.insert(relationship_id) {
            return Err(format!(
                "duplicate worksheet relationship reference is not allowed: {relationship_id}"
            ));
        }
        if let Some(sheet_id) = sheet_id
            && (sheet_id.parse::<u32>().ok().filter(|id| *id > 0).is_none())
        {
            return Err(format!(
                "invalid worksheet sheetId is not allowed: {sheet_id}"
            ));
        }
        if let Some(sheet_id) = sheet_id
            && !sheet_ids.insert(sheet_id)
        {
            return Err(format!(
                "duplicate worksheet sheetId is not allowed: {sheet_id}"
            ));
        }
        if let Some(state) = state
            && !matches!(state.as_str(), "visible" | "hidden" | "veryHidden")
        {
            return Err(format!("invalid worksheet state is not allowed: {state}"));
        }
    }
    Ok(())
}

/// A workbook defined-name declaration. `local_sheet_id` is the zero-based
/// worksheet position from OOXML's `localSheetId` attribute.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct XlsxDefinedName {
    pub name: String,
    pub local_sheet_id: Option<usize>,
    pub raw_text: String,
}

/// Defined names of an `.xls` workbook (with formula text); empty for `.xlsb`
/// and other sources with no names this reader decodes.
pub(crate) fn binary_defined_names(path: &str) -> Result<Vec<XlsxDefinedName>, String> {
    if super::has_table_extension(path) {
        return Ok(Vec::new());
    }
    match foreign::detect(&Source::path(path))? {
        foreign::SourceFormat::Xls => xls::defined_names_for_path(path),
        _ => Ok(Vec::new()),
    }
}

/// `decls` with each `localSheetId` (a position in `<sheets>`, which counts
/// chart, dialog and macro sheets) turned into the position among the
/// worksheets the readers load. A name scoped to a sheet that is not loaded
/// is dropped.
pub(crate) fn remap_local_sheet_ids(
    decls: Vec<XlsxDefinedName>,
    workbook_xml: &str,
    rels_xml: &str,
) -> Vec<XlsxDefinedName> {
    let others = xlsx_non_worksheet_sheet_rels(rels_xml);
    if others.is_empty() || !decls.iter().any(|d| d.local_sheet_id.is_some()) {
        return decls;
    }
    let worksheets = xlsx_worksheet_rels(rels_xml).unwrap_or_default();
    let mut next = 0;
    let positions: Vec<Option<usize>> = xlsx_workbook_sheets(workbook_xml)
        .into_iter()
        .map(|(_, rid, ..)| {
            if !worksheets.contains_key(&rid) && others.contains(&rid) {
                None
            } else {
                next += 1;
                Some(next - 1)
            }
        })
        .collect();
    decls
        .into_iter()
        .filter_map(|mut decl| {
            if let Some(local) = decl.local_sheet_id {
                decl.local_sheet_id = Some((*positions.get(local)?)?);
            }
            Some(decl)
        })
        .collect()
}

/// Returns defined-name declarations in document order, preserving scope.
pub(crate) fn xlsx_defined_name_decls(xml: &str) -> Result<Vec<XlsxDefinedName>, String> {
    let mut iter = XmlIter::new(xml);
    let mut result = vec![];
    let mut current_name: Option<String> = None;
    let mut current_local_sheet_id = None;
    let mut current_text = String::new();
    while let Some(ev) = iter.next_ev() {
        match &ev {
            Ev::Open(tag, attrs) => {
                let local = tag.split(':').next_back().unwrap_or(tag);
                if local == "definedName" {
                    current_name = attr_get(attrs, "name").map(str::to_string);
                    current_local_sheet_id = attr_get(attrs, "localSheetId")
                        .map(|value| value.parse::<usize>())
                        .transpose()
                        .map_err(|_| "invalid defined-name localSheetId".to_string())?;
                    current_text.clear();
                }
            }
            Ev::Close(tag) => {
                let local = tag.split(':').next_back().unwrap_or(tag);
                if local == "definedName"
                    && let Some(name) = current_name.take()
                {
                    if result.len() >= DEFINED_NAMES_MAX_COUNT {
                        return Err(format!(
                            "defined-name table is too large (more than {}; maximum is {})",
                            DEFINED_NAMES_MAX_COUNT, DEFINED_NAMES_MAX_COUNT
                        ));
                    }
                    result.push(XlsxDefinedName {
                        name,
                        local_sheet_id: current_local_sheet_id.take(),
                        raw_text: current_text.clone(),
                    });
                }
            }
            Ev::Text(text) => {
                if current_name.is_some() {
                    if current_text.len().saturating_add(text.len()) > DEFINED_NAME_MAX_TEXT_BYTES {
                        return Err(format!(
                            "defined-name formula is too large (more than {}; maximum is {})",
                            DEFINED_NAME_MAX_TEXT_BYTES, DEFINED_NAME_MAX_TEXT_BYTES
                        ));
                    }
                    current_text.push_str(text);
                }
            }
            Ev::SelfClose(_, _) => {}
        }
    }
    Ok(result)
}

/// Returns `[(name, raw_text)]` in document order, from every
/// `<definedName name="...">TEXT</definedName>` inside `xl/workbook.xml`'s
/// `<definedNames>`. `raw_text` is the exact formula-text content (e.g.
/// `"Sheet1!$A$1:$A$3"`), unresolved -- see `Vm::defined_names`'s own doc
/// comment for why resolving it into a sheet+address isn't attempted.
/// `localSheetId`-scoped (sheet-local) and workbook-scoped names are not
/// distinguished here -- both are returned under their own `name` attribute
/// exactly as written; `Vm::defined_names` is what decides how to flatten
/// them into one map.
pub(crate) fn xlsx_defined_names(xml: &str) -> Result<Vec<(String, String)>, String> {
    Ok(xlsx_defined_name_decls(xml)?
        .into_iter()
        .map(|decl| (decl.name, decl.raw_text))
        .collect())
}

/// Returns `{rId → target_path}` for relationships whose `Type` ends with
/// `type_suffix` (e.g. `"/worksheet"`, `"/table"` — 0.16.0-A1 generalized this from a
/// worksheet-only filter once a second relationship type needed the identical parse).
pub(crate) fn xlsx_rels(xml: &str, type_suffix: &str) -> HashMap<String, String> {
    let mut iter = XmlIter::new(xml);
    let mut map = HashMap::new();
    while let Some(ev) = iter.next_ev() {
        if let Ev::SelfClose(tag, ref attrs) = ev {
            let local = tag.split(':').next_back().unwrap_or(tag);
            if local == "Relationship"
                && let (Some(id), Some(ty), Some(target)) = (
                    attr_get(attrs, "Id"),
                    attr_get(attrs, "Type"),
                    attr_get(attrs, "Target"),
                )
                && ty.ends_with(type_suffix)
            {
                map.insert(id.to_string(), target.to_string());
            }
        }
    }
    map
}

/// Returns worksheet relationships while rejecting external targets. A worksheet must be
/// backed by an internal package part; treating a URL as a missing local part would make
/// malformed input look like an ordinary absent sheet.
pub(super) fn xlsx_worksheet_rels(xml: &str) -> Result<HashMap<String, String>, String> {
    let mut iter = XmlIter::new(xml);
    let mut map = HashMap::new();
    while let Some(ev) = iter.next_ev() {
        if let Ev::SelfClose(tag, ref attrs) = ev {
            let local = tag.split(':').next_back().unwrap_or(tag);
            if local != "Relationship" {
                continue;
            }
            let (Some(id), Some(ty), Some(target)) = (
                attr_get(attrs, "Id"),
                attr_get(attrs, "Type"),
                attr_get(attrs, "Target"),
            ) else {
                continue;
            };
            if !ty.ends_with("/worksheet") {
                continue;
            }
            if attr_get(attrs, "TargetMode")
                .is_some_and(|mode| mode.eq_ignore_ascii_case("External"))
            {
                return Err(format!(
                    "external worksheet relationship target is not allowed: {target}"
                ));
            }
            if map.contains_key(id) {
                return Err(format!(
                    "duplicate worksheet relationship id is not allowed: {id}"
                ));
            }
            map.insert(id.to_string(), target.to_string());
        }
    }
    Ok(map)
}

/// Relationship ids of the sheets in `xl/_rels/workbook.xml.rels` that are
/// not worksheets: chart sheets, dialog sheets and Excel 4.0 macro sheets
/// (`xlMacrosheet` / `xlIntlMacrosheet`). They hold no cells to import, so the
/// readers skip them instead of refusing the workbook.
pub(crate) fn xlsx_non_worksheet_sheet_rels(xml: &str) -> HashSet<String> {
    let mut iter = XmlIter::new(xml);
    let mut ids = HashSet::new();
    while let Some(ev) = iter.next_ev() {
        if let Ev::SelfClose(tag, ref attrs) | Ev::Open(tag, ref attrs) = ev {
            let local = tag.split(':').next_back().unwrap_or(tag);
            if local != "Relationship" {
                continue;
            }
            let (Some(id), Some(ty)) = (attr_get(attrs, "Id"), attr_get(attrs, "Type")) else {
                continue;
            };
            let kind = ty.rsplit('/').next().unwrap_or(ty);
            if matches!(
                kind,
                "chartsheet" | "dialogsheet" | "xlMacrosheet" | "xlIntlMacrosheet"
            ) {
                ids.insert(id.to_string());
            }
        }
    }
    ids
}

#[cfg(test)]
mod rich_string_tests {
    use super::inline_rich_strings;

    #[test]
    fn only_rich_inline_cells_are_kept() {
        let rich = "<is><r><rPr><b/></rPr><t>x</t></r></is>";
        let xml = format!(
            "<c r=\"A1\"/><c r=\"B1\" t=\"inlineStr\"><is><t>p</t></is></c>\
             <c r=\"C1\" t=\"str\"><v>inlineStr</v></c>\
             <c r=\"D1\" x=\"inlineStr\">{rich}</c>\
             <c r=\"E1\" t=\"inlineStr\"><rPr/></c>\
             <c t=\"inlineStr\">{rich}</c><c r='F2' t='inlineStr'>{rich}</c>"
        );
        let found = inline_rich_strings(&xml);
        assert_eq!(found.len(), 1);
        assert!(found[&(2, 6)].starts_with("\0<si><r>"));
        assert!(inline_rich_strings("<c t=\"inlineStr\"></c>").is_empty());
        for cut in ["<c <rPr inlineStr", "<c t=\"inlineStr\"><rPr"] {
            assert!(inline_rich_strings(cut).is_empty(), "{cut}");
        }
    }
}
