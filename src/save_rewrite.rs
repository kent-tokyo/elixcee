//! Pivot, external reference and defined name rewriting.

use super::*;

/// Rewrites only the worksheet source sheet attribute in pivot cache definitions.
/// Pivot cache contents and table-based sources are left byte-for-byte unchanged.
pub(super) fn rewrite_pivot_cache_sheet_refs(
    xml: &str,
    renames: &std::collections::HashMap<String, String>,
) -> Result<String, String> {
    if renames.is_empty() {
        return Ok(xml.to_string());
    }
    let mut out = String::with_capacity(xml.len());
    let mut cursor = 0;
    while let Some(open_rel) = xml[cursor..].find("<worksheetSource") {
        let open = cursor + open_rel;
        out.push_str(&xml[cursor..open]);
        let end_rel = xml[open..]
            .find('>')
            .ok_or_else(|| "pivot worksheetSource element is unterminated".to_string())?;
        let end = open + end_rel + 1;
        let mut tag = xml[open..end].to_string();
        if let Some(attr_rel) = tag.find("sheet=") {
            let value_start = attr_rel + "sheet=".len();
            let quote = tag.as_bytes().get(value_start).copied().ok_or_else(|| {
                "pivot worksheetSource sheet attribute is unterminated".to_string()
            })?;
            if quote != b'"' && quote != b'\'' {
                return Err("pivot worksheetSource sheet attribute is malformed".to_string());
            }
            let value_end = tag[value_start + 1..]
                .find(quote as char)
                .map(|rel| value_start + 1 + rel)
                .ok_or_else(|| {
                    "pivot worksheetSource sheet attribute is unterminated".to_string()
                })?;
            let old_name = reader::xml_unescape(&tag[value_start + 1..value_end]);
            if let Some(new_name) = renames.get(&old_name.to_lowercase()) {
                tag.replace_range(value_start + 1..value_end, &xml_escape(new_name));
            }
        }
        out.push_str(&tag);
        cursor = end;
    }
    out.push_str(&xml[cursor..]);
    Ok(out)
}

/// Rewrites the first worksheet-backed Pivot cache source's `sheet` and/or
/// `ref` attributes. Table-backed sources and cache records remain untouched.
pub(super) fn rewrite_pivot_worksheet_source(
    xml: &str,
    edit: &vm::PivotWorksheetSourceEdit,
) -> Result<String, String> {
    let cache_start = xml
        .find("<cacheSource")
        .ok_or_else(|| "Pivot cache is missing <cacheSource>".to_string())?;
    let cache_end = cache_start
        + xml[cache_start..]
            .find("</cacheSource>")
            .ok_or_else(|| "Pivot cacheSource element is unterminated".to_string())?;
    let source_start_rel = xml[cache_start..]
        .find("<worksheetSource")
        .ok_or_else(|| "Pivot cache is missing <worksheetSource>".to_string())?;
    let source_start = cache_start + source_start_rel;
    if source_start >= cache_end {
        return Err("Pivot cache is missing worksheet-backed source".to_string());
    }
    let source_end_rel = xml[source_start..]
        .find('>')
        .ok_or_else(|| "Pivot worksheetSource element is unterminated".to_string())?;
    let source_end = source_start + source_end_rel + 1;
    let mut tag = xml[source_start..source_end].to_string();

    fn replace_attr(tag: &mut String, name: &str, value: &str) -> Result<(), String> {
        let attr_rel = tag
            .find(&format!("{name}="))
            .ok_or_else(|| format!("Pivot worksheetSource is missing {name} attribute"))?;
        let value_start = attr_rel + name.len() + 1;
        let quote = tag
            .as_bytes()
            .get(value_start)
            .copied()
            .ok_or_else(|| format!("Pivot worksheetSource {name} attribute is unterminated"))?;
        if quote != b'"' && quote != b'\'' {
            return Err(format!(
                "Pivot worksheetSource {name} attribute is malformed"
            ));
        }
        let value_end = tag[value_start + 1..]
            .find(quote as char)
            .map(|rel| value_start + 1 + rel)
            .ok_or_else(|| format!("Pivot worksheetSource {name} attribute is unterminated"))?;
        tag.replace_range(value_start + 1..value_end, &xml_escape(value));
        Ok(())
    }

    if let Some(sheet) = edit.sheet.as_deref() {
        replace_attr(&mut tag, "sheet", sheet)?;
    }
    if let Some(reference) = edit.reference.as_deref() {
        replace_attr(&mut tag, "ref", reference)?;
    }
    let mut out = xml.to_string();
    out.replace_range(source_start..source_end, &tag);
    Ok(out)
}

/// Rewrites the root Pivot cache definition's `refreshOnLoad` flag. This is a
/// request for a later Excel-side refresh, not a headless cache refresh.
pub(super) fn rewrite_pivot_cache_refresh_on_load(
    xml: &str,
    enabled: bool,
) -> Result<String, String> {
    let root_start = xml
        .find("<pivotCacheDefinition")
        .ok_or_else(|| "Pivot cache is missing <pivotCacheDefinition>".to_string())?;
    let root_end = root_start
        + xml[root_start..]
            .find('>')
            .ok_or_else(|| "Pivot cache definition element is unterminated".to_string())?
        + 1;
    let mut tag = xml[root_start..root_end].to_string();
    let value = if enabled { "1" } else { "0" };
    if let Some(attr_rel) = tag.find("refreshOnLoad=") {
        let value_start = attr_rel + "refreshOnLoad=".len();
        let quote = tag
            .as_bytes()
            .get(value_start)
            .copied()
            .ok_or_else(|| "Pivot refreshOnLoad attribute is unterminated".to_string())?;
        if quote != b'"' && quote != b'\'' {
            return Err("Pivot refreshOnLoad attribute is malformed".to_string());
        }
        let value_end = tag[value_start + 1..]
            .find(quote as char)
            .map(|rel| value_start + 1 + rel)
            .ok_or_else(|| "Pivot refreshOnLoad attribute is unterminated".to_string())?;
        tag.replace_range(value_start + 1..value_end, value);
    } else {
        let insert_at = tag
            .strip_suffix('>')
            .map(str::len)
            .ok_or_else(|| "Pivot cache definition element is malformed".to_string())?;
        tag.insert_str(insert_at, &format!(" refreshOnLoad=\"{value}\""));
    }
    let mut out = xml.to_string();
    out.replace_range(root_start..root_end, &tag);
    Ok(out)
}

/// Rewrites selected `cacheField@name` captions while leaving shared items,
/// records, and field ordering untouched.
pub(super) fn rewrite_pivot_cache_field_captions(
    xml: &str,
    edits: &std::collections::HashMap<usize, String>,
) -> Result<String, String> {
    let fields_start = xml
        .find("<cacheFields")
        .ok_or_else(|| "Pivot cache is missing <cacheFields>".to_string())?;
    let fields_end = fields_start
        + xml[fields_start..]
            .find("</cacheFields>")
            .ok_or_else(|| "Pivot cacheFields element is unterminated".to_string())?
        + "</cacheFields>".len();
    let mut out = xml.to_string();
    let mut ordered: Vec<_> = edits.iter().collect();
    ordered.sort_by_key(|(index, _)| std::cmp::Reverse(**index));
    for (&field_index, caption) in ordered {
        let fields = &out[fields_start..fields_end];
        let mut cursor = 0;
        let mut selected = None;
        for current in 0..=field_index {
            let exact = fields[cursor..]
                .find("<cacheField>")
                .map(|offset| cursor + offset);
            let attributed = fields[cursor..]
                .find("<cacheField ")
                .map(|offset| cursor + offset);
            let open = match (exact, attributed) {
                (Some(left), Some(right)) => left.min(right),
                (Some(position), None) | (None, Some(position)) => position,
                (None, None) => {
                    return Err(format!(
                        "Pivot cache field index {field_index} is out of range"
                    ));
                }
            };
            let end = fields[open..]
                .find('>')
                .map(|offset| open + offset + 1)
                .ok_or_else(|| "Pivot cacheField element is unterminated".to_string())?;
            if current == field_index {
                selected = Some((open, end));
                break;
            }
            cursor = end;
        }
        let (open, end) = selected.expect("field selection loop always selects its index");
        let mut tag = fields[open..end].to_string();
        let attr = "name=";
        let attr_rel = tag
            .find(attr)
            .ok_or_else(|| "Pivot cacheField is missing name attribute".to_string())?;
        let value_start = attr_rel + attr.len();
        let quote = tag.as_bytes()[value_start];
        if quote != b'"' && quote != b'\'' {
            return Err("Pivot cacheField name attribute is malformed".to_string());
        }
        let value_end = tag[value_start + 1..]
            .find(quote as char)
            .map(|rel| value_start + 1 + rel)
            .ok_or_else(|| "Pivot cacheField name attribute is unterminated".to_string())?;
        tag.replace_range(value_start + 1..value_end, &xml_escape(caption));
        let absolute_open = fields_start + open;
        let absolute_end = fields_start + end;
        out.replace_range(absolute_open..absolute_end, &tag);
    }
    Ok(out)
}

/// Parses `rels_part` out of `raw_entries` (a source's raw zip contents) and returns
/// every `(Type, Target)` relationship whose target both (a) survived into `passthrough`
/// and (b) isn't already one of `skip_types` -- the types this writer emits its own
/// relationship for elsewhere, which would otherwise get a duplicate. `target_base` is
/// prepended before resolving (`"xl/"` for `xl/_rels/workbook.xml.rels`, whose targets
/// are relative to `xl/`; `""` for `_rels/.rels`, whose targets are already relative to
/// the package root). See `save_xlsx_impl`'s `carried_rels`/`carried_root_rels` doc
/// comments for why this exists at all: a writer-owned `.rels` file that's regenerated
/// from a fixed template (not derived from the source) silently drops any relationship
/// the template doesn't know about, orphaning an otherwise-correctly-passed-through part
/// -- confirmed live against real Excel, which refuses to open the result outright.
pub(super) fn carry_over_rels(
    raw_entries: &std::collections::HashMap<String, Vec<u8>>,
    rels_part: &str,
    target_base: &str,
    passthrough_names: &std::collections::HashSet<String>,
    skip_types: &[&str],
) -> Vec<(String, String)> {
    let Some(rels_xml) = raw_entries
        .get(rels_part)
        .and_then(|bytes| std::str::from_utf8(bytes).ok())
    else {
        return Vec::new();
    };
    reader::workbook_rels_decls(rels_xml)
        .into_iter()
        .filter(|(ty, _)| !skip_types.contains(&ty.as_str()))
        .filter(|(_, target)| {
            // An absolute target ("/xl/chartsheets/sheet1.xml") names the part
            // from the package root.
            let resolved = match target.strip_prefix('/') {
                Some(absolute) => normalize_part_path(absolute),
                None => normalize_part_path(&format!("{}{}", target_base, target)),
            };
            passthrough_names.contains(&resolved)
        })
        .collect()
}

/// Rewrites relationship ids inside the raw workbook-level external-reference owner.
/// The writer assigns fresh ids after its own worksheet/sharedStrings/styles/vba entries;
/// preserving the source r:id could therefore create a dangling or misbound reference.
/// Returning None for an unresolved source id deliberately omits the unsupported owner.
pub(super) fn rewrite_external_references_xml(
    raw_owner: &str,
    source_rels_xml: &str,
    carried_rels: &[(String, String)],
    first_carried_id: usize,
) -> Option<String> {
    let source = reader::workbook_rels_decls_with_ids(source_rels_xml);
    let mut replacements = std::collections::HashMap::new();
    let mut generated_ids = std::collections::HashSet::new();
    for (index, (ty, target)) in carried_rels.iter().enumerate() {
        let generated_id = format!("rId{}", first_carried_id + index);
        generated_ids.insert(generated_id.clone());
        replacements.insert((ty.as_str(), target.as_str()), generated_id);
    }
    let mut out = raw_owner.to_string();
    for (source_id, ty, target) in source {
        let Some(new_id) = replacements.get(&(ty.as_str(), target.as_str())) else {
            if raw_owner.contains(&format!(":id=\"{source_id}\"")) {
                return None;
            }
            continue;
        };
        for prefix in ["r:id=\"", "rel:id=\""] {
            let old = format!("{prefix}{source_id}\"");
            let new = format!("{prefix}{new_id}\"");
            out = out.replace(&old, &new);
        }
    }
    // Every relationship id referenced by the owner must now be a generated id.
    let mut remainder = out.as_str();
    while let Some(start) = remainder.find(":id=\"") {
        let value_start = start + ":id=\"".len();
        let end = remainder[value_start..].find('"')?;
        let id = &remainder[value_start..value_start + end];
        if !generated_ids.contains(id) {
            return None;
        }
        remainder = &remainder[value_start + end + 1..];
    }
    Some(out)
}

/// Confirms that every relationship id in an owner element resolves to an internal
/// target that will still be present in the output package. This is intentionally a
/// structural check only; it does not fetch or interpret external targets.
pub(super) fn relationship_owner_graph_is_connected(
    owner_xml: &str,
    root_rels_xml: &str,
    rels_name: &str,
    relationship_parts: &std::collections::HashMap<String, String>,
    surviving_parts: &std::collections::HashSet<String>,
) -> bool {
    let mut pending = vec![];
    let mut visited_rels = std::collections::HashSet::new();
    let visit = |current_rels_name: &str,
                 rels_xml: &str,
                 owner: Option<&str>,
                 pending: &mut Vec<String>,
                 visited_rels: &mut std::collections::HashSet<String>| {
        if !visited_rels.insert(current_rels_name.to_string()) {
            return true;
        }
        let declarations = reader::workbook_rels_decls_with_ids(rels_xml);
        let mut by_id = std::collections::HashMap::new();
        for (id, _ty, target) in declarations {
            if by_id.insert(id, target).is_some() {
                return false;
            }
        }
        // A link in a drawing may point at a file or an address: there is
        // no part to keep for it.
        let external = reader::external_relationship_ids(rels_xml);
        let mut ids = vec![];
        if let Some(owner_xml) = owner {
            let mut remainder = owner_xml;
            while let Some(start) = remainder.find(":id=\"") {
                let value_start = start + ":id=\"".len();
                let Some(end) = remainder[value_start..].find('"') else {
                    return false;
                };
                ids.push(remainder[value_start..value_start + end].to_string());
                remainder = &remainder[value_start + end + 1..];
            }
        } else {
            ids.extend(by_id.keys().cloned());
        }
        for id in ids {
            let Some(target) = by_id.get(&id) else {
                return false;
            };
            // `#Sheet1!A1` is a place in this workbook, not a part.
            if external.contains(&id) || target.starts_with('#') {
                continue;
            }
            // `resolve_part_target` also handles package-absolute targets
            // (`/xl/drawings/...`, as openpyxl writes them).
            let resolved = reader::resolve_part_target(rels_target_dir(current_rels_name), target);
            if !surviving_parts.contains(&resolved) {
                return false;
            }
            pending.push(resolved);
        }
        true
    };
    if !visit(
        rels_name,
        root_rels_xml,
        Some(owner_xml),
        &mut pending,
        &mut visited_rels,
    ) {
        return false;
    }
    while let Some(part) = pending.pop() {
        let rels_path = part_rels_name(&part);
        if let Some(rels_xml) = relationship_parts.get(&rels_path)
            && !visit(&rels_path, rels_xml, None, &mut pending, &mut visited_rels)
        {
            return false;
        }
    }
    true
}

/// Rewrites `container_xml` (the raw `<definedNames>...</definedNames>` blob already
/// cleared to pass through -- see the deletion/move gate right above this function's only
/// call site) for every sheet rename in `renames`, splicing each `<definedName>` element's
/// value via `formula::rewrite_defined_name_for_renames` instead of leaving stale text or
/// dropping the whole container. `CT_DefinedNames` has no attributes of its own (confirmed
/// against the real XSD -- just a sequence of `<definedName>` children), so the wrapper tag
/// is always emitted plain; `None` if nothing survives (every child individually dropped) or
/// if `container_xml` has no `<definedName>` children to rewrite (malformed/empty -- passed
/// through unchanged is wrong once a rename makes rewriting necessary, but there's nothing
/// here to rewrite, so the caller's fallback of just not using this path is equivalent).
///
/// `extract_defined_name_elements`'s spans are raw XML text, not the value a formula parser
/// understands (e.g. a concatenation `&` is `&amp;` on the wire) -- unescaped via
/// `reader::xml_unescape` before handing to `formula::rewrite_defined_name_for_renames`, and
/// a genuinely rewritten result is escaped back via `xml_escape` before splicing in. An
/// unchanged value is spliced back RAW (not round-tripped through unescape+escape), so a
/// source file's own escaping style (e.g. `&#38;` vs `&amp;`, both valid XML for the same
/// character) survives byte-for-byte when nothing about it needed to change.
/// `<definedNames>` for names read from an `.xls` (no workbook.xml to copy).
pub(super) fn binary_source_defined_names_xml(names: &[reader::XlsxDefinedName]) -> Option<String> {
    if names.is_empty() {
        return None;
    }
    let mut xml = String::from("<definedNames>");
    for name in names {
        xml.push_str("<definedName name=\"");
        xml.push_str(&xml_escape(&name.name));
        xml.push('"');
        if let Some(sheet) = name.local_sheet_id {
            xml.push_str(&format!(" localSheetId=\"{sheet}\""));
        }
        xml.push('>');
        xml.push_str(&xml_escape(&name.raw_text));
        xml.push_str("</definedName>");
    }
    xml.push_str("</definedNames>");
    Some(xml)
}

/// `container_xml` (a `<definedNames>` blob, if any) with each `(name,
/// localSheetId, text)` edit applied: a source name with the same name and
/// scope is dropped, and `Some(text)` adds the new one.
pub(super) fn merge_defined_names(
    container_xml: Option<&str>,
    edits: &[(String, Option<usize>, Option<String>)],
) -> Option<String> {
    let same = |el: &str, name: &str, local: Option<usize>| {
        let el_name = attr_values(el, "name").first().copied().unwrap_or("");
        let el_local = attr_values(el, "localSheetId")
            .first()
            .and_then(|v| v.parse::<usize>().ok());
        reader::xml_unescape(el_name).eq_ignore_ascii_case(name) && el_local == local
    };
    let mut out = String::new();
    if let Some(xml) = container_xml {
        for (el, _) in reader::extract_defined_name_elements(xml) {
            if !edits.iter().any(|(n, l, _)| same(&el, n, *l)) {
                out.push_str(&el);
            }
        }
    }
    let mut written: Vec<(String, Option<usize>)> = Vec::new();
    for (name, local, text) in edits.iter().rev() {
        let key = (name.to_lowercase(), *local);
        if written.contains(&key) {
            continue;
        }
        written.push(key);
        let Some(text) = text else { continue };
        out.push_str(&format!("<definedName name=\"{}\"", xml_escape(name)));
        if let Some(i) = local {
            out.push_str(&format!(" localSheetId=\"{i}\""));
        }
        out.push_str(&format!(">{}</definedName>", xml_escape(text)));
    }
    if out.is_empty() {
        None
    } else {
        Some(format!("<definedNames>{out}</definedNames>"))
    }
}

pub(super) fn rewrite_defined_names_xml(
    container_xml: &str,
    renames: &std::collections::HashMap<String, String>,
) -> Option<String> {
    let elements = reader::extract_defined_name_elements(container_xml);
    if elements.is_empty() {
        return None;
    }
    let mut rebuilt = String::new();
    for (el, (text_start, text_end)) in &elements {
        let raw_value = &el[*text_start..*text_end];
        let unescaped = reader::xml_unescape(raw_value);
        match formula::rewrite_defined_name_for_renames(&unescaped, renames) {
            formula::DefinedNameRewrite::Unchanged => rebuilt.push_str(el),
            formula::DefinedNameRewrite::Rewritten(new_value) => {
                rebuilt.push_str(&el[..*text_start]);
                rebuilt.push_str(&xml_escape(&new_value));
                rebuilt.push_str(&el[*text_end..]);
            }
            formula::DefinedNameRewrite::Drop => {}
        }
    }
    if rebuilt.is_empty() {
        None
    } else {
        Some(format!("<definedNames>{}</definedNames>", rebuilt))
    }
}

/// Brings a source `<definedNames>` blob in line with the workbook's sheets
/// as they are now: replays `edits` (row/column inserts and deletes, in
/// order) over each name's references, points each `localSheetId` at its
/// sheet's position in `new_positions`, drops a sheet-scoped name whose sheet
/// is gone, and turns a name referring to a `deleted` sheet into `#REF!`, as
/// Excel does. `source_keys[i]` is the current key of the sheet that source
/// `localSheetId="i"` meant. `None` if no name survives.
pub(super) fn remap_defined_names_xml(
    container_xml: &str,
    source_keys: &[String],
    new_positions: &std::collections::HashMap<&str, usize>,
    deleted: &[&str],
    edits: &[(String, formula::RefAxis, formula::StructuralEdit)],
) -> Option<String> {
    let elements = reader::extract_defined_name_elements(container_xml);
    if elements.is_empty() {
        return Some(container_xml.to_string());
    }
    let mut rebuilt = String::new();
    for (el, (text_start, text_end)) in &elements {
        let open_tag = &el[..*text_start];
        let mut open_tag = open_tag.to_string();
        if let Some(local) = attr_values(el, "localSheetId")
            .first()
            .and_then(|v| v.trim().parse::<usize>().ok())
        {
            let Some(position) = source_keys
                .get(local)
                .and_then(|key| new_positions.get(key.as_str()))
            else {
                // The sheet this name belongs to was deleted.
                continue;
            };
            if *position != local {
                open_tag = open_tag.replacen(
                    &format!("localSheetId=\"{local}\""),
                    &format!("localSheetId=\"{position}\""),
                    1,
                );
            }
        }
        let raw_value = &el[*text_start..*text_end];
        let mut value = reader::xml_unescape(raw_value);
        let mut changed = false;
        for (sheet_key, axis, edit) in edits {
            if let Some(shifted) =
                formula::shift_defined_name_value(&value, sheet_key, *axis, *edit)
            {
                value = shifted;
                changed = true;
            }
        }
        if deleted
            .iter()
            .any(|key| formula::defined_name_references_sheet(&value, key))
        {
            value = "#REF!".to_string();
            changed = true;
        }
        // Excel removes a print area or print-title band that was deleted
        // rather than keep a `#REF!` one, which it would refuse to load.
        let built_in = attr_values(el, "name")
            .first()
            .is_some_and(|name| name.starts_with("_xlnm."));
        if built_in && changed && value.contains("#REF!") {
            let kept: Vec<&str> = value
                .split(',')
                .filter(|item| !item.contains("#REF!"))
                .collect();
            if kept.is_empty() {
                continue;
            }
            value = kept.join(",");
        }
        rebuilt.push_str(&open_tag);
        if changed {
            rebuilt.push_str(&xml_escape(&value));
        } else {
            rebuilt.push_str(raw_value);
        }
        rebuilt.push_str(&el[*text_end..]);
    }
    if rebuilt.is_empty() {
        None
    } else {
        Some(format!("<definedNames>{rebuilt}</definedNames>"))
    }
}
