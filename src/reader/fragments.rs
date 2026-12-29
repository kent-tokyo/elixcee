//! Opaque XML fragment extraction for round-tripping.

use super::*;

/// `(defaults, overrides)` — see `content_type_decls`.
pub(crate) type ContentTypeDecls = (Vec<(String, String)>, Vec<(String, String)>);

/// Parses `[Content_Types].xml`'s `Default`/`Override` declarations, in document
/// order — `(extension, content_type)` for `Default`, `(part_name, content_type)`
/// for `Override`. Used by `save_xlsx_impl` to carry over a passed-through part's
/// real declared content type instead of guessing one.
pub(crate) fn content_type_decls(xml: &str) -> ContentTypeDecls {
    let mut defaults = vec![];
    let mut overrides = vec![];
    let mut iter = XmlIter::new(xml);
    while let Some(ev) = iter.next_ev() {
        if let Ev::Open(tag, ref attrs) | Ev::SelfClose(tag, ref attrs) = ev {
            let local = tag.split(':').next_back().unwrap_or(tag);
            match local {
                "Default" => {
                    if let (Some(ext), Some(ct)) =
                        (attr_get(attrs, "Extension"), attr_get(attrs, "ContentType"))
                    {
                        defaults.push((ext.to_string(), ct.to_string()));
                    }
                }
                "Override" => {
                    if let (Some(part), Some(ct)) =
                        (attr_get(attrs, "PartName"), attr_get(attrs, "ContentType"))
                    {
                        overrides.push((part.to_string(), ct.to_string()));
                    }
                }
                _ => {}
            }
        }
    }
    (defaults, overrides)
}

/// Returns `xml`'s root element's raw attribute string (everything between the tag name
/// and the closing `>`/`/>` of its start tag, trimmed, self-closing `/` stripped) iff the
/// root element's local name (namespace prefix ignored) matches `local_name`; `None`
/// otherwise, including when the root has no attributes at all. Used to carry a source
/// worksheet's `<worksheet xmlns=".." mc:Ignorable=".." xr:uid="..">` namespace
/// declarations verbatim into a regenerated root tag, rather than reconstructing them
/// selectively — see docs/xlsx-worksheet-preservation-0.10.0-design.md §8.
pub(crate) fn extract_root_attrs(xml: &str, local_name: &str) -> Option<String> {
    let (start, tag_close_rel, full_name) = find_next_open_tag(xml, 0)?;
    if full_name.rsplit(':').next().unwrap_or(full_name) != local_name {
        return None;
    }
    let after_name = &xml[start + 1 + full_name.len()..];
    let trimmed = after_name[..tag_close_rel].trim();
    let attrs = trimmed.strip_suffix('/').unwrap_or(trimmed).trim_end();
    if attrs.is_empty() {
        None
    } else {
        Some(attrs.to_string())
    }
}

/// The OOXML relationships namespace URI -- every hardcoded `r:id="..."` / `r:id=` this
/// writer emits assumes the `r:` prefix is bound to exactly this URI.
pub(crate) const OFFICE_REL_NS: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/// Guarantees `attrs` (a captured root tag's raw attribute string, from
/// `extract_root_attrs`) binds the `r:` prefix to `OFFICE_REL_NS` before it's reused
/// verbatim as a regenerated root tag's own attributes.
///
/// XML namespace binding is about the URI, not the prefix spelling -- a real, fully valid
/// OOXML producer is free to write `xmlns:rel="<the same URI>"` and `<sheet rel:id="..">`
/// instead of the conventional `xmlns:r=".."`/`r:id=".."`. Carrying such a source's root
/// attrs through unchanged while this writer's own worksheet-emission code still
/// hardcodes the literal `r:` prefix (`build_xlsx_workbook`'s `<sheet r:id="..">`, and
/// `build_xlsx_sheet`'s future 0.10.0-D r:id-bearing elements) produces `r:id` with `r:`
/// bound to nothing at all -- an unbound-namespace-prefix XML error every strict consumer
/// (openpyxl/lxml, Excel itself) rejects outright. Found via a real report against the
/// released `0.10.0`, reproduced with a synthetic fixture built by renaming a genuine
/// openpyxl-authored file's `xmlns:r`/`r:id` to `xmlns:rel`/`rel:id` (still valid OOXML on
/// its own) and round-tripping it through elixcee.
///
/// Returns the (possibly appended-to) attrs string when `r:` can be made to resolve
/// correctly -- unchanged if already correct, with `xmlns:r="<OFFICE_REL_NS>"` appended
/// if the prefix was simply never declared (the common real-world case: no source ever
/// uses anything but `r:`, so this is almost always a no-op). Returns `None` only when
/// `xmlns:r` is already bound to some OTHER, different URI -- rebinding it in place would
/// require rewriting every other place in `attrs` that might rely on the original
/// binding, which isn't worth the risk for a shape no real producer has ever been seen to
/// generate; the caller falls back to the writer's own safe hardcoded root tag instead of
/// risking a subtly wrong rebind.
/// Root attributes for a source whose `xmlns`/`xmlns:r` the writer cannot
/// reuse (Strict OOXML binds both to `purl.oclc.org` URIs): the writer's own
/// Transitional bindings, plus every other declaration and attribute the
/// source had. Fragments copied verbatim from the source (`<workbookView
/// xr2:uid=...>`) keep the prefixes they use bound.
pub(crate) fn transitional_root_attrs(attrs: &str) -> String {
    let mut out = format!("xmlns=\"{SPREADSHEETML_MAIN_NS}\" xmlns:r=\"{OFFICE_REL_NS}\"");
    for attr in parse_attrs(attrs) {
        if matches!(attr.name, "xmlns" | "xmlns:r" | "conformance") {
            continue;
        }
        out.push_str(&format!(
            " {}=\"{}\"",
            attr.name,
            xml_attr_escape(&attr.value)
        ));
    }
    out
}

/// `attrs` with a default namespace declaration. A source that binds the
/// SpreadsheetML namespace to a prefix only (`<x:worksheet xmlns:x=...>`,
/// common from the Open XML SDK) has none, and the writer's own unprefixed
/// elements would otherwise land in no namespace, which Excel rejects.
pub(crate) fn ensure_default_ns_bound(attrs: String) -> String {
    if parse_attrs(&attrs).iter().any(|a| a.name == "xmlns") {
        return attrs;
    }
    format!("xmlns=\"{SPREADSHEETML_MAIN_NS}\" {attrs}")
}

pub(super) fn xml_attr_escape(s: &str) -> String {
    s.replace('&', "&amp;")
        .replace('"', "&quot;")
        .replace('<', "&lt;")
}

pub(super) const SPREADSHEETML_MAIN_NS: &str =
    "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

pub(crate) fn ensure_r_prefix_bound(attrs: &str) -> Option<String> {
    match parse_attrs(attrs).into_iter().find(|a| a.name == "xmlns:r") {
        Some(a) if a.value == OFFICE_REL_NS => Some(attrs.to_string()),
        Some(_) => None,
        None => Some(format!("{attrs} xmlns:r=\"{OFFICE_REL_NS}\"")),
    }
}

/// Extracts the raw, byte-for-byte substring of the first `<local_name ..>...</local_name>`
/// or `<local_name ../>` top-level element found in `xml` (matched by local name, namespace
/// prefix ignored), including its own start/end tags — `None` if absent. Deliberately not a
/// full XML parser: opaque-fragment passthrough only needs one element's boundaries and its
/// untouched bytes, not a parsed tree — see
/// docs/xlsx-worksheet-preservation-0.10.0-design.md §7(b). The closing-tag search is a
/// literal string match on `</local_name>`, not tag-depth tracking, so this assumes
/// `local_name` never nests an element of the same name — true for every 0.10.0-B target
/// (`sheetViews`, `sheetPr`, `sheetFormatPr`, `dataValidations`, `autoFilter`,
/// `pageMargins` don't self-nest).
pub(crate) fn extract_raw_element(xml: &str, local_name: &str) -> Option<String> {
    // XML tag names are literal bytes (not entity-expanded). A missing local
    // name therefore proves absence, without visiting every cell tag in a large
    // sheet. A hit is only a prefilter: the normal tag-boundary checks still run.
    if !xml.contains(local_name) {
        return None;
    }
    let mut search_from = 0;
    loop {
        let (tag_start, tag_close_rel, full_name) = find_next_open_tag(xml, search_from)?;
        if full_name.rsplit(':').next().unwrap_or(full_name) != local_name {
            search_from = skip_extension_list(xml, tag_start, tag_close_rel, full_name, local_name);
            continue;
        }
        let name_end = tag_start + 1 + full_name.len();
        let start_tag_end = name_end + tag_close_rel + 1;
        let self_closing = xml[name_end..name_end + tag_close_rel]
            .trim_end()
            .ends_with('/');
        if self_closing {
            return Some(xml[tag_start..start_tag_end].to_string());
        }
        let close_tag = format!("</{}>", full_name);
        let end_rel = xml[start_tag_end..].find(&close_tag)?;
        let end = start_tag_end + end_rel + close_tag.len();
        return Some(xml[tag_start..end].to_string());
    }
}

/// The `<extLst>` that is a direct child of `<worksheet>`: the last element,
/// not one inside a rule or a table of rules. The elements may carry the
/// namespace prefix the root uses (`<x:extLst>`).
pub(crate) fn worksheet_ext_list(xml: &str) -> Option<String> {
    let root_close = xml.rfind("</")?;
    let prefix = xml[root_close + 2..]
        .trim_end()
        .strip_suffix("worksheet>")?;
    let body = xml[..root_close].trim_end();
    let close = format!("</{prefix}extLst>");
    if !body.ends_with(&close) {
        return None;
    }
    let open = format!("<{prefix}extLst");
    let mut depth = 0usize;
    let mut end = body.len();
    while let Some(at) = body[..end].rfind('<') {
        let tag = &body[at..];
        if tag.starts_with(&close) {
            depth += 1;
        } else if tag
            .strip_prefix(&open)
            .is_some_and(|rest| rest.starts_with(['>', ' ']))
        {
            depth = depth.checked_sub(1)?;
            if depth == 0 {
                return Some(tag.to_string());
            }
        }
        end = at;
    }
    None
}

/// A worksheet's `<oleObjects>` or `<controls>`, with the
/// `<mc:AlternateContent>` Excel wraps it in.
pub(crate) fn worksheet_objects(xml: &str, local_name: &str) -> Option<String> {
    // The elements may carry the prefix the root uses (`<x:controls>`).
    let root_close = xml.rfind("</")?;
    let prefix = xml[root_close + 2..]
        .trim_end()
        .strip_suffix("worksheet>")?;
    let at = xml.find(&format!("<{prefix}{local_name}>"))?;
    let before = xml[..at].trim_end();
    let wrapped = before
        .rfind('<')
        .is_some_and(|tag| before[tag..].starts_with("<mc:Choice"));
    if !wrapped {
        let close = format!("</{prefix}{local_name}>");
        let end = at + xml[at..].find(&close)? + close.len();
        return Some(xml[at..end].to_string());
    }
    let start = before.rfind("<mc:AlternateContent")?;
    let mut depth = 0usize;
    let mut from = start;
    while let Some(next) = xml[from..].find('<') {
        let tag = from + next;
        if xml[tag..].starts_with("<mc:AlternateContent") {
            depth += 1;
        } else if xml[tag..].starts_with("</mc:AlternateContent>") {
            depth = depth.checked_sub(1)?;
            if depth == 0 {
                return Some(xml[start..tag + "</mc:AlternateContent>".len()].to_string());
            }
        }
        from = tag + 1;
    }
    None
}

/// `ext_lst` without the `<ext>` that holds `<x14:{holder}>`.
pub(crate) fn without_ext(ext_lst: &str, holder: &str) -> String {
    // The prefix of the list itself, which its `<ext>` children share.
    let prefix = ext_lst
        .split_once("extLst")
        .map_or("", |(before, _)| before.trim_start_matches('<'));
    let Some(found) = ext_lst.find(&format!(":{holder}")) else {
        return ext_lst.to_string();
    };
    let Some(start) = ext_lst[..found].rfind(&format!("<{prefix}ext ")) else {
        return ext_lst.to_string();
    };
    let close = format!(":{holder}>");
    let Some(holder_end) = ext_lst.rfind(&close) else {
        return ext_lst.to_string();
    };
    let ext_close = format!("</{prefix}ext>");
    let Some(end) = ext_lst[holder_end..].find(&ext_close) else {
        return ext_lst.to_string();
    };
    let end = holder_end + end + ext_close.len();
    format!("{}{}", &ext_lst[..start], &ext_lst[end..])
}

/// Whether an extension list still has an extension in it.
pub(crate) fn has_extension(ext_lst: &str) -> bool {
    ext_lst.contains("<ext ") || ext_lst.contains(":ext ")
}

/// Extracts every raw, byte-for-byte `<local_name ..>...</local_name>`/`<local_name ../>`
/// top-level element in `xml` matched by local name (namespace prefix ignored), in document
/// order — unlike `extract_raw_element` above (first occurrence only), this is for elements
/// `CT_Worksheet` allows to repeat (`maxOccurs="unbounded"`), e.g. `conditionalFormatting`:
/// a worksheet commonly has one `<conditionalFormatting sqref="...">` block per distinct
/// range/rule-set, unlike `sheetPr`/`sheetViews`/`dataValidations`/etc., which never repeat.
/// Same non-self-nesting assumption as `extract_raw_element` (true for `conditionalFormatting`
/// — its children are `cfRule`/`extLst`, never another `conditionalFormatting`). Stops the
/// scan (rather than misparsing) if an opening tag's matching close tag is missing.
pub(crate) fn extract_all_raw_elements(xml: &str, local_name: &str) -> Vec<String> {
    if !xml.contains(local_name) {
        return Vec::new();
    }
    let mut out = Vec::new();
    let mut search_from = 0;
    while let Some((tag_start, tag_close_rel, full_name)) = find_next_open_tag(xml, search_from) {
        if full_name.rsplit(':').next().unwrap_or(full_name) != local_name {
            search_from = skip_extension_list(xml, tag_start, tag_close_rel, full_name, local_name);
            continue;
        }
        let name_end = tag_start + 1 + full_name.len();
        let start_tag_end = name_end + tag_close_rel + 1;
        let self_closing = xml[name_end..name_end + tag_close_rel]
            .trim_end()
            .ends_with('/');
        if self_closing {
            out.push(xml[tag_start..start_tag_end].to_string());
            search_from = start_tag_end;
            continue;
        }
        let close_tag = format!("</{}>", full_name);
        let Some(end_rel) = xml[start_tag_end..].find(&close_tag) else {
            break;
        };
        let end = start_tag_end + end_rel + close_tag.len();
        out.push(xml[tag_start..end].to_string());
        search_from = end;
    }
    out
}

/// Where an element scan continues after the non-matching tag at `tag_start`.
/// An `<extLst>` is skipped whole (unless it is what the caller asked for):
/// extension lists hold Office-specific copies of elements such as
/// `<x14:conditionalFormatting>` or `<x14:dataValidations>`, which are not
/// the top-level elements the callers extract and are invalid outside it.
pub(super) fn skip_extension_list(
    xml: &str,
    tag_start: usize,
    tag_close_rel: usize,
    full_name: &str,
    local_name: &str,
) -> usize {
    if local_name == "extLst" || full_name.rsplit(':').next().unwrap_or(full_name) != "extLst" {
        return tag_start + 1;
    }
    let name_end = tag_start + 1 + full_name.len();
    let start_tag_end = name_end + tag_close_rel + 1;
    if xml[name_end..name_end + tag_close_rel]
        .trim_end()
        .ends_with('/')
    {
        return start_tag_end;
    }
    let close_tag = format!("</{full_name}>");
    match xml[start_tag_end..].find(&close_tag) {
        Some(rel) => start_tag_end + rel + close_tag.len(),
        None => tag_start + 1,
    }
}

/// Shared scan primitive for `extract_root_attrs`/`extract_raw_element`: finds the next
/// opening or self-closing tag at or after byte offset `from` (skipping closing tags,
/// comments, CDATA, and processing instructions/XML declarations), returning
/// `(tag_start, tag_close_rel, full_name)` — `tag_start` is the byte offset of the tag's
/// `<`, `tag_close_rel` is the offset of its terminating unquoted `>` relative to just
/// after the tag name, and `full_name` borrows the original bytes, including its
/// namespace prefix, instead of allocating a string for each scanned cell tag.
/// `None` if no more tags exist.
pub(super) fn find_next_open_tag(
    xml: &str,
    mut search_from: usize,
) -> Option<(usize, usize, &str)> {
    loop {
        let rel = xml[search_from..].find('<')?;
        let tag_start = search_from + rel;
        let after_lt = &xml[tag_start + 1..];
        if after_lt.starts_with(['/', '!', '?']) {
            search_from = tag_start + 1;
            continue;
        }
        let name_end = after_lt
            .find(|c: char| c.is_ascii_whitespace() || c == '>' || c == '/')
            .unwrap_or(after_lt.len());
        let full_name = &after_lt[..name_end];
        let rest = &after_lt[name_end..];
        let tag_close_rel = find_tag_close(rest)?;
        return Some((tag_start, tag_close_rel, full_name));
    }
}

/// Extracts the raw, byte-for-byte `<hyperlink .../>` spans inside `xml`'s
/// `<hyperlinks>...</hyperlinks>` container. Same-workbook, relationship-free
/// `location=` hyperlinks are always kept. `r:id`-bearing children are only kept when
/// `include_relationship_backed` is true — the caller's job to pass that only when this
/// sheet's own worksheet-level `.rels` genuinely survived into the same save's output
/// (see `save_xlsx_impl`'s `rels_survived`): an r:id-bearing hyperlink is meaningless,
/// or worse a dangling reference, without its `.rels` entry surviving alongside it.
/// Empty if `<hyperlinks>` is absent from `xml`, or if every child was excluded.
///
/// Unlike `extract_raw_element`, this does NOT return the source bytes verbatim as one
/// blob — the container is reconstructed by the caller from a filtered child subset, so
/// each child's raw span is preserved individually rather than the whole container being
/// byte-copied. `attr_get(&attrs, "id")` (not a literal `"r:id"` string match) is reused
/// deliberately: `CT_Hyperlink`'s own XSD definition has exactly one id-shaped attribute
/// (`r:id`, namespace-prefixed) and no bare `id`, so this is precise, not a shortcut.
///
/// `CT_Hyperlink` has no child elements (only attributes, confirmed against the real
/// ECMA-376 XSD) — every real `<hyperlink>` is self-closing, so this doesn't attempt to
/// handle a non-self-closing form.
pub(crate) fn extract_hyperlinks(xml: &str, include_relationship_backed: bool) -> Vec<String> {
    let Some(container) = extract_raw_element(xml, "hyperlinks") else {
        return Vec::new();
    };
    let mut out = Vec::new();
    let mut search_from = 0;
    while let Some((tag_start, tag_close_rel, full_name)) =
        find_next_open_tag(&container, search_from)
    {
        if full_name.rsplit(':').next().unwrap_or(full_name) != "hyperlink" {
            search_from = tag_start + 1;
            continue;
        }
        let name_end = tag_start + 1 + full_name.len();
        let start_tag_end = name_end + tag_close_rel + 1;
        let attrs = parse_attrs(&container[name_end..name_end + tag_close_rel]);
        let has_rid = attr_get(&attrs, "id").is_some();
        if !has_rid || include_relationship_backed {
            out.push(container[tag_start..start_tag_end].to_string());
        }
        search_from = start_tag_end;
    }
    out
}

/// Extracts each `<definedName ...>value</definedName>` child inside `xml`'s
/// `<definedNames>...</definedNames>` container, as `(whole_element, (text_start, text_end))`
/// pairs -- `text_start`/`text_end` are byte offsets INTO `whole_element` bounding just the
/// inner value, so a caller rewriting that value can splice it back in via
/// `format!("{}{}{}", &el[..text_start], new_value, &el[text_end..])` without touching the
/// element's own attributes (`name`, `localSheetId`, `hidden`, ...). Empty if `<definedNames>`
/// is absent or has no `<definedName>` children. Unlike `extract_hyperlinks`'s `<hyperlink>`
/// (always self-closing per the real `CT_Hyperlink` XSD), `<definedName>`'s content is a
/// required `ST_Formula` string (`CT_DefinedName`, never `minOccurs="0"`) -- a self-closing
/// `<definedName/>` is invalid but handled defensively anyway, with an empty text span at the
/// end of its own opening tag, matching this reader's general "don't crash on malformed input"
/// posture; a `<definedName>` missing its closing tag stops the scan rather than misparsing
/// whatever XML happens to follow.
pub(crate) fn extract_defined_name_elements(xml: &str) -> Vec<(String, (usize, usize))> {
    let Some(container) = extract_raw_element(xml, "definedNames") else {
        return Vec::new();
    };
    let mut out = Vec::new();
    let mut search_from = 0;
    while let Some((tag_start, tag_close_rel, full_name)) =
        find_next_open_tag(&container, search_from)
    {
        if full_name.rsplit(':').next().unwrap_or(full_name) != "definedName" {
            search_from = tag_start + 1;
            continue;
        }
        let name_end = tag_start + 1 + full_name.len();
        let start_tag_end = name_end + tag_close_rel + 1;
        let self_closing = container[name_end..name_end + tag_close_rel]
            .trim_end()
            .ends_with('/');
        if self_closing {
            let el = container[tag_start..start_tag_end].to_string();
            let end = el.len();
            out.push((el, (end, end)));
            search_from = start_tag_end;
            continue;
        }
        let close_tag = format!("</{}>", full_name);
        let Some(end_rel) = container[start_tag_end..].find(&close_tag) else {
            break;
        };
        let text_end = start_tag_end + end_rel;
        let end = text_end + close_tag.len();
        out.push((
            container[tag_start..end].to_string(),
            (start_tag_end - tag_start, text_end - tag_start),
        ));
        search_from = end;
    }
    out
}

/// True iff `element_xml`'s own root tag (as returned by `extract_raw_element`) carries an
/// `r:id` attribute. `<pageSetup>` can: it then names a `printerSettings` part, and is only
/// restored when the sheet's `.rels` survived.
pub(crate) fn root_tag_has_rid(element_xml: &str) -> bool {
    let Some((tag_start, tag_close_rel, full_name)) = find_next_open_tag(element_xml, 0) else {
        return false;
    };
    let name_end = tag_start + 1 + full_name.len();
    let attrs = parse_attrs(&element_xml[name_end..name_end + tag_close_rel]);
    attr_get(&attrs, "id").is_some()
}
