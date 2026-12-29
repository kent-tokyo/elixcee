//! Style parsing and style XML edits.

use super::*;

/// `xl/styles.xml` projection used by the read bridge. Number formats and cellXf indices
/// feed the oracle-compatible `.w`/`.z` path; the bounded `cell_styles` and `dxf_styles`
/// projections carry common visual properties to the JS writer. Unsupported theme,
/// protection, named-style, and advanced border properties remain intentionally omitted.
#[derive(Default)]
pub(super) struct XlsxStyles {
    /// Custom `<numFmt numFmtId="N" formatCode="...">` definitions — see
    /// `BufferWorkbook::number_formats`.
    pub(super) number_formats: HashMap<u32, String>,
    /// `<cellXfs><xf numFmtId="N".../></cellXfs>` entries in document order — a cell's
    /// `s="N"` attribute is a 0-based index into this Vec (`None` when an `<xf>` has no
    /// `numFmtId` attribute at all, matching the oracle's own `cf.numFmtId != null` check).
    pub(super) cell_xfs: Vec<Option<u32>>,
    /// Common differential formats used by the bounded conditional-format projection.
    pub(super) dxf_styles: Vec<ConditionalFormatStyle>,
    pub(super) cell_styles: Vec<CellStyleDef>,
}

pub(super) fn xlsx_dxf_style(xml: &str) -> ConditionalFormatStyle {
    let mut style = ConditionalFormatStyle {
        bold: false,
        italic: false,
        underline: false,
        font_color: None,
        fill_color: None,
    };
    let mut in_font = false;
    let mut in_pattern_fill = false;
    let mut iter = XmlIter::new(xml);
    while let Some(ev) = iter.next_ev() {
        match ev {
            Ev::Open(tag, attrs) | Ev::SelfClose(tag, attrs) => match tag.split(':').next_back() {
                Some("font") => in_font = true,
                Some("b") => style.bold = true,
                Some("i") => style.italic = true,
                Some("u") => style.underline = true,
                Some("patternFill") => in_pattern_fill = true,
                Some("color") if style.font_color.is_none() && in_font => {
                    style.font_color = attr_get(&attrs, "rgb").map(str::to_string);
                }
                Some("fgColor") | Some("bgColor")
                    if in_pattern_fill && style.fill_color.is_none() =>
                {
                    style.fill_color = attr_get(&attrs, "rgb").map(str::to_string);
                }
                _ => {}
            },
            Ev::Close(tag) => match tag.split(':').next_back() {
                Some("font") => in_font = false,
                Some("patternFill") => in_pattern_fill = false,
                _ => {}
            },
            _ => {}
        }
    }
    style
}

/// A value from a shared record that goes into every `<xf>` using it. Real
/// values are short (`FF0000FF`, `thin`); a long one is dropped so a small
/// file cannot multiply it into gigabytes.
pub(super) fn shared_style_value(value: Option<String>) -> Option<String> {
    value.filter(|v| v.len() <= 64)
}

/// The `<font>`, `<fill>` and `<border>` records of `styles.xml` are parsed
/// once each. Many `<xf>` entries share one record, and parsing it again for
/// every entry made the cost the product of the two counts (calamine #782
/// is the same shape).
pub(super) fn xlsx_font_record(xml: &str) -> CellStyleDef {
    let font = xlsx_dxf_style(xml);
    CellStyleDef {
        bold: font.bold,
        italic: font.italic,
        underline: font.underline,
        font_color: shared_style_value(font.font_color),
        ..CellStyleDef::default()
    }
}

pub(super) fn xlsx_fill_record(xml: &str) -> CellStyleDef {
    CellStyleDef {
        fill_color: shared_style_value(xlsx_dxf_style(xml).fill_color),
        ..CellStyleDef::default()
    }
}

pub(super) fn xlsx_border_record(border_xml: &str) -> CellStyleDef {
    let mut style = CellStyleDef::default();
    let mut iter = XmlIter::new(border_xml);
    let mut active_side: Option<&str> = None;
    while let Some(ev) = iter.next_ev() {
        match ev {
            Ev::Open(tag, attrs) | Ev::SelfClose(tag, attrs) => match tag.split(':').next_back() {
                Some(side @ ("bottom" | "left" | "right" | "top")) => {
                    active_side = Some(side);
                    let value = shared_style_value(attr_get(&attrs, "style").map(str::to_string));
                    match side {
                        "bottom" => style.border_bottom = value,
                        "left" => style.border_left = value,
                        "right" => style.border_right = value,
                        "top" => style.border_top = value,
                        _ => {}
                    }
                }
                Some("color") if active_side.is_some() => {
                    let value = shared_style_value(attr_get(&attrs, "rgb").map(str::to_string));
                    match active_side {
                        Some("bottom") => style.border_bottom_color = value,
                        Some("left") => style.border_left_color = value,
                        Some("right") => style.border_right_color = value,
                        Some("top") => style.border_top_color = value,
                        _ => {}
                    }
                }
                _ => {}
            },
            Ev::Close(tag) => {
                if let Some("bottom" | "left" | "right" | "top") = tag.split(':').next_back() {
                    active_side = None;
                }
            }
            _ => {}
        }
    }
    style
}

pub(super) fn xlsx_cell_style(
    xml: &str,
    fonts: &[CellStyleDef],
    fills: &[CellStyleDef],
    borders: &[CellStyleDef],
) -> CellStyleDef {
    let mut style = CellStyleDef::default();
    let mut font_id = None;
    let mut fill_id = None;
    let mut border_id = None;
    let mut iter = XmlIter::new(xml);
    while let Some(ev) = iter.next_ev() {
        match ev {
            Ev::Open(tag, attrs) | Ev::SelfClose(tag, attrs) => match tag.split(':').next_back() {
                Some("xf") => {
                    font_id = attr_get(&attrs, "fontId").and_then(|v| v.parse::<usize>().ok());
                    fill_id = attr_get(&attrs, "fillId").and_then(|v| v.parse::<usize>().ok());
                    border_id = attr_get(&attrs, "borderId").and_then(|v| v.parse::<usize>().ok());
                }
                Some("alignment") => {
                    style.horizontal = attr_get(&attrs, "horizontal").map(str::to_string);
                    style.vertical = attr_get(&attrs, "vertical").map(str::to_string);
                    style.wrap_text = attr_get(&attrs, "wrapText").map(|v| v == "1" || v == "true");
                }
                _ => {}
            },
            _ => {}
        }
    }
    if let Some(font) = font_id.and_then(|id| fonts.get(id)) {
        style.bold = font.bold;
        style.italic = font.italic;
        style.underline = font.underline;
        style.font_color = font.font_color.clone();
    }
    if let Some(fill) = fill_id.and_then(|id| fills.get(id)) {
        style.fill_color = fill.fill_color.clone();
    }
    if let Some(border) = border_id.and_then(|id| borders.get(id)) {
        let b = border;
        style.border_bottom = b.border_bottom.clone();
        style.border_left = b.border_left.clone();
        style.border_right = b.border_right.clone();
        style.border_top = b.border_top.clone();
        style.border_bottom_color = b.border_bottom_color.clone();
        style.border_left_color = b.border_left_color.clone();
        style.border_right_color = b.border_right_color.clone();
        style.border_top_color = b.border_top_color.clone();
    }
    style
}

pub(super) fn xlsx_styles(xml: &str) -> XlsxStyles {
    let mut iter = XmlIter::new(xml);
    let mut number_formats: HashMap<u32, String> = HashMap::new();
    let mut cell_xfs: Vec<Option<u32>> = Vec::new();
    let dxf_styles = extract_records(xml, "dxfs", "dxf")
        .iter()
        .map(|span| xlsx_dxf_style(span))
        .collect();
    let fonts: Vec<_> = extract_records(xml, "fonts", "font")
        .iter()
        .map(|span| xlsx_font_record(span))
        .collect();
    let fills: Vec<_> = extract_records(xml, "fills", "fill")
        .iter()
        .map(|span| xlsx_fill_record(span))
        .collect();
    let borders: Vec<_> = extract_records(xml, "borders", "border")
        .iter()
        .map(|span| xlsx_border_record(span))
        .collect();
    let cell_styles = extract_records(xml, "cellXfs", "xf")
        .iter()
        .map(|span| xlsx_cell_style(span, &fonts, &fills, &borders))
        .collect();
    let mut in_cell_xfs = false;

    while let Some(ev) = iter.next_ev() {
        match &ev {
            Ev::Open(tag, attrs) | Ev::SelfClose(tag, attrs) => {
                let local = tag.split(':').next_back().unwrap_or(tag);
                match local {
                    "numFmt" => {
                        if let (Some(id), Some(code)) = (
                            attr_get(attrs, "numFmtId").and_then(|s| s.parse::<u32>().ok()),
                            attr_get(attrs, "formatCode"),
                        ) {
                            number_formats.insert(id, code.to_string());
                        }
                    }
                    // A self-closing <cellXfs/> (zero entries) never produces a matching
                    // Close event — only an actual Open sets in_cell_xfs, mirroring how
                    // xlsx_sheet_cells already guards <f/>.
                    "cellXfs" if matches!(ev, Ev::Open(_, _)) => {
                        in_cell_xfs = true;
                    }
                    "xf" if in_cell_xfs => {
                        cell_xfs
                            .push(attr_get(attrs, "numFmtId").and_then(|s| s.parse::<u32>().ok()));
                    }
                    _ => {}
                }
            }
            Ev::Close(tag) => {
                if tag.split(':').next_back() == Some("cellXfs") {
                    in_cell_xfs = false;
                }
            }
            Ev::Text(_) => {}
        }
    }
    XlsxStyles {
        number_formats,
        cell_xfs,
        dxf_styles,
        cell_styles,
    }
}

/// ECMA-376 Part 1 §18.8.30's built-in `numFmtId` -> format-code table (ids 0-49; 23-36
/// are reserved for legacy international formats the spec itself never assigns a code
/// to, and are omitted here the same way -- not a gap this reader introduced). A fixed,
/// published constant, unlike this project's usual "no writer code until a real fixture
/// shows the shape" rule for OOXML structural elements: there's nothing to discover here,
/// every real `.xlsx`/`.xlsm` producer uses these exact ids for these exact meanings.
pub(super) const BUILTIN_NUMBER_FORMATS: &[(u32, &str)] = &[
    (0, "General"),
    (1, "0"),
    (2, "0.00"),
    (3, "#,##0"),
    (4, "#,##0.00"),
    (5, "$#,##0;($#,##0)"),
    (6, "$#,##0;[Red]($#,##0)"),
    (7, "$#,##0.00;($#,##0.00)"),
    (8, "$#,##0.00;[Red]($#,##0.00)"),
    (9, "0%"),
    (10, "0.00%"),
    (11, "0.00E+00"),
    (12, "# ?/?"),
    (13, "# ??/??"),
    (14, "m/d/yyyy"),
    (15, "d-mmm-yy"),
    (16, "d-mmm"),
    (17, "mmm-yy"),
    (18, "h:mm AM/PM"),
    (19, "h:mm:ss AM/PM"),
    (20, "h:mm"),
    (21, "h:mm:ss"),
    (22, "m/d/yyyy h:mm"),
    (37, "#,##0 ;(#,##0)"),
    (38, "#,##0 ;[Red](#,##0)"),
    (39, "#,##0.00;(#,##0.00)"),
    (40, "#,##0.00;[Red](#,##0.00)"),
    (41, "_(* #,##0_);_(* (#,##0);_(* \"-\"_);_(@_)"),
    (42, "_($* #,##0_);_($* (#,##0);_($* \"-\"_);_(@_)"),
    (43, "_(* #,##0.00_);_(* (#,##0.00);_(* \"-\"??_);_(@_)"),
    (44, "_($* #,##0.00_);_($* (#,##0.00);_($* \"-\"??_);_(@_)"),
    (45, "mm:ss"),
    (46, "[h]:mm:ss"),
    (47, "mm:ss.0"),
    (48, "##0.0E+0"),
    (49, "@"),
];

/// Resolves a `numFmtId` to its format-code string -- a workbook-level custom
/// `<numFmt formatCode="...">` definition first (an id can only mean one thing in a
/// given file, but a custom entry is the file's own explicit statement of what an id
/// means, so it takes priority over the built-in table on the vanishingly rare chance
/// both exist for the same id), falling back to `BUILTIN_NUMBER_FORMATS`. `None` for
/// numFmtId 0 (General -- nothing to report) or any other id neither source defines.
pub(super) fn resolve_number_format(
    num_fmt_id: u32,
    custom_formats: &HashMap<u32, String>,
) -> Option<String> {
    if let Some(code) = custom_formats.get(&num_fmt_id) {
        return Some(code.clone());
    }
    if num_fmt_id == 0 {
        return None;
    }
    BUILTIN_NUMBER_FORMATS
        .iter()
        .find(|(id, _)| *id == num_fmt_id)
        .map(|(_, code)| code.to_string())
}

/// `xl/styles.xml`'s custom `<numFmt numFmtId="N" formatCode="...">` definitions --
/// `xlsx_styles`'s own `number_formats` field, exposed narrowly (not the whole
/// read-only-shaped `XlsxStyles` struct) for `set_number_format`'s write-direction lookup
/// (`resolve_number_format_id` below).
pub(crate) fn custom_number_formats(xml: &str) -> HashMap<u32, String> {
    xlsx_styles(xml).number_formats
}

/// A target format-code string resolves to either an id some existing record (built-in or
/// this file's own custom `<numFmt>`) already means, or a brand-new custom id this file
/// has never used before.
pub(crate) enum ResolvedNumFmt {
    Existing(u32),
    New(u32),
}

/// Inverts `resolve_number_format`: given a target format-code string, finds the
/// `numFmtId` that already means it (checking the file's own custom definitions first,
/// then the built-in 0-49 table -- matching `resolve_number_format`'s own priority), or
/// mints the next free custom id (ECMA-376 §18.8.30: ids 0-163 are reserved/built-in:
/// starts at 164, or one past the highest custom id this file already defines).
pub(crate) fn resolve_number_format_id(
    format_code: &str,
    custom_formats: &HashMap<u32, String>,
) -> ResolvedNumFmt {
    if let Some((&id, _)) = custom_formats
        .iter()
        .find(|(_, code)| code.as_str() == format_code)
    {
        return ResolvedNumFmt::Existing(id);
    }
    if let Some((id, _)) = BUILTIN_NUMBER_FORMATS
        .iter()
        .find(|(_, code)| *code == format_code)
    {
        return ResolvedNumFmt::Existing(*id);
    }
    let next = custom_formats
        .keys()
        .copied()
        .max()
        .map_or(164, |m| m.max(163) + 1);
    ResolvedNumFmt::New(next)
}

/// Extracts the raw, byte-for-byte `<record .../>`/`<record>...</record>` spans directly
/// inside `xml`'s `<container>...</container>` element, in document order. Generalized
/// from 0.15.0-A's `set_number_format`-only `extract_cell_xfs` (kept below as a thin
/// wrapper for its own call sites/tests) once 0.15.0-B's font/fill/border needed the exact
/// same extraction shape for `<fonts>`/`<fills>`/`<borders>` -- real duplication removed,
/// not a speculative generalization. Handles both self-closing and child-bearing forms
/// (matching `extract_defined_name_elements`'s approach). Empty if `container` is absent
/// or has no `record` children.
pub(crate) fn extract_records(xml: &str, container: &str, record: &str) -> Vec<String> {
    let Some(container_span) = extract_raw_element(xml, container) else {
        return Vec::new();
    };
    let mut out = Vec::new();
    let mut search_from = 0;
    while let Some((tag_start, tag_close_rel, full_name)) =
        find_next_open_tag(&container_span, search_from)
    {
        if full_name.rsplit(':').next().unwrap_or(full_name) != record {
            search_from = tag_start + 1;
            continue;
        }
        let name_end = tag_start + 1 + full_name.len();
        let start_tag_end = name_end + tag_close_rel + 1;
        let self_closing = container_span[name_end..name_end + tag_close_rel]
            .trim_end()
            .ends_with('/');
        if self_closing {
            out.push(container_span[tag_start..start_tag_end].to_string());
            search_from = start_tag_end;
            continue;
        }
        let close_tag = format!("</{}>", full_name);
        let Some(end_rel) = container_span[start_tag_end..].find(&close_tag) else {
            break;
        };
        let end = start_tag_end + end_rel + close_tag.len();
        out.push(container_span[tag_start..end].to_string());
        search_from = end;
    }
    out
}

/// `extract_records(xml, "cellXfs", "xf")` -- a cell's `s="N"` is a 0-based index into
/// this list. Named/kept separately from `extract_records` since every 0.15.0-A call site
/// already spells this name.
pub(crate) fn extract_cell_xfs(xml: &str) -> Vec<String> {
    extract_records(xml, "cellXfs", "xf")
}

/// Looks up `name`'s `xfId` from `xml`'s `<cellStyles>` element (0.15.0-C1 named-style
/// apply) -- `<cellStyle name="..." xfId="N" .../>` entries, matched by exact name.
/// `xfId` is a 0-based index into `<cellStyleXfs>`, a second style table parallel to (but
/// never confused with) `<cellXfs>`. `None` if `<cellStyles>` is absent or has no entry
/// with this name.
pub(crate) fn named_style_xf_id(xml: &str, name: &str) -> Option<u32> {
    extract_records(xml, "cellStyles", "cellStyle")
        .iter()
        .find_map(|span| {
            let (tag_start, tag_close_rel, full_name) = find_next_open_tag(span, 0)?;
            let name_end = tag_start + 1 + full_name.len();
            let raw_attrs = &span[name_end..name_end + tag_close_rel];
            let attrs_str = raw_attrs.trim_end().strip_suffix('/').unwrap_or(raw_attrs);
            let attrs = parse_attrs(attrs_str);
            if attr_get(&attrs, "name") != Some(name) {
                return None;
            }
            attr_get(&attrs, "xfId").and_then(|v| v.parse().ok())
        })
}

/// Clones `span` (any self-closing-or-not element span, e.g. from `extract_records`) with
/// `attr_name` set to `attr_value` -- added if absent, replaced if present -- and every
/// OTHER attribute and child element preserved verbatim. This is 0.15.0-A/B's shared core
/// safety primitive: it never needs to understand what any other attribute or child means,
/// only copy it into the new record unchanged. Generalized from 0.15.0-A's
/// `numFmtId`-only `with_num_fmt_id` (kept below as a thin wrapper) once 0.15.0-B needed
/// the identical shape for `fontId`/`fillId`/`borderId`/`applyFont`/`applyFill`/
/// `applyBorder`/`applyAlignment`/`applyProtection`/alignment's and protection's own
/// attributes.
pub(crate) fn with_attr(span: &str, attr_name: &str, attr_value: &str) -> String {
    let Some((tag_start, tag_close_rel, full_name)) = find_next_open_tag(span, 0) else {
        return span.to_string();
    };
    let name_end = tag_start + 1 + full_name.len();
    let tag_close_abs = name_end + tag_close_rel;
    let raw_attrs = &span[name_end..tag_close_abs];
    let self_closing = raw_attrs.trim_end().ends_with('/');
    let attrs_str = if self_closing {
        raw_attrs.trim_end().strip_suffix('/').unwrap_or(raw_attrs)
    } else {
        raw_attrs
    };
    let mut new_attrs = String::new();
    for a in parse_attrs(attrs_str) {
        if a.name.rsplit(':').next() == Some(attr_name) {
            continue;
        }
        new_attrs.push(' ');
        new_attrs.push_str(a.name);
        new_attrs.push_str("=\"");
        new_attrs.push_str(&crate::xml_escape(&a.value));
        new_attrs.push('"');
    }
    new_attrs.push_str(&format!(
        " {attr_name}=\"{}\"",
        crate::xml_escape(attr_value)
    ));
    if self_closing {
        format!("<{full_name}{new_attrs}/>")
    } else {
        format!("<{full_name}{new_attrs}{}", &span[tag_close_abs..])
    }
}

/// Reads `attr_name` off `span`'s own opening tag as a `u32`, defaulting to 0 when absent
/// or unparseable -- matching this codebase's existing "index 0 is the implicit default"
/// convention for `fontId`/`fillId`/`borderId` (a bare `<xf/>` with no explicit pointer
/// means "the first/default record", same as a cell with no `s="N"` meaning style index 0).
pub(crate) fn span_attr_u32(span: &str, attr_name: &str) -> u32 {
    let Some((tag_start, tag_close_rel, full_name)) = find_next_open_tag(span, 0) else {
        return 0;
    };
    let name_end = tag_start + 1 + full_name.len();
    let raw_attrs = &span[name_end..name_end + tag_close_rel];
    let attrs_str = raw_attrs.trim_end().strip_suffix('/').unwrap_or(raw_attrs);
    attr_get(&parse_attrs(attrs_str), attr_name)
        .and_then(|v| v.parse().ok())
        .unwrap_or(0)
}

pub(crate) fn with_num_fmt_id(xf_span: &str, new_id: u32) -> String {
    with_attr(xf_span, "numFmtId", &new_id.to_string())
}

/// Clones `parent_span` with its `child_tag` child upserted: `Some(new_child)` replaces an
/// existing `child_tag` child (found via `extract_raw_element`, so `child_tag` must not
/// self-nest -- true for every 0.15.0-B target) or appends one at the very end if absent
/// (promoting a self-closing parent to an open/close pair when a child must be added where
/// none exists); `None` removes an existing `child_tag` child if present, a no-op
/// otherwise. Order among siblings is not schema-significant here -- CT_Font's
/// `EG_FontProperty` is an unordered choice group, confirmed empirically: a real
/// `openpyxl`-authored file emits two different fonts with two different child orders in
/// the same `styleSheet` and reopens fine either way. Use `with_ordered_child` instead for
/// a genuinely order-significant sequence (`<border>`'s sides, `<xf>`'s
/// alignment/protection).
pub(crate) fn with_child(parent_span: &str, child_tag: &str, new_child: Option<&str>) -> String {
    let existing = extract_raw_element(parent_span, child_tag);
    match (new_child, existing) {
        (Some(new_child), Some(old)) => parent_span.replacen(old.as_str(), new_child, 1),
        (Some(new_child), None) => insert_before_close(parent_span, new_child),
        (None, Some(old)) => parent_span.replacen(&old, "", 1),
        (None, None) => parent_span.to_string(),
    }
}

/// Same upsert/remove semantics as `with_child`, but a freshly-inserted child is placed at
/// its correct position among `order` (which must list every sibling this codebase ever
/// writes for this parent, in real schema sequence order) rather than always last --
/// `<border>`'s `left/right/top/bottom/diagonal` and `<xf>`'s `alignment`/`protection` are
/// both genuine ordered `xsd:sequence`s (unlike `<font>`'s children, see `with_child`).
/// Replacing an EXISTING child keeps its current position unchanged (already correct).
pub(crate) fn with_ordered_child(
    parent_span: &str,
    child_tag: &str,
    order: &[&str],
    new_child: Option<&str>,
) -> String {
    let existing = extract_raw_element(parent_span, child_tag);
    let Some(new_child) = new_child else {
        return match existing {
            Some(old) => parent_span.replacen(&old, "", 1),
            None => parent_span.to_string(),
        };
    };
    if let Some(old) = &existing {
        return parent_span.replacen(old.as_str(), new_child, 1);
    }
    if let Some(pos) = order.iter().position(|s| *s == child_tag) {
        for later in &order[pos + 1..] {
            if let Some(later_span) = extract_raw_element(parent_span, later) {
                return parent_span.replacen(
                    later_span.as_str(),
                    &format!("{new_child}{later_span}"),
                    1,
                );
            }
        }
    }
    insert_before_close(parent_span, new_child)
}

/// Inserts `new_child` as the last child of `parent_span`, promoting a self-closing
/// element (`<font/>`) to an open/close pair (`<font>{new_child}</font>`) when it has no
/// children yet, or splicing just before the existing closing tag otherwise. Shared tail
/// of `with_child`/`with_ordered_child`'s insert-when-absent case. Also reused directly by
/// `save_xlsx_impl` (0.16.0-A3) to insert a new `<Relationship>` into an existing worksheet
/// `.rels` document before its `</Relationships>` close -- `find_next_open_tag` already
/// skips the leading `<?xml ...?>` declaration, so passing a whole `.rels` document (not
/// just an inner element span) works unchanged.
pub(crate) fn insert_before_close(parent_span: &str, new_child: &str) -> String {
    let Some((tag_start, tag_close_rel, full_name)) = find_next_open_tag(parent_span, 0) else {
        return parent_span.to_string();
    };
    let name_end = tag_start + 1 + full_name.len();
    let tag_close_abs = name_end + tag_close_rel;
    let self_closing = parent_span[name_end..tag_close_abs]
        .trim_end()
        .ends_with('/');
    if self_closing {
        let attrs = parent_span[name_end..tag_close_abs].trim_end();
        let attrs = attrs.strip_suffix('/').unwrap_or(attrs);
        format!("<{full_name}{attrs}>{new_child}</{full_name}>")
    } else {
        let close_tag = format!("</{full_name}>");
        match parent_span.rfind(&close_tag) {
            Some(pos) => format!(
                "{}{}{}",
                &parent_span[..pos],
                new_child,
                &parent_span[pos..]
            ),
            None => parent_span.to_string(),
        }
    }
}

/// CT_Border's real, order-significant side sequence -- see `with_ordered_child`.
pub(crate) const BORDER_SIDE_ORDER: [&str; 5] = ["left", "right", "top", "bottom", "diagonal"];
/// CT_Xf's real, order-significant `(alignment?, protection?, extLst?)` sequence (this
/// codebase never writes `extLst`) -- see `with_ordered_child`.
pub(crate) const XF_CHILD_ORDER: [&str; 2] = ["alignment", "protection"];

/// 0.15.0-B `font={...}` request -- `None` on any field means "leave this property
/// exactly as the cell's current font already has it," matching `set_number_format`'s own
/// "only touch what was asked" contract. Booleans are written as an explicit
/// `val="1"`/`val="0"` on their own child element rather than relying on
/// presence-means-true/absence-means-false -- confirmed against a real `openpyxl`-authored
/// file that a genuine Excel-ecosystem writer already does this (`<b val="1"/>`, not a bare
/// `<b/>`), and `CT_BooleanProperty`'s own `val` attribute supports both explicit forms, so
/// this is not a deviation from real-world convention, just the simpler of two valid ones
/// (no separate "remove to mean false" logic needed).
#[derive(Debug, Clone, Default, PartialEq)]
pub struct FontEdit {
    pub bold: Option<bool>,
    pub italic: Option<bool>,
    pub underline: Option<bool>,
    pub strike: Option<bool>,
    pub size: Option<f64>,
    /// Already-normalized 8-hex-digit ARGB (`"FFRRGGBB"`) -- normalization from a
    /// caller-supplied 6-digit RGB happens at the Python-API boundary (`src/lib.rs`), not
    /// here; this module only ever emits exactly what it's given.
    pub color_argb: Option<String>,
    pub name: Option<String>,
}

impl FontEdit {
    /// Merges `other`'s explicitly-set (`Some`) fields onto `self`, leaving whatever
    /// `other` left `None` untouched -- used when a cell already has a pending
    /// `set_style(font=...)` edit and a later call, before the same save, sets more font
    /// properties, so the earlier ones aren't lost (`Vm::pending_style_attrs`'s own
    /// merge-not-overwrite contract).
    pub(crate) fn merge_from(&mut self, other: &FontEdit) {
        if other.bold.is_some() {
            self.bold = other.bold;
        }
        if other.italic.is_some() {
            self.italic = other.italic;
        }
        if other.underline.is_some() {
            self.underline = other.underline;
        }
        if other.strike.is_some() {
            self.strike = other.strike;
        }
        if other.size.is_some() {
            self.size = other.size;
        }
        if other.color_argb.is_some() {
            self.color_argb = other.color_argb.clone();
        }
        if other.name.is_some() {
            self.name = other.name.clone();
        }
    }
}

/// CT_Font's real child sequence, restricted to the properties `FontEdit` supports (order
/// among these is not schema-significant, see `with_child`, but a consistent order is
/// still used for freshly-appended children rather than an arbitrary one).
pub(super) const FONT_CHILD_ORDER: [&str; 7] = ["name", "b", "i", "strike", "color", "sz", "u"];

/// Clones `font_span` (from `extract_records(xml, "fonts", "font")`) with `edit` applied --
/// every property `edit` leaves as `None` is preserved on the cloned record exactly as it
/// was (0.15.0's "preserve unknown style attributes" safety requirement: cloning
/// `fixture4`'s real in-use hyperlink font while only setting `bold` must keep its
/// existing `<u/>`/`<color theme="10"/>`/`<name>`/`<sz>` untouched).
pub(crate) fn with_font_edit(font_span: &str, edit: &FontEdit) -> String {
    let mut out = font_span.to_string();
    if let Some(b) = edit.bold {
        out = with_child(
            &out,
            "b",
            Some(&format!("<b val=\"{}\"/>", if b { 1 } else { 0 })),
        );
    }
    if let Some(i) = edit.italic {
        out = with_child(
            &out,
            "i",
            Some(&format!("<i val=\"{}\"/>", if i { 1 } else { 0 })),
        );
    }
    if let Some(u) = edit.underline {
        out = with_child(
            &out,
            "u",
            Some(if u {
                "<u val=\"single\"/>"
            } else {
                "<u val=\"none\"/>"
            }),
        );
    }
    if let Some(s) = edit.strike {
        out = with_child(
            &out,
            "strike",
            Some(&format!("<strike val=\"{}\"/>", if s { 1 } else { 0 })),
        );
    }
    if let Some(sz) = edit.size {
        out = with_child(&out, "sz", Some(&format!("<sz val=\"{sz}\"/>")));
    }
    if let Some(color) = &edit.color_argb {
        out = with_child(
            &out,
            "color",
            Some(&format!("<color rgb=\"{}\"/>", crate::xml_escape(color))),
        );
    }
    if let Some(name) = &edit.name {
        out = with_child(
            &out,
            "name",
            Some(&format!("<name val=\"{}\"/>", crate::xml_escape(name))),
        );
    }
    let _ = &FONT_CHILD_ORDER; // documents the intended order; with_child always appends last (order-insignificant here).
    out
}

/// Builds a brand-new `<fill>...</fill>` for a solid color -- 0.15.0-B deliberately
/// REPLACES the whole record rather than merging (unlike font/border), since "set this
/// cell's fill to solid color X" is a wholesale pattern-type change in real Excel's own
/// UI, not a patch onto whatever pattern/gradient existed before. `bgColor
/// indexed="64"` is the real, well-known Excel sentinel for "no second color" on a solid
/// fill -- `fgColor` is the one visible color; a caller-supplied single color naturally
/// maps to `fgColor` alone, matching how Excel's own single-color fill picker writes this
/// shape. `color_argb` is already-normalized 8-hex-digit ARGB, same convention as
/// `FontEdit::color_argb`.
/// `FillEdit::color_argb` value that removes a cell's fill
/// (`Interior.ColorIndex = xlNone`).
pub(crate) const NO_FILL: &str = "none";

pub(crate) fn build_solid_fill(color_argb: &str) -> String {
    if color_argb == NO_FILL {
        return "<fill><patternFill patternType=\"none\"/></fill>".to_string();
    }
    format!(
        "<fill><patternFill patternType=\"solid\"><fgColor rgb=\"{}\"/><bgColor indexed=\"64\"/></patternFill></fill>",
        crate::xml_escape(color_argb)
    )
}

/// One `<border>` side (`<left>`/`<right>`/`<top>`/`<bottom>`/`<diagonal>`) -- `None`
/// fields preserve the side exactly as it already was, same "only touch what was asked"
/// contract as `FontEdit`.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct BorderSideEdit {
    pub style: Option<String>,
    pub color_argb: Option<String>,
}

/// 0.15.0-B `border={...}` request -- each side is independently optional; a side left
/// `None` is preserved on the cloned `<border>` record exactly as it was.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct BorderEdit {
    pub left: Option<BorderSideEdit>,
    pub right: Option<BorderSideEdit>,
    pub top: Option<BorderSideEdit>,
    pub bottom: Option<BorderSideEdit>,
    pub diagonal: Option<BorderSideEdit>,
}

impl BorderEdit {
    /// Merges `other`'s explicitly-set sides onto `self` -- a whole side (style + color
    /// together) is the merge unit, matching `with_border_edit`'s own per-side
    /// granularity. See `FontEdit::merge_from` for why this exists.
    pub(crate) fn merge_from(&mut self, other: &BorderEdit) {
        if other.left.is_some() {
            self.left = other.left.clone();
        }
        if other.right.is_some() {
            self.right = other.right.clone();
        }
        if other.top.is_some() {
            self.top = other.top.clone();
        }
        if other.bottom.is_some() {
            self.bottom = other.bottom.clone();
        }
        if other.diagonal.is_some() {
            self.diagonal = other.diagonal.clone();
        }
    }
}

pub(super) fn build_border_side_span(tag: &str, side: &BorderSideEdit) -> String {
    let style_attr = side
        .style
        .as_ref()
        .map(|s| format!(" style=\"{}\"", crate::xml_escape(s)))
        .unwrap_or_default();
    match &side.color_argb {
        Some(color) => format!(
            "<{tag}{style_attr}><color rgb=\"{}\"/></{tag}>",
            crate::xml_escape(color)
        ),
        None if style_attr.is_empty() => format!("<{tag}/>"),
        None => format!("<{tag}{style_attr}/>"),
    }
}

/// Clones `border_span` (from `extract_records(xml, "borders", "border")`) with `edit`
/// applied -- each requested side replaces (or inserts, at its correct schema position via
/// `with_ordered_child`/`BORDER_SIDE_ORDER`) that side's span; every other side, present or
/// absent, is preserved exactly as it was.
pub(crate) fn with_border_edit(border_span: &str, edit: &BorderEdit) -> String {
    let mut out = border_span.to_string();
    if let Some(side) = &edit.left {
        out = with_ordered_child(
            &out,
            "left",
            &BORDER_SIDE_ORDER,
            Some(&build_border_side_span("left", side)),
        );
    }
    if let Some(side) = &edit.right {
        out = with_ordered_child(
            &out,
            "right",
            &BORDER_SIDE_ORDER,
            Some(&build_border_side_span("right", side)),
        );
    }
    if let Some(side) = &edit.top {
        out = with_ordered_child(
            &out,
            "top",
            &BORDER_SIDE_ORDER,
            Some(&build_border_side_span("top", side)),
        );
    }
    if let Some(side) = &edit.bottom {
        out = with_ordered_child(
            &out,
            "bottom",
            &BORDER_SIDE_ORDER,
            Some(&build_border_side_span("bottom", side)),
        );
    }
    if let Some(side) = &edit.diagonal {
        out = with_ordered_child(
            &out,
            "diagonal",
            &BORDER_SIDE_ORDER,
            Some(&build_border_side_span("diagonal", side)),
        );
    }
    out
}

/// 0.15.0-B `alignment={...}` request -- `None` fields preserve the cell's existing
/// `<alignment>` attributes exactly (every real fixture in this project already carries
/// `vertical="center"` on every `<xf>`; replacing wholesale instead of merging would
/// silently drop it, a real "preserve unknown attributes" violation).
#[derive(Debug, Clone, Default, PartialEq)]
pub struct AlignmentEdit {
    pub horizontal: Option<String>,
    pub vertical: Option<String>,
    pub wrap_text: Option<bool>,
    pub indent: Option<u32>,
}

impl AlignmentEdit {
    /// See `FontEdit::merge_from`.
    pub(crate) fn merge_from(&mut self, other: &AlignmentEdit) {
        if other.horizontal.is_some() {
            self.horizontal = other.horizontal.clone();
        }
        if other.vertical.is_some() {
            self.vertical = other.vertical.clone();
        }
        if other.wrap_text.is_some() {
            self.wrap_text = other.wrap_text;
        }
        if other.indent.is_some() {
            self.indent = other.indent;
        }
    }
}

/// 0.15.0-B `protection={...}` request -- same merge-not-replace contract as
/// `AlignmentEdit`.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct ProtectionEdit {
    pub locked: Option<bool>,
    pub hidden: Option<bool>,
}

impl ProtectionEdit {
    /// See `FontEdit::merge_from`.
    pub(crate) fn merge_from(&mut self, other: &ProtectionEdit) {
        if other.locked.is_some() {
            self.locked = other.locked;
        }
        if other.hidden.is_some() {
            self.hidden = other.hidden;
        }
    }
}

/// Merges `edit` onto `xf_span`'s EXISTING `<alignment>` child (or a fresh `<alignment/>`
/// if none exists yet) -- attribute-level merge via `with_attr`, not a wholesale replace.
/// Returns just the new `<alignment .../>` span; the caller still has to splice it back
/// into `xf_span` via `with_ordered_child`/`XF_CHILD_ORDER`.
pub(crate) fn merged_alignment_span(xf_span: &str, edit: &AlignmentEdit) -> String {
    let mut out =
        extract_raw_element(xf_span, "alignment").unwrap_or_else(|| "<alignment/>".to_string());
    if let Some(h) = &edit.horizontal {
        out = with_attr(&out, "horizontal", h);
    }
    if let Some(v) = &edit.vertical {
        out = with_attr(&out, "vertical", v);
    }
    if let Some(w) = edit.wrap_text {
        out = with_attr(&out, "wrapText", if w { "1" } else { "0" });
    }
    if let Some(indent) = edit.indent {
        out = with_attr(&out, "indent", &indent.to_string());
    }
    out
}

/// Same merge-onto-existing-child contract as `merged_alignment_span`, for `<protection>`.
pub(crate) fn merged_protection_span(xf_span: &str, edit: &ProtectionEdit) -> String {
    let mut out =
        extract_raw_element(xf_span, "protection").unwrap_or_else(|| "<protection/>".to_string());
    if let Some(l) = edit.locked {
        out = with_attr(&out, "locked", if l { "1" } else { "0" });
    }
    if let Some(h) = edit.hidden {
        out = with_attr(&out, "hidden", if h { "1" } else { "0" });
    }
    out
}
