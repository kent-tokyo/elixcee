//! Comments, VML, conditional formats, validation and autofilter XML.

use super::*;

/// Allocation-free A1 address: a u32 column takes at most seven letters and a
/// u32 row ten decimal digits. Keep the full u32 range of the existing writer.
#[cfg(feature = "python")]
pub(super) fn comment_dict<'py>(
    py: Python<'py>,
    cell: Option<(u32, u32)>,
    note: &vm::CommentSpec,
) -> PyResult<Bound<'py, PyDict>> {
    let dict = PyDict::new(py);
    if let Some((row, col)) = cell {
        let mut buffer = [0u8; 17];
        dict.set_item("cell", xlsx_cell_ref(row, col, &mut buffer))?;
    }
    dict.set_item("text", &note.text)?;
    dict.set_item("author", &note.author)?;
    Ok(dict)
}

/// Every value of `name="..."` attributes anywhere in `xml`.
pub(super) fn attr_values<'a>(xml: &'a str, name: &str) -> Vec<&'a str> {
    let needle = format!(" {name}=\"");
    let mut out = Vec::new();
    let mut rest = xml;
    while let Some(i) = rest.find(needle.as_str()) {
        let tail = &rest[i + needle.len()..];
        let end = tail.find('"').unwrap_or(tail.len());
        out.push(&tail[..end]);
        rest = &tail[end..];
    }
    out
}

/// A `<dxf>` (differential format) for a conditional-format rule's style.
pub(super) fn render_dxf(style: &reader::ConditionalFormatStyle) -> String {
    let mut font = String::new();
    if style.bold {
        font.push_str("<b/>");
    }
    if style.italic {
        font.push_str("<i/>");
    }
    if style.underline {
        font.push_str("<u/>");
    }
    if let Some(color) = &style.font_color {
        font.push_str(&format!("<color rgb=\"{}\"/>", xml_escape(color)));
    }
    let mut out = String::from("<dxf>");
    if !font.is_empty() {
        out.push_str(&format!("<font>{font}</font>"));
    }
    if let Some(color) = &style.fill_color {
        // Excel's own dxf fills carry the color as bgColor with no patternType.
        out.push_str(&format!(
            "<fill><patternFill><bgColor rgb=\"{}\"/></patternFill></fill>",
            xml_escape(color)
        ));
    }
    out.push_str("</dxf>");
    out
}

/// Appends `dxfs` to a stylesheet's `<dxfs>` (creating it at its schema
/// position when absent) and returns the new XML plus the first new dxfId.
pub(super) fn append_dxfs(styles: &str, dxfs: &[String]) -> Result<(String, u32), String> {
    let joined = dxfs.concat();
    if let Some(open) = styles.find("<dxfs") {
        let open_end = open
            + styles[open..]
                .find('>')
                .ok_or("malformed <dxfs> in xl/styles.xml")?;
        let existing = reader::extract_records(styles, "dxfs", "dxf").len() as u32;
        let count = existing + dxfs.len() as u32;
        let open_tag = format!("<dxfs count=\"{count}\">");
        let out = if styles[..open_end].ends_with('/') {
            format!(
                "{}{open_tag}{joined}</dxfs>{}",
                &styles[..open],
                &styles[open_end + 1..]
            )
        } else {
            let close = open_end
                + styles[open_end..]
                    .find("</dxfs>")
                    .ok_or("malformed <dxfs> in xl/styles.xml")?;
            format!(
                "{}{open_tag}{}{joined}{}",
                &styles[..open],
                &styles[open_end + 1..close],
                &styles[close..]
            )
        };
        return Ok((out, existing));
    }
    let block = format!("<dxfs count=\"{}\">{joined}</dxfs>", dxfs.len());
    // CT_Stylesheet: ... cellXfs, cellStyles, dxfs, tableStyles, colors, extLst.
    let insert_at = ["</cellStyles>", "</cellXfs>"]
        .iter()
        .find_map(|tag| styles.find(tag).map(|i| i + tag.len()))
        .or_else(|| {
            ["<tableStyles", "<colors", "<extLst", "</styleSheet>"]
                .iter()
                .find_map(|tag| styles.find(tag))
        })
        .ok_or("xl/styles.xml has no <styleSheet> to add conditional formats to")?;
    let mut out = styles.to_string();
    out.insert_str(insert_at, &block);
    Ok((out, 0))
}

/// One `<conditionalFormatting>` block holding a single new rule.
pub(super) fn render_conditional_formatting(
    rule: &vm::ConditionalFormatRule,
    priority: u32,
    dxf_id: Option<u32>,
) -> String {
    use vm::ConditionalFormatKind as K;
    let sqref = format_sqref(&rule.sqref);
    let top_left = rule
        .sqref
        .iter()
        .map(|&(start, _)| start)
        .min()
        .unwrap_or((1, 1));
    let mut buffer = [0u8; 17];
    let anchor = xlsx_cell_ref(top_left.0, top_left.1, &mut buffer).to_string();
    let formula = |f: &str| {
        format!(
            "<formula>{}</formula>",
            xml_escape(&crate::formula::to_file_formula(f))
        )
    };
    let mut attrs = String::new();
    let mut body = String::new();
    let rule_type = match &rule.kind {
        K::CellIs {
            operator,
            formula1,
            formula2,
        } => {
            attrs.push_str(&format!(" operator=\"{}\"", xml_escape(operator)));
            body.push_str(&formula(formula1));
            if let Some(f2) = formula2 {
                body.push_str(&formula(f2));
            }
            "cellIs"
        }
        K::Expression { formula: f } => {
            body.push_str(&formula(f));
            "expression"
        }
        K::Text { rule_type, text } => {
            let quoted = format!("\"{}\"", text.replace('"', "\"\""));
            let (operator, test) = match rule_type.as_str() {
                "notContainsText" => ("notContains", format!("ISERROR(SEARCH({quoted},{anchor}))")),
                "beginsWith" => (
                    "beginsWith",
                    format!("LEFT({anchor},LEN({quoted}))={quoted}"),
                ),
                "endsWith" => (
                    "endsWith",
                    format!("RIGHT({anchor},LEN({quoted}))={quoted}"),
                ),
                _ => (
                    "containsText",
                    format!("NOT(ISERROR(SEARCH({quoted},{anchor})))"),
                ),
            };
            attrs.push_str(&format!(
                " operator=\"{operator}\" text=\"{}\"",
                xml_escape(text)
            ));
            body.push_str(&formula(&test));
            rule_type.as_str()
        }
        K::DuplicateValues => "duplicateValues",
        K::UniqueValues => "uniqueValues",
        K::Top10 {
            rank,
            percent,
            bottom,
        } => {
            if *percent {
                attrs.push_str(" percent=\"1\"");
            }
            if *bottom {
                attrs.push_str(" bottom=\"1\"");
            }
            attrs.push_str(&format!(" rank=\"{rank}\""));
            "top10"
        }
        K::AboveAverage { above, equal } => {
            if !above {
                attrs.push_str(" aboveAverage=\"0\"");
            }
            if *equal {
                attrs.push_str(" equalAverage=\"1\"");
            }
            "aboveAverage"
        }
        K::ColorScale { colors } => {
            body.push_str("<colorScale><cfvo type=\"min\"/>");
            if colors.len() == 3 {
                body.push_str("<cfvo type=\"percentile\" val=\"50\"/>");
            }
            body.push_str("<cfvo type=\"max\"/>");
            for color in colors {
                body.push_str(&format!("<color rgb=\"{}\"/>", xml_escape(color)));
            }
            body.push_str("</colorScale>");
            "colorScale"
        }
        K::DataBar { color } => {
            body.push_str(&format!(
                "<dataBar><cfvo type=\"min\"/><cfvo type=\"max\"/><color rgb=\"{}\"/></dataBar>",
                xml_escape(color)
            ));
            "dataBar"
        }
    };
    let dxf = dxf_id
        .map(|id| format!(" dxfId=\"{id}\""))
        .unwrap_or_default();
    let stop = if rule.stop_if_true {
        " stopIfTrue=\"1\""
    } else {
        ""
    };
    format!(
        "<conditionalFormatting sqref=\"{}\"><cfRule type=\"{rule_type}\"{dxf} priority=\"{priority}\"{stop}{attrs}>{body}</cfRule></conditionalFormatting>",
        xml_escape(&sqref)
    )
}

/// `value * numerator / denominator`, rounded, at least 1.
#[cfg(feature = "python")]
pub(super) fn scale_dimension(value: u32, numerator: u32, denominator: u32) -> u32 {
    if denominator == 0 {
        return numerator.max(1);
    }
    ((value as u64 * numerator as u64 + denominator as u64 / 2) / denominator as u64).max(1) as u32
}

/// The largest `id` on a drawing's `cNvPr` elements (shape ids must be unique
/// within a drawing), or 1 so new ids start at 2 like Excel's.
pub(super) fn drawing_shape_max_id(xml: &str) -> u32 {
    let mut max = 1;
    let mut rest = xml;
    while let Some(i) = rest.find("cNvPr ") {
        rest = &rest[i + "cNvPr ".len()..];
        let tag = &rest[..rest.find('>').unwrap_or(rest.len())];
        if let Some(id) = attr_values(&format!(" {tag}"), "id")
            .first()
            .and_then(|v| v.parse::<u32>().ok())
        {
            max = max.max(id);
        }
    }
    max
}

/// Inserts `content` before the root element's closing tag, whatever its prefix.
pub(super) fn insert_before_root_close(xml: &str, content: &str) -> Option<String> {
    let close = xml.trim_end().rfind("</")?;
    let mut out = String::with_capacity(xml.len() + content.len());
    out.push_str(&xml[..close]);
    out.push_str(content);
    out.push_str(&xml[close..]);
    Some(out)
}

/// A `oneCellAnchor` picture. Namespaces are declared on the anchor itself so it
/// is valid inside a drawing that binds other prefixes.
pub(super) fn image_anchor_xml(image: &vm::ImageSpec, shape_id: u32, rid: u32) -> String {
    const EMU_PER_PIXEL: u64 = 9_525;
    let cx = image.width_px as u64 * EMU_PER_PIXEL;
    let cy = image.height_px as u64 * EMU_PER_PIXEL;
    let descr = image
        .description
        .as_deref()
        .map(|d| format!(" descr=\"{}\"", xml_escape(d)))
        .unwrap_or_default();
    format!(
        concat!(
            "<xdr:oneCellAnchor xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" ",
            "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" ",
            "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">",
            "<xdr:from><xdr:col>{col}</xdr:col><xdr:colOff>0</xdr:colOff>",
            "<xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>",
            "<xdr:ext cx=\"{cx}\" cy=\"{cy}\"/>",
            "<xdr:pic><xdr:nvPicPr><xdr:cNvPr id=\"{id}\" name=\"Picture {id}\"{descr}/>",
            "<xdr:cNvPicPr><a:picLocks noChangeAspect=\"1\"/></xdr:cNvPicPr></xdr:nvPicPr>",
            "<xdr:blipFill><a:blip r:embed=\"rId{rid}\"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>",
            "<xdr:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"{cx}\" cy=\"{cy}\"/></a:xfrm>",
            "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>",
            "<xdr:clientData/></xdr:oneCellAnchor>"
        ),
        col = image.col - 1,
        row = image.row - 1,
        cx = cx,
        cy = cy,
        id = shape_id,
        descr = descr,
        rid = rid,
    )
}

/// Writes a brand-new `xl/commentsN.xml` for the notes in `edits` (removals are
/// skipped). Authors are listed in first-use order.
pub(super) fn render_comments_xml(edits: &[((u32, u32), Option<&vm::CommentSpec>)]) -> String {
    let mut authors: Vec<&str> = Vec::new();
    let mut list = String::new();
    for &((row, col), note) in edits {
        let Some(note) = note else { continue };
        list.push_str(&comment_element(row, col, note, &mut authors));
    }
    let authors_xml: String = authors
        .iter()
        .map(|a| format!("<author>{}</author>", xml_escape(a)))
        .collect();
    format!(
        concat!(
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n",
            "<comments xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">",
            "<authors>{}</authors><commentList>{}</commentList></comments>\n"
        ),
        authors_xml, list
    )
}

pub(super) fn comment_element<'a>(
    row: u32,
    col: u32,
    note: &'a vm::CommentSpec,
    authors: &mut Vec<&'a str>,
) -> String {
    let author_id = match authors.iter().position(|a| *a == note.author) {
        Some(i) => i,
        None => {
            authors.push(&note.author);
            authors.len() - 1
        }
    };
    let mut buffer = [0u8; 17];
    let cell = xlsx_cell_ref(row, col, &mut buffer);
    format!(
        "<comment ref=\"{cell}\" authorId=\"{author_id}\"><text><t xml:space=\"preserve\">{}</t></text></comment>",
        xml_escape(&note.text)
    )
}

/// Rewrites an existing comments part: drops `<comment>`s on edited cells,
/// appends the new ones, and keeps every other byte of the part.
pub(super) fn merge_comments_xml(
    source: &str,
    edits: &[((u32, u32), Option<&vm::CommentSpec>)],
) -> Result<String, String> {
    let list_start = source
        .find("<commentList")
        .ok_or("cannot edit notes: the comments part has no <commentList>")?;
    let open_end = list_start
        + source[list_start..]
            .find('>')
            .ok_or("cannot edit notes: malformed <commentList>")?;
    let list_end = if source[..open_end].ends_with('/') {
        open_end + 1
    } else {
        source[open_end..]
            .find("</commentList>")
            .map(|i| open_end + i + "</commentList>".len())
            .ok_or("cannot edit notes: malformed <commentList>")?
    };
    let mut authors: Vec<String> = reader::extract_records(source, "authors", "author")
        .iter()
        .map(|el| {
            let inner = el
                .split_once('>')
                .map(|(_, rest)| rest.trim_end_matches("</author>"))
                .unwrap_or("");
            if el.ends_with("/>") {
                String::new()
            } else {
                xml_unescape(inner)
            }
        })
        .collect();
    let original_author_count = authors.len();
    let kept: Vec<String> = reader::extract_records(source, "commentList", "comment")
        .into_iter()
        .filter(|el| {
            let Some(r) = reader::span_attr_str(el, "ref") else {
                return true;
            };
            let Ok(((r1, c1), _)) = validate_range_addr(&r) else {
                return true;
            };
            !edits.iter().any(|((row, col), _)| (*row, *col) == (r1, c1))
        })
        .collect();
    let mut created = String::new();
    {
        let mut refs: Vec<&str> = authors.iter().map(String::as_str).collect();
        let mut new_notes = Vec::new();
        for &((row, col), note) in edits {
            if let Some(note) = note {
                new_notes.push(comment_element(row, col, note, &mut refs));
            }
        }
        let added: Vec<String> = refs[original_author_count..]
            .iter()
            .map(|a| a.to_string())
            .collect();
        authors.extend(added);
        created.push_str(&new_notes.concat());
    }
    let mut out = String::with_capacity(source.len() + created.len());
    out.push_str(&source[..list_start]);
    out.push_str("<commentList>");
    out.push_str(&kept.concat());
    out.push_str(&created);
    out.push_str("</commentList>");
    out.push_str(&source[list_end..]);
    if authors.len() > original_author_count {
        let extra: String = authors[original_author_count..]
            .iter()
            .map(|a| format!("<author>{}</author>", xml_escape(a)))
            .collect();
        out = match (out.find("</authors>"), out.find("<authors/>")) {
            (Some(i), _) => format!("{}{}{}", &out[..i], extra, &out[i..]),
            (None, Some(i)) => format!(
                "{}<authors>{}</authors>{}",
                &out[..i],
                extra,
                &out[i + "<authors/>".len()..]
            ),
            (None, None) => {
                return Err("cannot edit notes: the comments part has no <authors>".into());
            }
        };
    }
    Ok(out)
}

pub(super) fn xml_unescape(s: &str) -> String {
    s.replace("&lt;", "<")
        .replace("&gt;", ">")
        .replace("&quot;", "\"")
        .replace("&apos;", "'")
        .replace("&amp;", "&")
}

pub(super) const VML_NS: &str = "urn:schemas-microsoft-com:vml";
pub(super) const VML_OFFICE_NS: &str = "urn:schemas-microsoft-com:office:office";
pub(super) const VML_EXCEL_NS: &str = "urn:schemas-microsoft-com:office:excel";

/// The element-name prefixes (`"v:"`, `"ns1:"`, or `""` for a default
/// namespace) a VML document uses for the VML, Office and Excel namespaces.
pub(super) struct VmlPrefixes {
    pub(super) v: String,
    pub(super) o: String,
    pub(super) x: String,
}

impl VmlPrefixes {
    pub(super) fn standard() -> Self {
        VmlPrefixes {
            v: "v:".into(),
            o: "o:".into(),
            x: "x:".into(),
        }
    }
}

pub(super) fn vml_note_shapetype(p: &VmlPrefixes) -> String {
    let (v, o) = (&p.v, &p.o);
    format!(
        concat!(
            "<{v}shapetype id=\"_x0000_t202\" coordsize=\"21600,21600\" {o}spt=\"202\" ",
            "path=\"m,l,21600r21600,l21600,xe\"><{v}stroke joinstyle=\"miter\"/>",
            "<{v}path gradientshapeok=\"t\" {o}connecttype=\"rect\"/></{v}shapetype>"
        ),
        v = v,
        o = o
    )
}

/// One hidden note box anchored next to 1-based `(row, col)`, like Excel's own.
pub(super) fn vml_note_shape(p: &VmlPrefixes, shape_id: u32, row: u32, col: u32) -> String {
    let (r0, c0) = (row - 1, col - 1);
    let top = r0.saturating_sub(1);
    format!(
        concat!(
            "<{v}shape id=\"_x0000_s{id}\" type=\"#_x0000_t202\" ",
            "style=\"position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:108pt;",
            "height:59.25pt;z-index:1;visibility:hidden\" fillcolor=\"#ffffe1\" ",
            "{o}insetmode=\"auto\"><{v}fill color2=\"#ffffe1\"/>",
            "<{v}shadow on=\"t\" color=\"black\" obscured=\"t\"/>",
            "<{v}path {o}connecttype=\"none\"/><{v}textbox style=\"mso-direction-alt:auto\">",
            "<div style=\"text-align:left\"></div></{v}textbox>",
            "<{x}ClientData ObjectType=\"Note\"><{x}MoveWithCells/><{x}SizeWithCells/>",
            "<{x}Anchor>{c1}, 15, {top}, 10, {c2}, 15, {bottom}, 4</{x}Anchor>",
            "<{x}AutoFill>False</{x}AutoFill><{x}Row>{r0}</{x}Row><{x}Column>{c0}</{x}Column>",
            "</{x}ClientData></{v}shape>"
        ),
        v = p.v,
        o = p.o,
        x = p.x,
        id = shape_id,
        c1 = c0 + 1,
        c2 = c0 + 3,
        top = top,
        bottom = top + 4,
        r0 = r0,
        c0 = c0,
    )
}

/// Every `<o:idmap data="...">` block number a VML part claims (`data` is a
/// comma-separated list).
pub(super) fn vml_idmap_blocks(xml: &str) -> Vec<u32> {
    let mut out = Vec::new();
    let mut rest = xml;
    while let Some(i) = rest.find("idmap") {
        rest = &rest[i + "idmap".len()..];
        let tag_end = rest.find('>').unwrap_or(rest.len());
        let tag = &rest[..tag_end];
        if let Some((_, tail)) = tag.split_once("data=") {
            let tail = tail.trim_start_matches(['"', '\'']);
            let value = &tail[..tail.find(['"', '\'']).unwrap_or(tail.len())];
            out.extend(
                value
                    .split(',')
                    .filter_map(|n| n.trim().parse::<u32>().ok()),
            );
        }
    }
    out
}

/// A new `xl/drawings/vmlDrawingN.vml` holding one note shape per created note.
pub(super) fn render_vml_drawing(
    idmap: u32,
    edits: &[((u32, u32), Option<&vm::CommentSpec>)],
) -> String {
    let p = VmlPrefixes::standard();
    let mut shapes = String::new();
    let mut next_id = idmap * 1024 + 1;
    for &((row, col), note) in edits {
        if note.is_some() {
            shapes.push_str(&vml_note_shape(&p, next_id, row, col));
            next_id += 1;
        }
    }
    format!(
        concat!(
            "<xml xmlns:v=\"{vns}\" xmlns:o=\"{ons}\" xmlns:x=\"{xns}\">",
            "<o:shapelayout v:ext=\"edit\"><o:idmap v:ext=\"edit\" data=\"{idmap}\"/></o:shapelayout>",
            "{shapetype}{shapes}</xml>\n"
        ),
        vns = VML_NS,
        ons = VML_OFFICE_NS,
        xns = VML_EXCEL_NS,
        idmap = idmap,
        shapetype = vml_note_shapetype(&p),
        shapes = shapes
    )
}

/// Rewrites an existing VML drawing: removes the note shapes of edited cells,
/// appends shapes for created notes, and keeps every other shape (form
/// controls, untouched notes) unchanged. New shapes use the prefixes the
/// source already binds; a namespace the root doesn't declare is declared.
pub(super) fn merge_vml_drawing(
    source: &str,
    edits: &[((u32, u32), Option<&vm::CommentSpec>)],
) -> String {
    let root_start = source.find("<xml").unwrap_or(0);
    let root_end = source[root_start..]
        .find('>')
        .map(|i| root_start + i)
        .unwrap_or(root_start);
    let root_tag = &source[root_start..root_end];
    let mut missing_decls = String::new();
    let mut prefix_for = |uri: &str, fallback: &str| -> String {
        let mut rest = root_tag;
        while let Some(i) = rest.find("xmlns") {
            let tail = &rest[i + "xmlns".len()..];
            let (prefix, after) = match tail.strip_prefix(':') {
                Some(t) => {
                    let end = t.find('=').unwrap_or(0);
                    (Some(t[..end].trim()), &t[end..])
                }
                None => (None, tail),
            };
            let value = after
                .trim_start_matches(|c: char| c == '=' || c.is_whitespace())
                .trim_start_matches(['"', '\'']);
            let value = &value[..value.find(['"', '\'']).unwrap_or(0)];
            if value == uri {
                return match prefix {
                    Some(p) => format!("{p}:"),
                    None => String::new(),
                };
            }
            rest = tail;
        }
        missing_decls.push_str(&format!(" xmlns:{fallback}=\"{uri}\""));
        format!("{fallback}:")
    };
    let p = VmlPrefixes {
        v: prefix_for(VML_NS, "v"),
        o: prefix_for(VML_OFFICE_NS, "o"),
        x: prefix_for(VML_EXCEL_NS, "x"),
    };
    let edited: std::collections::HashSet<(u32, u32)> = edits
        .iter()
        .map(|((row, col), _)| (*row - 1, *col - 1))
        .collect();
    let shape_open = format!("<{}shape", p.v);
    let shape_close = format!("</{}shape>", p.v);
    let mut out = String::with_capacity(source.len());
    let mut rest = source;
    let mut max_id = 0u32;
    loop {
        // `<v:shape` but not `<v:shapetype`/`<v:shapelayout`.
        let start = rest.match_indices(shape_open.as_str()).find_map(|(i, _)| {
            matches!(
                rest.as_bytes().get(i + shape_open.len()),
                Some(b' ' | b'>' | b'\t' | b'\n' | b'\r')
            )
            .then_some(i)
        });
        let Some(start) = start else { break };
        let Some(end_rel) = rest[start..].find(shape_close.as_str()) else {
            break;
        };
        let end = start + end_rel + shape_close.len();
        let shape = &rest[start..end];
        if let Some(id) = shape
            .split_once("_x0000_s")
            .and_then(|(_, tail)| tail.split(|c: char| !c.is_ascii_digit()).next())
            .and_then(|digits| digits.parse::<u32>().ok())
        {
            max_id = max_id.max(id);
        }
        let tag_text = |name: &str| -> Option<u32> {
            let open = format!("<{}{name}>", p.x);
            let (_, tail) = shape.split_once(open.as_str())?;
            tail.split('<').next()?.trim().parse().ok()
        };
        let is_note = shape.contains("ObjectType=\"Note\"");
        let drop = is_note
            && matches!((tag_text("Row"), tag_text("Column")), (Some(r), Some(c)) if edited.contains(&(r, c)));
        out.push_str(&rest[..start]);
        if !drop {
            out.push_str(shape);
        }
        rest = &rest[end..];
    }
    out.push_str(rest);
    let mut created = String::new();
    if !out.contains("\"_x0000_t202\"") && edits.iter().any(|(_, note)| note.is_some()) {
        created.push_str(&vml_note_shapetype(&p));
    }
    let mut next_id = max_id.max(1024) + 1;
    for &((row, col), note) in edits {
        if note.is_some() {
            created.push_str(&vml_note_shape(&p, next_id, row, col));
            next_id += 1;
        }
    }
    if !missing_decls.is_empty() && source[root_start..].starts_with("<xml") {
        // `root_end` is unchanged in `out`: everything before the first shape is copied.
        out.insert_str(root_end, &missing_decls);
    }
    match out.rfind("</xml>") {
        Some(i) => format!("{}{}{}", &out[..i], created, &out[i..]),
        None => out + &created,
    }
}

/// Appends one relationship to a worksheet's `.rels` part (`rels_name`) and
/// returns its numeric `rId`. Patches the copy already in `passthrough`, else the
/// source `.rels`, else creates the part. `external` adds `TargetMode="External"`
/// (hyperlinks); `target` is escaped for the attribute.
pub(super) fn append_worksheet_relationship(
    passthrough: &mut Vec<(String, Vec<u8>)>,
    passthrough_source_names: &mut Vec<String>,
    source_relationship_parts: &std::collections::HashMap<String, String>,
    rels_name: &str,
    rel_type: &str,
    target: &str,
    external: bool,
) -> u32 {
    let existing_rels_idx = passthrough.iter().position(|(name, _)| name == rels_name);
    let existing_rels_xml = existing_rels_idx
        .map(|i| String::from_utf8_lossy(&passthrough[i].1).into_owned())
        .or_else(|| source_relationship_parts.get(rels_name).cloned());
    let next_rid = existing_rels_xml
        .as_deref()
        .map(reader::relationship_ids)
        .unwrap_or_default()
        .iter()
        .filter_map(|id| id.strip_prefix("rId").and_then(|n| n.parse::<u32>().ok()))
        .max()
        .unwrap_or(0)
        + 1;
    let mode = if external {
        " TargetMode=\"External\""
    } else {
        ""
    };
    let new_rel = format!(
        "<Relationship Id=\"rId{next_rid}\" Type=\"{rel_type}\" Target=\"{}\"{mode}/>",
        xml_escape(target)
    );
    let new_rels_bytes = match &existing_rels_xml {
        Some(xml) => reader::insert_before_close(xml, &new_rel).into_bytes(),
        None => format!(
            concat!(
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n",
                "<Relationships xmlns=\"http://schemas.openxmlformats.org/",
                "package/2006/relationships\">{}</Relationships>\n",
            ),
            new_rel
        )
        .into_bytes(),
    };
    match existing_rels_idx {
        Some(i) => passthrough[i].1 = new_rels_bytes,
        None => {
            passthrough_source_names.retain(|name| name != rels_name);
            passthrough.push((rels_name.to_string(), new_rels_bytes));
        }
    }
    next_rid
}

/// Rewrites (or creates) a worksheet's `<sheetViews>` so its first `<sheetView>`
/// freezes the panes above/left of `top_left` (1-based `(row, col)` of the first
/// scrollable cell), or carries no freeze when `top_left` is `None`. Any existing
/// `<pane>` and `<selection>` children of that view are replaced -- a selection's
/// `pane` attribute must name a pane that exists -- while the view's own attributes
/// (zoom, tabSelected, ...) and its later children are kept. Returns `None` only
/// when there was no source view and nothing to freeze.
pub(super) fn sheet_views_with_freeze(
    source: Option<&str>,
    top_left: Option<(u32, u32)>,
) -> Option<String> {
    let mut children = String::new();
    if let Some((row, col)) = top_left {
        let mut buffer = [0u8; 17];
        let cell = xlsx_cell_ref(row, col, &mut buffer).to_string();
        let active = match (row > 1, col > 1) {
            (true, true) => "bottomRight",
            (true, false) => "bottomLeft",
            _ => "topRight",
        };
        children.push_str("<pane");
        if col > 1 {
            children.push_str(&format!(" xSplit=\"{}\"", col - 1));
        }
        if row > 1 {
            children.push_str(&format!(" ySplit=\"{}\"", row - 1));
        }
        children.push_str(&format!(
            " topLeftCell=\"{cell}\" activePane=\"{active}\" state=\"frozen\"/>\
             <selection pane=\"{active}\" activeCell=\"{cell}\" sqref=\"{cell}\"/>"
        ));
    }
    let Some(source) = source else {
        return top_left.map(|_| {
            format!(
                "<sheetViews><sheetView workbookViewId=\"0\">{children}</sheetView></sheetViews>"
            )
        });
    };
    let view_start = source.match_indices("<sheetView").find_map(|(i, _)| {
        let next = source.as_bytes().get(i + "<sheetView".len()).copied();
        matches!(next, Some(b' ' | b'\t' | b'\r' | b'\n' | b'>' | b'/')).then_some(i)
    });
    let Some(view_start) = view_start else {
        return Some(source.to_string());
    };
    let Some(tag_len) = source[view_start..].find('>') else {
        return Some(source.to_string());
    };
    let tag_end = view_start + tag_len + 1;
    let open_tag = &source[view_start..tag_end];
    if let Some(attrs) = open_tag.strip_suffix("/>") {
        let attrs = attrs.trim_end();
        return Some(format!(
            "{}{attrs}>{children}</sheetView>{}",
            &source[..view_start],
            &source[tag_end..]
        ));
    }
    let Some(close_rel) = source[tag_end..].find("</sheetView>") else {
        return Some(source.to_string());
    };
    let body = &source[tag_end..tag_end + close_rel];
    let kept = strip_xml_elements(&strip_xml_elements(body, "pane"), "selection");
    Some(format!(
        "{}{children}{}{}",
        &source[..tag_end],
        kept,
        &source[tag_end + close_rel..]
    ))
}

/// Removes every `<name .../>` or `<name ...>...</name>` element (non-nested)
/// from an XML fragment.
pub(super) fn strip_xml_elements(xml: &str, name: &str) -> String {
    let open = format!("<{name}");
    let close = format!("</{name}>");
    let mut out = String::with_capacity(xml.len());
    let mut rest = xml;
    loop {
        let found = rest.match_indices(&open).find(|(i, _)| {
            matches!(
                rest.as_bytes().get(i + open.len()).copied(),
                Some(b' ' | b'\t' | b'\r' | b'\n' | b'>' | b'/')
            )
        });
        let Some((start, _)) = found else {
            out.push_str(rest);
            return out;
        };
        out.push_str(&rest[..start]);
        let Some(tag_len) = rest[start..].find('>') else {
            return out;
        };
        let tag_end = start + tag_len + 1;
        if rest[start..tag_end].ends_with("/>") {
            rest = &rest[tag_end..];
        } else if let Some(close_rel) = rest[tag_end..].find(&close) {
            rest = &rest[tag_end + close_rel + close.len()..];
        } else {
            rest = &rest[tag_end..];
        }
    }
}

pub(super) fn xlsx_cell_ref(mut row: u32, mut col: u32, buffer: &mut [u8; 17]) -> &str {
    let mut start = buffer.len();
    loop {
        start -= 1;
        buffer[start] = b'0' + (row % 10) as u8;
        row /= 10;
        if row == 0 {
            break;
        }
    }
    while col > 0 {
        col -= 1;
        start -= 1;
        buffer[start] = b'A' + (col % 26) as u8;
        col /= 26;
    }
    std::str::from_utf8(&buffer[start..]).expect("A1 addresses contain only ASCII")
}

/// `((r1,c1),(r2,c2))` -> A1-style range string (e.g. `"B1:D1"`). Factored out
/// of `save_xlsx_impl`'s `<mergeCell ref="...">` writer since it's now also
/// used by `PyVm::merged_cells`.
pub(super) fn merge_rect_to_a1(rect: &((u32, u32), (u32, u32))) -> String {
    let ((r1, c1), (r2, c2)) = *rect;
    format!("{}{}:{}{}", column_letters(c1), r1, column_letters(c2), r2)
}

/// Formats data-validation-style `sqref` areas back to `ST_Sqref` notation (0.16.0-C):
/// one SPACE-delimited token per range, a single-cell area omitting the colon ("E1", not
/// "E1:E1") to match real Excel's own convention (confirmed against `fixture3`'s real
/// `sqref="E1"`) -- distinct from `merge_rect_to_a1`, which always includes the colon.
pub(crate) fn format_sqref(ranges: &[RangeBounds]) -> String {
    ranges
        .iter()
        .map(|&((r1, c1), (r2, c2))| {
            if (r1, c1) == (r2, c2) {
                format!("{}{}", column_letters(c1), r1)
            } else {
                merge_rect_to_a1(&((r1, c1), (r2, c2)))
            }
        })
        .collect::<Vec<_>>()
        .join(" ")
}

/// Builds a brand-new `<dataValidation>` element from `add_data_validation`'s own
/// fields (0.16.0-C) -- used only for a genuinely NEW rule, which has no prior
/// `raw_span` to preserve unknown attributes of (there are none yet). An existing rule's
/// `raw_span`, by contrast, is only ever surgically patched (`reader::with_attr`), never
/// rebuilt this way -- see `DataValidationRule`'s own doc comment.
pub(crate) fn build_data_validation_span(
    spec: &reader::DataValidationSpec,
    sqref: &[RangeBounds],
) -> String {
    let mut attrs = format!(" type=\"{}\"", xml_escape(&spec.validation_type));
    if let Some(op) = &spec.operator {
        attrs.push_str(&format!(" operator=\"{}\"", xml_escape(op)));
    }
    if spec.allow_blank {
        attrs.push_str(" allowBlank=\"1\"");
    }
    if spec.show_input_message {
        attrs.push_str(" showInputMessage=\"1\"");
    }
    if spec.show_error_message {
        attrs.push_str(" showErrorMessage=\"1\"");
    }
    if let Some(es) = &spec.error_style {
        attrs.push_str(&format!(" errorStyle=\"{}\"", xml_escape(es)));
    }
    if let Some(t) = &spec.error_title {
        attrs.push_str(&format!(" errorTitle=\"{}\"", xml_attr_text_escape(t)));
    }
    if let Some(e) = &spec.error {
        attrs.push_str(&format!(" error=\"{}\"", xml_attr_text_escape(e)));
    }
    if let Some(t) = &spec.prompt_title {
        attrs.push_str(&format!(" promptTitle=\"{}\"", xml_attr_text_escape(t)));
    }
    if let Some(p) = &spec.prompt {
        attrs.push_str(&format!(" prompt=\"{}\"", xml_attr_text_escape(p)));
    }
    attrs.push_str(&format!(" sqref=\"{}\"", xml_escape(&format_sqref(sqref))));

    let mut body = String::new();
    if let Some(f1) = &spec.formula1 {
        body.push_str(&format!(
            "<formula1>{}</formula1>",
            xml_escape(&crate::formula::to_file_formula(f1))
        ));
    }
    if let Some(f2) = &spec.formula2 {
        body.push_str(&format!(
            "<formula2>{}</formula2>",
            xml_escape(&crate::formula::to_file_formula(f2))
        ));
    }
    if body.is_empty() {
        format!("<dataValidation{attrs}/>")
    } else {
        format!("<dataValidation{attrs}>{body}</dataValidation>")
    }
}

/// Rebuilds a counted container element (e.g. `<dataValidations count="N">...`) with
/// `count` set to `new_count` and `body` as its new inner content, preserving every
/// OTHER attribute the ORIGINAL container had (if any) -- e.g. a real `disablePrompts`/
/// `xWindow`/`yWindow` on `<dataValidations>` itself, which a naive count-only
/// reconstruction would otherwise silently drop. Reuses `reader::with_attr` rather than
/// reimplementing attribute-merging: synthesizes the original's own attributes as a bare
/// self-closing tag, lets `with_attr` upsert `count` on it, then wraps `body` in the
/// result. `original` absent (no such container existed in the source at all) falls back
/// to a plain `count`-only tag.
pub(super) fn rebuild_counted_container(
    original: Option<&str>,
    container_tag: &str,
    new_count: usize,
    body: &str,
) -> String {
    let attrs_only = original
        .and_then(|span| {
            let open_end = span.find('>')?;
            span[..open_end].strip_prefix(&format!("<{container_tag}"))
        })
        .map(|raw| raw.trim_end().strip_suffix('/').unwrap_or(raw).to_string())
        .unwrap_or_default();
    let synthetic = format!("<{container_tag}{attrs_only}/>");
    let with_count = reader::with_attr(&synthetic, "count", &new_count.to_string());
    let open = with_count
        .trim_end()
        .strip_suffix("/>")
        .unwrap_or(&with_count);
    format!("{open}>{body}</{container_tag}>")
}

/// Regenerates `<dataValidations>` for a sheet whose rules were touched (add/remove/a
/// real structural-edit shift, or a sheet-copy landing with no original XML of its own)
/// since load -- `vm.data_validations_touched` gates whether this runs at all (see
/// `write_xlsx_sheet`'s own call site: an untouched sheet's original fragment is passed
/// through byte-identical instead, this function is never even called for it). Each
/// rule's `raw_span` is used as-is UNLESS `dirty` (a structural-edit shift updated its
/// parsed `sqref` but not yet its `raw_span`), in which case exactly the `sqref`
/// attribute is patched via `with_attr`, preserving every other attribute/child
/// (including extension GUIDs like a real `xr:uid`) byte-for-byte. `None` when every
/// rule was removed -- `CT_DataValidations`' own `<dataValidation>` child is
/// `minOccurs="1"` (same convention already confirmed for `<hyperlinks>`), so an empty
/// container must be omitted entirely, not emitted as `<dataValidations count="0"/>`.
pub(super) fn resolve_data_validations_for_sheet(
    vm: &Vm,
    sheet_key: &str,
    original: Option<&str>,
) -> Option<String> {
    let rules = vm.xl.data_validations.get(sheet_key)?;
    if rules.is_empty() {
        return None;
    }
    let body: String = rules
        .iter()
        .map(|r| {
            if r.dirty {
                reader::with_attr(&r.raw_span, "sqref", &format_sqref(&r.sqref))
            } else {
                r.raw_span.clone()
            }
        })
        .collect();
    Some(rebuild_counted_container(
        original,
        "dataValidations",
        rules.len(),
        &body,
    ))
}

/// Read-side mirror of `build_filter_column_xml` -- turns one `FilterColumn` into the
/// same `{"col_offset": ..., "type": ..., ...}` dict shape, shared by `autofilter()`
/// (standalone) and `tables()`'s own `autofilter_columns` key (0.16.0-B2), so the two
/// storage contexts report identically rather than duplicating this match.
#[cfg(feature = "python")]
pub(super) fn filter_column_to_pydict<'py>(
    py: Python<'py>,
    c: &reader::FilterColumn,
) -> PyResult<Bound<'py, PyDict>> {
    let cd = PyDict::new(py);
    cd.set_item("col_offset", c.col_offset)?;
    match &c.criteria {
        reader::FilterCriteria::Values(v) => {
            cd.set_item("type", "values")?;
            cd.set_item("values", v.clone())?;
        }
        reader::FilterCriteria::Custom {
            op1,
            val1,
            and,
            op2,
            val2,
        } => {
            cd.set_item("type", "custom")?;
            cd.set_item("operator", op1)?;
            cd.set_item("value", val1)?;
            cd.set_item("and_", *and)?;
            cd.set_item("operator2", op2.as_deref())?;
            cd.set_item("value2", val2.as_deref())?;
        }
        reader::FilterCriteria::Blank => {
            cd.set_item("type", "blank")?;
        }
        reader::FilterCriteria::Top10 { top, percent, val } => {
            cd.set_item("type", "top10")?;
            cd.set_item("top", *top)?;
            cd.set_item("percent", *percent)?;
            cd.set_item("val", *val)?;
        }
        reader::FilterCriteria::DateGroup(items) => {
            cd.set_item("type", "date_group")?;
            let groups = PyList::empty(py);
            for it in items {
                let gd = PyDict::new(py);
                gd.set_item("year", it.year)?;
                gd.set_item("month", it.month)?;
                gd.set_item("day", it.day)?;
                gd.set_item("hour", it.hour)?;
                gd.set_item("minute", it.minute)?;
                gd.set_item("second", it.second)?;
                gd.set_item("grouping", &it.date_time_grouping)?;
                groups.append(gd)?;
            }
            cd.set_item("groups", groups)?;
        }
    }
    Ok(cd)
}

/// Builds one `<filterColumn>` element fresh from a `FilterColumn` whose criteria was
/// just set via `set_*_filter` (`raw_span: None` -- nothing to preserve). Real shapes
/// verified against actual `openpyxl`-generated bytes for every variant (0.16.0-B),
/// not assumed from spec text alone -- see `internal_docs/autofilter-0.16.0-b-design.md`
/// Finding 3.
pub(super) fn build_filter_column_xml(fc: &reader::FilterColumn) -> String {
    let mut attrs = format!(" colId=\"{}\"", fc.col_offset);
    if fc.hidden_button {
        attrs.push_str(" hiddenButton=\"1\"");
    }
    if !fc.show_button {
        attrs.push_str(" showButton=\"0\"");
    }
    let body = match &fc.criteria {
        reader::FilterCriteria::Values(vals) => {
            let inner: String = vals
                .iter()
                .map(|v| format!("<filter val=\"{}\"/>", xml_escape(v)))
                .collect();
            format!("<filters>{inner}</filters>")
        }
        reader::FilterCriteria::Custom {
            op1,
            val1,
            and,
            op2,
            val2,
        } => {
            let mut inner = format!(
                "<customFilter operator=\"{}\" val=\"{}\"/>",
                xml_escape(op1),
                xml_escape(val1)
            );
            if let (Some(op2), Some(val2)) = (op2, val2) {
                inner.push_str(&format!(
                    "<customFilter operator=\"{}\" val=\"{}\"/>",
                    xml_escape(op2),
                    xml_escape(val2)
                ));
            }
            format!(
                "<customFilters and=\"{}\">{inner}</customFilters>",
                if *and { "1" } else { "0" }
            )
        }
        reader::FilterCriteria::Blank => "<filters blank=\"1\"/>".to_string(),
        reader::FilterCriteria::Top10 { top, percent, val } => {
            format!(
                "<top10 top=\"{}\" percent=\"{}\" val=\"{}\"/>",
                if *top { "1" } else { "0" },
                if *percent { "1" } else { "0" },
                val
            )
        }
        reader::FilterCriteria::DateGroup(items) => {
            let inner: String = items
                .iter()
                .map(|g| {
                    let mut a = String::new();
                    if let Some(y) = g.year {
                        a.push_str(&format!(" year=\"{y}\""));
                    }
                    if let Some(m) = g.month {
                        a.push_str(&format!(" month=\"{m}\""));
                    }
                    if let Some(d) = g.day {
                        a.push_str(&format!(" day=\"{d}\""));
                    }
                    if let Some(h) = g.hour {
                        a.push_str(&format!(" hour=\"{h}\""));
                    }
                    if let Some(mi) = g.minute {
                        a.push_str(&format!(" minute=\"{mi}\""));
                    }
                    if let Some(s) = g.second {
                        a.push_str(&format!(" second=\"{s}\""));
                    }
                    a.push_str(&format!(
                        " dateTimeGrouping=\"{}\"",
                        xml_escape(&g.date_time_grouping)
                    ));
                    format!("<dateGroupItem{a}/>")
                })
                .collect();
            format!("<filters calendarType=\"gregorian\">{inner}</filters>")
        }
    };
    format!("<filterColumn{attrs}>{body}</filterColumn>")
}

/// Regenerates `<autoFilter>` for a sheet whose autofilter was touched (add/remove/set/
/// clear a filter column, a real structural-edit shift, or a copy landing with no
/// original XML of its own) since load -- `vm.autofilters_touched` gates whether this
/// runs at all (see `write_xlsx_sheet`'s own call site: an untouched sheet's original
/// fragment passes through byte-identical instead). Each `FilterColumn`'s `raw_span` is
/// used as-is unless `dirty` (a structural-edit shift updated `col_offset` but not yet
/// `raw_span`, patched via `with_attr`) or absent (a freshly set/replaced column, built
/// fresh via `build_filter_column_xml`) -- mirrors `resolve_data_validations_for_sheet`'s
/// exact per-record preservation discipline. `None` when the autofilter was removed
/// entirely.
pub(super) fn resolve_autofilter_for_sheet(
    vm: &Vm,
    sheet_key: &str,
    original: Option<&str>,
) -> Option<String> {
    let af = vm.xl.autofilters.get(sheet_key)?;
    let body: String = af
        .columns
        .iter()
        .map(|c| match (&c.raw_span, c.dirty) {
            (Some(raw), false) => raw.clone(),
            (Some(raw), true) => reader::with_attr(raw, "colId", &c.col_offset.to_string()),
            (None, _) => build_filter_column_xml(c),
        })
        .collect();
    Some(rebuild_autofilter_container(
        original,
        &merge_rect_to_a1(&af.ref_range),
        &body,
    ))
}

/// Rebuilds `<autoFilter ref="...">...</autoFilter>` (or a bare self-closing
/// `<autoFilter ref="..."/>` when `body` is empty -- unlike `<dataValidation>`,
/// `<filterColumn>` has no `minOccurs="1"` constraint on its parent, confirmed against a
/// real bare `<autoFilter ref="A1:C4"/>` with zero filter columns, e.g. right after
/// `add_autofilter` before any column criteria is set), preserving every OTHER attribute
/// the original `<autoFilter>` had (there are none real Excel/openpyxl ever emit beyond
/// `ref`, but the mechanism doesn't assume that). Reuses `reader::with_attr` the same way
/// `rebuild_counted_container` does for `<dataValidations>`'s `count`, applied to `ref`
/// instead.
pub(super) fn rebuild_autofilter_container(
    original: Option<&str>,
    new_ref: &str,
    body: &str,
) -> String {
    let attrs_only = original
        .and_then(|span| {
            let open_end = span.find('>')?;
            span[..open_end].strip_prefix("<autoFilter")
        })
        .map(|raw| raw.trim_end().strip_suffix('/').unwrap_or(raw).to_string())
        .unwrap_or_default();
    let synthetic = format!("<autoFilter{attrs_only}/>");
    let with_ref = reader::with_attr(&synthetic, "ref", new_ref);
    let open = with_ref.trim_end().strip_suffix("/>").unwrap_or(&with_ref);
    if body.is_empty() {
        format!("{open}/>")
    } else {
        format!("{open}>{body}</autoFilter>")
    }
}

// ── ODS write ────────────────────────────────────────────────────────────────

/// A `<conditionalFormatting>` block from the source file, moved by the rows
/// and columns inserted or deleted since it was loaded: its ranges when the
/// sheet itself was edited, and the references in its formulas. `None` when
/// everything it applied to was deleted.
pub(super) fn shift_conditional_formatting(
    block: &str,
    sheet_key: &str,
    edits: &[(String, formula::RefAxis, formula::StructuralEdit)],
) -> Option<String> {
    let mut out = block.to_string();
    for (edited, axis, edit) in edits {
        if edited == sheet_key
            && let Some(start) = out.find(" sqref=\"").map(|i| i + 8)
            && let Some(len) = out[start..].find('"')
        {
            let areas: Vec<String> = out[start..start + len]
                .split_whitespace()
                .filter_map(|area| shift_area(area, *axis, *edit))
                .collect();
            if areas.is_empty() {
                return None;
            }
            out.replace_range(start..start + len, &areas.join(" "));
        }
        let mut from = 0;
        while let Some(start) = out[from..].find("<formula>").map(|i| from + i + 9) {
            let Some(len) = out[start..].find("</formula>") else {
                break;
            };
            let text = out[start..start + len]
                .replace("&lt;", "<")
                .replace("&gt;", ">")
                .replace("&quot;", "\"")
                .replace("&apos;", "'")
                .replace("&amp;", "&");
            from = start + len;
            if let Ok(Some(moved)) =
                formula::shift_references(&text, sheet_key, edited, *axis, *edit)
            {
                let moved = xml_escape(&moved);
                from = start + moved.len();
                out.replace_range(start..start + len, &moved);
            }
        }
    }
    Some(out)
}

/// One area of a `sqref` after `edit`; unreadable text is kept as it is.
fn shift_area(area: &str, axis: formula::RefAxis, edit: formula::StructuralEdit) -> Option<String> {
    let plain = area.replace('$', "");
    let (first, last) = plain.split_once(':').unwrap_or((&plain, &plain));
    let (Some((r1, c1)), Some((r2, c2))) = (
        crate::types::parse_cell_addr(first),
        crate::types::parse_cell_addr(last),
    ) else {
        return Some(area.to_string());
    };
    let (low, high) = match axis {
        formula::RefAxis::Row => (r1, r2),
        formula::RefAxis::Col => (c1, c2),
    };
    let low = formula::shift_bound_low(low, edit);
    let high = formula::shift_bound_high(high, edit);
    if i64::from(low) > high {
        return None;
    }
    let high = high as u32;
    let rect = match axis {
        formula::RefAxis::Row => ((low, c1), (high, c2)),
        formula::RefAxis::Col => ((r1, low), (r2, high)),
    };
    Some(format_sqref(&[rect]))
}
