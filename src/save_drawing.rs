//! Drawing shape rewriting.

use super::*;

/// Rewrite selected two-cell drawing anchors while preserving shape XML,
/// relationship IDs, and all extension content. Public VM coordinates have
/// already been validated as 1-based; OOXML markers are zero-based.
pub(super) fn rewrite_drawing_anchors(
    xml: &str,
    edits: &std::collections::HashMap<usize, vm::DrawingAnchorEdit>,
) -> Result<String, String> {
    fn next_anchor_open(xml: &str, cursor: usize) -> Option<usize> {
        let exact = xml[cursor..]
            .find("<xdr:twoCellAnchor>")
            .map(|offset| cursor + offset);
        let attributed = xml[cursor..]
            .find("<xdr:twoCellAnchor ")
            .map(|offset| cursor + offset);
        match (exact, attributed) {
            (Some(left), Some(right)) => Some(left.min(right)),
            (Some(position), None) | (None, Some(position)) => Some(position),
            (None, None) => None,
        }
    }

    fn replace_child_text(fragment: &str, element: &str, value: &str) -> Result<String, String> {
        let open = fragment
            .find(element)
            .ok_or_else(|| format!("drawing anchor is missing {element}"))?;
        let content_start = open + element.len();
        let closing = element.replace('<', "</");
        let close = content_start
            + fragment[content_start..]
                .find(&closing)
                .ok_or_else(|| format!("drawing anchor {element} is unterminated"))?;
        let mut out = String::with_capacity(fragment.len() + value.len());
        out.push_str(&fragment[..content_start]);
        out.push_str(value);
        out.push_str(&fragment[close..]);
        Ok(out)
    }

    fn replace_marker(anchor: &str, marker: &str, row: u32, col: u32) -> Result<String, String> {
        let open = anchor
            .find(marker)
            .ok_or_else(|| format!("drawing anchor is missing {marker}"))?;
        let content_start = open + marker.len();
        let closing = marker.replace('<', "</");
        let close = content_start
            + anchor[content_start..]
                .find(&closing)
                .ok_or_else(|| format!("drawing anchor {marker} is unterminated"))?;
        let marker_body = &anchor[content_start..close];
        let marker_body = replace_child_text(marker_body, "<xdr:col>", &col.to_string())?;
        let marker_body = replace_child_text(&marker_body, "<xdr:row>", &row.to_string())?;
        let mut out = String::with_capacity(anchor.len());
        out.push_str(&anchor[..content_start]);
        out.push_str(&marker_body);
        out.push_str(&anchor[close..]);
        Ok(out)
    }

    let mut ordered: Vec<_> = edits.iter().collect();
    ordered.sort_by_key(|(index, _)| std::cmp::Reverse(**index));
    let mut out = xml.to_string();
    for (&anchor_index, edit) in ordered {
        let mut cursor = 0;
        let mut selected = None;
        for current in 0..=anchor_index {
            let open = next_anchor_open(&out, cursor)
                .ok_or_else(|| format!("drawing anchor index {anchor_index} is out of range"))?;
            let close_rel = out[open..]
                .find("</xdr:twoCellAnchor>")
                .ok_or_else(|| "drawing twoCellAnchor is unterminated".to_string())?;
            let close = open + close_rel + "</xdr:twoCellAnchor>".len();
            if current == anchor_index {
                selected = Some((open, close));
                break;
            }
            cursor = close;
        }
        let (open, close) = selected.expect("anchor selection loop always selects its index");
        let anchor = &out[open..close];
        let anchor = replace_marker(anchor, "<xdr:from>", edit.from_row - 1, edit.from_col - 1)?;
        let anchor = replace_marker(&anchor, "<xdr:to>", edit.to_row - 1, edit.to_col - 1)?;
        out.replace_range(open..close, &anchor);
    }
    Ok(out)
}

/// Rewrites only the selected drawing anchor's non-visual shape name.
pub(super) fn rewrite_drawing_shape_attribute(
    xml: &str,
    edits: &std::collections::HashMap<usize, String>,
    attribute: &str,
) -> Result<String, String> {
    let mut ordered: Vec<_> = edits.iter().collect();
    ordered.sort_by_key(|(index, _)| std::cmp::Reverse(**index));
    let mut out = xml.to_string();
    for (&anchor_index, name) in ordered {
        let mut cursor = 0;
        let mut selected = None;
        for current in 0..=anchor_index {
            let candidates = [
                ("<xdr:twoCellAnchor>", "</xdr:twoCellAnchor>"),
                ("<xdr:twoCellAnchor ", "</xdr:twoCellAnchor>"),
                ("<xdr:oneCellAnchor>", "</xdr:oneCellAnchor>"),
                ("<xdr:oneCellAnchor ", "</xdr:oneCellAnchor>"),
                ("<xdr:absoluteAnchor>", "</xdr:absoluteAnchor>"),
                ("<xdr:absoluteAnchor ", "</xdr:absoluteAnchor>"),
            ];
            let (open, closing) = candidates
                .iter()
                .filter_map(|(opening, closing)| {
                    out[cursor..]
                        .find(opening)
                        .map(|offset| (cursor + offset, *closing))
                })
                .min_by_key(|(position, _)| *position)
                .ok_or_else(|| format!("drawing anchor index {anchor_index} is out of range"))?;
            let close_rel = out[open..]
                .find(closing)
                .ok_or_else(|| "drawing anchor is unterminated".to_string())?;
            let close = open + close_rel + closing.len();
            if current == anchor_index {
                selected = Some((open, close));
                break;
            }
            cursor = close;
        }
        let (open, close) = selected.expect("anchor selection loop always selects its index");
        let anchor = &out[open..close];
        let c_nv_pr = anchor
            .find("<xdr:cNvPr")
            .ok_or_else(|| "drawing anchor is missing <xdr:cNvPr>".to_string())?;
        let tag_end = c_nv_pr
            + anchor[c_nv_pr..]
                .find('>')
                .ok_or_else(|| "drawing cNvPr element is unterminated".to_string())?;
        let mut tag = anchor[c_nv_pr..=tag_end].to_string();
        let attr = format!("{attribute}=");
        if let Some(attr_rel) = tag.find(&attr) {
            let value_start = attr_rel + attr.len();
            let quote = tag.as_bytes()[value_start];
            if quote != b'"' && quote != b'\'' {
                return Err(format!("drawing cNvPr {attribute} attribute is malformed"));
            }
            let value_end = tag[value_start + 1..]
                .find(quote as char)
                .map(|rel| value_start + 1 + rel)
                .ok_or_else(|| format!("drawing cNvPr {attribute} attribute is unterminated"))?;
            tag.replace_range(value_start + 1..value_end, &xml_escape(name));
        } else if matches!(attribute, "descr" | "title" | "hidden") {
            let insert_at = tag
                .rfind("/>")
                .or_else(|| tag.rfind('>'))
                .ok_or_else(|| "drawing cNvPr element is malformed".to_string())?;
            tag.insert_str(insert_at, &format!(" {attribute}=\"{}\"", xml_escape(name)));
        } else {
            return Err(format!("drawing cNvPr is missing {attribute} attribute"));
        }
        let mut replacement = anchor.to_string();
        replacement.replace_range(c_nv_pr..=tag_end, &tag);
        out.replace_range(open..close, &replacement);
    }
    Ok(out)
}

/// Rewrites only existing DrawingML text runs in selected anchors. This is
/// deliberately limited to existing `<a:t>` content so shape structure and
/// unrelated rich-text runs remain opaque and unchanged.
pub(super) fn rewrite_drawing_shape_text(
    xml: &str,
    edits: &std::collections::HashMap<usize, String>,
) -> Result<String, String> {
    let indexed = edits
        .iter()
        .map(|(&anchor_index, text)| ((anchor_index, 0), text.clone()))
        .collect();
    rewrite_drawing_shape_text_runs(xml, &indexed)
}

pub(super) fn rewrite_drawing_shape_text_runs(
    xml: &str,
    edits: &std::collections::HashMap<(usize, usize), String>,
) -> Result<String, String> {
    let mut ordered: Vec<_> = edits.iter().collect();
    ordered.sort_by_key(|((anchor_index, run_index), _)| {
        std::cmp::Reverse((*anchor_index, *run_index))
    });
    let mut out = xml.to_string();
    for (&(anchor_index, run_index), text) in ordered {
        let mut cursor = 0;
        let mut selected = None;
        for current in 0..=anchor_index {
            let candidates = [
                ("<xdr:twoCellAnchor>", "</xdr:twoCellAnchor>"),
                ("<xdr:twoCellAnchor ", "</xdr:twoCellAnchor>"),
                ("<xdr:oneCellAnchor>", "</xdr:oneCellAnchor>"),
                ("<xdr:oneCellAnchor ", "</xdr:oneCellAnchor>"),
                ("<xdr:absoluteAnchor>", "</xdr:absoluteAnchor>"),
                ("<xdr:absoluteAnchor ", "</xdr:absoluteAnchor>"),
            ];
            let (open, closing) = candidates
                .iter()
                .filter_map(|(opening, closing)| {
                    out[cursor..]
                        .find(opening)
                        .map(|offset| (cursor + offset, *closing))
                })
                .min_by_key(|(position, _)| *position)
                .ok_or_else(|| format!("drawing anchor index {anchor_index} is out of range"))?;
            let close_rel = out[open..]
                .find(closing)
                .ok_or_else(|| "drawing anchor is unterminated".to_string())?;
            let close = open + close_rel + closing.len();
            if current == anchor_index {
                selected = Some((open, close));
                break;
            }
            cursor = close;
        }
        let (open, close) = selected.expect("anchor selection loop always selects its index");
        let anchor = &out[open..close];
        let mut text_open = None;
        let mut search_from = 0;
        for _ in 0..=run_index {
            let relative = anchor[search_from..].find("<a:t>").ok_or_else(|| {
                format!("drawing shape text run index {run_index} is out of range")
            })?;
            let absolute = search_from + relative;
            text_open = Some(absolute);
            search_from = absolute + "<a:t>".len();
        }
        let text_open = text_open.expect("text run selection loop always selects its index");
        let content_start = text_open + "<a:t>".len();
        let content_end = content_start
            + anchor[content_start..]
                .find("</a:t>")
                .ok_or_else(|| "drawing shape text run is unterminated".to_string())?;
        let mut replacement = anchor.to_string();
        replacement.replace_range(content_start..content_end, &xml_escape(text));
        out.replace_range(open..close, &replacement);
    }
    Ok(out)
}

/// Rewrites only an existing DrawingML transform rotation on the selected
/// document-order drawing anchors. The transform is intentionally not created
/// when absent because its geometry is required for a valid shape.
pub(super) fn rewrite_drawing_shape_rotation(
    xml: &str,
    edits: &std::collections::HashMap<usize, i32>,
) -> Result<String, String> {
    let mut ordered: Vec<_> = edits.iter().collect();
    ordered.sort_by_key(|(index, _)| std::cmp::Reverse(**index));
    let mut out = xml.to_string();
    for (&anchor_index, degrees) in ordered {
        let mut cursor = 0;
        let mut selected = None;
        for current in 0..=anchor_index {
            let candidates = [
                ("<xdr:twoCellAnchor>", "</xdr:twoCellAnchor>"),
                ("<xdr:twoCellAnchor ", "</xdr:twoCellAnchor>"),
                ("<xdr:oneCellAnchor>", "</xdr:oneCellAnchor>"),
                ("<xdr:oneCellAnchor ", "</xdr:oneCellAnchor>"),
                ("<xdr:absoluteAnchor>", "</xdr:absoluteAnchor>"),
                ("<xdr:absoluteAnchor ", "</xdr:absoluteAnchor>"),
            ];
            let (open, closing) = candidates
                .iter()
                .filter_map(|(opening, closing)| {
                    out[cursor..]
                        .find(opening)
                        .map(|offset| (cursor + offset, *closing))
                })
                .min_by_key(|(position, _)| *position)
                .ok_or_else(|| format!("drawing anchor index {anchor_index} is out of range"))?;
            let close_rel = out[open..]
                .find(closing)
                .ok_or_else(|| "drawing anchor is unterminated".to_string())?;
            let close = open + close_rel + closing.len();
            if current == anchor_index {
                selected = Some((open, close));
                break;
            }
            cursor = close;
        }
        let (open, close) = selected.expect("anchor selection loop always selects its index");
        let anchor = &out[open..close];
        let xfrm = anchor
            .find("<a:xfrm")
            .ok_or_else(|| "drawing shape is missing <a:xfrm>".to_string())?;
        let tag_end = xfrm
            + anchor[xfrm..]
                .find('>')
                .ok_or_else(|| "drawing shape transform is unterminated".to_string())?;
        let mut tag = anchor[xfrm..=tag_end].to_string();
        let value = i64::from(*degrees) * 60_000;
        if let Some(attr_rel) = tag.find("rot=") {
            let value_start = attr_rel + "rot=".len();
            let quote = tag.as_bytes()[value_start];
            if quote != b'"' && quote != b'\'' {
                return Err("drawing shape transform rot attribute is malformed".to_string());
            }
            let value_end = tag[value_start + 1..]
                .find(quote as char)
                .map(|rel| value_start + 1 + rel)
                .ok_or_else(|| {
                    "drawing shape transform rot attribute is unterminated".to_string()
                })?;
            tag.replace_range(value_start + 1..value_end, &value.to_string());
        } else {
            let insert_at = tag
                .rfind("/>")
                .or_else(|| tag.rfind('>'))
                .ok_or_else(|| "drawing shape transform is malformed".to_string())?;
            tag.insert_str(insert_at, &format!(" rot=\"{value}\""));
        }
        let mut replacement = anchor.to_string();
        replacement.replace_range(xfrm..=tag_end, &tag);
        out.replace_range(open..close, &replacement);
    }
    Ok(out)
}

pub(super) fn rewrite_drawing_shape_flip(
    xml: &str,
    edits: &std::collections::HashMap<usize, vm::DrawingShapeFlipEdit>,
) -> Result<String, String> {
    let mut ordered: Vec<_> = edits.iter().collect();
    ordered.sort_by_key(|(index, _)| std::cmp::Reverse(**index));
    let mut out = xml.to_string();
    for (&anchor_index, (flip_h, flip_v)) in ordered {
        let mut cursor = 0;
        let mut selected = None;
        for current in 0..=anchor_index {
            let candidates = [
                ("<xdr:twoCellAnchor>", "</xdr:twoCellAnchor>"),
                ("<xdr:twoCellAnchor ", "</xdr:twoCellAnchor>"),
                ("<xdr:oneCellAnchor>", "</xdr:oneCellAnchor>"),
                ("<xdr:oneCellAnchor ", "</xdr:oneCellAnchor>"),
                ("<xdr:absoluteAnchor>", "</xdr:absoluteAnchor>"),
                ("<xdr:absoluteAnchor ", "</xdr:absoluteAnchor>"),
            ];
            let (open, closing) = candidates
                .iter()
                .filter_map(|(opening, closing)| {
                    out[cursor..]
                        .find(opening)
                        .map(|offset| (cursor + offset, *closing))
                })
                .min_by_key(|(position, _)| *position)
                .ok_or_else(|| format!("drawing anchor index {anchor_index} is out of range"))?;
            let close_rel = out[open..]
                .find(closing)
                .ok_or_else(|| "drawing anchor is unterminated".to_string())?;
            let close = open + close_rel + closing.len();
            if current == anchor_index {
                selected = Some((open, close));
                break;
            }
            cursor = close;
        }
        let (open, close) = selected.expect("anchor selection loop always selects its index");
        let anchor = &out[open..close];
        let xfrm = anchor
            .find("<a:xfrm")
            .ok_or_else(|| "drawing shape is missing <a:xfrm>".to_string())?;
        let tag_end = xfrm
            + anchor[xfrm..]
                .find('>')
                .ok_or_else(|| "drawing shape transform is unterminated".to_string())?;
        let mut tag = anchor[xfrm..=tag_end].to_string();
        for (attribute, value) in [("flipH", *flip_h), ("flipV", *flip_v)] {
            let Some(value) = value else { continue };
            let value = if value { "1" } else { "0" };
            if let Some(attr_rel) = tag.find(&format!("{attribute}=")) {
                let value_start = attr_rel + attribute.len() + 1;
                let quote = tag.as_bytes()[value_start];
                if quote != b'"' && quote != b'\'' {
                    return Err(format!(
                        "drawing shape transform {attribute} attribute is malformed"
                    ));
                }
                let value_end = tag[value_start + 1..]
                    .find(quote as char)
                    .map(|rel| value_start + 1 + rel)
                    .ok_or_else(|| {
                        format!("drawing shape transform {attribute} attribute is unterminated")
                    })?;
                tag.replace_range(value_start + 1..value_end, value);
            } else {
                let insert_at = tag
                    .rfind("/>")
                    .or_else(|| tag.rfind('>'))
                    .ok_or_else(|| "drawing shape transform is malformed".to_string())?;
                tag.insert_str(insert_at, &format!(" {attribute}=\"{value}\""));
            }
        }
        let mut replacement = anchor.to_string();
        replacement.replace_range(xfrm..=tag_end, &tag);
        out.replace_range(open..close, &replacement);
    }
    Ok(out)
}

/// Rewrites the first solid RGB fill in the selected document-order drawing
/// anchors. If the shape has no solid fill, a minimal one is added to its
/// existing shape-properties element; no geometry or relationship is inferred.
pub(super) fn rewrite_drawing_shape_fill(
    xml: &str,
    edits: &std::collections::HashMap<usize, String>,
) -> Result<String, String> {
    let mut ordered: Vec<_> = edits.iter().collect();
    ordered.sort_by_key(|(index, _)| std::cmp::Reverse(**index));
    let mut out = xml.to_string();
    for (&anchor_index, color) in ordered {
        let mut cursor = 0;
        let mut selected = None;
        for current in 0..=anchor_index {
            let candidates = [
                ("<xdr:twoCellAnchor>", "</xdr:twoCellAnchor>"),
                ("<xdr:twoCellAnchor ", "</xdr:twoCellAnchor>"),
                ("<xdr:oneCellAnchor>", "</xdr:oneCellAnchor>"),
                ("<xdr:oneCellAnchor ", "</xdr:oneCellAnchor>"),
                ("<xdr:absoluteAnchor>", "</xdr:absoluteAnchor>"),
                ("<xdr:absoluteAnchor ", "</xdr:absoluteAnchor>"),
            ];
            let (open, closing) = candidates
                .iter()
                .filter_map(|(opening, closing)| {
                    out[cursor..]
                        .find(opening)
                        .map(|offset| (cursor + offset, *closing))
                })
                .min_by_key(|(position, _)| *position)
                .ok_or_else(|| format!("drawing anchor index {anchor_index} is out of range"))?;
            let close_rel = out[open..]
                .find(closing)
                .ok_or_else(|| "drawing anchor is unterminated".to_string())?;
            let close = open + close_rel + closing.len();
            if current == anchor_index {
                selected = Some((open, close));
                break;
            }
            cursor = close;
        }
        let (open, close) = selected.expect("anchor selection loop always selects its index");
        let anchor = &out[open..close];
        let sp_pr = anchor
            .find("<xdr:spPr")
            .ok_or_else(|| "drawing shape is missing <xdr:spPr>".to_string())?;
        let sp_pr_end = sp_pr
            + anchor[sp_pr..]
                .find('>')
                .ok_or_else(|| "drawing shape properties are unterminated".to_string())?;
        let solid_fill = anchor[sp_pr_end..]
            .find("<a:solidFill")
            .map(|offset| sp_pr_end + offset);
        let mut replacement = anchor.to_string();
        if let Some(solid_fill) = solid_fill {
            let color_start = solid_fill
                + anchor[solid_fill..]
                    .find("<a:srgbClr")
                    .ok_or_else(|| "drawing solid fill is missing <a:srgbClr>".to_string())?;
            let tag_end = color_start
                + anchor[color_start..]
                    .find('>')
                    .ok_or_else(|| "drawing RGB color is unterminated".to_string())?;
            let tag = &anchor[color_start..=tag_end];
            let attr_rel = tag
                .find("val=")
                .ok_or_else(|| "drawing RGB color is missing val".to_string())?;
            let value_start = color_start + attr_rel + "val=".len();
            let quote = anchor.as_bytes()[value_start];
            if quote != b'"' && quote != b'\'' {
                return Err("drawing RGB color val attribute is malformed".to_string());
            }
            let value_end = anchor[value_start + 1..]
                .find(quote as char)
                .map(|rel| value_start + 1 + rel)
                .ok_or_else(|| "drawing RGB color val attribute is unterminated".to_string())?;
            replacement.replace_range(value_start + 1..value_end, &color[2..]);
        } else {
            let close_tag = anchor[sp_pr_end..]
                .find("</xdr:spPr>")
                .map(|offset| sp_pr_end + offset)
                .ok_or_else(|| "drawing shape properties are unterminated".to_string())?;
            replacement.insert_str(
                close_tag,
                &format!(
                    "<a:solidFill><a:srgbClr val=\"{}\"/></a:solidFill>",
                    &color[2..]
                ),
            );
        }
        out.replace_range(open..close, &replacement);
    }
    Ok(out)
}

pub(super) fn rewrite_drawing_shape_line_color(
    xml: &str,
    edits: &std::collections::HashMap<usize, String>,
) -> Result<String, String> {
    let mut ordered: Vec<_> = edits.iter().collect();
    ordered.sort_by_key(|(index, _)| std::cmp::Reverse(**index));
    let mut out = xml.to_string();
    for (&anchor_index, color) in ordered {
        let mut cursor = 0;
        let mut selected = None;
        for current in 0..=anchor_index {
            let candidates = [
                ("<xdr:twoCellAnchor>", "</xdr:twoCellAnchor>"),
                ("<xdr:twoCellAnchor ", "</xdr:twoCellAnchor>"),
                ("<xdr:oneCellAnchor>", "</xdr:oneCellAnchor>"),
                ("<xdr:oneCellAnchor ", "</xdr:oneCellAnchor>"),
                ("<xdr:absoluteAnchor>", "</xdr:absoluteAnchor>"),
                ("<xdr:absoluteAnchor ", "</xdr:absoluteAnchor>"),
            ];
            let (open, closing) = candidates
                .iter()
                .filter_map(|(opening, closing)| {
                    out[cursor..]
                        .find(opening)
                        .map(|offset| (cursor + offset, *closing))
                })
                .min_by_key(|(position, _)| *position)
                .ok_or_else(|| format!("drawing anchor index {anchor_index} is out of range"))?;
            let close_rel = out[open..]
                .find(closing)
                .ok_or_else(|| "drawing anchor is unterminated".to_string())?;
            let close = open + close_rel + closing.len();
            if current == anchor_index {
                selected = Some((open, close));
                break;
            }
            cursor = close;
        }
        let (open, close) = selected.expect("anchor selection loop always selects its index");
        let anchor = &out[open..close];
        let line = anchor
            .find("<a:ln")
            .ok_or_else(|| "drawing shape is missing <a:ln>".to_string())?;
        let line_end = line
            + anchor[line..]
                .find("</a:ln>")
                .ok_or_else(|| "drawing shape line is unterminated".to_string())?;
        let line_body = &anchor[line..line_end];
        let color_rel = line_body
            .find("<a:srgbClr")
            .ok_or_else(|| "drawing shape line is missing <a:srgbClr>".to_string())?;
        let color_start = line + color_rel;
        let tag_end = color_start
            + anchor[color_start..]
                .find('>')
                .ok_or_else(|| "drawing line RGB color is unterminated".to_string())?;
        let tag = &anchor[color_start..=tag_end];
        let attr_rel = tag
            .find("val=")
            .ok_or_else(|| "drawing line RGB color is missing val".to_string())?;
        let value_start = color_start + attr_rel + "val=".len();
        let quote = anchor.as_bytes()[value_start];
        if quote != b'"' && quote != b'\'' {
            return Err("drawing line RGB color val attribute is malformed".to_string());
        }
        let value_end = anchor[value_start + 1..]
            .find(quote as char)
            .map(|rel| value_start + 1 + rel)
            .ok_or_else(|| "drawing line RGB color val attribute is unterminated".to_string())?;
        let mut replacement = anchor.to_string();
        replacement.replace_range(value_start + 1..value_end, &color[2..]);
        out.replace_range(open..close, &replacement);
    }
    Ok(out)
}

pub(super) fn rewrite_drawing_shape_line_width(
    xml: &str,
    edits: &std::collections::HashMap<usize, u32>,
) -> Result<String, String> {
    let mut ordered: Vec<_> = edits.iter().collect();
    ordered.sort_by_key(|(index, _)| std::cmp::Reverse(**index));
    let mut out = xml.to_string();
    for (&anchor_index, width) in ordered {
        let mut cursor = 0;
        let mut selected = None;
        for current in 0..=anchor_index {
            let candidates = [
                ("<xdr:twoCellAnchor>", "</xdr:twoCellAnchor>"),
                ("<xdr:twoCellAnchor ", "</xdr:twoCellAnchor>"),
                ("<xdr:oneCellAnchor>", "</xdr:oneCellAnchor>"),
                ("<xdr:oneCellAnchor ", "</xdr:oneCellAnchor>"),
                ("<xdr:absoluteAnchor>", "</xdr:absoluteAnchor>"),
                ("<xdr:absoluteAnchor ", "</xdr:absoluteAnchor>"),
            ];
            let (open, closing) = candidates
                .iter()
                .filter_map(|(opening, closing)| {
                    out[cursor..]
                        .find(opening)
                        .map(|offset| (cursor + offset, *closing))
                })
                .min_by_key(|(position, _)| *position)
                .ok_or_else(|| format!("drawing anchor index {anchor_index} is out of range"))?;
            let close_rel = out[open..]
                .find(closing)
                .ok_or_else(|| "drawing anchor is unterminated".to_string())?;
            let close = open + close_rel + closing.len();
            if current == anchor_index {
                selected = Some((open, close));
                break;
            }
            cursor = close;
        }
        let (open, close) = selected.expect("anchor selection loop always selects its index");
        let anchor = &out[open..close];
        let line = anchor
            .find("<a:ln")
            .ok_or_else(|| "drawing shape is missing <a:ln>".to_string())?;
        let tag_end = line
            + anchor[line..]
                .find('>')
                .ok_or_else(|| "drawing shape line is unterminated".to_string())?;
        let tag = &anchor[line..=tag_end];
        let attr_rel = tag.find("w=");
        let mut replacement = anchor.to_string();
        if let Some(attr_rel) = attr_rel {
            let value_start = line + attr_rel + 2;
            let quote = anchor.as_bytes()[value_start];
            if quote != b'"' && quote != b'\'' {
                return Err("drawing line width w attribute is malformed".to_string());
            }
            let value_end = anchor[value_start + 1..]
                .find(quote as char)
                .map(|rel| value_start + 1 + rel)
                .ok_or_else(|| "drawing line width w attribute is unterminated".to_string())?;
            replacement.replace_range(value_start + 1..value_end, &width.to_string());
        } else {
            let insert_at = tag_end;
            replacement.insert_str(insert_at, &format!(" w=\"{width}\""));
        }
        out.replace_range(open..close, &replacement);
    }
    Ok(out)
}

pub(super) fn rewrite_drawing_shape_line_dash(
    xml: &str,
    edits: &std::collections::HashMap<usize, String>,
) -> Result<String, String> {
    let mut ordered: Vec<_> = edits.iter().collect();
    ordered.sort_by_key(|(index, _)| std::cmp::Reverse(**index));
    let mut out = xml.to_string();
    for (&anchor_index, dash) in ordered {
        let mut cursor = 0;
        let mut selected = None;
        for current in 0..=anchor_index {
            let candidates = [
                ("<xdr:twoCellAnchor>", "</xdr:twoCellAnchor>"),
                ("<xdr:twoCellAnchor ", "</xdr:twoCellAnchor>"),
                ("<xdr:oneCellAnchor>", "</xdr:oneCellAnchor>"),
                ("<xdr:oneCellAnchor ", "</xdr:oneCellAnchor>"),
                ("<xdr:absoluteAnchor>", "</xdr:absoluteAnchor>"),
                ("<xdr:absoluteAnchor ", "</xdr:absoluteAnchor>"),
            ];
            let (open, closing) = candidates
                .iter()
                .filter_map(|(opening, closing)| {
                    out[cursor..]
                        .find(opening)
                        .map(|offset| (cursor + offset, *closing))
                })
                .min_by_key(|(position, _)| *position)
                .ok_or_else(|| format!("drawing anchor index {anchor_index} is out of range"))?;
            let close_rel = out[open..]
                .find(closing)
                .ok_or_else(|| "drawing anchor is unterminated".to_string())?;
            let close = open + close_rel + closing.len();
            if current == anchor_index {
                selected = Some((open, close));
                break;
            }
            cursor = close;
        }
        let (open, close) = selected.expect("anchor selection loop always selects its index");
        let anchor = &out[open..close];
        let line = anchor
            .find("<a:ln")
            .ok_or_else(|| "drawing shape is missing <a:ln>".to_string())?;
        let line_end = line
            + anchor[line..]
                .find("</a:ln>")
                .ok_or_else(|| "drawing shape line is unterminated".to_string())?;
        let line_body = &anchor[line..line_end];
        let dash_start = line_body
            .find("<a:prstDash")
            .ok_or_else(|| "drawing shape line is missing <a:prstDash>".to_string())?;
        let dash_start = line + dash_start;
        let tag_end = dash_start
            + anchor[dash_start..]
                .find('>')
                .ok_or_else(|| "drawing preset dash is unterminated".to_string())?;
        let tag = &anchor[dash_start..=tag_end];
        let attr_rel = tag
            .find("val=")
            .ok_or_else(|| "drawing preset dash is missing val".to_string())?;
        let value_start = dash_start + attr_rel + "val=".len();
        let quote = anchor.as_bytes()[value_start];
        if quote != b'"' && quote != b'\'' {
            return Err("drawing preset dash val attribute is malformed".to_string());
        }
        let value_end = anchor[value_start + 1..]
            .find(quote as char)
            .map(|rel| value_start + 1 + rel)
            .ok_or_else(|| "drawing preset dash val attribute is unterminated".to_string())?;
        let mut replacement = anchor.to_string();
        replacement.replace_range(value_start + 1..value_end, dash);
        out.replace_range(open..close, &replacement);
    }
    Ok(out)
}

/// Rewrites only the `prst` attribute of an existing DrawingML preset
/// geometry. Custom geometry and missing geometry are rejected.
pub(super) fn rewrite_drawing_shape_geometry(
    xml: &str,
    edits: &std::collections::HashMap<usize, String>,
) -> Result<String, String> {
    let mut ordered: Vec<_> = edits.iter().collect();
    ordered.sort_by_key(|(index, _)| std::cmp::Reverse(**index));
    let mut out = xml.to_string();
    for (&anchor_index, preset) in ordered {
        let mut cursor = 0;
        let mut selected = None;
        for current in 0..=anchor_index {
            let candidates = [
                ("<xdr:twoCellAnchor>", "</xdr:twoCellAnchor>"),
                ("<xdr:twoCellAnchor ", "</xdr:twoCellAnchor>"),
                ("<xdr:oneCellAnchor>", "</xdr:oneCellAnchor>"),
                ("<xdr:oneCellAnchor ", "</xdr:oneCellAnchor>"),
                ("<xdr:absoluteAnchor>", "</xdr:absoluteAnchor>"),
                ("<xdr:absoluteAnchor ", "</xdr:absoluteAnchor>"),
            ];
            let (open, closing) = candidates
                .iter()
                .filter_map(|(opening, closing)| {
                    out[cursor..]
                        .find(opening)
                        .map(|offset| (cursor + offset, *closing))
                })
                .min_by_key(|(position, _)| *position)
                .ok_or_else(|| format!("drawing anchor index {anchor_index} is out of range"))?;
            let close_rel = out[open..]
                .find(closing)
                .ok_or_else(|| "drawing anchor is unterminated".to_string())?;
            let close = open + close_rel + closing.len();
            if current == anchor_index {
                selected = Some((open, close));
                break;
            }
            cursor = close;
        }
        let (open, close) = selected.expect("anchor selection loop always selects its index");
        let anchor = &out[open..close];
        let geometry = anchor
            .find("<a:prstGeom")
            .ok_or_else(|| "drawing shape is missing <a:prstGeom>".to_string())?;
        let tag_end = geometry
            + anchor[geometry..]
                .find('>')
                .ok_or_else(|| "drawing preset geometry is unterminated".to_string())?;
        let tag = &anchor[geometry..=tag_end];
        let attr_rel = tag
            .find("prst=")
            .ok_or_else(|| "drawing preset geometry is missing prst".to_string())?;
        let value_start = open + geometry + attr_rel + "prst=".len();
        let quote = out.as_bytes()[value_start];
        if quote != b'"' && quote != b'\'' {
            return Err("drawing preset geometry prst attribute is malformed".to_string());
        }
        let value_end = out[value_start + 1..]
            .find(quote as char)
            .map(|rel| value_start + 1 + rel)
            .ok_or_else(|| "drawing preset geometry prst attribute is unterminated".to_string())?;
        out.replace_range(value_start + 1..value_end, preset);
    }
    Ok(out)
}
