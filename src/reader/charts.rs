//! Chart and drawing anchor parsing.

use super::*;

pub(super) fn chart_ref_from_formula(formula: &str) -> Option<MergeRect> {
    let address = formula
        .rsplit_once('!')
        .map(|(_, value)| value)
        .unwrap_or(formula);
    let mut parts = address.split(':');
    let start = parts.next()?.trim().replace('$', "");
    let end = parts.next()?.trim().replace('$', "");
    if parts.next().is_some() {
        return None;
    }
    Some((parse_cell_ref(&start)?, parse_cell_ref(&end)?))
}

pub(super) fn chart_text(xml: &str) -> String {
    let mut iter = XmlIter::new(xml);
    let mut in_text = false;
    let mut out = String::new();
    while let Some(event) = iter.next_ev() {
        match event {
            Ev::Open(tag, _) if tag.split(':').next_back() == Some("t") => in_text = true,
            Ev::Close(tag) if tag.split(':').next_back() == Some("t") => in_text = false,
            Ev::Text(text) if in_text => out.push_str(&text),
            _ => {}
        }
    }
    out
}

pub(super) fn axis_title(xml: &str, axis: &str) -> Option<String> {
    extract_all_raw_elements(xml, axis)
        .first()
        .and_then(|element| {
            extract_all_raw_elements(element, "title")
                .first()
                .map(|title| chart_text(title))
        })
        .filter(|title| !title.is_empty())
}

pub(super) fn chart_series_colors(xml: &str) -> Vec<String> {
    extract_all_raw_elements(xml, "ser")
        .into_iter()
        .filter_map(|series| {
            extract_all_raw_elements(&series, "srgbClr")
                .first()
                .and_then(|color| match XmlIter::new(color).next_ev() {
                    Some(Ev::Open(_, attrs)) | Some(Ev::SelfClose(_, attrs)) => {
                        attr_get(&attrs, "val").map(str::to_ascii_uppercase)
                    }
                    _ => None,
                })
                .filter(|value| value.len() == 6 && value.chars().all(|ch| ch.is_ascii_hexdigit()))
        })
        .collect()
}

pub(super) fn parse_chart_xml(xml: &str) -> Option<ChartDef> {
    let mut iter = XmlIter::new(xml);
    let mut refs = Vec::new();
    let mut in_formula = false;
    let mut formula = String::new();
    while let Some(event) = iter.next_ev() {
        match event {
            Ev::Open(tag, _) if tag.split(':').next_back() == Some("f") => {
                in_formula = true;
                formula.clear();
            }
            Ev::Close(tag) if tag.split(':').next_back() == Some("f") => {
                if let Some(range) = chart_ref_from_formula(&formula) {
                    refs.push(range);
                }
                in_formula = false;
            }
            Ev::Text(text) if in_formula => formula.push_str(&text),
            _ => {}
        }
    }
    // The first reference is the category range in the chart shapes emitted by
    // this project and by ordinary Excel bar/line charts. Remaining references
    // are value ranges; all must be compatible with one bounded rectangular source.
    let category = *refs.first()?;
    let mut end = category.1;
    for range in refs.iter().skip(1) {
        if range.0.0 != category.0.0 || range.1.0 != category.1.0 {
            return None;
        }
        end.1 = end.1.max(range.1.1);
    }
    // `parse_cell_ref` returns 1-based coordinates. Most charts reference data
    // rows only (for example A2:A3), so include the header row in the projection;
    // charts that explicitly reference row 1 already include that header.
    let start_row = category.0.0.saturating_sub(1).max(1);
    if end.0 < category.1.0 || end.1 < category.0.1 {
        return None;
    }
    Some(ChartDef {
        ref_range: ((start_row, category.0.1), end),
        chart_type: if xml.contains("lineChart") {
            "line"
        } else if xml.contains("barChart") {
            "bar"
        } else {
            return None;
        }
        .to_string(),
        title: extract_all_raw_elements(xml, "title")
            .first()
            .map(|title| chart_text(title))
            .unwrap_or_else(|| chart_text(xml)),
        x_axis_title: axis_title(xml, "catAx"),
        y_axis_title: axis_title(xml, "valAx"),
        // Any prefix, or the default namespace openpyxl writes.
        legend: xml.contains(":legend") || xml.contains("<legend"),
        series_colors: chart_series_colors(xml),
        width_cols: 7,
        height_rows: 16,
    })
}

pub(super) fn drawing_chart_anchors(xml: &str) -> Vec<(String, u32, u32)> {
    let mut out = Vec::new();
    for anchor_kind in ["twoCellAnchor", "oneCellAnchor"] {
        for anchor in extract_all_raw_elements(xml, anchor_kind) {
            let mut iter = XmlIter::new(&anchor);
            let mut section = 0u8;
            let mut element = String::new();
            let mut from_col = None;
            let mut from_row = None;
            let mut to_col = None;
            let mut to_row = None;
            let mut ext_cx = None;
            let mut ext_cy = None;
            let mut chart_rid = None;
            while let Some(event) = iter.next_ev() {
                match event {
                    Ev::Open(tag, attrs) => {
                        let local = tag.split(':').next_back().unwrap_or(tag);
                        match local {
                            "from" => section = 1,
                            "to" => section = 2,
                            "col" | "row" => element = local.to_string(),
                            "ext" => {
                                ext_cx = attr_get(&attrs, "cx")
                                    .and_then(|value| value.parse::<u32>().ok());
                                ext_cy = attr_get(&attrs, "cy")
                                    .and_then(|value| value.parse::<u32>().ok());
                            }
                            "chart" => chart_rid = attr_get(&attrs, "id").map(str::to_string),
                            _ => {}
                        }
                    }
                    Ev::Text(text) => {
                        let value = text.parse::<u32>().ok();
                        match (section, element.as_str()) {
                            (1, "col") => from_col = value,
                            (1, "row") => from_row = value,
                            (2, "col") => to_col = value,
                            (2, "row") => to_row = value,
                            _ => {}
                        }
                        element.clear();
                    }
                    Ev::Close(tag) => {
                        let local = tag.split(':').next_back().unwrap_or(tag);
                        if local == "from" || local == "to" {
                            section = 0;
                        }
                    }
                    Ev::SelfClose(tag, attrs) => match tag.split(':').next_back() {
                        Some("chart") => chart_rid = attr_get(&attrs, "id").map(str::to_string),
                        Some("ext") => {
                            ext_cx =
                                attr_get(&attrs, "cx").and_then(|value| value.parse::<u32>().ok());
                            ext_cy =
                                attr_get(&attrs, "cy").and_then(|value| value.parse::<u32>().ok());
                        }
                        _ => {}
                    },
                }
            }
            if let (Some(rid), Some(fc), Some(fr)) = (chart_rid, from_col, from_row) {
                let (width, height) = match anchor_kind {
                    "twoCellAnchor" => {
                        let (Some(tc), Some(tr)) = (to_col, to_row) else {
                            continue;
                        };
                        (tc.saturating_sub(fc).max(1), tr.saturating_sub(fr).max(1))
                    }
                    // Excel commonly uses 5,400,000 x 2,700,000 EMU for a
                    // seven-column by sixteen-row chart. Keep this projection
                    // approximate; the raw anchor remains available to native APIs.
                    _ => (
                        ext_cx
                            .map(|value| ((value + 385_714) / 771_428).clamp(1, 255))
                            .unwrap_or(1),
                        ext_cy
                            .map(|value| ((value + 84_375) / 168_750).clamp(1, 255))
                            .unwrap_or(1),
                    ),
                };
                out.push((rid, width, height));
            }
        }
    }
    out
}

pub(crate) fn resolve_part_target(base: &str, target: &str) -> String {
    if target.starts_with('/') {
        crate::normalize_part_path(target.trim_start_matches('/'))
    } else {
        crate::normalize_part_path(&format!("{base}{target}"))
    }
}
