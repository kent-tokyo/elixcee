//! Column attributes and cell-style bookkeeping for save.

use super::*;

#[cfg_attr(not(feature = "python"), allow(dead_code))]
pub(super) type RangeBounds = ((u32, u32), (u32, u32));

/// Per-sheet, per-cell style index -- `Vm::cell_style_indices`'s own shape, reused here
/// for `resolve_pending_number_formats`'s "effective" (edits applied) return value.
pub(super) type StyleIndexMap =
    std::collections::HashMap<String, std::collections::HashMap<(u32, u32), u32>>;

pub(super) fn pending_cell_style_sheets(vm: &Vm) -> std::collections::HashSet<String> {
    vm.xl
        .pending_number_formats
        .keys()
        .chain(vm.xl.pending_style_attrs.keys())
        .chain(vm.xl.pending_style_copies.keys())
        .filter(|key| {
            vm.xl
                .pending_number_formats
                .get(*key)
                .is_some_and(|edits| !edits.is_empty())
                || vm
                    .xl
                    .pending_style_attrs
                    .get(*key)
                    .is_some_and(|edits| !edits.is_empty())
                || vm
                    .xl
                    .pending_style_copies
                    .get(*key)
                    .is_some_and(|edits| !edits.is_empty())
        })
        .cloned()
        .collect()
}

pub(super) fn clone_pending_cell_style_sheets(
    vm: &Vm,
    starting: &StyleIndexMap,
    sheets: &std::collections::HashSet<String>,
) -> StyleIndexMap {
    sheets
        .iter()
        .map(|sheet| {
            (
                sheet.clone(),
                starting
                    .get(sheet)
                    .or_else(|| vm.xl.cell_style_indices.get(sheet))
                    .cloned()
                    .unwrap_or_default(),
            )
        })
        .collect()
}

/// `<cols>` emission's merge-by-exact-range accumulator (`write_xlsx_sheet`) --
/// `(hidden, width, style, outline)`, one entry per exact `(min,max)` range.
pub(super) type ColAttrs = (
    bool,
    Option<f64>,
    Option<u32>,
    Option<vm::outline::OutlineEntry>,
);
pub(super) type ColAttrsMap = std::collections::BTreeMap<(u32, u32), ColAttrs>;

/// ` outlineLevel="n"` / ` collapsed="1"` for a `<row>` or `<col>`.
pub(super) fn outline_attrs(entry: Option<vm::outline::OutlineEntry>) -> String {
    let Some(entry) = entry else {
        return String::new();
    };
    let mut out = String::new();
    if entry.level > 0 {
        out.push_str(&format!(" outlineLevel=\"{}\"", entry.level));
    }
    if entry.collapsed {
        out.push_str(" collapsed=\"1\"");
    }
    out
}

/// Removes attribute `attr` from an element's opening tag.
pub(super) fn remove_xml_attr(xml: &str, attr: &str) -> String {
    let needle = format!(" {attr}=\"");
    let Some(start) = xml.find(&needle) else {
        return xml.to_string();
    };
    let value_start = start + needle.len();
    let Some(len) = xml[value_start..].find('"') else {
        return xml.to_string();
    };
    format!("{}{}", &xml[..start], &xml[value_start + len + 1..])
}

/// Turns `ColAttrsMap`'s possibly-overlapping exact ranges into disjoint
/// `<col>` ranges. Excel rejects a worksheet whose `<col>` elements overlap
/// (it shows the repair prompt), which happens when, e.g., a hidden column sits
/// inside a wider width range. Each column takes the union of every range that
/// covers it; adjacent columns with identical attributes are merged again.
/// Non-overlapping input is returned unchanged.
pub(super) fn disjoint_col_attrs(map: ColAttrsMap) -> Vec<((u32, u32), ColAttrs)> {
    let entries: Vec<_> = map.into_iter().collect();
    if entries.windows(2).all(|w| w[0].0.1 < w[1].0.0) {
        return entries;
    }
    let mut points: Vec<u32> = entries
        .iter()
        .flat_map(|&((min, max), _)| [min, max.saturating_add(1)])
        .collect();
    points.sort_unstable();
    points.dedup();
    let mut out: Vec<((u32, u32), ColAttrs)> = Vec::new();
    for pair in points.windows(2) {
        let (start, end) = (pair[0], pair[1] - 1);
        let mut covered = false;
        let mut attrs: ColAttrs = (false, None, None, None);
        for &((min, max), (hidden, width, style, outline)) in &entries {
            if min <= start && end <= max {
                covered = true;
                attrs.0 |= hidden;
                attrs.1 = width.or(attrs.1);
                attrs.2 = style.or(attrs.2);
                attrs.3 = outline.or(attrs.3);
            }
        }
        if !covered {
            continue;
        }
        match out.last_mut() {
            Some(((_, prev_end), prev)) if *prev_end + 1 == start && *prev == attrs => {
                *prev_end = end;
            }
            _ => out.push(((start, end), attrs)),
        }
    }
    out
}
