//! What differs between two workbooks: values, formulas, types, formats and
//! structure, each reported separately.

use std::collections::{BTreeMap, BTreeSet};

use super::address;
use crate::diagnostics::{json_string, variant_to_json};
use crate::types::{CellContent, Variant};
use crate::vm::Vm;

const MAX_LISTED: usize = 1000;

/// One difference.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Change {
    /// `value`, `formula`, `type`, `number_format`, `style`, `sheet_added`,
    /// `sheet_removed`, `sheet_renamed`, `sheet_moved`, `name`, `merge`,
    /// `table`, `row_hidden`, `column_hidden`, `row_height` or `column_width`.
    pub kind: &'static str,
    /// Empty for workbook-level differences.
    pub sheet: String,
    /// Cell, range, name, row or column concerned; empty for a sheet.
    pub at: String,
    /// The old state as JSON text; `None` if there was nothing.
    pub before: Option<String>,
    /// The new state as JSON text; `None` if there is nothing now.
    pub after: Option<String>,
}

/// The result of [`diff`].
#[derive(Debug, Clone, Default)]
pub struct DiffReport {
    /// At most 1,000; `counts` covers every difference.
    pub changes: Vec<Change>,
    /// How many differences there are of each kind.
    pub counts: BTreeMap<&'static str, usize>,
}

impl DiffReport {
    pub fn total(&self) -> usize {
        self.counts.values().sum()
    }

    pub fn is_empty(&self) -> bool {
        self.counts.is_empty()
    }

    fn push(
        &mut self,
        kind: &'static str,
        sheet: &str,
        at: String,
        before: Option<String>,
        after: Option<String>,
    ) {
        *self.counts.entry(kind).or_default() += 1;
        if self.changes.len() < MAX_LISTED {
            self.changes.push(Change {
                kind,
                sheet: sheet.to_string(),
                at,
                before,
                after,
            });
        }
    }

    pub fn to_json(&self) -> String {
        let optional = |v: &Option<String>| v.clone().unwrap_or_else(|| "null".into());
        let counts: Vec<String> = self
            .counts
            .iter()
            .map(|(k, n)| format!("{}:{n}", json_string(k)))
            .collect();
        let changes: Vec<String> = self
            .changes
            .iter()
            .map(|c| {
                format!(
                    "{{\"kind\":{},\"sheet\":{},\"at\":{},\"before\":{},\"after\":{}}}",
                    json_string(c.kind),
                    json_string(&c.sheet),
                    json_string(&c.at),
                    optional(&c.before),
                    optional(&c.after),
                )
            })
            .collect();
        format!(
            "{{\"schema_version\":1,\"ok\":true,\"total\":{},\"counts\":{{{}}},\"changes\":[{}]}}",
            self.total(),
            counts.join(","),
            changes.join(",")
        )
    }
}

fn type_name(value: &Variant) -> &'static str {
    match value {
        Variant::Integer(_) | Variant::Float(_) => "number",
        Variant::Str(_) => "text",
        Variant::Boolean(_) => "boolean",
        Variant::Error(_) => "error",
        Variant::Empty | Variant::Null => "empty",
        _ => "other",
    }
}

/// The cell's value as a file stores it: a date is a number with a date
/// format, and the format is compared on its own.
fn stored(cell: Option<&CellContent>) -> Variant {
    match cell.map(|c| &c.value) {
        Some(Variant::Date(serial)) => Variant::Integer(*serial),
        Some(other) => other.clone(),
        None => Variant::Empty,
    }
}

fn formula_of(cell: Option<&CellContent>) -> Option<&str> {
    cell.and_then(|c| c.formula.as_deref())
        .map(|f| f.trim_start_matches('='))
}

/// Compare `before` with `after`. Cells are matched by sheet name and
/// address, so an inserted row shows as changes to every row below it. A
/// date is compared as the number a file stores.
///
/// Both are `&mut` only to read their stylesheets on first use.
pub fn diff(before: &mut Vm, after: &mut Vm) -> DiffReport {
    let mut report = DiffReport::default();
    let titles = |vm: &Vm| -> Vec<(String, String)> {
        vm.sheet_titles()
            .into_iter()
            .map(|t| (t.to_lowercase(), t))
            .collect()
    };
    let (old, new) = (titles(before), titles(after));
    let has = |list: &[(String, String)], key: &str| list.iter().any(|(k, _)| k == key);
    let mut removed: Vec<&(String, String)> = old.iter().filter(|(k, _)| !has(&new, k)).collect();
    let mut added: Vec<&(String, String)> = new.iter().filter(|(k, _)| !has(&old, k)).collect();
    // A sheet that disappeared while an identical one appeared was renamed.
    removed.retain(|(old_key, old_title)| {
        let same = added
            .iter()
            .position(|(new_key, _)| same_cells(before, old_key, after, new_key));
        match same {
            Some(i) => {
                let (_, new_title) = added.remove(i);
                report.push(
                    "sheet_renamed",
                    "",
                    String::new(),
                    Some(json_string(old_title)),
                    Some(json_string(new_title)),
                );
                false
            }
            None => true,
        }
    });
    for (_, title) in removed {
        report.push(
            "sheet_removed",
            title,
            String::new(),
            Some(json_string(title)),
            None,
        );
    }
    for (_, title) in added {
        report.push(
            "sheet_added",
            title,
            String::new(),
            None,
            Some(json_string(title)),
        );
    }
    let common = |list: &[(String, String)], other: &[(String, String)]| -> Vec<String> {
        list.iter()
            .filter(|(k, _)| has(other, k))
            .map(|(k, _)| k.clone())
            .collect()
    };
    let (old_order, new_order) = (common(&old, &new), common(&new, &old));
    if old_order != new_order {
        let list = |v: &[String]| json_string(&v.join(", "));
        report.push(
            "sheet_moved",
            "",
            String::new(),
            Some(list(&old_order)),
            Some(list(&new_order)),
        );
    }
    for (key, title) in &new {
        if has(&old, key) {
            diff_sheet(&mut report, before, after, key, title);
        }
    }
    let names = |vm: &Vm| -> BTreeMap<String, String> {
        vm.defined_names().unwrap_or_default().into_iter().collect()
    };
    let (old_names, new_names) = (names(before), names(after));
    for name in old_names
        .keys()
        .chain(new_names.keys())
        .collect::<BTreeSet<_>>()
    {
        let (a, b) = (old_names.get(name), new_names.get(name));
        if a != b {
            report.push(
                "name",
                "",
                name.clone(),
                a.map(|v| json_string(v)),
                b.map(|v| json_string(v)),
            );
        }
    }
    report
}

fn same_cells(a: &Vm, a_key: &str, b: &Vm, b_key: &str) -> bool {
    let (Some(a), Some(b)) = (a.get_sheet_cells(a_key), b.get_sheet_cells(b_key)) else {
        return false;
    };
    !a.is_empty()
        && a.len() == b.len()
        && a.iter().zip(b.iter()).all(|((pa, ca), (pb, cb))| {
            pa == pb && ca.value == cb.value && formula_of(Some(ca)) == formula_of(Some(cb))
        })
}

fn diff_sheet(report: &mut DiffReport, before: &mut Vm, after: &mut Vm, key: &str, title: &str) {
    let mut positions: BTreeSet<(u32, u32)> = BTreeSet::new();
    let mut styled: BTreeSet<(u32, u32)> = BTreeSet::new();
    for vm in [&*before, &*after] {
        if let Some(cells) = vm.get_sheet_cells(key) {
            positions.extend(cells.keys().copied());
        }
        styled.extend(vm.styled_cells(key));
    }
    for &pos in &positions {
        let at = || address(pos.0, pos.1);
        let old = before.get_sheet_cells(key).and_then(|c| c.get(&pos));
        let new = after.get_sheet_cells(key).and_then(|c| c.get(&pos));
        let (old_formula, new_formula) = (formula_of(old), formula_of(new));
        if old_formula != new_formula {
            let text = |f: Option<&str>| f.map(|f| json_string(&format!("={f}")));
            report.push("formula", title, at(), text(old_formula), text(new_formula));
        }
        let old_value = &stored(old);
        let new_value = &stored(new);
        let (old_type, new_type) = (type_name(old_value), type_name(new_value));
        let (old_json, new_json) = (variant_to_json(old_value), variant_to_json(new_value));
        let json = |v: &str, t: &str| (t != "empty").then(|| v.to_string());
        if old_type != new_type && old_type != "empty" && new_type != "empty" {
            let typed =
                |v: &str, t: &str| Some(format!("{{\"type\":{},\"value\":{v}}}", json_string(t)));
            report.push(
                "type",
                title,
                at(),
                typed(&old_json, old_type),
                typed(&new_json, new_type),
            );
        } else if old_json != new_json || old_type != new_type {
            report.push(
                "value",
                title,
                at(),
                json(&old_json, old_type),
                json(&new_json, new_type),
            );
        }
    }
    positions.extend(styled.iter().copied());
    for &(row, col) in &positions {
        let at = || address(row, col);
        let old_format = before
            .cell_number_format_on_sheet(key, row, col)
            .map(str::to_string);
        let new_format = after
            .cell_number_format_on_sheet(key, row, col)
            .map(str::to_string);
        if old_format != new_format {
            report.push(
                "number_format",
                title,
                at(),
                old_format.as_deref().map(json_string),
                new_format.as_deref().map(json_string),
            );
        }
        if !styled.contains(&(row, col)) {
            continue;
        }
        let a = before.cell_format(key, row, col);
        let b = after.cell_format(key, row, col);
        if a != b {
            report.push(
                "style",
                title,
                at(),
                Some(json_string(&a.describe_difference(&b, false))),
                Some(json_string(&a.describe_difference(&b, true))),
            );
        }
    }
    diff_sheet_layout(report, before, after, key, title);
}

fn diff_sheet_layout(report: &mut DiffReport, before: &Vm, after: &Vm, key: &str, title: &str) {
    let old: BTreeSet<String> = before.merged_ranges_text(key).into_iter().collect();
    let new: BTreeSet<String> = after.merged_ranges_text(key).into_iter().collect();
    for range in old.symmetric_difference(&new) {
        let there = |set: &BTreeSet<String>| set.contains(range).then(|| json_string(range));
        report.push("merge", title, range.clone(), there(&old), there(&new));
    }
    let old: BTreeMap<String, String> = before.table_ranges(key).into_iter().collect();
    let new: BTreeMap<String, String> = after.table_ranges(key).into_iter().collect();
    for name in old.keys().chain(new.keys()).collect::<BTreeSet<_>>() {
        let (a, b) = (old.get(name), new.get(name));
        if a != b {
            report.push(
                "table",
                title,
                name.clone(),
                a.map(|v| json_string(v)),
                b.map(|v| json_string(v)),
            );
        }
    }
    for (kind, old, new) in [
        (
            "row_hidden",
            before.hidden_rows_on_sheet(key),
            after.hidden_rows_on_sheet(key),
        ),
        (
            "column_hidden",
            before.hidden_columns_on_sheet(key),
            after.hidden_columns_on_sheet(key),
        ),
    ] {
        let old: BTreeSet<u32> = old.into_iter().collect();
        let new: BTreeSet<u32> = new.into_iter().collect();
        for index in old.symmetric_difference(&new) {
            let flag = |set: &BTreeSet<u32>| Some(set.contains(index).to_string());
            report.push(kind, title, index.to_string(), flag(&old), flag(&new));
        }
    }
    // Sizes are only known for rows and columns the sheet has cells in.
    let mut rows = BTreeSet::new();
    let mut cols = BTreeSet::new();
    for vm in [before, after] {
        if let Some(cells) = vm.get_sheet_cells(key) {
            for &(r, c) in cells.keys() {
                rows.insert(r);
                cols.insert(c);
            }
        }
    }
    for row in rows {
        let (a, b) = (
            before.row_height_on_sheet(key, row),
            after.row_height_on_sheet(key, row),
        );
        if a != b {
            let text = |v: Option<f64>| v.map(|v| v.to_string());
            report.push("row_height", title, row.to_string(), text(a), text(b));
        }
    }
    for col in cols {
        let (a, b) = (
            before.column_width_on_sheet(key, col),
            after.column_width_on_sheet(key, col),
        );
        if a != b {
            let text = |v: Option<f64>| v.map(|v| v.to_string());
            report.push("column_width", title, address(1, col), text(a), text(b));
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::analysis::tests_support::vm;

    fn kinds(report: &DiffReport) -> Vec<(&str, &str)> {
        report
            .changes
            .iter()
            .map(|c| (c.kind, c.at.as_str()))
            .collect()
    }

    #[test]
    fn a_changed_formula_with_the_same_result_is_reported() {
        let mut before = vm(&[("A1", "2"), ("B1", "=A1*2")]);
        let mut after = vm(&[("A1", "2"), ("B1", "=A1+2")]);
        before.recalculate_all().unwrap();
        after.recalculate_all().unwrap();
        assert_eq!(kinds(&diff(&mut before, &mut after)), [("formula", "B1")]);
        let mut same = before.fork();
        assert!(diff(&mut before, &mut same).is_empty());
    }

    #[test]
    fn types_formats_merges_and_sheets_are_separate_kinds() {
        let mut before = vm(&[("A1", "2"), ("B1", "3")]);
        let mut after = before.fork();
        after
            .set_cell_value(1, 1, Variant::Str("2".into()))
            .unwrap();
        after.set_number_format_on_sheet("sheet1", 1, 2, 1, 2, "0.00");
        after.merge_cells("sheet1", 3, 1, 3, 2).unwrap();
        after.ensure_sheet("Extra");
        let report = diff(&mut before, &mut after);
        assert_eq!(
            kinds(&report),
            [
                ("sheet_added", ""),
                ("type", "A1"),
                ("number_format", "B1"),
                ("merge", "A3:B3"),
            ]
        );
        assert!(report.to_json().contains("\"type\":\"text\""));
    }
}
