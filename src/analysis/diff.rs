//! What differs between two workbooks: values, formulas, types, formats and
//! structure, each reported separately.

use std::collections::{BTreeMap, BTreeSet, HashSet};

use super::{address, align};
use crate::diagnostics::{json_string, variant_to_json};
use crate::reader::review;
use crate::types::{CellContent, Variant};
use crate::vm::Vm;

const MAX_LISTED: usize = 1000;

/// One difference.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Change {
    /// `value`, `formula`, `type`, `number_format`, `style`, `sheet_added`,
    /// `sheet_removed`, `sheet_renamed`, `sheet_moved`, `name`, `merge`,
    /// `table`, `row_hidden`, `column_hidden`, `row_height`, `column_width`,
    /// `row_inserted`, `row_deleted`, `column_inserted`, `column_deleted`,
    /// `conditional_format`, `data_validation`, `chart`, `image` or
    /// `part_removed`.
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

/// Inserts into or deletes from `before` the rows and columns that `after`
/// gained or lost, reporting each block, so that the cells below or beside them
/// are compared with the ones they moved to. Returns the inserted rows and
/// columns, whose cells are already listed with their block.
fn align_sheet(
    report: &mut DiffReport,
    before: &mut Vm,
    after: &Vm,
    key: &str,
    title: &str,
) -> (HashSet<u32>, HashSet<u32>) {
    let mut rows = HashSet::new();
    let mut cols = HashSet::new();
    for columns in [false, true] {
        for block in align::blocks(before, after, key, columns, &rows) {
            let (first, count) = (block.at, block.count);
            let line = |n: u32| {
                if columns {
                    address(1, n).trim_end_matches('1').to_string()
                } else {
                    n.to_string()
                }
            };
            let at = if count == 1 {
                line(first)
            } else {
                format!("{}:{}", line(first), line(first + count - 1))
            };
            let contents = |vm: &Vm| lines_json(vm, key, columns, first..first + count);
            let (kind, old, new, done) = match (columns, block.inserted) {
                (false, true) => (
                    "row_inserted",
                    None,
                    Some(contents(after)),
                    before.insert_rows_on_sheet(key, first, count),
                ),
                (false, false) => (
                    "row_deleted",
                    Some(contents(before)),
                    None,
                    before.delete_rows_on_sheet(key, first, count),
                ),
                (true, true) => (
                    "column_inserted",
                    None,
                    Some(contents(after)),
                    before.insert_cols_on_sheet(key, first, count),
                ),
                (true, false) => (
                    "column_deleted",
                    Some(contents(before)),
                    None,
                    before.delete_cols_on_sheet(key, first, count),
                ),
            };
            // A protected sheet refuses the edit: compare it as it is.
            if done.is_err() {
                break;
            }
            if block.inserted {
                let lines = if columns { &mut cols } else { &mut rows };
                lines.extend(first..first + count);
            }
            report.push(kind, title, at, old, new);
        }
    }
    (rows, cols)
}

/// The non-empty cells of the given rows or columns, as a JSON object.
fn lines_json(vm: &Vm, key: &str, columns: bool, lines: std::ops::Range<u32>) -> String {
    let mut cells: Vec<String> = Vec::new();
    for (&(row, col), cell) in vm.get_sheet_cells(key).into_iter().flatten() {
        if !lines.contains(if columns { &col } else { &row }) {
            continue;
        }
        let value = match formula_of(Some(cell)) {
            Some(f) => json_string(&format!("={f}")),
            None => match stored(Some(cell)) {
                Variant::Empty => continue,
                value => variant_to_json(&value),
            },
        };
        cells.push(format!("{}:{value}", json_string(&address(row, col))));
    }
    format!("{{{}}}", cells.join(","))
}

/// Compares what [`diff`] cannot see in a loaded workbook: conditional formats,
/// data validation, charts and images on each sheet, and package parts that
/// `after` no longer has. Both paths must be `.xlsx` or `.xlsm` files;
/// otherwise nothing is added and `false` is returned.
pub fn diff_packages(report: &mut DiffReport, before: &str, after: &str) -> bool {
    let (Some(old), Some(new)) = (review::features(before), review::features(after)) else {
        return false;
    };
    for (key, a) in &old.sheets {
        let Some(b) = new.sheets.get(key) else {
            continue;
        };
        let new_name = b.name.clone();
        // The rows and columns `diff` found inserted or deleted also move the
        // ranges and the formulas of the rules on them.
        let moves = moves(report, key);
        let moved = |rules: &BTreeMap<String, String>, shift: bool| -> BTreeMap<String, String> {
            rules
                .iter()
                .map(|(range, rule)| {
                    if moves.is_empty() {
                        return (range.clone(), rule.clone());
                    }
                    let range = if shift {
                        shift_ranges(range, &moves)
                    } else {
                        range.clone()
                    };
                    (range, review::without_references(rule))
                })
                .collect()
        };
        let (a_conditional, b_conditional) =
            (moved(&a.conditional, true), moved(&b.conditional, false));
        let (a_validation, b_validation) =
            (moved(&a.validation, true), moved(&b.validation, false));
        for (kind, a, b) in [
            ("conditional_format", &a_conditional, &b_conditional),
            ("data_validation", &a_validation, &b_validation),
        ] {
            for range in a.keys().chain(b.keys()).collect::<BTreeSet<_>>() {
                let (a, b) = (a.get(range), b.get(range));
                if a != b {
                    let json = |v: Option<&String>| v.map(|v| json_string(v));
                    report.push(kind, &new_name, range.clone(), json(a), json(b));
                }
            }
        }
        for (kind, a, b) in [
            ("chart", &a.charts, &b.charts),
            ("image", &a.images, &b.images),
        ] {
            if a != b {
                let count = |v: &[u64]| Some(v.len().to_string());
                report.push(kind, &new_name, String::new(), count(a), count(b));
            }
        }
    }
    // A saver rebuilds these two from the cells.
    let rebuilt = ["xl/calcChain.xml", "xl/sharedStrings.xml"];
    for part in old.parts.difference(&new.parts) {
        if !rebuilt.contains(&part.as_str()) {
            report.push("part_removed", "", part.clone(), Some("true".into()), None);
        }
    }
    true
}

/// The inserted and deleted blocks of a sheet, as `(columns, inserted, first,
/// count)` in the order they were applied.
fn moves(report: &DiffReport, key: &str) -> Vec<(bool, bool, u32, u32)> {
    report
        .changes
        .iter()
        .filter(|c| c.sheet.to_lowercase() == key)
        .filter_map(|c| {
            let (columns, inserted) = match c.kind {
                "row_inserted" => (false, true),
                "row_deleted" => (false, false),
                "column_inserted" => (true, true),
                "column_deleted" => (true, false),
                _ => return None,
            };
            let number = |text: &str| {
                if columns {
                    crate::types::parse_cell_addr(&format!("{text}1")).map(|(_, col)| col)
                } else {
                    text.parse().ok()
                }
            };
            let (first, last) = c.at.split_once(':').unwrap_or((&c.at, &c.at));
            let (first, last) = (number(first)?, number(last)?);
            Some((columns, inserted, first, last - first + 1))
        })
        .collect()
}

/// A space-separated range list such as `sqref`, after `moves`.
fn shift_ranges(ranges: &str, moves: &[(bool, bool, u32, u32)]) -> String {
    let shift = |corner: &str, end: bool| -> Option<String> {
        let (mut row, mut col) = crate::types::parse_cell_addr(&corner.replace('$', ""))?;
        for &(columns, inserted, first, count) in moves {
            let line = if columns { &mut col } else { &mut row };
            if *line >= first {
                *line = if inserted {
                    *line + count
                } else if *line >= first + count {
                    *line - count
                } else {
                    // The corner was deleted: clamp to what survives.
                    first.saturating_sub(u32::from(end)).max(1)
                };
            }
        }
        Some(address(row, col))
    };
    ranges
        .split_whitespace()
        .map(|range| {
            let moved = match range.split_once(':') {
                Some((a, b)) => shift(a, false)
                    .zip(shift(b, true))
                    .map(|(a, b)| format!("{a}:{b}")),
                None => shift(range, false),
            };
            moved.unwrap_or_else(|| range.to_string())
        })
        .collect::<Vec<_>>()
        .join(" ")
}

/// Compare `before` with `after`. Sheets are matched by name and cells by
/// address, after allowing for rows and columns inserted or deleted, which are
/// reported once as a block. Addresses are those of `after`. A date is
/// compared as the number a file stores.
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
    // The block alignment edits a copy of `before`.
    let mut aligned = before.fork();
    for (key, title) in &new {
        if has(&old, key) {
            let inserted = align_sheet(&mut report, &mut aligned, after, key, title);
            diff_sheet(&mut report, &mut aligned, after, key, title, &inserted);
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

fn diff_sheet(
    report: &mut DiffReport,
    before: &mut Vm,
    after: &mut Vm,
    key: &str,
    title: &str,
    inserted: &(HashSet<u32>, HashSet<u32>),
) {
    let mut positions: BTreeSet<(u32, u32)> = BTreeSet::new();
    let mut styled: BTreeSet<(u32, u32)> = BTreeSet::new();
    for vm in [&*before, &*after] {
        if let Some(cells) = vm.get_sheet_cells(key) {
            positions.extend(cells.keys().copied());
        }
        styled.extend(vm.styled_cells(key));
    }
    let new_line = |(row, col): (u32, u32)| inserted.0.contains(&row) || inserted.1.contains(&col);
    positions.retain(|&pos| !new_line(pos));
    styled.retain(|&pos| !new_line(pos));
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
    fn an_inserted_row_is_one_difference() {
        let mut before = vm(&[("A1", "1"), ("A2", "2"), ("A3", "3"), ("A4", "=SUM(A1:A3)")]);
        before.recalculate_all().unwrap();
        let mut after = before.fork();
        after.insert_rows_on_sheet("sheet1", 2, 1).unwrap();
        after.set_cell_value(2, 1, Variant::Integer(9)).unwrap();
        let report = diff(&mut before, &mut after);
        assert_eq!(kinds(&report), [("row_inserted", "2")]);
        assert!(report.to_json().contains("{\"A2\":9}"));

        let report = diff(&mut after, &mut before);
        assert_eq!(kinds(&report), [("row_deleted", "2")]);
    }

    #[test]
    fn a_row_and_a_column_inserted_together_are_two_differences() {
        let mut before = vm(&[
            ("A1", "1"),
            ("B1", "2"),
            ("A2", "3"),
            ("B2", "4"),
            ("A3", "5"),
            ("B3", "6"),
        ]);
        let mut after = before.fork();
        after.insert_rows_on_sheet("sheet1", 2, 1).unwrap();
        after.insert_cols_on_sheet("sheet1", 2, 1).unwrap();
        after.set_cell_value(2, 1, Variant::Integer(9)).unwrap();
        after.set_cell_value(1, 2, Variant::Integer(8)).unwrap();
        let report = diff(&mut before, &mut after);
        assert_eq!(
            kinds(&report),
            [("row_inserted", "2"), ("column_inserted", "B")]
        );
    }

    #[test]
    fn an_inserted_column_is_one_difference() {
        let mut before = vm(&[("A1", "1"), ("B1", "2"), ("A2", "3"), ("B2", "=A2*2")]);
        before.recalculate_all().unwrap();
        let mut after = before.fork();
        after.insert_cols_on_sheet("sheet1", 2, 1).unwrap();
        let report = diff(&mut before, &mut after);
        assert_eq!(kinds(&report), [("column_inserted", "B")]);
    }

    #[test]
    fn edited_values_are_not_taken_for_moved_rows() {
        let mut before = vm(&[("A1", "1"), ("A2", "2"), ("A3", "3")]);
        let mut after = vm(&[("A1", "4"), ("A2", "5"), ("A3", "3"), ("A4", "6")]);
        assert_eq!(
            kinds(&diff(&mut before, &mut after)),
            [("value", "A1"), ("value", "A2"), ("value", "A4")]
        );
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
