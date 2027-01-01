//! What a structural edit would do to the formulas that point at a sheet.

use super::{Finding, address, findings_json};
use crate::diagnostics::json_string;
use crate::formula::{self, RefAxis, RefOccurrence, StructuralEdit};
use crate::vm::Vm;

const MAX_LISTED: usize = 1000;

/// A row or column insert or delete.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum StructuralChange {
    InsertRows { at: u32, count: u32 },
    DeleteRows { at: u32, count: u32 },
    InsertColumns { at: u32, count: u32 },
    DeleteColumns { at: u32, count: u32 },
}

impl StructuralChange {
    fn parts(self) -> (RefAxis, u32, u32, bool) {
        match self {
            Self::InsertRows { at, count } => (RefAxis::Row, at, count, false),
            Self::DeleteRows { at, count } => (RefAxis::Row, at, count, true),
            Self::InsertColumns { at, count } => (RefAxis::Col, at, count, false),
            Self::DeleteColumns { at, count } => (RefAxis::Col, at, count, true),
        }
    }

    /// Make the change to the sheet with key `sheet`.
    pub fn apply(self, vm: &mut Vm, sheet: &str) -> Result<(), String> {
        match self {
            Self::InsertRows { at, count } => vm.insert_rows_on_sheet(sheet, at, count),
            Self::DeleteRows { at, count } => vm.delete_rows_on_sheet(sheet, at, count),
            Self::InsertColumns { at, count } => vm.insert_cols_on_sheet(sheet, at, count),
            Self::DeleteColumns { at, count } => vm.delete_cols_on_sheet(sheet, at, count),
        }
    }
}

/// A formula the change rewrites or removes.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct AffectedFormula {
    pub sheet: String,
    /// Address before the change.
    pub cell: String,
    /// Address afterwards; `None` if the cell is deleted.
    pub new_cell: Option<String>,
    pub before: String,
    /// `None` if the cell is deleted.
    pub after: Option<String>,
}

/// A defined name whose target changes.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct RenamedReference {
    pub name: String,
    pub before: String,
    pub after: String,
}

/// The result of [`analyze_structural_edit`] or [`analyze_sort`].
#[derive(Debug, Clone, Default)]
pub struct ImpactReport {
    /// At most 1,000; `affected_total` counts them all.
    pub affected: Vec<AffectedFormula>,
    pub affected_total: usize,
    pub names: Vec<RenamedReference>,
    /// At most 1,000; `warnings_total` counts them all.
    pub warnings: Vec<Finding>,
    pub warnings_total: usize,
}

impl ImpactReport {
    /// Nothing will silently change meaning.
    pub fn is_safe(&self) -> bool {
        self.warnings_total == 0
    }

    fn warn(&mut self, finding: Finding) {
        self.warnings_total += 1;
        if self.warnings.len() < MAX_LISTED {
            self.warnings.push(finding);
        }
    }

    pub fn to_json(&self) -> String {
        let optional = |v: &Option<String>| v.as_deref().map_or("null".to_string(), json_string);
        let affected: Vec<String> = self
            .affected
            .iter()
            .map(|a| {
                format!(
                    "{{\"sheet\":{},\"cell\":{},\"new_cell\":{},\"before\":{},\"after\":{}}}",
                    json_string(&a.sheet),
                    json_string(&a.cell),
                    optional(&a.new_cell),
                    json_string(&a.before),
                    optional(&a.after),
                )
            })
            .collect();
        let names: Vec<String> = self
            .names
            .iter()
            .map(|n| {
                format!(
                    "{{\"name\":{},\"before\":{},\"after\":{}}}",
                    json_string(&n.name),
                    json_string(&n.before),
                    json_string(&n.after)
                )
            })
            .collect();
        format!(
            "{{\"schema_version\":1,\"ok\":true,\"safe\":{},\"affected_total\":{},\"affected\":[{}],\"names\":[{}],\"warnings_total\":{},\"warnings\":{}}}",
            self.is_safe(),
            self.affected_total,
            affected.join(","),
            names.join(","),
            self.warnings_total,
            findings_json(&self.warnings),
        )
    }
}

/// Report what `change` on `sheet` (`None` for the active one) would do,
/// by making it on a copy of the workbook. `vm` is not changed.
///
/// Warning codes: `insert_at_range_edge` (the new lines fall just outside a
/// range that reads the lines next to them), `reference_deleted` (a formula
/// or name gets `#REF!`) and `range_shrunk` (a range loses some of its
/// lines).
pub fn analyze_structural_edit(
    vm: &Vm,
    sheet: Option<&str>,
    change: StructuralChange,
) -> Result<ImpactReport, String> {
    let key = vm.resolve_sheet_key(sheet)?;
    let mut draft = vm.fork();
    change.apply(&mut draft, &key)?;
    let (axis, at, count, delete) = change.parts();
    let edit = if delete {
        StructuralEdit::Delete { at, count }
    } else {
        StructuralEdit::insert(axis, at, count)
    };
    let moved = |(row, col): (u32, u32)| -> Option<(u32, u32)> {
        let index = if axis == RefAxis::Row { row } else { col };
        let new = if delete && index >= at && index < at + count {
            return None;
        } else if index >= at + if delete { count } else { 0 } {
            if delete { index - count } else { index + count }
        } else {
            index
        };
        Some(if axis == RefAxis::Row {
            (new, col)
        } else {
            (row, new)
        })
    };
    let mut report = ImpactReport::default();
    for title in vm.sheet_titles() {
        let host = title.to_lowercase();
        let Some(cells) = vm.get_sheet_cells(&host) else {
            continue;
        };
        for (&pos, cell) in cells {
            let Some(before) = cell.formula.as_deref() else {
                continue;
            };
            let new_pos = if host == key { moved(pos) } else { Some(pos) };
            let after = new_pos.and_then(|p| {
                draft
                    .get_sheet_cells(&host)
                    .and_then(|cells| cells.get(&p))
                    .and_then(|c| c.formula.clone())
            });
            let same = after
                .as_deref()
                .is_some_and(|a| a.trim_start_matches('=') == before.trim_start_matches('='));
            if !same {
                report.affected_total += 1;
                if report.affected.len() < MAX_LISTED {
                    report.affected.push(AffectedFormula {
                        sheet: title.clone(),
                        cell: address(pos.0, pos.1),
                        new_cell: new_pos.map(|p| address(p.0, p.1)),
                        before: before.to_string(),
                        after: after.clone(),
                    });
                }
            }
            // A deleted formula takes its own references with it.
            if new_pos.is_none() {
                continue;
            }
            let warning = |code, message| Finding {
                code,
                severity: "warning",
                sheet: title.clone(),
                cell: address(pos.0, pos.1),
                message,
                suggestion: None,
            };
            if after
                .as_deref()
                .is_some_and(|a| a.matches("#REF!").count() > before.matches("#REF!").count())
            {
                report.warn(warning(
                    "reference_deleted",
                    format!("{before} would lose a reference (#REF!)"),
                ));
                continue;
            }
            let Ok((_, refs)) = formula::parse_with_refs(before) else {
                continue;
            };
            for r in &refs {
                let RefOccurrence::Range {
                    r1,
                    c1,
                    r2,
                    c2,
                    sheet: qualifier,
                    ..
                } = r
                else {
                    continue;
                };
                let target = qualifier
                    .as_ref()
                    .map_or_else(|| host.clone(), |q| q.normalized_name.to_lowercase());
                let (low, high) = match axis {
                    RefAxis::Row => (*r1.min(r2), *r1.max(r2)),
                    RefAxis::Col => (*c1.min(c2), *c1.max(c2)),
                };
                // Whole columns or rows take in whatever is inserted.
                if target != key || high >= StructuralEdit::axis_limit(axis) || high == low {
                    continue;
                }
                let lines = if axis == RefAxis::Row {
                    "rows"
                } else {
                    "columns"
                };
                if !delete && (at == low || at == high + 1) {
                    report.warn(warning(
                        "insert_at_range_edge",
                        format!("the {lines} inserted at {at} stay outside a range in {before}"),
                    ));
                } else if delete && at <= high && at + count > low {
                    report.warn(warning(
                        "range_shrunk",
                        format!("a range in {before} would lose some of its {lines}"),
                    ));
                }
            }
        }
    }
    for (name, before) in vm.defined_names()? {
        // Only a sheet-qualified target can be told apart.
        if let Ok(Some(after)) = formula::shift_references(&before, "", &key, axis, edit) {
            if after.contains("#REF!") && !before.contains("#REF!") {
                report.warn(Finding {
                    code: "reference_deleted",
                    severity: "warning",
                    sheet: name.clone(),
                    cell: String::new(),
                    message: format!("the name {name} ({before}) would lose its target"),
                    suggestion: None,
                });
            }
            report.names.push(RenamedReference {
                name,
                before,
                after,
            });
        }
    }
    report.names.sort_by(|a, b| a.name.cmp(&b.name));
    Ok(report)
}

/// Report formulas that sorting the rows of a range would leave pointing at
/// other records. `first` and `last` are the corners `(row, column)` of the
/// rows to be sorted, without the header.
///
/// Warning codes: `sort_reads_other_row` (a sorted formula reads another
/// sorted row) and `sort_outside_reference` (a formula outside reads one
/// particular row, which will hold another record).
pub fn analyze_sort(
    vm: &Vm,
    sheet: Option<&str>,
    first: (u32, u32),
    last: (u32, u32),
) -> Result<ImpactReport, String> {
    let key = vm.resolve_sheet_key(sheet)?;
    let (r1, r2) = (first.0.min(last.0), first.0.max(last.0));
    let (c1, c2) = (first.1.min(last.1), first.1.max(last.1));
    let mut report = ImpactReport::default();
    for title in vm.sheet_titles() {
        let host = title.to_lowercase();
        let Some(cells) = vm.get_sheet_cells(&host) else {
            continue;
        };
        for (&(row, col), cell) in cells {
            let Some(source) = cell.formula.as_deref() else {
                continue;
            };
            let Ok((_, refs)) = formula::parse_with_refs(source) else {
                continue;
            };
            let sorted = host == key && (r1..=r2).contains(&row) && (c1..=c2).contains(&col);
            for r in &refs {
                let (rows, cols, qualifier, anchored) = match r {
                    RefOccurrence::Cell {
                        row,
                        col,
                        abs_row,
                        sheet,
                        ..
                    } => ((*row, *row), (*col, *col), sheet, *abs_row),
                    RefOccurrence::Range {
                        r1,
                        c1,
                        r2,
                        c2,
                        abs_r1,
                        sheet,
                        ..
                    } => (
                        (*r1.min(r2), *r1.max(r2)),
                        (*c1.min(c2), *c1.max(c2)),
                        sheet,
                        *abs_r1,
                    ),
                };
                let target = qualifier
                    .as_ref()
                    .map_or_else(|| host.clone(), |q| q.normalized_name.to_lowercase());
                let overlaps =
                    target == key && rows.0 <= r2 && rows.1 >= r1 && cols.0 <= c2 && cols.1 >= c1;
                if !overlaps {
                    continue;
                }
                let (code, message) = if sorted {
                    // A relative reference to its own row moves with it.
                    if rows == (row, row) && !anchored {
                        continue;
                    }
                    (
                        "sort_reads_other_row",
                        format!("{source} reads a row other than its own, which sorting moves"),
                    )
                } else {
                    // A total over all the sorted rows is unaffected.
                    if rows.0 <= r1 && rows.1 >= r2 {
                        continue;
                    }
                    (
                        "sort_outside_reference",
                        format!("{source} reads particular rows that sorting refills"),
                    )
                };
                report.warn(Finding {
                    code,
                    severity: "warning",
                    sheet: title.clone(),
                    cell: address(row, col),
                    message,
                    suggestion: None,
                });
                break;
            }
        }
    }
    Ok(report)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::analysis::tests_support::vm;

    fn codes(report: &ImpactReport) -> Vec<(&str, &str)> {
        report
            .warnings
            .iter()
            .map(|f| (f.code, f.cell.as_str()))
            .collect()
    }

    const CELLS: [(&str, &str); 5] = [
        ("B2", "1"),
        ("B3", "2"),
        ("B4", "3"),
        ("B10", "=SUM(B2:B4)"),
        ("C1", "=B3*2"),
    ];

    #[test]
    fn rows_added_below_a_total_are_left_out() {
        let original = vm(&CELLS);
        let change = StructuralChange::InsertRows { at: 5, count: 2 };
        let report = analyze_structural_edit(&original, None, change).unwrap();
        assert_eq!(codes(&report), [("insert_at_range_edge", "B10")]);
        // The total moves down but still reads the same rows.
        assert_eq!(report.affected_total, 0);
        assert!(
            original
                .get_sheet_cells("sheet1")
                .unwrap()
                .contains_key(&(10, 2))
        );
    }

    #[test]
    fn rows_added_inside_a_range_are_safe() {
        let change = StructuralChange::InsertRows { at: 3, count: 1 };
        let report = analyze_structural_edit(&vm(&CELLS), None, change).unwrap();
        assert!(report.is_safe());
        assert_eq!(report.affected_total, 2);
        assert_eq!(report.affected[1].after.as_deref(), Some("=SUM(B2:B5)"));
    }

    #[test]
    fn deleted_rows_break_or_shrink_references() {
        let change = StructuralChange::DeleteRows { at: 3, count: 1 };
        let report = analyze_structural_edit(&vm(&CELLS), None, change).unwrap();
        assert_eq!(
            codes(&report),
            [("reference_deleted", "C1"), ("range_shrunk", "B10")]
        );
    }

    #[test]
    fn sorting_moves_rows_away_from_their_readers() {
        let cells = [
            ("A2", "1"),
            ("A3", "2"),
            ("B2", "=A2*2"),
            ("B3", "=A2+A3"),
            ("D1", "=A2"),
            ("D2", "=SUM(A2:A3)"),
        ];
        let report = analyze_sort(&vm(&cells), None, (2, 1), (3, 2)).unwrap();
        assert_eq!(
            codes(&report),
            [
                ("sort_outside_reference", "D1"),
                ("sort_reads_other_row", "B3")
            ]
        );
    }
}
