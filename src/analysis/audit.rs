//! Formulas that stand out from their neighbours.

use std::collections::BTreeMap;

use super::{Finding, address, findings_json, normalize::relative_formula};
use crate::CellMap;
use crate::formula::{self, FormulaExpr};
use crate::types::{CellContent, Variant};
use crate::vm::Vm;

/// The most findings listed; [`AuditReport::total`] counts them all.
const MAX_LISTED: usize = 1000;

/// Functions that total or summarise a block of cells.
const AGGREGATES: &[&str] = &[
    "SUM",
    "AVERAGE",
    "COUNT",
    "COUNTA",
    "MIN",
    "MAX",
    "MEDIAN",
    "PRODUCT",
    "SUBTOTAL",
    "AGGREGATE",
    "STDEV",
    "STDEV.S",
    "STDEV.P",
    "VAR",
    "VAR.S",
    "VAR.P",
];

/// The result of [`audit`].
#[derive(Debug, Clone, Default)]
pub struct AuditReport {
    /// Findings in sheet, row, column order (at most 1,000).
    pub findings: Vec<Finding>,
    /// How many there were, listed or not.
    pub total: usize,
    /// Formula cells looked at.
    pub formulas: usize,
    /// Formulas that could not be parsed and were left out of the checks.
    pub unparsed: usize,
}

impl AuditReport {
    pub fn to_json(&self) -> String {
        format!(
            "{{\"schema_version\":1,\"ok\":true,\"formulas\":{},\"unparsed\":{},\"total\":{},\"findings\":{}}}",
            self.formulas,
            self.unparsed,
            self.total,
            findings_json(&self.findings)
        )
    }
}

/// A single-row or single-column block an aggregate reads.
#[derive(Clone, Copy)]
struct Summed {
    host: (usize, u32, u32),
    sheet: usize,
    r1: u32,
    c1: u32,
    r2: u32,
    c2: u32,
}

struct Formula {
    /// The formula relative to its cell.
    key: String,
    aggregate: bool,
}

struct Sheet<'a> {
    title: String,
    cells: &'a CellMap,
    formulas: BTreeMap<(u32, u32), Formula>,
}

/// Check every sheet's formulas.
///
/// Codes: `ref_error`, `inconsistent_formula`, `hardcoded_value`,
/// `missing_formula` and `range_omits_adjacent`. Apart from `ref_error`
/// these are patterns that are usually, not always, mistakes.
pub fn audit(vm: &Vm) -> AuditReport {
    let mut report = AuditReport::default();
    let titles = vm.sheet_titles();
    let keys: Vec<String> = titles.iter().map(|t| t.to_lowercase()).collect();
    let mut sheets = Vec::new();
    let mut summed = Vec::new();
    let mut found: BTreeMap<(usize, u32, u32), Finding> = BTreeMap::new();
    for (index, title) in titles.iter().enumerate() {
        let Some(cells) = vm.get_sheet_cells(&keys[index]) else {
            continue;
        };
        let mut formulas = BTreeMap::new();
        for (&(row, col), cell) in cells {
            let Some(source) = cell.formula.as_deref() else {
                continue;
            };
            report.formulas += 1;
            if source.contains("#REF!") {
                found.insert(
                    (sheets.len(), row, col),
                    Finding {
                        code: "ref_error",
                        severity: "error",
                        sheet: title.clone(),
                        cell: address(row, col),
                        message: "the formula refers to cells that no longer exist".into(),
                        suggestion: None,
                    },
                );
            }
            let (Some(key), Ok(expr)) =
                (relative_formula(source, row, col), formula::parse(source))
            else {
                report.unparsed += 1;
                continue;
            };
            let mut ranges = Vec::new();
            let aggregate = collect_summed(&expr, false, &mut ranges);
            for (qualifier, r1, c1, r2, c2) in ranges {
                let sheet = match qualifier {
                    Some(name) => keys.iter().position(|k| *k == name.to_lowercase()),
                    None => Some(index),
                };
                if let Some(sheet) = sheet {
                    summed.push(Summed {
                        host: (index, row, col),
                        sheet,
                        r1,
                        c1,
                        r2,
                        c2,
                    });
                }
            }
            formulas.insert((row, col), Formula { key, aggregate });
        }
        sheets.push(Sheet {
            title: title.clone(),
            cells,
            formulas,
        });
    }
    // Every title has cells, so positions in `sheets` match `keys`.
    for (index, sheet) in sheets.iter().enumerate() {
        check_patterns(index, sheet, &mut found);
    }
    check_ranges(&sheets, &summed, &mut found);
    report.total = found.len();
    report.findings = found.into_values().take(MAX_LISTED).collect();
    report
}

/// Collects the one-line ranges aggregates read; returns whether `expr`
/// aggregates anything.
fn collect_summed(
    expr: &FormulaExpr,
    inside: bool,
    out: &mut Vec<(Option<String>, u32, u32, u32, u32)>,
) -> bool {
    match expr {
        FormulaExpr::Range {
            c1,
            r1,
            c2,
            r2,
            sheet,
            ..
        } if inside => {
            let (r1, r2) = (*r1.min(r2), *r1.max(r2));
            let (c1, c2) = (*c1.min(c2), *c1.max(c2));
            // One line of cells, not a whole column or row.
            let line = (c1 == c2 && r2 > r1 && r2 < formula::StructuralEdit::MAX_ROW)
                || (r1 == r2 && c2 > c1 && c2 < formula::StructuralEdit::MAX_COL);
            if line {
                let name = sheet.as_ref().map(|s| s.normalized_name.clone());
                out.push((name, r1, c1, r2, c2));
            }
            true
        }
        FormulaExpr::BinOp { lhs, rhs, .. } => {
            let left = collect_summed(lhs, inside, out);
            collect_summed(rhs, inside, out) || left
        }
        FormulaExpr::UnaryMinus(inner) => collect_summed(inner, inside, out),
        FormulaExpr::FuncCall { name, args } => {
            let aggregate = AGGREGATES.iter().any(|a| name.eq_ignore_ascii_case(a));
            let mut any = aggregate;
            for arg in args {
                any |= collect_summed(arg, aggregate, out);
            }
            any
        }
        _ => false,
    }
}

fn is_number(cell: Option<&CellContent>) -> bool {
    matches!(
        cell.map(|c| &c.value),
        Some(Variant::Integer(_) | Variant::Float(_))
    )
}

fn is_blank(cell: Option<&CellContent>) -> bool {
    cell.is_none_or(|c| c.formula.is_none() && matches!(c.value, Variant::Empty))
}

/// A cell whose two neighbours (above and below, or left and right) hold the
/// same formula, while it does not.
fn check_patterns(
    index: usize,
    sheet: &Sheet<'_>,
    found: &mut BTreeMap<(usize, u32, u32), Finding>,
) {
    for (&(row, col), above) in &sheet.formulas {
        for (d_row, d_col, side) in [(1u32, 0u32, "above and below"), (0, 1, "left and right")] {
            let middle = (row + d_row, col + d_col);
            let beyond = (row + 2 * d_row, col + 2 * d_col);
            let Some(below) = sheet.formulas.get(&beyond) else {
                continue;
            };
            if below.key != above.key || found.contains_key(&(index, middle.0, middle.1)) {
                continue;
            }
            let own = sheet.formulas.get(&middle);
            // The usual case: the filled block goes on.
            if own.is_some_and(|own| own.key == above.key || own.aggregate) {
                continue;
            }
            let cell = sheet.cells.get(&middle);
            let source = sheet
                .cells
                .get(&(row, col))
                .and_then(|c| c.formula.as_deref())
                .unwrap_or_default();
            let expected = formula::offset_relative_references(source, d_row.into(), d_col.into())
                .ok()
                .flatten()
                .unwrap_or_else(|| source.to_string());
            let expected = format!("={}", expected.trim_start_matches('='));
            let (code, message) = match own {
                Some(_) => (
                    "inconsistent_formula",
                    format!("the formula differs from the matching ones {side}"),
                ),
                None if cell.is_some_and(|c| c.formula.is_some()) => continue,
                None if is_number(cell) => (
                    "hardcoded_value",
                    format!("a typed number sits between matching formulas {side}"),
                ),
                None if is_blank(cell) && has_input(sheet, &expected) => (
                    "missing_formula",
                    format!("the cell is empty between matching formulas {side}"),
                ),
                None => continue,
            };
            found.insert(
                (index, middle.0, middle.1),
                Finding {
                    code,
                    severity: "warning",
                    sheet: sheet.title.clone(),
                    cell: address(middle.0, middle.1),
                    message,
                    suggestion: Some(expected),
                },
            );
        }
    }
}

/// Whether the formula would have anything to work on.
fn has_input(sheet: &Sheet<'_>, formula_text: &str) -> bool {
    let Ok((_, refs)) = formula::parse_with_refs(formula_text) else {
        return false;
    };
    refs.iter().any(|r| match r {
        formula::RefOccurrence::Cell {
            row,
            col,
            abs_row,
            abs_col,
            sheet: None,
            ..
        } => !abs_row && !abs_col && !is_blank(sheet.cells.get(&(*row, *col))),
        _ => false,
    })
}

/// Whether another total reads the line at `at`. `spans` are merged and in
/// order; `at` is outside the block being checked.
fn summed_elsewhere(spans: &[(u32, u32)], at: u32) -> bool {
    let after = spans.partition_point(|&(low, _)| low <= at);
    after > 0 && spans[after - 1].1 >= at
}

/// A total that stops right before (or starts right after) another number.
fn check_ranges(
    sheets: &[Sheet<'_>],
    summed: &[Summed],
    found: &mut BTreeMap<(usize, u32, u32), Finding>,
) {
    // The cells read on each column and row, to recognise totals split into
    // sections. A block is (sheet, vertical, column or row).
    let mut lines: BTreeMap<(usize, bool, u32), Vec<(u32, u32)>> = BTreeMap::new();
    for s in summed {
        let (line, span) = if s.c1 == s.c2 {
            ((s.sheet, true, s.c1), (s.r1, s.r2))
        } else {
            ((s.sheet, false, s.r1), (s.c1, s.c2))
        };
        lines.entry(line).or_default().push(span);
    }
    for spans in lines.values_mut() {
        spans.sort_unstable();
        spans.dedup_by(|next, prev| {
            let joins = next.0 <= prev.1 + 1;
            if joins {
                prev.1 = prev.1.max(next.1);
            }
            joins
        });
    }
    for s in summed {
        let (host_sheet, host_row, host_col) = s.host;
        let vertical = s.c1 == s.c2;
        // Running totals and moving windows sit beside the rows they read.
        let beside = host_sheet == s.sheet
            && if vertical {
                host_col != s.c1 && host_row + 1 >= s.r1 && host_row <= s.r2 + 1
            } else {
                host_row != s.r1 && host_col + 1 >= s.c1 && host_col <= s.c2 + 1
            };
        if beside {
            continue;
        }
        let sheet = &sheets[s.sheet];
        let numbers = (s.r1..=s.r2.min(s.r1 + 999))
            .flat_map(|r| (s.c1..=s.c2.min(s.c1 + 999)).map(move |c| (r, c)))
            .filter(|pos| is_number(sheet.cells.get(pos)))
            .count();
        if numbers < 2 {
            continue;
        }
        let before = if vertical {
            s.r1.checked_sub(1).map(|r| (r, s.c1))
        } else {
            s.c1.checked_sub(1).map(|c| (s.r1, c))
        };
        let after = if vertical {
            (s.r2 + 1, s.c1)
        } else {
            (s.r1, s.c2 + 1)
        };
        let spans = &lines[&(s.sheet, vertical, if vertical { s.c1 } else { s.r1 })];
        for next in before.into_iter().chain([after]) {
            if next.0 == 0 || next.1 == 0 || (s.sheet, next.0, next.1) == s.host {
                continue;
            }
            let Some(cell) = sheet.cells.get(&next) else {
                continue;
            };
            let total = sheet.formulas.get(&next).is_some_and(|f| f.aggregate);
            // A header such as a year, or the start of another section.
            let header = next.0 == 1 && vertical;
            let at = if vertical { next.0 } else { next.1 };
            let elsewhere = summed_elsewhere(spans, at);
            if !is_number(Some(cell)) || total || header || elsewhere {
                continue;
            }
            found
                .entry((host_sheet, host_row, host_col))
                .or_insert_with(|| Finding {
                    code: "range_omits_adjacent",
                    severity: "warning",
                    sheet: sheets[host_sheet].title.clone(),
                    cell: address(host_row, host_col),
                    message: format!(
                        "{}!{}:{} leaves out the number in {}",
                        sheet.title,
                        address(s.r1, s.c1),
                        address(s.r2, s.c2),
                        address(next.0, next.1)
                    ),
                    suggestion: None,
                });
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::analysis::tests_support::vm;

    fn codes(report: &AuditReport) -> Vec<(&str, &str)> {
        report
            .findings
            .iter()
            .map(|f| (f.code, f.cell.as_str()))
            .collect()
    }

    #[test]
    fn reports_breaks_in_a_filled_column() {
        let mut rows = Vec::new();
        for r in 1..=8 {
            rows.push((format!("A{r}"), r.to_string()));
            rows.push((format!("B{r}"), "2".to_string()));
            rows.push((format!("C{r}"), format!("=A{r}*B{r}")));
        }
        let mut cells: Vec<(&str, &str)> =
            rows.iter().map(|(a, v)| (a.as_str(), v.as_str())).collect();
        cells.retain(|(a, _)| !["C2", "C4", "C6"].contains(a));
        cells.push(("C2", "=A2+B2"));
        cells.push(("C4", "99"));
        let report = audit(&vm(&cells));
        assert_eq!(
            codes(&report),
            [
                ("inconsistent_formula", "C2"),
                ("hardcoded_value", "C4"),
                ("missing_formula", "C6"),
            ]
        );
        assert_eq!(report.findings[2].suggestion.as_deref(), Some("=A6*B6"));
    }

    #[test]
    fn reports_a_total_that_stops_short() {
        let cells = [("A2", "1"), ("A3", "2"), ("A4", "3"), ("A6", "=SUM(A2:A3)")];
        assert_eq!(codes(&audit(&vm(&cells))), [("range_omits_adjacent", "A6")]);
    }

    #[test]
    fn accepts_sections_running_totals_and_subtotals() {
        let cells = [
            ("A2", "1"),
            ("A3", "2"),
            ("A4", "3"),
            ("A5", "4"),
            ("D1", "=SUM(A2:A3)"),
            ("D2", "=SUM(A4:A5)"),
            ("B2", "=SUM($A$2:A2)"),
            ("B3", "=SUM($A$2:A3)"),
            ("B4", "=SUM($A$2:A4)"),
        ];
        assert_eq!(codes(&audit(&vm(&cells))), []);
    }

    #[test]
    fn reports_broken_references() {
        let report = audit(&vm(&[("A1", "=#REF!+1")]));
        assert_eq!(codes(&report), [("ref_error", "A1")]);
    }
}
