//! Which cells a formula reads, and which formulas read a cell.

use std::collections::BTreeSet;

use super::address;
use crate::diagnostics::json_string;
use crate::formula::{self, RefOccurrence};
use crate::vm::Vm;

/// Most references listed in either direction.
const MAX_LINKS: usize = 200;

/// A cell or range reached from the traced cell.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Link {
    pub sheet: String,
    /// A cell or `A1:B2` range.
    pub at: String,
    /// The formula there, for a single formula cell.
    pub formula: Option<String>,
    /// 1 for a direct link.
    pub depth: usize,
}

/// The result of [`trace`].
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct Trace {
    /// What the cell reads, directly or through other formulas.
    pub precedents: Vec<Link>,
    /// What reads the cell, and so changes with it.
    pub dependents: Vec<Link>,
    /// More links exist than are listed.
    pub truncated: bool,
}

impl Trace {
    pub fn to_json(&self) -> String {
        let list = |links: &[Link]| {
            let items: Vec<String> = links
                .iter()
                .map(|l| {
                    format!(
                        "{{\"sheet\":{},\"at\":{},\"formula\":{},\"depth\":{}}}",
                        json_string(&l.sheet),
                        json_string(&l.at),
                        l.formula
                            .as_deref()
                            .map_or_else(|| "null".to_string(), json_string),
                        l.depth
                    )
                })
                .collect();
            items.join(",")
        };
        format!(
            "{{\"precedents\":[{}],\"dependents\":[{}],\"truncated\":{}}}",
            list(&self.precedents),
            list(&self.dependents),
            self.truncated
        )
    }
}

/// `(sheet, r1, c1, r2, c2)`
type Area = (usize, u32, u32, u32, u32);

struct Node {
    sheet: usize,
    pos: (u32, u32),
    formula: String,
    reads: Vec<Area>,
}

fn overlaps(a: Area, b: Area) -> bool {
    a.0 == b.0 && a.1 <= b.3 && a.3 >= b.1 && a.2 <= b.4 && a.4 >= b.2
}

/// Follow the references from and to cell `at` of `sheet`, up to `depth`
/// steps. Formulas that cannot be parsed have no links.
pub fn trace(vm: &Vm, sheet: Option<&str>, at: (u32, u32), depth: usize) -> Result<Trace, String> {
    let key = vm.resolve_sheet_key(sheet)?;
    let titles = vm.sheet_titles();
    let keys: Vec<String> = titles.iter().map(|t| t.to_lowercase()).collect();
    let home = keys
        .iter()
        .position(|k| *k == key)
        .ok_or_else(|| format!("no sheet '{key}'"))?;
    let mut nodes = Vec::new();
    for (index, key) in keys.iter().enumerate() {
        let Some(cells) = vm.get_sheet_cells(key) else {
            continue;
        };
        for (&pos, cell) in cells {
            let Some(source) = cell.formula.as_deref() else {
                continue;
            };
            let Ok((_, refs)) = formula::parse_with_refs(source) else {
                continue;
            };
            let area = |sheet: &Option<formula::SheetQualifier>, r1, c1, r2, c2| {
                let sheet = match sheet {
                    Some(q) => keys
                        .iter()
                        .position(|k| *k == q.normalized_name.to_lowercase())?,
                    None => index,
                };
                Some((sheet, r1, c1, r2, c2))
            };
            let reads = refs
                .iter()
                .filter_map(|r| match r {
                    RefOccurrence::Cell {
                        row, col, sheet, ..
                    } => area(sheet, *row, *col, *row, *col),
                    RefOccurrence::Range {
                        r1,
                        c1,
                        r2,
                        c2,
                        sheet,
                        ..
                    } => area(sheet, *r1.min(r2), *c1.min(c2), *r1.max(r2), *c1.max(c2)),
                })
                .collect();
            nodes.push(Node {
                sheet: index,
                pos,
                formula: format!("={}", source.trim_start_matches('=')),
                reads,
            });
        }
    }
    let mut result = Trace::default();
    let start: Area = (home, at.0, at.1, at.0, at.1);
    let cell_of = |n: &Node| (n.sheet, n.pos.0, n.pos.1, n.pos.0, n.pos.1);
    let link = |area: Area, formula: Option<String>, depth| {
        let first = address(area.1, area.2);
        let at = if (area.1, area.2) == (area.3, area.4) {
            first
        } else {
            format!("{first}:{}", address(area.3, area.4))
        };
        Link {
            sheet: titles[area.0].clone(),
            at,
            formula,
            depth,
        }
    };
    // Precedents: areas read by the formulas inside the frontier.
    let mut frontier = vec![start];
    let mut seen: BTreeSet<Area> = BTreeSet::from([start]);
    for level in 1..=depth {
        let mut next = Vec::new();
        for node in &nodes {
            if !frontier.iter().any(|&a| overlaps(cell_of(node), a)) {
                continue;
            }
            for &read in &node.reads {
                if !seen.insert(read) {
                    continue;
                }
                let formula = (read.1 == read.3 && read.2 == read.4)
                    .then(|| nodes.iter().find(|n| cell_of(n) == read))
                    .flatten()
                    .map(|n| n.formula.clone());
                if result.precedents.len() < MAX_LINKS {
                    result.precedents.push(link(read, formula, level));
                    next.push(read);
                } else {
                    result.truncated = true;
                }
            }
        }
        frontier = next;
    }
    // Dependents: formulas reading any area in the frontier.
    let mut frontier = vec![start];
    let mut seen: BTreeSet<Area> = BTreeSet::from([start]);
    for level in 1..=depth {
        let mut next = Vec::new();
        for node in &nodes {
            let cell = cell_of(node);
            let reads_frontier = node
                .reads
                .iter()
                .any(|&r| frontier.iter().any(|&a| overlaps(r, a)));
            if !reads_frontier || !seen.insert(cell) {
                continue;
            }
            if result.dependents.len() < MAX_LINKS {
                result
                    .dependents
                    .push(link(cell, Some(node.formula.clone()), level));
                next.push(cell);
            } else {
                result.truncated = true;
            }
        }
        frontier = next;
    }
    Ok(result)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::analysis::tests_support::vm;

    #[test]
    fn follows_links_both_ways() {
        let sheet = vm(&[
            ("A1", "1"),
            ("B1", "=A1*2"),
            ("C1", "=SUM(A1:B1)"),
            ("D1", "=C1"),
        ]);
        let t = trace(&sheet, None, (1, 3), 5).unwrap();
        let at = |links: &[Link]| -> Vec<(String, usize)> {
            links.iter().map(|l| (l.at.clone(), l.depth)).collect()
        };
        assert_eq!(at(&t.precedents), [("A1:B1".into(), 1), ("A1".into(), 2)]);
        assert_eq!(at(&t.dependents), [("D1".into(), 1)]);
    }
}
