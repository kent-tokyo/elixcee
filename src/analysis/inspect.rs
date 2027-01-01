//! A compact description of a workbook: where its tables are, what their
//! columns hold and which formulas fill them.

use std::collections::{BTreeMap, BTreeSet};

use super::{address, normalize::relative_formula};
use crate::CellMap;
use crate::diagnostics::{json_string, variant_to_json};
use crate::types::{CellContent, Variant};
use crate::vm::Vm;

/// Most blocks and columns described per sheet.
const MAX_BLOCKS: usize = 50;
const MAX_COLUMNS: usize = 60;
/// Most sample values per column.
const SAMPLES: usize = 3;

/// One column of a [`Block`].
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Column {
    /// Column letters.
    pub column: String,
    pub header: Option<String>,
    /// `number`, `text`, `boolean`, `date`, `error`, `mixed` or `empty`.
    pub kind: &'static str,
    /// The formula of the first data row that has one, as written there.
    pub formula: Option<String>,
    /// Whether every formula in the column follows that same pattern.
    pub uniform: bool,
    /// Up to three distinct values, as JSON.
    pub samples: Vec<String>,
}

/// A block of cells separated from others by an empty row or column.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Block {
    /// A1 range of the block.
    pub range: String,
    /// The header row, if the first row looks like one.
    pub header_row: Option<u32>,
    /// A last row that totals the ones above.
    pub total_row: Option<u32>,
    pub data_rows: u32,
    pub columns: Vec<Column>,
}

/// One sheet's blocks.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct SheetOutline {
    pub name: String,
    pub formulas: usize,
    pub blocks: Vec<Block>,
    /// Blocks not described because there are too many.
    pub omitted_blocks: usize,
}

impl SheetOutline {
    pub fn to_json(&self) -> String {
        let blocks: Vec<String> = self.blocks.iter().map(block_json).collect();
        format!(
            "{{\"name\":{},\"formulas\":{},\"omitted_blocks\":{},\"blocks\":[{}]}}",
            json_string(&self.name),
            self.formulas,
            self.omitted_blocks,
            blocks.join(",")
        )
    }
}

fn block_json(b: &Block) -> String {
    let optional = |v: Option<u32>| v.map_or("null".to_string(), |v| v.to_string());
    let columns: Vec<String> = b
        .columns
        .iter()
        .map(|c| {
            let mut out = format!(
                "{{\"column\":{},\"type\":{}",
                json_string(&c.column),
                json_string(c.kind)
            );
            if let Some(header) = &c.header {
                out.push_str(&format!(",\"header\":{}", json_string(header)));
            }
            if let Some(formula) = &c.formula {
                out.push_str(&format!(
                    ",\"formula\":{},\"uniform\":{}",
                    json_string(formula),
                    c.uniform
                ));
            } else {
                out.push_str(&format!(",\"samples\":[{}]", c.samples.join(",")));
            }
            out.push('}');
            out
        })
        .collect();
    format!(
        "{{\"range\":{},\"header_row\":{},\"total_row\":{},\"data_rows\":{},\"columns\":[{}]}}",
        json_string(&b.range),
        optional(b.header_row),
        optional(b.total_row),
        b.data_rows,
        columns.join(",")
    )
}

/// Describe every sheet, or only `sheet`.
pub fn inspect(vm: &Vm, sheet: Option<&str>) -> Result<Vec<SheetOutline>, String> {
    let only = sheet.map(|s| vm.resolve_sheet_key(Some(s))).transpose()?;
    let mut out = Vec::new();
    for title in vm.sheet_titles() {
        let key = title.to_lowercase();
        if only.as_ref().is_some_and(|o| *o != key) {
            continue;
        }
        let Some(cells) = vm.get_sheet_cells(&key) else {
            continue;
        };
        let used: BTreeSet<(u32, u32)> = cells
            .iter()
            .filter(|(_, c)| !is_blank(c))
            .map(|(&pos, _)| pos)
            .collect();
        let mut outline = SheetOutline {
            name: title,
            formulas: cells.values().filter(|c| c.formula.is_some()).count(),
            ..SheetOutline::default()
        };
        let mut rects = Vec::new();
        split(used.iter().copied().collect(), &mut rects, 0);
        rects.sort_unstable();
        outline.omitted_blocks = rects.len().saturating_sub(MAX_BLOCKS);
        for rect in rects.into_iter().take(MAX_BLOCKS) {
            outline.blocks.push(describe(cells, rect));
        }
        out.push(outline);
    }
    Ok(out)
}

fn is_blank(c: &CellContent) -> bool {
    c.formula.is_none() && matches!(c.value, Variant::Empty)
}

type Rect = (u32, u32, u32, u32);

/// Cuts `cells` at empty rows, then empty columns, until neither splits it.
fn split(cells: Vec<(u32, u32)>, out: &mut Vec<Rect>, depth: usize) {
    if cells.is_empty() {
        return;
    }
    for by_column in [false, true] {
        let key = |&(r, c): &(u32, u32)| if by_column { c } else { r };
        let mut sorted = cells.clone();
        sorted.sort_unstable_by_key(key);
        let mut groups = vec![Vec::new()];
        let mut last = key(&sorted[0]);
        for pos in sorted {
            if key(&pos) > last + 1 {
                groups.push(Vec::new());
            }
            last = key(&pos);
            if let Some(group) = groups.last_mut() {
                group.push(pos);
            }
        }
        // The depth limit keeps a scattered sheet from recursing forever.
        if groups.len() > 1 && depth < 32 {
            for group in groups {
                split(group, out, depth + 1);
            }
            return;
        }
    }
    let rows = cells.iter().map(|p| p.0);
    let cols = cells.iter().map(|p| p.1);
    out.push((
        rows.clone().min().unwrap_or(1),
        cols.clone().min().unwrap_or(1),
        rows.max().unwrap_or(1),
        cols.max().unwrap_or(1),
    ));
}

fn describe(cells: &CellMap, (r1, c1, r2, c2): Rect) -> Block {
    let text_header = |r: u32| {
        let mut any = false;
        (c1..=c2).all(|c| match cells.get(&(r, c)) {
            Some(cell) if !is_blank(cell) => {
                any = true;
                cell.formula.is_none() && matches!(cell.value, Variant::Str(_))
            }
            _ => true,
        }) && any
    };
    let header_row = (r2 > r1 && text_header(r1)).then_some(r1);
    let first = header_row.map_or(r1, |r| r + 1);
    let totals = |r: u32| {
        (c1..=c2).any(|c| {
            cells
                .get(&(r, c))
                .and_then(|cell| cell.formula.as_deref())
                .is_some_and(|f| {
                    let f = f.to_ascii_uppercase();
                    ["SUM(", "SUBTOTAL(", "AVERAGE(", "COUNT("]
                        .iter()
                        .any(|name| f.contains(name))
                })
        })
    };
    let total_row = (r2 > first && totals(r2) && !totals(r2 - 1)).then_some(r2);
    let last = total_row.map_or(r2, |r| r - 1);
    let mut columns = Vec::new();
    for c in (c1..=c2).take(MAX_COLUMNS) {
        let mut kinds: BTreeMap<&'static str, usize> = BTreeMap::new();
        let mut formula = None;
        let mut pattern = None;
        let mut uniform = true;
        let mut samples: Vec<String> = Vec::new();
        for r in first..=last {
            let Some(cell) = cells.get(&(r, c)).filter(|c| !is_blank(c)) else {
                continue;
            };
            let kind = match cell.value {
                Variant::Integer(_) | Variant::Float(_) => "number",
                Variant::Str(_) => "text",
                Variant::Boolean(_) => "boolean",
                Variant::Date(_) => "date",
                Variant::Error(_) => "error",
                _ => "empty",
            };
            *kinds.entry(kind).or_default() += 1;
            if let Some(source) = &cell.formula {
                let relative = relative_formula(source, r, c);
                if formula.is_none() {
                    formula = Some(format!("={}", source.trim_start_matches('=')));
                    pattern = relative;
                } else if relative != pattern {
                    uniform = false;
                }
            } else if formula.is_some() {
                uniform = false;
            } else if samples.len() < SAMPLES {
                let value = variant_to_json(&cell.value);
                if !samples.contains(&value) {
                    samples.push(value);
                }
            }
        }
        let header = header_row
            .and_then(|r| cells.get(&(r, c)))
            .and_then(|cell| match &cell.value {
                Variant::Str(s) => Some(s.as_str().to_string()),
                _ => None,
            });
        let kind = match kinds.len() {
            0 => "empty",
            1 => kinds.keys().next().copied().unwrap_or("empty"),
            _ => "mixed",
        };
        columns.push(Column {
            column: crate::a1::column_letters(c),
            header,
            kind,
            formula,
            uniform,
            samples,
        });
    }
    Block {
        range: format!("{}:{}", address(r1, c1), address(r2, c2)),
        header_row,
        total_row,
        data_rows: (last + 1).saturating_sub(first),
        columns,
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::analysis::tests_support::vm;

    #[test]
    fn finds_tables_headers_and_totals() {
        let sheet = vm(&[
            ("A1", "item"),
            ("B1", "qty"),
            ("C1", "double"),
            ("A2", "a"),
            ("B2", "1"),
            ("C2", "=B2*2"),
            ("A3", "b"),
            ("B3", "2"),
            ("C3", "=B3*2"),
            ("B4", "=SUM(B2:B3)"),
            ("F1", "note"),
        ]);
        let outline = &inspect(&sheet, None).unwrap()[0];
        assert_eq!(outline.blocks.len(), 2);
        let table = &outline.blocks[0];
        assert_eq!(table.range, "A1:C4");
        assert_eq!((table.header_row, table.total_row), (Some(1), Some(4)));
        assert_eq!(table.data_rows, 2);
        assert_eq!(table.columns[2].formula.as_deref(), Some("=B2*2"));
        assert!(table.columns[2].uniform);
        assert!(outline.to_json().contains("\"header\":\"qty\""));
    }
}
