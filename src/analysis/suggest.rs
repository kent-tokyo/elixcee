//! Formula completion from the formulas around a cell, and a short text view
//! of that surrounding for a model that writes formulas itself.

use super::address;
use crate::CellMap;
use crate::diagnostics::json_string;
use crate::formula;
use crate::types::{CellContent, Variant};
use crate::vm::Vm;

/// How far from the cell neighbouring formulas are looked for.
const REACH: u32 = 8;
const MAX_SUGGESTIONS: usize = 3;

/// A formula that would continue the surrounding pattern.
#[derive(Debug, Clone, PartialEq)]
pub struct Suggestion {
    pub formula: String,
    /// Between 0 and 1: how much of the neighbourhood agrees.
    pub confidence: f64,
    /// Addresses of the cells the formula was copied from.
    pub from: Vec<String>,
}

impl Suggestion {
    pub fn to_json(&self) -> String {
        let from: Vec<String> = self.from.iter().map(|f| json_string(f)).collect();
        format!(
            "{{\"formula\":{},\"confidence\":{:.2},\"from\":[{}]}}",
            json_string(&self.formula),
            self.confidence,
            from.join(",")
        )
    }
}

fn formula_at(cells: &CellMap, pos: (u32, u32)) -> Option<&str> {
    cells.get(&pos).and_then(|c| c.formula.as_deref())
}

fn is_blank(cell: Option<&CellContent>) -> bool {
    cell.is_none_or(|c| c.formula.is_none() && matches!(c.value, Variant::Empty))
}

/// Suggest formulas for the cell `(row, column)` from the formulas above,
/// below, left and right of it, best first. Empty when none are near.
///
/// Only copies neighbours, shifting relative references as filling does.
pub fn suggest(vm: &Vm, sheet: Option<&str>, at: (u32, u32)) -> Result<Vec<Suggestion>, String> {
    let key = vm.resolve_sheet_key(sheet)?;
    let Some(cells) = vm.get_sheet_cells(&key) else {
        return Ok(Vec::new());
    };
    let (row, col) = at;
    // (weight, relative form, formula shifted to `at`, source)
    let mut votes: Vec<(f64, String, String, (u32, u32))> = Vec::new();
    // A formula filled down a column is the usual case, so vertical
    // neighbours weigh more than horizontal ones.
    for (d_row, d_col, weight) in [(-1i64, 0i64, 1.0), (1, 0, 1.0), (0, -1, 0.6), (0, 1, 0.6)] {
        for step in 1..=i64::from(REACH) {
            let r = i64::from(row) + d_row * step;
            let c = i64::from(col) + d_col * step;
            let (Ok(r), Ok(c)) = (u32::try_from(r), u32::try_from(c)) else {
                break;
            };
            if r == 0 || c == 0 {
                break;
            }
            let Some(source) = formula_at(cells, (r, c)) else {
                // A blank ends the block this cell belongs to.
                if is_blank(cells.get(&(r, c))) {
                    break;
                }
                continue;
            };
            let shifted = formula::offset_relative_references(
                source,
                i64::from(row) - i64::from(r),
                i64::from(col) - i64::from(c),
            );
            let Ok(shifted) = shifted else { continue };
            let text = shifted.unwrap_or_else(|| source.to_string());
            let text = format!("={}", text.trim_start_matches('='));
            if text.contains("#REF!") {
                continue;
            }
            let Some(form) = super::relative_formula(&text, row, col) else {
                continue;
            };
            votes.push((weight / step as f64, form, text, (r, c)));
        }
    }
    let total: f64 = votes.iter().map(|v| v.0).sum();
    let mut groups: Vec<(f64, String, Suggestion)> = Vec::new();
    for (weight, form, text, from) in votes {
        let from = address(from.0, from.1);
        match groups.iter_mut().find(|g| g.1 == form) {
            Some(group) => {
                group.0 += weight;
                group.2.from.push(from);
            }
            None => groups.push((
                weight,
                form,
                Suggestion {
                    formula: text,
                    confidence: 0.0,
                    from: vec![from],
                },
            )),
        }
    }
    groups.sort_by(|a, b| b.0.total_cmp(&a.0));
    Ok(groups
        .into_iter()
        .take(MAX_SUGGESTIONS)
        .map(|(weight, _, mut s)| {
            // One neighbour alone is weaker evidence than several agreeing.
            let support = 1.0 - 0.5f64.powi(s.from.len() as i32);
            s.confidence = weight / total * support;
            s
        })
        .collect())
}

/// The headers and cells around `(row, column)` as `address=value` lines,
/// nearest rows first, in at most `max_chars` characters.
///
/// The column headers come first, then the cell's own row, then the rows
/// around it. Formulas are shown instead of their results.
pub fn formula_context(
    vm: &Vm,
    sheet: Option<&str>,
    at: (u32, u32),
    max_chars: usize,
) -> Result<String, String> {
    let key = vm.resolve_sheet_key(sheet)?;
    let title = vm
        .sheet_titles()
        .into_iter()
        .find(|t| t.to_lowercase() == key)
        .unwrap_or_else(|| key.clone());
    let mut out = format!("target {title}!{}", address(at.0, at.1));
    let Some(cells) = vm.get_sheet_cells(&key) else {
        return Ok(out);
    };
    let line = |row: u32| -> String {
        let items: Vec<String> = cells
            .iter_in((row, at.1.saturating_sub(12).max(1)), (row, at.1 + 12))
            .filter(|(_, c)| !is_blank(Some(c)))
            .map(|(&(r, c), cell)| {
                let shown = match &cell.formula {
                    Some(f) => format!("={}", f.trim_start_matches('=')),
                    None => crate::diagnostics::variant_to_json(&cell.value),
                };
                format!("{}{shown}", address(r, c) + ":")
            })
            .collect();
        items.join(" ")
    };
    // The header row: the top of the unbroken block above the cell.
    let mut header = at.0;
    while header > 1 && !line(header - 1).is_empty() {
        header -= 1;
    }
    let mut rows = vec![header, at.0];
    for step in 1..=20u32 {
        rows.extend(at.0.checked_sub(step).filter(|&r| r > header));
        rows.push(at.0 + step);
    }
    let mut kept = std::collections::BTreeMap::new();
    let mut used = out.len();
    for row in rows {
        if kept.contains_key(&row) {
            continue;
        }
        let text = line(row);
        if text.is_empty() {
            continue;
        }
        if used + text.len() + 1 > max_chars {
            break;
        }
        used += text.len() + 1;
        kept.insert(row, text);
    }
    for text in kept.into_values() {
        out.push('\n');
        out.push_str(&text);
    }
    Ok(out)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::analysis::tests_support::vm;

    #[test]
    fn continues_a_filled_column() {
        let sheet = vm(&[
            ("A1", "qty"),
            ("B1", "price"),
            ("C1", "amount"),
            ("A2", "10"),
            ("B2", "100"),
            ("C2", "=A2*B2"),
            ("A3", "20"),
            ("B3", "150"),
            ("C3", "=A3*B3"),
            ("A4", "30"),
            ("B4", "200"),
        ]);
        let found = suggest(&sheet, None, (4, 3)).unwrap();
        assert_eq!(found[0].formula, "=A4*B4");
        assert_eq!(found[0].from, ["C3", "C2"]);
        assert!(found[0].confidence > 0.7);
        assert!(suggest(&sheet, None, (20, 20)).unwrap().is_empty());

        let context = formula_context(&sheet, None, (4, 3), 1000).unwrap();
        assert!(context.contains("C1:\"amount\""), "{context}");
        assert!(context.contains("C3:=A3*B3"), "{context}");
        let short = formula_context(&sheet, None, (4, 3), 100).unwrap();
        assert!(short.len() <= 100 && short.contains("A4:30"), "{short}");
    }
}
