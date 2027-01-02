//! Static checks that make edits to a workbook reviewable: formulas that
//! break their surrounding pattern ([`audit()`]) and what a row or column
//! insert, delete or sort would do to the formulas that point at it
//! ([`analyze_structural_edit`], [`analyze_sort`]).
//!
//! Nothing here evaluates a formula or changes the workbook it is given.
//! The idea of checking references against structural edits comes from
//! Kale (arXiv:2608.26345); this is an independent implementation that
//! reports risks and never restricts what a formula may say.

mod align;
mod audit;
mod diff;
mod impact;
mod inspect;
mod normalize;
mod suggest;
mod trace;

pub use audit::{AuditReport, audit};
pub use diff::{Change, DiffReport, diff, diff_packages};
pub use impact::{
    AffectedFormula, ImpactReport, RenamedReference, StructuralChange, analyze_sort,
    analyze_structural_edit,
};
pub use inspect::{Block, Column, SheetOutline, inspect};
pub(crate) use normalize::formula_shape;
pub use normalize::relative_formula;
pub use suggest::{Suggestion, formula_context, suggest};
pub use trace::{Link, Trace, trace};

use crate::diagnostics::json_string;

/// One thing worth a person's attention.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Finding {
    /// Stable identifier, e.g. `inconsistent_formula`.
    pub code: &'static str,
    /// `error`, `warning` or `info`.
    pub severity: &'static str,
    /// Sheet name as the workbook shows it.
    pub sheet: String,
    /// A1 address of the cell concerned.
    pub cell: String,
    pub message: String,
    /// A formula that would restore the surrounding pattern, when one is known.
    pub suggestion: Option<String>,
}

impl Finding {
    pub fn to_json(&self) -> String {
        format!(
            "{{\"code\":{},\"severity\":{},\"sheet\":{},\"cell\":{},\"message\":{},\"suggestion\":{}}}",
            json_string(self.code),
            json_string(self.severity),
            json_string(&self.sheet),
            json_string(&self.cell),
            json_string(&self.message),
            self.suggestion
                .as_deref()
                .map_or_else(|| "null".to_string(), json_string),
        )
    }
}

fn findings_json(findings: &[Finding]) -> String {
    let items: Vec<String> = findings.iter().map(Finding::to_json).collect();
    format!("[{}]", items.join(","))
}

fn address(row: u32, col: u32) -> String {
    format!("{}{row}", crate::a1::column_letters(col))
}

#[cfg(test)]
mod tests_support {
    use crate::types::Variant;
    use crate::vm::Vm;

    /// A one-sheet workbook from `(address, text)` pairs.
    pub(super) fn vm(cells: &[(&str, &str)]) -> Vm {
        let mut vm = Vm::new();
        for (address, text) in cells {
            let split = address.find(|c: char| c.is_ascii_digit()).unwrap();
            let col = address[..split]
                .bytes()
                .fold(0, |n, b| n * 26 + u32::from(b - b'A' + 1));
            let row = address[split..].parse().unwrap();
            if text.starts_with('=') {
                vm.set_cell_formula(row, col, text).unwrap();
            } else {
                let value = match text.parse::<i64>() {
                    Ok(n) => Variant::Integer(n),
                    Err(_) => Variant::Str((*text).into()),
                };
                vm.set_cell_value(row, col, value).unwrap();
            }
        }
        vm
    }
}
