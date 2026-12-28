pub mod ast;
pub(crate) mod cjk;
pub mod eval;
mod numfmt;
mod numfmt_locales;
pub mod parser;
pub mod rewrite;
mod workbook;
mod xlfn;

pub use ast::{FormulaExpr, SheetQualifier};

/// Locale used by worksheet functions that interpret localized format codes.
#[derive(Debug, Default, Clone, Copy, PartialEq, Eq)]
pub enum FormulaLocale {
    #[default]
    EnUs,
    JaJp,
}

impl FormulaLocale {
    /// The language tag, `en-US` or `ja-JP`.
    pub fn as_str(self) -> &'static str {
        match self {
            Self::EnUs => "en-US",
            Self::JaJp => "ja-JP",
        }
    }
}

impl std::str::FromStr for FormulaLocale {
    type Err = String;

    /// Parses `en-US` or `ja-JP`, ignoring case.
    fn from_str(tag: &str) -> Result<Self, String> {
        [Self::EnUs, Self::JaJp]
            .into_iter()
            .find(|locale| tag.eq_ignore_ascii_case(locale.as_str()))
            .ok_or_else(|| "formula locale must be en-US or ja-JP".to_string())
    }
}

thread_local! {
    static FORMULA_LOCALE: std::cell::Cell<FormulaLocale> = const {
        std::cell::Cell::new(FormulaLocale::EnUs)
    };
}

pub(crate) fn current_locale() -> FormulaLocale {
    FORMULA_LOCALE.get()
}

pub(crate) fn with_locale<T>(locale: FormulaLocale, evaluate: impl FnOnce() -> T) -> T {
    struct Restore(FormulaLocale);
    impl Drop for Restore {
        fn drop(&mut self) {
            FORMULA_LOCALE.set(self.0);
        }
    }
    let _restore = Restore(FORMULA_LOCALE.replace(locale));
    evaluate()
}
pub(crate) use eval::array_shape_for_expr;
pub(crate) use eval::criteria_matcher;
pub(crate) use eval::database_criteria_matches;
pub use eval::evaluate;
pub(crate) use eval::evaluate_formula;
pub(crate) use eval::evaluate_formula_lazy;
pub(crate) use eval::let_reference_body;
pub(crate) use eval::range_cache;
pub(crate) use eval::references_another_sheet;
pub(crate) use eval::wildcard_match;
pub(crate) use eval::{HiddenRows, HiddenRowsGuard, SheetHiddenRows};
pub(crate) use eval::{
    with_caller_cell, with_deadline, with_implicit_intersection, with_sheet_context,
};
pub(crate) use numfmt::{
    format_number as numfmt_format_number, format_text as numfmt_format_text, is_date_format,
};
pub use parser::{RefOccurrence, parse, parse_with_refs};
pub(crate) use rewrite::transpose_formula_for_paste;
pub use rewrite::{
    MoveRect, MoveRewrite, RefAxis, StructuralEdit, offset_relative_references,
    rename_sheet_references, shift_references, translate_references_for_move,
};
pub(crate) use workbook::PlanCache as WorkbookPlanCache;
pub(crate) use workbook::normalize_structured_refs;
pub(crate) use workbook::recalculate as recalculate_workbook;
#[cfg(feature = "python")]
pub(crate) use workbook::{
    formula_dependencies, formula_dependency_diagnostics, formula_io_candidates,
};
pub use xlfn::to_file_formula;

/// Return whether a workbook's parsed formula dependency graph is cyclic.
/// This is a diagnostic signal; it does not change best-effort calculation.
pub fn workbook_has_formula_cycle(
    sheets: &std::collections::HashMap<String, crate::CellMap>,
) -> bool {
    workbook::has_formula_cycle(sheets, None)
}

/// [`workbook_has_formula_cycle`] for a workbook whose sheet tab order is
/// known, so 3D references (`Jan:Mar!A1`) contribute their dependency edges.
pub fn workbook_has_formula_cycle_with_sheet_order(
    sheets: &std::collections::HashMap<String, crate::CellMap>,
    sheet_order: &[String],
) -> bool {
    workbook::has_formula_cycle(sheets, Some(sheet_order))
}

/// Recalculate a complete workbook through the shared Rust formula runtime.
///
/// This is the public, runtime-neutral entry point used by the WASM bridge. The
/// VM keeps the lower-level dirty-set variant private because its cache
/// bookkeeping is VM-specific; callers that own a plain workbook map get a
/// deterministic full evaluation and can then serialize the updated values in
/// their own host format.
pub fn calculate_workbook(
    sheets: &mut std::collections::HashMap<String, crate::CellMap>,
    named_ranges: &std::collections::HashMap<String, String>,
) -> Result<bool, String> {
    calculate_workbook_with_scoped_names(sheets, named_ranges, &std::collections::HashMap::new())
}

/// Recalculate a workbook with both global and worksheet-local defined names.
///
/// The local map is keyed by the lower-cased host worksheet name, then by the
/// lower-cased defined name. Keeping this as a separate public entry point
/// lets buffer/WASM callers preserve Excel's scope rule without changing the
/// long-standing two-argument API.
pub fn calculate_workbook_with_scoped_names(
    sheets: &mut std::collections::HashMap<String, crate::CellMap>,
    named_ranges: &std::collections::HashMap<String, String>,
    scoped_named_ranges: &std::collections::HashMap<
        String,
        std::collections::HashMap<String, String>,
    >,
) -> Result<bool, String> {
    calculate_workbook_with_context(
        sheets,
        named_ranges,
        scoped_named_ranges,
        &std::collections::HashMap::new(),
    )
}

/// Recalculate a workbook with defined names and bounded table structured references.
/// `structured_ranges` maps normalized table syntax (for example `Sales[Amount]`) to
/// ordinary A1 references. The map is intentionally supplied by the host reader so the
/// formula module remains independent of any OOXML representation.
///
/// A `HashMap` has no sheet tab order, so a 3D reference spanning more than one
/// sheet (`SUM(Jan:Mar!A1)`) evaluates to `#REF!` here; pass the tab order to
/// [`calculate_workbook_with_sheet_order`] to resolve it as Excel does.
pub fn calculate_workbook_with_context(
    sheets: &mut std::collections::HashMap<String, crate::CellMap>,
    named_ranges: &std::collections::HashMap<String, String>,
    scoped_named_ranges: &std::collections::HashMap<
        String,
        std::collections::HashMap<String, String>,
    >,
    structured_ranges: &std::collections::HashMap<String, String>,
) -> Result<bool, String> {
    calculate_workbook_in_order(
        sheets,
        named_ranges,
        scoped_named_ranges,
        structured_ranges,
        None,
    )
}

/// [`calculate_workbook_with_context`] for a workbook whose sheet tab order is
/// known. `sheet_order` lists sheet names (case-insensitive) left to right as
/// the tabs appear; 3D references (`SUM(Jan:Mar!A1)`) cover every sheet from
/// the first to the last tab of the span, as in Excel. A span that reaches a
/// sheet missing from `sheet_order` evaluates to `#REF!`.
pub fn calculate_workbook_with_sheet_order(
    sheets: &mut std::collections::HashMap<String, crate::CellMap>,
    named_ranges: &std::collections::HashMap<String, String>,
    scoped_named_ranges: &std::collections::HashMap<
        String,
        std::collections::HashMap<String, String>,
    >,
    structured_ranges: &std::collections::HashMap<String, String>,
    sheet_order: &[String],
) -> Result<bool, String> {
    calculate_workbook_in_order(
        sheets,
        named_ranges,
        scoped_named_ranges,
        structured_ranges,
        Some(sheet_order),
    )
}

fn calculate_workbook_in_order(
    sheets: &mut std::collections::HashMap<String, crate::CellMap>,
    named_ranges: &std::collections::HashMap<String, String>,
    scoped_named_ranges: &std::collections::HashMap<
        String,
        std::collections::HashMap<String, String>,
    >,
    structured_ranges: &std::collections::HashMap<String, String>,
    sheet_order: Option<&[String]>,
) -> Result<bool, String> {
    if workbook::recalculate(
        sheets,
        named_ranges,
        scoped_named_ranges,
        structured_ranges,
        None,
        true,
        sheet_order,
        None,
    )? {
        return Ok(true);
    }
    let mut calculated = false;
    for cells in sheets.values_mut() {
        let formulas = cells
            .iter()
            .filter_map(|(&position, cell)| {
                cell.formula.as_deref().map(|formula| (position, formula))
            })
            .map(|(position, formula)| (position, formula.to_string()))
            .collect::<Vec<_>>();
        for (position, formula) in formulas {
            // A syntax error is still reported (the public contract pinned by
            // `unparseable_formula_is_an_error_not_a_silent_value`), but a
            // formula that fails to evaluate becomes `#VALUE!` in its cell.
            let expr = parse(&formula)?;
            let value = eval::evaluate_formula(&expr, cells)?;
            if let Some(cell) = cells.get_mut(&position) {
                cell.value = value;
                calculated = true;
            }
        }
    }
    Ok(calculated)
}
// `pub(crate)`, not `pub` -- these are 0.14.0-A/A4's own internal arithmetic,
// reused (not reimplemented) by 0.14.0-B's cell-metadata transform; see
// internal_docs/cell-metadata-transform-0.14.0-b-design.md §6.
pub(crate) use rewrite::{CellShift, shift_bound_high, shift_bound_low, shift_cell_coord};
// `pub(crate)`, not `pub` -- internal to `save_xlsx_impl`'s `<definedNames>`
// rename-preservation pass (`src/lib.rs`), see
// internal_docs/defined-names-rename-preservation-scoping.md.
pub(crate) use rewrite::{
    DefinedNameRewrite, defined_name_references_sheet, rewrite_defined_name_for_renames,
    shift_defined_name_value,
};
