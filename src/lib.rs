use elixcee_vba::a1;
pub mod analysis;
pub mod cell_map;
pub mod check;
#[cfg(not(target_family = "wasm"))]
pub mod delimited;
pub mod diagnose;
pub mod diagnoseworkbook;
pub mod diagnostics;
mod float_text;
pub mod formula;
mod par;
pub mod parser;
pub mod reader;
pub mod repair;
pub mod report;
pub mod snapshot;
#[cfg(feature = "python")]
pub mod stream;
#[cfg(not(target_family = "wasm"))]
pub mod stream_writer;
pub mod testworkbook;
pub mod validate;
pub mod vm;
mod zip_out;

#[cfg(feature = "python")]
mod py_convert;
#[cfg(feature = "python")]
mod py_functions;
#[cfg(feature = "python")]
mod py_vm;
#[cfg(feature = "python")]
mod py_vm_support;
mod save;
mod save_binary;
mod save_chart;
mod save_cols;
mod save_drawing;
mod save_ods;
mod save_package;
mod save_plan;
mod save_rewrite;
mod save_sheet;
mod save_sheet_parts;
mod save_styles;
#[cfg(not(target_family = "wasm"))]
mod save_text;
mod save_xlsx;
mod xml_util;
use a1::column_letters;
#[cfg(feature = "python")]
pub use py_convert::*;
#[cfg(feature = "python")]
use py_functions::*;
#[cfg(feature = "python")]
pub use py_vm::*;
#[cfg(feature = "python")]
use py_vm_support::*;
pub use save::*;
use save_binary::*;
use save_chart::*;
use save_cols::*;
use save_drawing::*;
use save_ods::*;
pub(crate) use save_package::*;
use save_plan::*;
use save_rewrite::*;
use save_sheet::*;
pub(crate) use save_sheet_parts::*;
use save_styles::*;
#[cfg(not(target_family = "wasm"))]
use save_text::*;
use save_xlsx::*;
pub(crate) use xml_util::*;

pub use cell_map::CellMap;
/// Shared value types (`Variant`, `ExcelError`, `CellContent`, date-serial
/// math), physically defined in the `elixcee-types` crate — aliased here so
/// existing `crate::types::*` references (used internally by `vm`/`formula`)
/// resolve without every call site needing to know it's an external crate.
pub use elixcee_types as types;

#[cfg(feature = "python")]
use std::sync::{
    Arc,
    atomic::{AtomicBool, Ordering},
};
#[cfg(feature = "python")]
use std::time::{Duration, Instant};
#[cfg(test)]
use vm::CellContent;
#[cfg(feature = "python")]
use vm::RuntimeFailureKind;
#[cfg(any(feature = "python", test))]
use vm::{FillEdit, StyleAttrEdit};
use vm::{Variant, Vm, WorksheetOrigin};

#[cfg(feature = "python")]
use pyo3::prelude::*;
#[cfg(feature = "python")]
use pyo3::types::{PyDict, PyList};
#[cfg(feature = "python")]
use vm::{ExcelError, serial_to_display};

// A Rust panic escaping a PyO3 entry point becomes PanicException, which is a
// BaseException-only type. Keep reader/diagnostic failures catchable by normal
// Python `except Exception` handlers.
#[cfg(feature = "python")]
pyo3::create_exception!(
    elixcee,
    InternalError,
    pyo3::exceptions::PyRuntimeError,
    "An internal elixcee bug was hit (a Rust panic)."
);

#[cfg(any(feature = "python", not(target_family = "wasm")))]
fn panic_payload_message(payload: &(dyn std::any::Any + Send)) -> String {
    if let Some(message) = payload.downcast_ref::<&str>() {
        (*message).to_string()
    } else if let Some(message) = payload.downcast_ref::<String>() {
        message.clone()
    } else {
        "unknown panic payload".to_string()
    }
}

/// Validates and parses a single-area A1 range address for the bulk-range
/// Python API (`get_range`/`set_range`). Deliberately NOT a new A1 parser —
/// delegates to `crate::types::parse_range_addr` for the actual grammar.
/// Adds only, as explicit errors instead of the shared parser's silent
/// `None`:
///   - `$`-stripping before delegating (Excel absolute-reference syntax;
///     `elixcee-types`'s column-letter parsing does an unchecked `u32`
///     subtraction that underflows on a leading `$` today — a real,
///     many-call-site, pre-existing gap in the shared parser that this
///     closes ONLY for calls that go through this wrapper, not
///     project-wide; see docs/openpyxl-gap-audit.md),
///   - multi-area (`,`-containing) rejection,
///   - reversed-range rejection (`start > end`), matching the precedent
///     `reader.rs`'s own `parse_dimension_ref` already sets for dimension
///     refs,
///   - row/col `0` rejection (`parse_cell_addr("A0")` succeeds as `(0,1)`
///     today — another disclosed, out-of-scope shared-parser gap).
///
/// Both this and `check_grid_shape` below are only ever called from the
/// `#[cfg(feature = "python")]` `PyVm` methods, but are deliberately left
/// ungated themselves (see the section comment above) — a plain,
/// feature-less build has no caller for them outside `#[cfg(test)]`, hence
/// the narrow, conditional `dead_code` allow rather than a broad one.
#[cfg_attr(not(feature = "python"), allow(dead_code))]
fn validate_range_addr(addr: &str) -> Result<RangeBounds, String> {
    if addr.contains(',') {
        return Err(format!("multi-area address not supported: {addr:?}"));
    }
    let stripped = addr.replace('$', "");
    let (start, end) = crate::types::parse_range_addr(&stripped)
        .ok_or_else(|| format!("invalid range address: {addr:?}"))?;
    if start.0 == 0 || start.1 == 0 || end.0 == 0 || end.1 == 0 {
        return Err(format!(
            "invalid range address (row/column must be >= 1): {addr:?}"
        ));
    }
    if start.0 > end.0 || start.1 > end.1 {
        return Err(format!("reversed range address: {addr:?}"));
    }
    Ok((start, end))
}

/// Splits and validates an `add_data_validation`-style multi-area `sqref` string
/// ("A1:A10 C1:C10", SPACE-delimited, matching real Excel's own convention — distinct
/// from `validate_range_addr`'s single-area, comma-rejecting contract) into its
/// individual `RangeBounds`. Fails closed on the FIRST bad token (whole call rejected,
/// nothing added) rather than silently dropping unparseable areas, unlike the tolerant
/// LOAD-time `reader::parse_sqref` — this is user-facing API input, held to the same
/// validated-before-touching-anything bar as `set_range`'s own shape check.
#[cfg_attr(not(feature = "python"), allow(dead_code))]
fn parse_sqref_areas(sqref: &str) -> Result<Vec<RangeBounds>, String> {
    const MAX_ROW: u32 = 1_048_576;
    const MAX_COL: u32 = 16_384;
    let areas: Result<Vec<RangeBounds>, String> =
        sqref.split_whitespace().map(validate_range_addr).collect();
    let areas = areas?;
    if areas.is_empty() {
        return Err(format!("sqref must not be empty: {sqref:?}"));
    }
    for &(_, (r2, c2)) in &areas {
        if r2 > MAX_ROW || c2 > MAX_COL {
            return Err(format!(
                "sqref area exceeds sheet bounds (max row {MAX_ROW}, max col {MAX_COL}), got row {r2}, col {c2}"
            ));
        }
    }
    Ok(areas)
}

/// Validates a Python-supplied nested-list grid's shape against `set_range`'s
/// target rect, given each already-extracted outer-list row's length in
/// order. Two distinct failure messages: ragged input (row lengths disagree
/// with each other) vs. shape mismatch (rectangular, but wrong size) — both
/// surfaced as `ValueError` at the call site. Never indexes into the
/// original values, only their pre-collected lengths, so it can't panic on
/// empty input (`row_lens == []`: no ragged check fires, falls straight to
/// the 0x0-vs-expected shape-mismatch branch).
#[cfg_attr(not(feature = "python"), allow(dead_code))]
fn check_grid_shape(expected: (u32, u32), row_lens: &[usize]) -> Result<(), String> {
    if let Some(&first) = row_lens.first()
        && row_lens.iter().any(|&n| n != first)
    {
        return Err(format!(
            "ragged input: row lengths must all be equal, got {row_lens:?}"
        ));
    }
    let (expected_rows, expected_cols) = (expected.0 as usize, expected.1 as usize);
    let actual_rows = row_lens.len();
    let actual_cols = row_lens.first().copied().unwrap_or(0);
    if actual_rows != expected_rows || actual_cols != expected_cols {
        return Err(format!(
            "shape mismatch: range expects {expected_rows}x{expected_cols}, got {actual_rows}x{actual_cols}"
        ));
    }
    Ok(())
}

#[cfg(test)]
mod bulk_range_validation_tests;

// ── PyVm class ────────────────────────────────────────────────────────────────

#[cfg(test)]
mod cell_ref_tests;
#[cfg(test)]
mod parser_limit_tests;
#[cfg(test)]
mod shared_strings_tests;
#[cfg(feature = "python")]
#[pymodule]
mod elixcee {
    use pyo3::prelude::*;

    #[pymodule_export]
    use super::stream::{PyStreamReader, PyStreamWriter};
    #[pymodule_export]
    use super::{
        PyExcelError, PyReadCancellation, PyVm, create_stream, create_stream_bounded,
        decrypt_workbook, diagnose_macro, hello, load_workbook, open_stream, read_values,
        repair_workbook, run_macro, validate_workbook,
    };

    #[pymodule_init]
    fn init(module: &Bound<'_, PyModule>) -> PyResult<()> {
        let py = module.py();
        module.add("InternalError", py.get_type::<super::InternalError>())?;
        // `elixcee.openpyxl`: a pure-Python openpyxl-style object API over `Vm`,
        // compiled from source at import so the wheel layout stays a single
        // extension module.
        let code = std::ffi::CString::new(include_str!("python/openpyxl.py"))
            .expect("openpyxl.py contains no NUL bytes");
        let compat = PyModule::from_code(
            py,
            code.as_c_str(),
            c"elixcee/openpyxl.py",
            c"elixcee.openpyxl",
        )?;
        compat.setattr("_native", module)?;
        module.add_submodule(&compat)?;
        py.import("sys")?
            .getattr("modules")?
            .set_item("elixcee.openpyxl", &compat)?;
        // `elixcee.pandas`: `read_excel`/`to_excel` built on the same layer.
        let code = std::ffi::CString::new(include_str!("python/pandas.py"))
            .expect("pandas.py contains no NUL bytes");
        let frames =
            PyModule::from_code(py, code.as_c_str(), c"elixcee/pandas.py", c"elixcee.pandas")?;
        frames.setattr("_native", module)?;
        frames.setattr("_compat", &compat)?;
        module.add_submodule(&frames)?;
        py.import("sys")?
            .getattr("modules")?
            .set_item("elixcee.pandas", &frames)?;
        // `elixcee.csv`: CSV import/export without a separate dependency.
        let code = std::ffi::CString::new(include_str!("python/csv.py"))
            .expect("csv.py contains no NUL bytes");
        let csv = PyModule::from_code(py, code.as_c_str(), c"elixcee/csv.py", c"elixcee.csv")?;
        csv.setattr("_native", module)?;
        csv.setattr("_compat", &compat)?;
        module.add_submodule(&csv)?;
        py.import("sys")?
            .getattr("modules")?
            .set_item("elixcee.csv", &csv)?;
        let code = std::ffi::CString::new(include_str!("python/jsonl.py"))
            .expect("jsonl.py contains no NUL bytes");
        let jsonl =
            PyModule::from_code(py, code.as_c_str(), c"elixcee/jsonl.py", c"elixcee.jsonl")?;
        jsonl.setattr("_native", module)?;
        module.add_submodule(&jsonl)?;
        py.import("sys")?
            .getattr("modules")?
            .set_item("elixcee.jsonl", &jsonl)?;
        let code = std::ffi::CString::new(include_str!("python/parquet.py"))
            .expect("parquet.py contains no NUL bytes");
        let parquet = PyModule::from_code(
            py,
            code.as_c_str(),
            c"elixcee/parquet.py",
            c"elixcee.parquet",
        )?;
        parquet.setattr("_native", module)?;
        module.add_submodule(&parquet)?;
        py.import("sys")?
            .getattr("modules")?
            .set_item("elixcee.parquet", &parquet)?;
        Ok(())
    }
}

#[cfg(test)]
mod tests;

// ── Differential read tests: calamine (oracle) vs hand-written reader ─────────
#[cfg(test)]
mod chart_rewrite_sweep_tests;
#[cfg(test)]
mod diff_reader_tests;
#[cfg(test)]
mod drawing_rewrite_sweep_tests;
#[cfg(test)]
mod lib_helper_tests;
#[cfg(test)]
mod save_edit_tests;

/// Runs the code in `docs/host-api.md`.
#[cfg(all(doctest, feature = "host"))]
#[doc = include_str!("../docs/host-api.md")]
pub struct HostApiDocs;
