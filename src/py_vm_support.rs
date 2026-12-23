//! Helpers for the Python `Vm` class.

use super::*;

#[cfg(feature = "python")]
impl PyVm {
    pub(super) fn edit_page_break(
        &mut self,
        row: Option<u32>,
        col: Option<&Bound<'_, PyAny>>,
        sheet: Option<&str>,
        add: bool,
    ) -> PyResult<()> {
        let value_err = PyErr::new::<pyo3::exceptions::PyValueError, _>;
        if row.is_none() && col.is_none() {
            return Err(value_err("give row and/or col".to_string()));
        }
        let col = match col {
            Some(col) => Some(parse_column_span(col)?.0),
            None => None,
        };
        let key = self.inner.resolve_sheet_key(sheet).map_err(value_err)?;
        // Validate both before changing either.
        for (columns, index) in [(false, row), (true, col)] {
            if let Some(index) = index {
                let limit = if columns { 16_383 } else { 1_048_575 };
                if index == 0 || index > limit {
                    return Err(value_err(format!(
                        "page break index {index} is out of range"
                    )));
                }
            }
        }
        for (columns, index) in [(false, row), (true, col)] {
            if let Some(index) = index {
                self.inner
                    .set_page_break(&key, columns, index, add)
                    .map_err(value_err)?;
            }
        }
        Ok(())
    }

    /// Applies `PageSetup` property edits to sheet `key` (all validated
    /// before any is stored, so a bad value changes nothing).
    pub(super) fn apply_page_setup_edits(
        &mut self,
        key: &str,
        edits: Vec<(&str, Variant)>,
    ) -> PyResult<()> {
        let mut trial = self.inner.page_setup_snapshot(key);
        for (prop, value) in &edits {
            if let Err(e) = self.inner.set_page_setup_property(key, prop, value) {
                self.inner.restore_page_setup_snapshot(key, trial.take());
                return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(e));
            }
        }
        Ok(())
    }
}

/// Parses a single A1 cell address (`"B2"`, `"$B$2"`) for the Python API.
#[cfg(feature = "python")]
pub(super) fn single_cell_addr(addr: &str) -> PyResult<(u32, u32)> {
    let ((r1, c1), (r2, c2)) =
        validate_range_addr(addr).map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
    if (r1, c1) != (r2, c2) {
        return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
            "expected a single cell address such as \"B2\", got {addr:?}"
        )));
    }
    Ok((r1, c1))
}

/// Parses a Python column argument for `set_column_width`: a 1-based `int`,
/// a letter (`"B"`), or a letter range (`"B:D"`), into an inclusive span.
#[cfg(feature = "python")]
pub(super) fn parse_column_span(col: &Bound<'_, PyAny>) -> PyResult<(u32, u32)> {
    const MAX_COL: u32 = 16_384;
    let bad = |msg: &str| PyErr::new::<pyo3::exceptions::PyValueError, _>(msg.to_string());
    if let Ok(n) = col.extract::<i64>() {
        if !(1..=MAX_COL as i64).contains(&n) {
            return Err(bad("column must be between 1 and 16_384"));
        }
        return Ok((n as u32, n as u32));
    }
    let text: String = col.extract().map_err(|_| {
        PyErr::new::<pyo3::exceptions::PyTypeError, _>(
            "column must be an int or letters such as \"B\" or \"B:D\"",
        )
    })?;
    let letters = |part: &str| -> PyResult<u32> {
        let part = part.trim().trim_start_matches('$');
        if part.is_empty() || part.len() > 3 || !part.chars().all(|c| c.is_ascii_alphabetic()) {
            return Err(bad("column letters must be A through XFD"));
        }
        let n = part.chars().fold(0u32, |acc, c| {
            acc * 26 + (c.to_ascii_uppercase() as u32 - 'A' as u32 + 1)
        });
        if n > MAX_COL {
            return Err(bad("column letters must be A through XFD"));
        }
        Ok(n)
    };
    let (first, last) = match text.split_once(':') {
        Some((a, b)) => (letters(a)?, letters(b)?),
        None => {
            let n = letters(&text)?;
            (n, n)
        }
    };
    if first > last {
        return Err(bad("column range must run left to right, e.g. \"B:D\""));
    }
    Ok((first, last))
}
