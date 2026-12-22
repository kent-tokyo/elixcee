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
pub mod snapshot;
#[cfg(feature = "python")]
pub mod stream;
#[cfg(not(target_family = "wasm"))]
pub mod stream_writer;
pub mod testworkbook;
pub mod validate;
pub mod vm;
mod zip_out;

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

#[cfg(feature = "python")]
pub(crate) fn contain_panic<T>(context: &str, f: impl FnOnce() -> PyResult<T>) -> PyResult<T> {
    match std::panic::catch_unwind(std::panic::AssertUnwindSafe(f)) {
        Ok(result) => result,
        Err(payload) => Err(InternalError::new_err(format!(
            "elixcee internal error while {context}: {}",
            panic_payload_message(payload.as_ref())
        ))),
    }
}

// ── ExcelError Python class ───────────────────────────────────────────────────

/// Represents an Excel cell error value (#N/A, #VALUE!, #DIV/0!, etc.).
/// Returned by ``get_cell`` and ``cells()`` for error cells, and accepted by
/// ``set_cell`` to store an error value.
// `from_py_object` opts in explicitly to the auto-derived `FromPyObject` impl pyo3 is
// deprecating as implicit-by-default for `Clone` pyclasses -- kept, not dropped, because
// `python_to_variant` (below) does `obj.extract::<PyExcelError>()` to accept an ExcelError
// a Python caller passes back into `set_cell`; `skip_from_py_object` would silently break
// that real, documented round-trip.
#[cfg(feature = "python")]
#[pyclass(name = "ExcelError", from_py_object)]
#[derive(Clone, Debug)]
pub struct PyExcelError {
    /// The error string, e.g. ``"#N/A"``, ``"#VALUE!"``, ``"#DIV/0!"``.
    #[pyo3(get)]
    pub code: String,
}

#[cfg(feature = "python")]
#[pymethods]
impl PyExcelError {
    #[new]
    fn new(code: String) -> Self {
        PyExcelError { code }
    }
    fn __repr__(&self) -> String {
        format!("ExcelError('{}')", self.code)
    }
    fn __str__(&self) -> String {
        self.code.clone()
    }
    fn __eq__(&self, other: &PyExcelError) -> bool {
        self.code == other.code
    }
    fn __hash__(&self) -> isize {
        self.code.len() as isize
    }
}

/// Cooperative cancellation handle for a workbook read.
#[cfg(feature = "python")]
#[pyclass(name = "ReadCancellation", from_py_object)]
#[derive(Clone)]
pub struct PyReadCancellation {
    flag: Arc<AtomicBool>,
}

#[cfg(feature = "python")]
#[pymethods]
impl PyReadCancellation {
    #[new]
    fn new() -> Self {
        Self {
            flag: Arc::new(AtomicBool::new(false)),
        }
    }

    /// Request cancellation of a workbook read using this handle.
    fn cancel(&self) {
        self.flag.store(true, Ordering::Relaxed);
    }

    #[getter]
    fn cancelled(&self) -> bool {
        self.flag.load(Ordering::Relaxed)
    }
}

// ── Variant ↔ Python conversion ───────────────────────────────────────────────

#[cfg(feature = "python")]
fn variant_to_py(py: Python<'_>, v: &Variant) -> Py<PyAny> {
    match v {
        Variant::Integer(n) => (*n).into_pyobject(py).unwrap().into_any().unbind(),
        Variant::Float(f) => (*f).into_pyobject(py).unwrap().into_any().unbind(),
        Variant::Str(s) => s.as_str().into_pyobject(py).unwrap().into_any().unbind(),
        Variant::Boolean(b) => {
            let borrowed = (*b).into_pyobject(py).unwrap();
            <pyo3::Bound<'_, pyo3::types::PyBool> as Clone>::clone(&borrowed)
                .unbind()
                .into_any()
        }
        Variant::Date(s) => {
            let (y, m, d) = crate::types::serial_to_ymd(*s);
            pyo3::types::PyDate::new(py, y, m as u8, d as u8)
                .map(|dt| dt.into_any().unbind())
                .unwrap_or_else(|_| {
                    serial_to_display(*s)
                        .into_pyobject(py)
                        .unwrap()
                        .into_any()
                        .unbind()
                })
        }
        Variant::Error(e) => PyExcelError {
            code: e.as_str().to_string(),
        }
        .into_pyobject(py)
        .unwrap()
        .into_any()
        .unbind(),
        // VBA's `Null` crosses into Python as `None`, exactly as `Empty`
        // already does — neither has a Python value, and giving Null its own
        // Python representation would be a bindings-contract change. The
        // Empty-vs-Null distinction is observable through the VBA language
        // (`IsNull`, `TypeName`, `VarType`), not across this boundary.
        Variant::Empty | Variant::Null => py.None(),
        Variant::Array(a) => {
            let list =
                pyo3::types::PyList::new(py, a.iter().map(|x| variant_to_py(py, x))).unwrap();
            list.into_any().unbind()
        }
        Variant::VbaArray(a) => vba_array_to_py(py, a, &mut Vec::new()),
        Variant::Record(m) => {
            let dict = pyo3::types::PyDict::new(py);
            for (k, v) in m.iter() {
                dict.set_item(k, variant_to_py(py, v)).unwrap();
            }
            dict.into_any().unbind()
        }
    }
}

/// Reshapes a `VbaArray` into nested Python lists matching its real shape —
/// `Dim arr(1 To 2, 1 To 3)` crosses into Python as a 2-element list of
/// 3-element lists, not one flat 6-element list. `prefix` accumulates the
/// index down each recursion level; empty on the initial call.
#[cfg(feature = "python")]
fn vba_array_to_py(py: Python<'_>, arr: &vm::VbaArray, prefix: &mut Vec<i64>) -> Py<PyAny> {
    if prefix.len() == arr.bounds.len() {
        let v = arr.get(prefix).expect("prefix built from arr's own bounds");
        return variant_to_py(py, v);
    }
    let bound = arr.bounds[prefix.len()];
    let mut items = Vec::new();
    let mut i = bound.lower;
    while i <= bound.upper {
        prefix.push(i);
        items.push(vba_array_to_py(py, arr, prefix));
        prefix.pop();
        i += 1;
    }
    pyo3::types::PyList::new(py, items)
        .unwrap()
        .into_any()
        .unbind()
}

/// Number formats a cell gets when Python writes a date or time into it
/// (the same codes the openpyxl and pandas layers use).
#[cfg(feature = "python")]
pub(crate) const PY_DATE_FORMAT: &str = "yyyy-mm-dd";
#[cfg(feature = "python")]
pub(crate) const PY_DATETIME_FORMAT: &str = "yyyy-mm-dd h:mm:ss";
#[cfg(feature = "python")]
pub(crate) const PY_TIME_FORMAT: &str = "h:mm:ss";
#[cfg(feature = "python")]
pub(crate) const PY_DURATION_FORMAT: &str = "[h]:mm:ss";

/// A Python `datetime`, `date`, `time` or `timedelta` (pandas `Timestamp`
/// and `Timedelta` are subclasses; numpy `datetime64`/`timedelta64` are
/// converted first) as an Excel serial, plus the number format such a cell
/// gets. `None` for any other value. A timezone-aware datetime is written as
/// its wall-clock time (Excel has no time zones), and a missing value
/// (`pandas.NaT`) as an empty cell. `date1904` picks the workbook's date
/// system.
#[cfg(feature = "python")]
pub(crate) fn py_date_cell(
    obj: &Bound<'_, PyAny>,
    date1904: bool,
) -> PyResult<Option<(Variant, Option<&'static str>)>> {
    use pyo3::types::{PyDate, PyDateTime, PyDelta, PyTime};
    let is_datetime = obj.is_instance_of::<PyDateTime>();
    let is_date = !is_datetime && obj.is_instance_of::<PyDate>();
    let is_time = obj.is_instance_of::<PyTime>();
    let is_delta = obj.is_instance_of::<PyDelta>();
    if !(is_datetime || is_date || is_time || is_delta) {
        // numpy datetime64/timedelta64 scalars: `.item()` at microsecond
        // precision gives a datetime/timedelta (None for NaT).
        let kind = obj
            .getattr("dtype")
            .and_then(|dtype| dtype.getattr("kind"))
            .and_then(|kind| kind.extract::<String>());
        let unit = match kind.as_deref() {
            Ok("M") => "datetime64[us]",
            Ok("m") => "timedelta64[us]",
            _ => return Ok(None),
        };
        let item = obj.call_method1("astype", (unit,))?.call_method0("item")?;
        if item.is_none() {
            return Ok(Some((Variant::Empty, None)));
        }
        if item.is_instance_of::<PyDateTime>() || item.is_instance_of::<PyDelta>() {
            return py_date_cell(&item, date1904);
        }
        // Outside datetime's range numpy returns a plain int.
        return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
            "numpy datetime64/timedelta64 value is outside the range Excel can store",
        ));
    }
    // pandas.NaT is a datetime (and timedelta) that isn't equal to itself.
    if obj.ne(obj)? {
        return Ok(Some((Variant::Empty, None)));
    }
    let int = |name: &str| -> PyResult<i64> { obj.getattr(name)?.extract::<i64>() };
    let seconds_of_day = || -> PyResult<f64> {
        Ok(
            (int("hour")? * 3600 + int("minute")? * 60 + int("second")?) as f64
                + int("microsecond")? as f64 / 1e6,
        )
    };
    if is_delta {
        let seconds: f64 = obj.call_method0("total_seconds")?.extract()?;
        return Ok(Some((
            Variant::Float(seconds / 86_400.0),
            Some(PY_DURATION_FORMAT),
        )));
    }
    if is_time {
        return Ok(Some((
            Variant::Float(seconds_of_day()? / 86_400.0),
            Some(PY_TIME_FORMAT),
        )));
    }
    let (year, month, day) = (int("year")?, int("month")? as u32, int("day")? as u32);
    let epoch = if date1904 {
        reader::days_from_civil(1904, 1, 1)
    } else {
        reader::days_from_civil(1899, 12, 30)
    };
    let mut days = reader::days_from_civil(year, month, day) - epoch;
    // Excel reserves serial 60 for the nonexistent 1900-02-29. Dates before
    // March use an epoch one day later than dates after the leap-year bug.
    if !date1904 && days <= 60 {
        days -= 1;
    }
    if days < if date1904 { 0 } else { 1 } {
        return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
            "{year:04}-{month:02}-{day:02} is before the workbook's first date ({})",
            if date1904 { "1904-01-01" } else { "1900-01-01" }
        )));
    }
    if is_date {
        // A whole-day 1900-system serial reads back as a Python `date`.
        let value = if date1904 {
            Variant::Float(days as f64)
        } else {
            Variant::Date(days)
        };
        return Ok(Some((value, Some(PY_DATE_FORMAT))));
    }
    Ok(Some((
        Variant::Float(days as f64 + seconds_of_day()? / 86_400.0),
        Some(PY_DATETIME_FORMAT),
    )))
}

/// [`py_to_variant`] that also takes dates and times ([`py_date_cell`]):
/// the value, and the number format a date/time cell should get.
#[cfg(feature = "python")]
pub(crate) fn py_to_cell(
    obj: &Bound<'_, PyAny>,
    date1904: bool,
) -> PyResult<(Variant, Option<&'static str>)> {
    match py_to_variant(obj) {
        Ok(value) => Ok((value, None)),
        Err(error) => match py_date_cell(obj, date1904)? {
            Some(cell) => Ok(cell),
            None => Err(error),
        },
    }
}

#[cfg(feature = "python")]
fn py_to_variant(obj: &Bound<'_, PyAny>) -> PyResult<Variant> {
    if obj.is_none() {
        return Ok(Variant::Empty);
    }
    // bool must come before int (Python bool is a subclass of int)
    if let Ok(b) = obj.extract::<bool>() {
        return Ok(Variant::Boolean(b));
    }
    if let Ok(n) = obj.extract::<i64>() {
        return Ok(Variant::Integer(n));
    }
    if let Ok(f) = obj.extract::<f64>() {
        return Ok(Variant::Float(f));
    }
    if let Ok(s) = obj.extract::<String>() {
        return Ok(Variant::Str(s.into()));
    }
    if let Ok(e) = obj.extract::<PyExcelError>() {
        return Ok(Variant::Error(match e.code.as_str() {
            "#DIV/0!" => ExcelError::DivZero,
            "#N/A" => ExcelError::NA,
            "#VALUE!" => ExcelError::Value,
            "#REF!" => ExcelError::Ref,
            "#NAME?" => ExcelError::Name,
            "#NUM!" => ExcelError::Num,
            "#NULL!" => ExcelError::Null,
            _ => ExcelError::Value,
        }));
    }
    Err(PyErr::new::<pyo3::exceptions::PyTypeError, _>(
        "Unsupported cell value type",
    ))
}

// ── `set_style` (0.15.0-B) — dict-to-Edit-struct parsing ────────────────────────

/// Normalizes a caller-supplied color string to 8-hex-digit ARGB (real Excel's own
/// `rgb="..."` attribute shape) -- accepts a 6-digit RGB (alpha assumed fully opaque,
/// `"FF"`) or an already-8-digit ARGB, with or without a leading `#`. Case-insensitive
/// on input, always emits uppercase (matching Excel/openpyxl's own convention, confirmed
/// against a real openpyxl-authored fixture).
#[cfg(feature = "python")]
fn normalize_color_hex(input: &str) -> PyResult<String> {
    let s = input.trim().trim_start_matches('#');
    let is_hex = !s.is_empty() && s.chars().all(|c| c.is_ascii_hexdigit());
    match s.len() {
        6 if is_hex => Ok(format!("FF{}", s.to_uppercase())),
        8 if is_hex => Ok(s.to_uppercase()),
        _ => Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
            "color must be a 6-digit RGB or 8-digit ARGB hex string, got {input:?}"
        ))),
    }
}

/// Extracts `dict[key]` as `String`, `TypeError` on a wrong-typed value, `None` if absent.
#[cfg(feature = "python")]
fn dict_str(dict: &Bound<'_, PyDict>, key: &str) -> PyResult<Option<String>> {
    match dict.get_item(key)? {
        Some(v) => Ok(Some(v.extract().map_err(|_| {
            PyErr::new::<pyo3::exceptions::PyTypeError, _>(format!("{key:?} must be a string"))
        })?)),
        None => Ok(None),
    }
}

#[cfg(feature = "python")]
fn dict_bool(dict: &Bound<'_, PyDict>, key: &str) -> PyResult<Option<bool>> {
    match dict.get_item(key)? {
        Some(v) => Ok(Some(v.extract().map_err(|_| {
            PyErr::new::<pyo3::exceptions::PyTypeError, _>(format!("{key:?} must be a bool"))
        })?)),
        None => Ok(None),
    }
}

#[cfg(feature = "python")]
fn dict_f64(dict: &Bound<'_, PyDict>, key: &str) -> PyResult<Option<f64>> {
    match dict.get_item(key)? {
        Some(v) => Ok(Some(v.extract().map_err(|_| {
            PyErr::new::<pyo3::exceptions::PyTypeError, _>(format!("{key:?} must be a number"))
        })?)),
        None => Ok(None),
    }
}

#[cfg(feature = "python")]
fn dict_u32(dict: &Bound<'_, PyDict>, key: &str) -> PyResult<Option<u32>> {
    match dict.get_item(key)? {
        Some(v) => Ok(Some(v.extract().map_err(|_| {
            PyErr::new::<pyo3::exceptions::PyTypeError, _>(format!(
                "{key:?} must be a non-negative integer"
            ))
        })?)),
        None => Ok(None),
    }
}

#[cfg(feature = "python")]
fn dict_color(dict: &Bound<'_, PyDict>, key: &str) -> PyResult<Option<String>> {
    match dict_str(dict, key)? {
        Some(s) => Ok(Some(normalize_color_hex(&s)?)),
        None => Ok(None),
    }
}

#[cfg(feature = "python")]
fn extract_font_edit(dict: &Bound<'_, PyDict>) -> PyResult<reader::FontEdit> {
    Ok(reader::FontEdit {
        bold: dict_bool(dict, "bold")?,
        italic: dict_bool(dict, "italic")?,
        underline: dict_bool(dict, "underline")?,
        strike: dict_bool(dict, "strike")?,
        size: dict_f64(dict, "size")?,
        color_argb: dict_color(dict, "color")?,
        name: dict_str(dict, "name")?,
    })
}

#[cfg(feature = "python")]
fn extract_fill_edit(dict: &Bound<'_, PyDict>) -> PyResult<FillEdit> {
    let fill_type = dict_str(dict, "type")?.unwrap_or_else(|| "solid".to_string());
    if fill_type == "none" {
        return Ok(FillEdit {
            color_argb: reader::NO_FILL.to_string(),
        });
    }
    if fill_type != "solid" {
        return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
            "fill['type'] {fill_type:?} not supported yet -- only \"solid\" is implemented \
             (0.15.0-B); gradient/pattern fills are a future milestone"
        )));
    }
    let color_argb = dict_color(dict, "color")?.ok_or_else(|| {
        PyErr::new::<pyo3::exceptions::PyValueError, _>("fill requires a 'color'")
    })?;
    Ok(FillEdit { color_argb })
}

#[cfg(feature = "python")]
fn extract_border_side_edit(
    dict: &Bound<'_, PyDict>,
    side_name: &str,
) -> PyResult<Option<reader::BorderSideEdit>> {
    let Some(side_val) = dict.get_item(side_name)? else {
        return Ok(None);
    };
    let side_dict = side_val.cast::<PyDict>().map_err(|_| {
        PyErr::new::<pyo3::exceptions::PyTypeError, _>(format!(
            "border[{side_name:?}] must be a dict"
        ))
    })?;
    Ok(Some(reader::BorderSideEdit {
        style: dict_str(side_dict, "style")?,
        color_argb: dict_color(side_dict, "color")?,
    }))
}

#[cfg(feature = "python")]
fn extract_border_edit(dict: &Bound<'_, PyDict>) -> PyResult<reader::BorderEdit> {
    Ok(reader::BorderEdit {
        left: extract_border_side_edit(dict, "left")?,
        right: extract_border_side_edit(dict, "right")?,
        top: extract_border_side_edit(dict, "top")?,
        bottom: extract_border_side_edit(dict, "bottom")?,
        diagonal: extract_border_side_edit(dict, "diagonal")?,
    })
}

#[cfg(feature = "python")]
fn extract_alignment_edit(dict: &Bound<'_, PyDict>) -> PyResult<reader::AlignmentEdit> {
    Ok(reader::AlignmentEdit {
        horizontal: dict_str(dict, "horizontal")?,
        vertical: dict_str(dict, "vertical")?,
        wrap_text: dict_bool(dict, "wrap_text")?,
        indent: dict_u32(dict, "indent")?,
    })
}

#[cfg(feature = "python")]
fn extract_protection_edit(dict: &Bound<'_, PyDict>) -> PyResult<reader::ProtectionEdit> {
    Ok(reader::ProtectionEdit {
        locked: dict_bool(dict, "locked")?,
        hidden: dict_bool(dict, "hidden")?,
    })
}

// ── Bulk worksheet range/row API (R1) — address/shape validation ───────────────
//
// These two functions are deliberately NOT `#[cfg(feature = "python")]` — they
// take no pyo3 types at all, and `cargo check --features python --lib` (the
// only CI step that type-checks the gated PyVm code below) never *runs*
// anything, so keeping this pure validation logic ungated is what gives it
// any automated test coverage at all (via plain `cargo test --workspace`).

#[cfg_attr(not(feature = "python"), allow(dead_code))]
type RangeBounds = ((u32, u32), (u32, u32));

/// Per-sheet, per-cell style index -- `Vm::cell_style_indices`'s own shape, reused here
/// for `resolve_pending_number_formats`'s "effective" (edits applied) return value.
type StyleIndexMap = std::collections::HashMap<String, std::collections::HashMap<(u32, u32), u32>>;

fn pending_cell_style_sheets(vm: &Vm) -> std::collections::HashSet<String> {
    vm.pending_number_formats
        .keys()
        .chain(vm.pending_style_attrs.keys())
        .chain(vm.pending_style_copies.keys())
        .filter(|key| {
            vm.pending_number_formats
                .get(*key)
                .is_some_and(|edits| !edits.is_empty())
                || vm
                    .pending_style_attrs
                    .get(*key)
                    .is_some_and(|edits| !edits.is_empty())
                || vm
                    .pending_style_copies
                    .get(*key)
                    .is_some_and(|edits| !edits.is_empty())
        })
        .cloned()
        .collect()
}

fn clone_pending_cell_style_sheets(
    vm: &Vm,
    starting: &StyleIndexMap,
    sheets: &std::collections::HashSet<String>,
) -> StyleIndexMap {
    sheets
        .iter()
        .map(|sheet| {
            (
                sheet.clone(),
                starting
                    .get(sheet)
                    .or_else(|| vm.cell_style_indices.get(sheet))
                    .cloned()
                    .unwrap_or_default(),
            )
        })
        .collect()
}

/// `<cols>` emission's merge-by-exact-range accumulator (`write_xlsx_sheet`) --
/// `(hidden, width, style, outline)`, one entry per exact `(min,max)` range.
type ColAttrs = (
    bool,
    Option<f64>,
    Option<u32>,
    Option<vm::outline::OutlineEntry>,
);
type ColAttrsMap = std::collections::BTreeMap<(u32, u32), ColAttrs>;

/// ` outlineLevel="n"` / ` collapsed="1"` for a `<row>` or `<col>`.
fn outline_attrs(entry: Option<vm::outline::OutlineEntry>) -> String {
    let Some(entry) = entry else {
        return String::new();
    };
    let mut out = String::new();
    if entry.level > 0 {
        out.push_str(&format!(" outlineLevel=\"{}\"", entry.level));
    }
    if entry.collapsed {
        out.push_str(" collapsed=\"1\"");
    }
    out
}

/// Removes attribute `attr` from an element's opening tag.
fn remove_xml_attr(xml: &str, attr: &str) -> String {
    let needle = format!(" {attr}=\"");
    let Some(start) = xml.find(&needle) else {
        return xml.to_string();
    };
    let value_start = start + needle.len();
    let Some(len) = xml[value_start..].find('"') else {
        return xml.to_string();
    };
    format!("{}{}", &xml[..start], &xml[value_start + len + 1..])
}

/// Turns `ColAttrsMap`'s possibly-overlapping exact ranges into disjoint
/// `<col>` ranges. Excel rejects a worksheet whose `<col>` elements overlap
/// (it shows the repair prompt), which happens when, e.g., a hidden column sits
/// inside a wider width range. Each column takes the union of every range that
/// covers it; adjacent columns with identical attributes are merged again.
/// Non-overlapping input is returned unchanged.
fn disjoint_col_attrs(map: ColAttrsMap) -> Vec<((u32, u32), ColAttrs)> {
    let entries: Vec<_> = map.into_iter().collect();
    if entries.windows(2).all(|w| w[0].0.1 < w[1].0.0) {
        return entries;
    }
    let mut points: Vec<u32> = entries
        .iter()
        .flat_map(|&((min, max), _)| [min, max.saturating_add(1)])
        .collect();
    points.sort_unstable();
    points.dedup();
    let mut out: Vec<((u32, u32), ColAttrs)> = Vec::new();
    for pair in points.windows(2) {
        let (start, end) = (pair[0], pair[1] - 1);
        let mut covered = false;
        let mut attrs: ColAttrs = (false, None, None, None);
        for &((min, max), (hidden, width, style, outline)) in &entries {
            if min <= start && end <= max {
                covered = true;
                attrs.0 |= hidden;
                attrs.1 = width.or(attrs.1);
                attrs.2 = style.or(attrs.2);
                attrs.3 = outline.or(attrs.3);
            }
        }
        if !covered {
            continue;
        }
        match out.last_mut() {
            Some(((_, prev_end), prev)) if *prev_end + 1 == start && *prev == attrs => {
                *prev_end = end;
            }
            _ => out.push(((start, end), attrs)),
        }
    }
    out
}

/// A document-property date from Python: W3CDTF text as given, or a
/// `datetime` / `date` (`isoformat()`; a naive datetime is taken as UTC).
#[cfg(feature = "python")]
fn w3cdtf_from_py(value: &Bound<'_, PyAny>) -> PyResult<String> {
    if let Ok(text) = value.extract::<String>() {
        return Ok(text);
    }
    if !value.hasattr("isoformat")? {
        return Err(PyErr::new::<pyo3::exceptions::PyTypeError, _>(
            "dates must be a datetime, a date or W3CDTF text",
        ));
    }
    let is_datetime = value.hasattr("hour")?;
    let mut text: String = if is_datetime {
        value
            .call_method1("isoformat", ("T", "seconds"))?
            .extract()?
    } else {
        value.call_method0("isoformat")?.extract()?
    };
    if is_datetime && value.getattr("tzinfo")?.is_none() {
        text.push('Z');
    } else if text.ends_with("+00:00") {
        text.truncate(text.len() - 6);
        text.push('Z');
    }
    Ok(text)
}

/// `"1:2"` / `"$1:$3"` (rows) or `"A:B"` / `"$A:$C"` (columns), as print titles take.
#[cfg(feature = "python")]
fn is_whole_axis_span(text: &str, rows: bool) -> bool {
    let Some((a, b)) = text.split_once(':') else {
        return false;
    };
    let part_ok = |p: &str| {
        let p = p.trim_start_matches('$');
        !p.is_empty()
            && if rows {
                p.chars().all(|c| c.is_ascii_digit())
                    && p.parse::<u32>().is_ok_and(|n| (1..=1_048_576).contains(&n))
            } else {
                p.len() <= 3 && p.chars().all(|c| c.is_ascii_alphabetic())
            }
    };
    part_ok(a) && part_ok(b)
}

#[cfg(feature = "python")]
impl PyVm {
    fn edit_page_break(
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
    fn apply_page_setup_edits(&mut self, key: &str, edits: Vec<(&str, Variant)>) -> PyResult<()> {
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
fn single_cell_addr(addr: &str) -> PyResult<(u32, u32)> {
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
fn parse_column_span(col: &Bound<'_, PyAny>) -> PyResult<(u32, u32)> {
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
mod bulk_range_validation_tests {
    use super::*;

    #[test]
    fn validate_range_addr_accepts_a_normal_range() {
        assert_eq!(validate_range_addr("A1:C5").unwrap(), ((1, 1), (5, 3)));
    }

    #[test]
    fn validate_range_addr_accepts_a_bare_single_cell() {
        assert_eq!(validate_range_addr("B2").unwrap(), ((2, 2), (2, 2)));
    }

    #[test]
    fn validate_range_addr_strips_dollar_signs() {
        assert_eq!(validate_range_addr("$A$1:$C$5").unwrap(), ((1, 1), (5, 3)));
    }

    #[test]
    fn validate_range_addr_rejects_multi_area() {
        let err = validate_range_addr("A1:B2,D1:E2").unwrap_err();
        assert!(err.contains("multi-area"), "{err:?}");
    }

    #[test]
    fn validate_range_addr_rejects_malformed_input() {
        assert!(validate_range_addr("!!").is_err());
        assert!(validate_range_addr("").is_err());
    }

    #[test]
    fn validate_range_addr_rejects_a_reversed_range() {
        let err = validate_range_addr("C3:A1").unwrap_err();
        assert!(err.contains("reversed"), "{err:?}");
    }

    #[test]
    fn validate_range_addr_rejects_row_or_col_zero() {
        assert!(validate_range_addr("A0").is_err());
        assert!(validate_range_addr("A0:B1").is_err());
    }

    #[test]
    fn check_grid_shape_accepts_an_exact_match() {
        check_grid_shape((2, 3), &[3, 3]).unwrap();
    }

    #[test]
    fn check_grid_shape_rejects_ragged_input() {
        let err = check_grid_shape((2, 3), &[3, 2]).unwrap_err();
        assert!(err.contains("ragged"), "{err:?}");
    }

    #[test]
    fn check_grid_shape_rejects_a_shape_mismatch() {
        let err = check_grid_shape((2, 3), &[2, 2]).unwrap_err();
        assert!(err.contains("2x3"), "{err:?}");
        assert!(err.contains("2x2"), "{err:?}");
    }

    #[test]
    fn check_grid_shape_on_empty_input_does_not_panic() {
        let err = check_grid_shape((2, 3), &[]).unwrap_err();
        assert!(err.contains("0x0"), "{err:?}");
    }
}

// ── PyVm class ────────────────────────────────────────────────────────────────

/// VBA execution engine. Create one, pre-populate cells with ``set_cell``,
/// run a macro with ``run``, then read results via ``get_cell`` / ``cells``.
#[cfg(feature = "python")]
#[pyclass(name = "Vm")]
pub struct PyVm {
    inner: Vm,
    timeout_ms: Option<u64>,
    program_cache: Option<(String, parser::Program)>,
    last_termination_class: Option<String>,
    #[cfg(test)]
    program_parse_count: u32,
}

#[cfg(feature = "python")]
fn record_termination(vm: &mut PyVm, class: &'static str) {
    vm.last_termination_class = Some(class.to_owned());
}

#[cfg(feature = "python")]
fn record_error_termination(vm: &mut PyVm, message: &str) {
    let failure = vm.inner.take_runtime_failure();
    let class = if message.starts_with("TIMEOUT:") {
        "timeout"
    } else if message.starts_with("CANCELED:") {
        "canceled"
    } else if matches!(
        failure,
        Some(RuntimeFailureKind::SecurityBlockedExternalEffect | RuntimeFailureKind::MsgBoxBlocked)
    ) {
        "policy_blocked"
    } else if message.starts_with("Parse error") || message.starts_with("parse error") {
        "parse_error"
    } else {
        "runtime_error"
    };
    record_termination(vm, class);
}

#[cfg(feature = "python")]
fn exception_for_error(message: String) -> PyErr {
    if message.starts_with("TIMEOUT:") {
        PyErr::new::<pyo3::exceptions::PyTimeoutError, _>(message)
    } else {
        PyErr::new::<pyo3::exceptions::PyRuntimeError, _>(message)
    }
}

#[cfg(feature = "python")]
fn validate_execution_timeout_ms(timeout_ms: Option<u64>) -> PyResult<()> {
    if timeout_ms == Some(0) {
        Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
            "timeout_ms must be greater than zero",
        ))
    } else {
        Ok(())
    }
}

#[cfg(feature = "python")]
impl PyVm {
    /// Gives each `(row, col, code)` cell Python just wrote a date or time
    /// into a date number format, unless it already shows dates (a cell
    /// formatted `dd/mm/yyyy` keeps that format, as in openpyxl).
    fn apply_date_formats(&mut self, key: &str, cells: &[(u32, u32, &str)]) {
        for &(row, col, code) in cells {
            let shows_dates = self
                .inner
                .cell_number_format_on_sheet(key, row, col)
                .is_some_and(crate::delimited::is_date_format);
            if !shows_dates {
                self.inner
                    .set_number_format_on_sheet(key, row, col, row, col, code);
            }
        }
    }
}

#[cfg(feature = "python")]
#[pymethods]
impl PyVm {
    /// Return the stable category for the most recent Python execution.
    /// This is ``None`` before the first execution, and does not replace the
    /// existing Python exception raised for a failed execution.
    #[getter]
    fn last_termination_class(&self) -> Option<String> {
        self.last_termination_class.clone()
    }

    /// Statements the most recent run reached but elixcee does not model, so
    /// they had no effect. Each is a dict with ``code`` (``"I1002"``),
    /// ``reason``, ``line``/``column`` (1-based, or ``None``) and ``count``.
    /// An empty list means no effect was dropped.
    #[getter]
    fn skipped(&self, py: Python<'_>) -> PyResult<Py<PyAny>> {
        let list = PyList::empty(py);
        let source = self
            .program_cache
            .as_ref()
            .map(|(source, _)| source.as_str());
        let push = |reason: &str, span: Option<parser::SourceSpan>, count: u64| -> PyResult<()> {
            let item = PyDict::new(py);
            item.set_item("code", "I1002")?;
            item.set_item("reason", reason)?;
            let location = match (span, source) {
                (Some(span), Some(source)) => Some(diagnostics::locate(source, "", span)),
                _ => None,
            };
            item.set_item("line", location.as_ref().map(|l| l.line))?;
            item.set_item("column", location.as_ref().map(|l| l.column))?;
            item.set_item("count", count)?;
            list.append(item)
        };
        for s in self.inner.skipped_statements() {
            push(&s.reason, s.span, s.count)?;
        }
        if self.inner.skipped_overflow() > 0 {
            push(
                "more skipped statements not listed",
                None,
                self.inner.skipped_overflow(),
            )?;
        }
        Ok(list.into_any().unbind())
    }

    /// When true, a run fails with ``RuntimeError`` (code E1013) on the first
    /// statement elixcee does not model instead of skipping it. Default false.
    #[getter]
    fn fail_on_unsupported(&self) -> bool {
        self.inner.fail_on_unsupported
    }

    #[setter]
    fn set_fail_on_unsupported(&mut self, value: bool) {
        self.inner.fail_on_unsupported = value;
    }

    #[new]
    #[pyo3(signature = (on_msgbox = "skip", timeout_ms = None))]
    fn new(on_msgbox: &str, timeout_ms: Option<u64>) -> PyResult<Self> {
        validate_execution_timeout_ms(timeout_ms)?;
        let mut vm = Vm::new();
        vm.error_on_msgbox = on_msgbox == "error";
        Ok(PyVm {
            inner: vm,
            timeout_ms,
            program_cache: None,
            last_termination_class: None,
            #[cfg(test)]
            program_parse_count: 0,
        })
    }

    /// Attach a host-owned cooperative cancellation handle to VBA execution and
    /// recalculation. Passing ``None`` clears the handle; the same handle may be
    /// canceled from another Python thread while a batch is running.
    fn set_cancellation(&mut self, cancellation: Option<PyRef<'_, PyReadCancellation>>) {
        self.inner
            .set_cancellation(cancellation.map(|value| value.flag.clone()));
    }

    /// Configure deterministic VBA value/execution budgets for this VM.
    /// Explicit ``None`` disables that individual budget. Omitted values use
    /// the safe defaults, so changing one limit never disables the others.
    #[pyo3(signature = (max_instructions = 10000000, max_call_depth = 256, max_string_bytes = 16777216, max_array_elements = 10000000, max_cells = 5000000))]
    fn set_budgets(
        &mut self,
        max_instructions: Option<u64>,
        max_call_depth: Option<usize>,
        max_string_bytes: Option<usize>,
        max_array_elements: Option<usize>,
        max_cells: Option<usize>,
    ) -> PyResult<()> {
        if max_instructions == Some(0) {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "max_instructions must be greater than zero",
            ));
        }
        if max_call_depth == Some(0) {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "max_call_depth must be greater than zero",
            ));
        }
        if max_string_bytes == Some(0) {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "max_string_bytes must be greater than zero",
            ));
        }
        if max_array_elements == Some(0) {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "max_array_elements must be greater than zero",
            ));
        }
        if max_cells == Some(0) {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "max_cells must be greater than zero",
            ));
        }
        self.inner.max_instructions = max_instructions;
        self.inner.max_call_depth = max_call_depth;
        self.inner.max_string_bytes = max_string_bytes;
        self.inner.max_array_elements = max_array_elements;
        self.inner.max_cells = max_cells;
        Ok(())
    }

    /// Enable a bounded, redaction-safe execution trace. Trace records never
    /// include cell values or formulas and are available through
    /// :meth:`take_trace` after :meth:`run` returns (including on failure).
    #[pyo3(signature = (execution_id, source_hash, max_events = 4096, max_bytes = 262144))]
    fn enable_trace(
        &mut self,
        execution_id: &str,
        source_hash: &str,
        max_events: usize,
        max_bytes: usize,
    ) -> PyResult<()> {
        if max_events == 0 {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "max_events must be greater than zero",
            ));
        }
        if max_bytes == 0 {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "max_bytes must be greater than zero",
            ));
        }
        self.inner
            .enable_trace_with_limits(execution_id, source_hash, max_events, max_bytes);
        Ok(())
    }

    /// Select the headless policy for a failed ``Debug.Assert``. ``"ignore"``
    /// preserves VBA batch compatibility; ``"error"`` returns a runtime
    /// failure instead of attempting GUI/VBE break behavior.
    fn set_debug_assert_policy(&mut self, policy: &str) -> PyResult<()> {
        self.inner.debug_assert_policy = match policy.to_ascii_lowercase().as_str() {
            "ignore" => crate::vm::DebugAssertPolicy::Ignore,
            "error" => crate::vm::DebugAssertPolicy::Error,
            _ => {
                return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                    "debug assert policy must be 'ignore' or 'error'",
                ));
            }
        };
        Ok(())
    }

    /// Queue answers for ``InputBox`` / ``Application.InputBox``, used in
    /// order. Without an answer, ``InputBox`` returns its ``Default`` (or
    /// ``""``) and ``Application.InputBox`` its ``Default`` (or ``False``).
    fn set_input_box_responses(&mut self, responses: Vec<String>) {
        self.inner.input_box_responses = responses.into();
    }

    /// Let ``Dir`` list files under ``path`` only. ``Dir`` is disabled by
    /// default and raises a ``SECURITY: blocked external VBA effect`` error.
    fn allow_dir(&mut self, path: &str) -> PyResult<()> {
        self.inner
            .allow_dir(path)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Disable ``Dir`` again (the default).
    fn disallow_dir(&mut self) {
        self.inner.disallow_dir();
    }

    /// Make another workbook available to the macro as
    /// ``Workbooks("<file name>")`` and ``Workbooks.Open(".../<file name>")``.
    /// Only cell values are read. Opening any other file stays a
    /// ``SECURITY: blocked external VBA effect`` error, and nothing is ever
    /// written back to ``path``. Returns the workbook's name.
    fn add_workbook(&mut self, py: Python<'_>, path: &str) -> PyResult<String> {
        let inner = &mut self.inner;
        py.detach(|| inner.add_host_workbook_file(path))
            .map_err(PyErr::new::<pyo3::exceptions::PyIOError, _>)
    }

    /// Cell values of a sheet in a workbook added with ``add_workbook``
    /// (including what a macro wrote there): ``{(row, col): value}``.
    fn workbook_cells(&self, py: Python<'_>, workbook: &str, sheet: &str) -> PyResult<Py<PyAny>> {
        let cells = self
            .inner
            .host_workbook_cells(workbook, sheet)
            .ok_or_else(|| {
                PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                    "no sheet '{}' in workbook '{}'",
                    sheet, workbook
                ))
            })?;
        let dict = PyDict::new(py);
        for ((row, col), content) in cells {
            if !matches!(content.value, Variant::Empty) {
                dict.set_item((*row, *col), variant_to_py(py, &content.value))?;
            }
        }
        Ok(dict.into_any().unbind())
    }

    /// Drain the redaction-safe execution trace as a list of dictionaries.
    fn take_trace(&mut self, py: Python<'_>) -> PyResult<Py<PyAny>> {
        let events = PyList::empty(py);
        for event in self.inner.take_trace() {
            let item = PyDict::new(py);
            item.set_item("sequence", event.sequence)?;
            item.set_item("execution_id", event.execution_id)?;
            item.set_item("source_hash", event.source_hash)?;
            item.set_item("kind", event.kind)?;
            item.set_item("procedure", event.procedure)?;
            let span = event.span.map(|span| {
                let value = PyDict::new(py);
                value.set_item("start", span.start)?;
                value.set_item("end", span.end)?;
                Ok::<_, PyErr>(value.unbind().into_any())
            });
            match span {
                Some(value) => item.set_item("span", value?)?,
                None => item.set_item("span", py.None())?,
            }
            item.set_item("detail", event.detail)?;
            events.append(item)?;
        }
        Ok(events.into_any().unbind())
    }

    /// Parse and execute *vba_code*, running the Sub named *macro_name*.
    #[pyo3(signature = (vba_code, macro_name, timeout_ms = None))]
    fn run(&mut self, vba_code: &str, macro_name: &str, timeout_ms: Option<u64>) -> PyResult<()> {
        validate_execution_timeout_ms(timeout_ms)?;
        self.last_termination_class = None;
        if self
            .program_cache
            .as_ref()
            .is_none_or(|(cached_source, _)| cached_source != vba_code)
        {
            let prog = parser::parse(vba_code).map_err(|e| {
                record_termination(self, "parse_error");
                PyErr::new::<pyo3::exceptions::PySyntaxError, _>(e.to_string())
            })?;
            self.program_cache = Some((vba_code.to_owned(), prog));
            #[cfg(test)]
            {
                self.program_parse_count += 1;
            }
        }
        let prog = &self
            .program_cache
            .as_ref()
            .expect("program cache populated immediately above")
            .1;
        let timeout_ms = timeout_ms.or(self.timeout_ms);
        self.inner.deadline = timeout_ms.map(|ms| Instant::now() + Duration::from_millis(ms));
        let result = self.inner.run_sub(prog, macro_name);
        self.inner.deadline = None;
        match result {
            Ok(()) => {
                record_termination(self, "success");
                Ok(())
            }
            Err(err) => {
                record_error_termination(self, &err);
                Err(exception_for_error(err))
            }
        }
    }

    /// Execute a VBA macro, recalculate the workbook, and publish it through
    /// the durable atomic-save path. If execution or recalculation fails,
    /// the destination is not touched; if saving fails, an existing
    /// destination remains intact.
    #[pyo3(signature = (vba_code, macro_name, output_path, timeout_ms = None))]
    fn run_and_save(
        &mut self,
        vba_code: &str,
        macro_name: &str,
        output_path: &str,
        timeout_ms: Option<u64>,
    ) -> PyResult<()> {
        // Execute on an isolated fork. A failed macro or recalculation may have
        // performed earlier writes; those must not contaminate the reusable host VM
        // even though the destination file is already protected by atomic publish.
        let mut candidate = PyVm {
            inner: self.inner.fork(),
            timeout_ms: self.timeout_ms,
            program_cache: self.program_cache.clone(),
            last_termination_class: None,
            #[cfg(test)]
            program_parse_count: 0,
        };
        if let Err(error) = candidate.run(vba_code, macro_name, timeout_ms) {
            self.last_termination_class = candidate.last_termination_class;
            return Err(error);
        }
        if let Err(error) = candidate.inner.recalculate_all_with_spills() {
            record_error_termination(&mut candidate, &error);
            self.last_termination_class = candidate.last_termination_class;
            return Err(PyErr::new::<pyo3::exceptions::PyRuntimeError, _>(error));
        }
        if let Err(error) = save_workbook_verified_impl(&candidate.inner, output_path) {
            record_termination(&mut candidate, "io_error");
            self.last_termination_class = candidate.last_termination_class;
            return Err(PyErr::new::<pyo3::exceptions::PyIOError, _>(error));
        }
        self.inner = candidate.inner;
        self.program_cache = candidate.program_cache;
        #[cfg(test)]
        {
            self.program_parse_count += candidate.program_parse_count;
        }
        record_termination(self, "success");
        Ok(())
    }

    /// Parse and execute *macro_name*, dispatching ``Workbook_Open`` first
    /// when that handler exists. The ordinary :meth:`run` method remains
    /// event-free; this opt-in method fails before the main macro if the open
    /// handler fails.
    #[pyo3(signature = (vba_code, macro_name, timeout_ms = None))]
    fn run_with_events(
        &mut self,
        vba_code: &str,
        macro_name: &str,
        timeout_ms: Option<u64>,
    ) -> PyResult<()> {
        validate_execution_timeout_ms(timeout_ms)?;
        self.last_termination_class = None;
        if self
            .program_cache
            .as_ref()
            .is_none_or(|(cached_source, _)| cached_source != vba_code)
        {
            let prog = parser::parse(vba_code).map_err(|e| {
                record_termination(self, "parse_error");
                PyErr::new::<pyo3::exceptions::PySyntaxError, _>(e.to_string())
            })?;
            self.program_cache = Some((vba_code.to_owned(), prog));
            #[cfg(test)]
            {
                self.program_parse_count += 1;
            }
        }
        let prog = &self
            .program_cache
            .as_ref()
            .expect("program cache populated immediately above")
            .1;
        let timeout_ms = timeout_ms.or(self.timeout_ms);
        self.inner.deadline = timeout_ms.map(|ms| Instant::now() + Duration::from_millis(ms));
        let result = self.inner.run_sub_with_events(prog, macro_name);
        self.inner.deadline = None;
        match result {
            Ok(()) => {
                record_termination(self, "success");
                Ok(())
            }
            Err(err) => {
                record_error_termination(self, &err);
                Err(exception_for_error(err))
            }
        }
    }

    /// Dispatch an explicitly requested zero-argument VBA event procedure.
    /// Returns ``True`` when it ran, or ``False`` when ``EnableEvents`` is
    /// disabled or re-entry is suppressed. Automatic event discovery and
    /// ``Worksheet_Change`` Target binding remains explicit; cell writes can
    /// opt into it with ``set_cell(..., trigger_events=True)``.
    #[pyo3(signature = (vba_code, event_name, timeout_ms = None))]
    fn run_event(
        &mut self,
        vba_code: &str,
        event_name: &str,
        timeout_ms: Option<u64>,
    ) -> PyResult<bool> {
        validate_execution_timeout_ms(timeout_ms)?;
        self.last_termination_class = None;
        let prog = parser::parse(vba_code).map_err(|e| {
            record_termination(self, "parse_error");
            PyErr::new::<pyo3::exceptions::PySyntaxError, _>(e.to_string())
        })?;
        let timeout_ms = timeout_ms.or(self.timeout_ms);
        self.inner.deadline = timeout_ms.map(|ms| Instant::now() + Duration::from_millis(ms));
        let result = self.inner.run_event(&prog, event_name);
        self.inner.deadline = None;
        match result {
            Ok(value) => {
                record_termination(self, "success");
                Ok(value)
            }
            Err(err) => {
                record_error_termination(self, &err);
                Err(PyErr::new::<pyo3::exceptions::PyRuntimeError, _>(err))
            }
        }
    }

    /// Dispatch ``Worksheet_Change(Target)`` with an explicit A1 target range
    /// on the active sheet. The handler must declare one ``As Range`` parameter.
    #[pyo3(signature = (vba_code, target_address, timeout_ms = None))]
    fn run_worksheet_change(
        &mut self,
        vba_code: &str,
        target_address: &str,
        timeout_ms: Option<u64>,
    ) -> PyResult<bool> {
        validate_execution_timeout_ms(timeout_ms)?;
        self.last_termination_class = None;
        let prog = parser::parse(vba_code).map_err(|e| {
            record_termination(self, "parse_error");
            PyErr::new::<pyo3::exceptions::PySyntaxError, _>(e.to_string())
        })?;
        let timeout_ms = timeout_ms.or(self.timeout_ms);
        self.inner.deadline = timeout_ms.map(|ms| Instant::now() + Duration::from_millis(ms));
        let result = self.inner.run_worksheet_change(&prog, target_address);
        self.inner.deadline = None;
        match result {
            Ok(value) => {
                record_termination(self, "success");
                Ok(value)
            }
            Err(err) => {
                record_error_termination(self, &err);
                Err(PyErr::new::<pyo3::exceptions::PyRuntimeError, _>(err))
            }
        }
    }

    /// Set ``Application.EnableEvents`` for explicit headless event dispatch.
    fn set_enable_events(&mut self, enabled: bool) {
        self.inner.set_enable_events(enabled);
    }

    /// Return the current ``Application.EnableEvents`` value.
    #[getter]
    fn enable_events(&self) -> bool {
        self.inner.enable_events()
    }

    /// Write a value into a cell. ``row`` and ``col`` are 1-based (VBA convention).
    /// When ``trigger_events`` is true, dispatch the cached program's
    /// ``Worksheet_Change(Target)`` after the write.
    #[pyo3(signature = (row, col, value, trigger_events = false))]
    fn set_cell(
        &mut self,
        row: u32,
        col: u32,
        value: &Bound<'_, PyAny>,
        trigger_events: bool,
    ) -> PyResult<()> {
        let (v, date_format) = py_to_cell(value, self.inner.workbook_date1904())?;
        self.inner
            .check_variant_budget(&v)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let program = if trigger_events {
            Some(
                self.program_cache
                    .as_ref()
                    .ok_or_else(|| {
                        PyErr::new::<pyo3::exceptions::PyRuntimeError, _>(
                            "trigger_events requires a previously parsed VBA program",
                        )
                    })?
                    .1
                    .clone(),
            )
        } else {
            None
        };
        self.inner
            .set_cell_value(row, col, v)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        if let Some(code) = date_format {
            let key = self
                .inner
                .resolve_sheet_key(None)
                .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
            self.apply_date_formats(&key, &[(row, col, code)]);
        }
        if let Some(program) = program {
            let target_address = format!("{}{}", xlsx_col_letters(col), row);
            self.inner.deadline = self
                .timeout_ms
                .map(|ms| Instant::now() + Duration::from_millis(ms));
            let result = self
                .inner
                .run_worksheet_change(&program, &target_address)
                .map_err(PyErr::new::<pyo3::exceptions::PyRuntimeError, _>);
            self.inner.deadline = None;
            result.map(|_| ())?;
        }
        Ok(())
    }

    /// Return the value of a cell (1-based row/col). Returns ``None`` for empty cells.
    fn get_cell(&self, py: Python<'_>, row: u32, col: u32) -> Py<PyAny> {
        variant_to_py(py, &self.inner.get_cell(row, col))
    }

    /// Return an independent VM copy for isolated batch execution.
    ///
    /// Changes to the returned VM do not affect this VM, and vice versa.
    fn fork(&self) -> Self {
        PyVm {
            inner: self.inner.fork(),
            timeout_ms: self.timeout_ms,
            program_cache: self.program_cache.clone(),
            last_termination_class: None,
            #[cfg(test)]
            program_parse_count: 0,
        }
    }

    /// Return the active sheet's resolved number-format code for a cell (1-based
    /// row/col), e.g. ``"m/d/yyyy"`` for a date-formatted cell, or ``None`` for a cell
    /// with no format, the General format, or a sheet with no source-file styles.
    fn get_cell_number_format(&self, row: u32, col: u32) -> Option<&str> {
        self.inner.get_cell_number_format(row, col)
    }

    /// Return whether the loaded workbook declares Excel's 1904 date system.
    /// New VMs and 1900-system workbooks return ``False``.
    #[getter]
    fn workbook_date1904(&self) -> bool {
        self.inner.workbook_date1904()
    }

    /// Return all non-empty cells as a dict: ``{(row, col): value}``.
    fn cells(&self, py: Python<'_>) -> PyResult<Py<PyAny>> {
        let dict = PyDict::new(py);
        for ((row, col), content) in self.inner.cells() {
            if !matches!(content.value, Variant::Empty) {
                let key = (*row, *col).into_pyobject(py)?.into_any().unbind();
                dict.set_item(key, variant_to_py(py, &content.value))?;
            }
        }
        Ok(dict.into_any().unbind())
    }

    /// Return a read-only Python snapshot of the workbook state.
    ///
    /// The returned nested dictionaries are copies and use 1-based
    /// ``(row, col)`` keys, so mutating the result cannot change this VM.
    #[pyo3(signature = (include_formulas = false, include_dependencies = false))]
    fn snapshot(
        &self,
        py: Python<'_>,
        include_formulas: bool,
        include_dependencies: bool,
    ) -> PyResult<Py<PyAny>> {
        let snapshot = PyDict::new(py);
        snapshot.set_item("schema_version", 1u32)?;
        snapshot.set_item("active_sheet", self.inner.active_sheet.as_str())?;
        snapshot.set_item("sheet_order", self.inner.sheet_order.clone())?;
        snapshot.set_item("defined_names", self.inner.named_ranges.clone())?;
        let merged_ranges = PyDict::new(py);
        let cell_address = |row: u32, mut col: u32| {
            let mut letters = Vec::new();
            while col > 0 {
                col -= 1;
                letters.push((b'A' + (col % 26) as u8) as char);
                col /= 26;
            }
            letters.reverse();
            format!("{}{}", letters.into_iter().collect::<String>(), row)
        };
        for name in self.inner.sheet_names() {
            let ranges: Vec<String> = self
                .inner
                .merged_ranges
                .get(&name)
                .into_iter()
                .flat_map(|items| items.iter())
                .map(|&((row1, col1), (row2, col2))| {
                    format!("{}:{}", cell_address(row1, col1), cell_address(row2, col2))
                })
                .collect();
            merged_ranges.set_item(name, ranges)?;
        }
        snapshot.set_item("merged_ranges", merged_ranges)?;
        let hidden_rows = PyDict::new(py);
        let hidden_columns = PyDict::new(py);
        let column_address = |mut col: u32| {
            let mut letters = Vec::new();
            while col > 0 {
                col -= 1;
                letters.push((b'A' + (col % 26) as u8) as char);
                col /= 26;
            }
            letters.reverse();
            letters.into_iter().collect::<String>()
        };
        for name in self.inner.sheet_names() {
            let visibility = self.inner.sheet_visibility.get(&name);
            let rows: Vec<String> = visibility
                .map(|value| {
                    value
                        .hidden_rows
                        .iter()
                        .map(|interval| format!("{}:{}", interval.start, interval.end))
                        .collect()
                })
                .unwrap_or_default();
            let columns: Vec<String> = visibility
                .map(|value| {
                    value
                        .hidden_columns
                        .iter()
                        .map(|interval| {
                            format!(
                                "{}:{}",
                                column_address(interval.start),
                                column_address(interval.end)
                            )
                        })
                        .collect()
                })
                .unwrap_or_default();
            hidden_rows.set_item(&name, rows)?;
            hidden_columns.set_item(name, columns)?;
        }
        snapshot.set_item("hidden_rows", hidden_rows)?;
        snapshot.set_item("hidden_columns", hidden_columns)?;
        let sheet_states = PyDict::new(py);
        for name in self.inner.sheet_names() {
            let state = self
                .inner
                .sheet_state(&name)
                .expect("sheet_names only returns existing sheets");
            sheet_states.set_item(name, state.as_str())?;
        }
        snapshot.set_item("sheet_states", sheet_states)?;
        let calculation_mode = match &self.inner.calc_mode {
            vm::CalculationMode::Automatic => "automatic",
            vm::CalculationMode::Manual => "manual",
        };
        snapshot.set_item("calculation_mode", calculation_mode)?;
        snapshot.set_item("workbook_date1904", self.inner.workbook_date1904())?;

        let sheets = PyDict::new(py);
        let formulas = include_formulas.then(|| PyDict::new(py));
        for name in self.inner.sheet_names() {
            let cells = PyDict::new(py);
            let sheet_formulas = include_formulas.then(|| PyDict::new(py));
            if let Some(sheet) = self.inner.get_sheet_cells(&name) {
                for ((row, col), content) in sheet {
                    if !matches!(content.value, Variant::Empty) {
                        let key = (*row, *col).into_pyobject(py)?.into_any().unbind();
                        cells.set_item(key, variant_to_py(py, &content.value))?;
                    }
                    if let (Some(formula), Some(sheet_formulas)) =
                        (content.formula.as_ref(), sheet_formulas.as_ref())
                    {
                        let key = (*row, *col).into_pyobject(py)?.into_any().unbind();
                        sheet_formulas.set_item(key, formula)?;
                    }
                }
            }
            sheets.set_item(&name, cells)?;
            if let (Some(formulas), Some(sheet_formulas)) = (formulas.as_ref(), sheet_formulas) {
                formulas.set_item(name, sheet_formulas)?;
            }
        }
        snapshot.set_item("sheets", sheets)?;
        if let Some(formulas) = formulas {
            snapshot.set_item("formulas", formulas)?;
        }
        if include_dependencies {
            let dependencies = PyList::empty(py);
            for edge in crate::formula::formula_dependencies(
                self.inner.sheets(),
                Some(&self.inner.sheet_order),
            ) {
                let item = PyDict::new(py);
                item.set_item("sheet", &edge.source_sheet)?;
                item.set_item("address", cell_address(edge.source_row, edge.source_col))?;
                item.set_item("target_sheet", &edge.target_sheet)?;
                item.set_item("target_kind", edge.target_kind)?;
                item.set_item(
                    "target_address",
                    if edge.target_kind == "cell" {
                        cell_address(edge.target_row, edge.target_col)
                    } else {
                        format!(
                            "{}:{}",
                            cell_address(edge.target_row, edge.target_col),
                            cell_address(edge.target_end_row, edge.target_end_col)
                        )
                    },
                )?;
                dependencies.append(item)?;
            }
            snapshot.set_item("dependencies", dependencies)?;
            let diagnostics = PyList::empty(py);
            for diagnostic in crate::formula::formula_dependency_diagnostics(
                self.inner.sheets(),
                Some(&self.inner.sheet_order),
            ) {
                let item = PyDict::new(py);
                item.set_item("sheet", &diagnostic.source_sheet)?;
                item.set_item(
                    "address",
                    cell_address(diagnostic.source_row, diagnostic.source_col),
                )?;
                item.set_item("kind", diagnostic.kind)?;
                item.set_item("detail", diagnostic.detail)?;
                diagnostics.append(item)?;
            }
            snapshot.set_item("dependency_diagnostics", diagnostics)?;
            snapshot.set_item(
                "has_formula_cycle",
                crate::formula::workbook_has_formula_cycle_with_sheet_order(
                    self.inner.sheets(),
                    &self.inner.sheet_order,
                ),
            )?;
            let (inputs, outputs) = crate::formula::formula_io_candidates(
                self.inner.sheets(),
                Some(&self.inner.sheet_order),
            );
            for (key, candidates) in [("input_candidates", inputs), ("output_candidates", outputs)]
            {
                let values = PyList::empty(py);
                for candidate in candidates {
                    let item = PyDict::new(py);
                    item.set_item("sheet", &candidate.sheet)?;
                    item.set_item("address", cell_address(candidate.row, candidate.col))?;
                    item.set_item("kind", candidate.kind)?;
                    values.append(item)?;
                }
                snapshot.set_item(key, values)?;
            }
        }
        Ok(snapshot.into_any().unbind())
    }

    /// Return all VBA variables as a dict: ``{name: value}``.
    fn variables(&self, py: Python<'_>) -> PyResult<Py<PyAny>> {
        let dict = PyDict::new(py);
        for (name, value) in &self.inner.variables {
            dict.set_item(name.as_str(), variant_to_py(py, value))?;
        }
        Ok(dict.into_any().unbind())
    }

    /// Store a formula string (e.g. ``"=SUM(A1:A3)"``) on a cell and evaluate it
    /// immediately against the current cell state.
    fn set_cell_formula(&mut self, row: u32, col: u32, formula: &str) -> PyResult<()> {
        self.inner
            .set_cell_formula(row, col, formula)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Register a simple sheet-local A1 named range for formula evaluation.
    fn set_sheet_named_range(&mut self, sheet: &str, name: &str, address: &str) -> PyResult<()> {
        self.inner
            .set_sheet_named_range(sheet, name, address)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Re-evaluate all cells that have a stored formula.
    fn recalculate(&mut self) -> PyResult<()> {
        self.inner
            .recalculate_all()
            .map_err(PyErr::new::<pyo3::exceptions::PyRuntimeError, _>)
    }

    /// Undo the most recent explicit cell/range value or formula edit.
    /// Returns ``True`` when an edit was restored, otherwise ``False``.
    fn undo(&mut self) -> bool {
        self.inner.undo_edit()
    }

    /// Redo the most recently undone explicit cell/range value or formula edit.
    /// Returns ``True`` when an edit was restored, otherwise ``False``.
    fn redo(&mut self) -> bool {
        self.inner.redo_edit()
    }

    #[getter]
    fn can_undo(&self) -> bool {
        self.inner.can_undo_edit()
    }

    #[getter]
    fn can_redo(&self) -> bool {
        self.inner.can_redo_edit()
    }

    /// Start a transaction for cell/range value and formula edits.
    fn begin_transaction(&mut self) -> PyResult<()> {
        self.inner
            .begin_edit_transaction()
            .map_err(PyErr::new::<pyo3::exceptions::PyRuntimeError, _>)
    }

    /// Commit the active edit transaction as one undoable edit. Returns
    /// ``False`` when none exists.
    fn commit_transaction(&mut self) -> bool {
        self.inner.commit_edit_transaction()
    }

    /// Abort the active edit transaction and restore all edited cells/formulas.
    /// Returns ``False`` when none exists.
    fn abort_transaction(&mut self) -> bool {
        self.inner.abort_edit_transaction()
    }

    /// Set multiple cell formulas at once.
    /// ``formulas`` should be a dict mapping ``(row, col)`` tuples (1-based) to formula strings.
    fn set_cell_formula_batch(&mut self, formulas: &Bound<'_, PyDict>) -> PyResult<()> {
        for (key, val) in formulas.iter() {
            let (row, col): (u32, u32) = key.extract().map_err(|_| {
                PyErr::new::<pyo3::exceptions::PyTypeError, _>(
                    "keys must be (row, col) tuples of integers",
                )
            })?;
            let formula: String = val.extract().map_err(|_| {
                PyErr::new::<pyo3::exceptions::PyTypeError, _>("values must be formula strings")
            })?;
            self.inner
                .set_cell_formula(row, col, &formula)
                .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        }
        Ok(())
    }

    /// Switch the active sheet. Creates the sheet if it does not exist.
    /// ``index`` (0-based) places a newly-created sheet at that position among the
    /// existing sheets instead of appending it at the end; ignored if ``name`` already
    /// exists, and clamped rather than erroring if it's past the current sheet count.
    #[pyo3(signature = (name, index = None))]
    fn set_sheet(&mut self, name: &str, index: Option<usize>) {
        self.inner.ensure_sheet_at(name, index);
        self.inner.active_sheet = name.to_lowercase();
    }

    /// Delete the sheet named ``name``. Raises ``ValueError`` if it doesn't exist.
    fn delete_sheet(&mut self, name: &str) -> PyResult<()> {
        self.inner
            .delete_sheet(name)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Rename a sheet.
    ///
    /// Every formula reference qualified with *old_name* (``='Old Name'!A1``),
    /// on ANY sheet in the workbook, is rewritten to name *new_name* instead —
    /// requoted/escaped as *new_name* itself requires, regardless of how the old
    /// reference was written. An unqualified reference is never touched, even on
    /// the renamed sheet itself (``=A1`` still means "this same sheet", whatever
    /// it's now called). A formula this parser can't parse at all (an external
    /// workbook reference, a 3D reference) is left completely untouched rather
    /// than partially rewritten. Does **not** rewrite ``<definedName>`` text that
    /// refers to this sheet by its old name — that mechanism stays out of scope;
    /// see docs/openpyxl-gap-audit.md.
    ///
    /// Parameters
    /// ----------
    /// old_name:
    ///     The sheet's current name (case-insensitive).
    /// new_name:
    ///     The new name. Renaming the active sheet is supported (it stays active
    ///     under the new name). Renaming a sheet to itself, or to a different
    ///     casing of its own name, succeeds — and still updates any formula
    ///     reference's qualifier to match the new casing.
    ///
    /// Raises ``ValueError`` if *old_name* doesn't exist, *new_name* is empty or
    /// whitespace-only, *new_name* (case-insensitively) already names a *different*
    /// existing sheet, or the sheet is protected.
    fn rename_sheet(&mut self, old_name: &str, new_name: &str) -> PyResult<()> {
        self.inner
            .rename_sheet(old_name, new_name)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue an edit to an existing chart series. ``chart_part`` is an
    /// ``xl/charts/chartN.xml`` path and ``series_index`` is zero-based.
    /// Pass either formula or both; formulas use chart XML spelling such as
    /// ``Sheet1!$A$1:$A$3`` and do not require a leading ``=``.
    fn set_chart_series_formulas(
        &mut self,
        chart_part: &str,
        series_index: usize,
        categories: Option<&str>,
        values: Option<&str>,
    ) -> PyResult<()> {
        self.inner
            .set_chart_series_formulas(chart_part, series_index, categories, values)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a new chart in an existing worksheet Drawing part. Returns the
    /// generated chart part path. Coordinates are 1-based worksheet cells.
    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (drawing_part, chart_type, categories, values, title = None, from_row = 1, from_col = 1, to_row = 15, to_col = 8))]
    fn add_chart(
        &mut self,
        drawing_part: &str,
        chart_type: &str,
        categories: &str,
        values: &str,
        title: Option<&str>,
        from_row: u32,
        from_col: u32,
        to_row: u32,
        to_col: u32,
    ) -> PyResult<String> {
        self.inner
            .add_chart(
                drawing_part,
                chart_type,
                categories,
                values,
                title,
                from_row,
                from_col,
                to_row,
                to_col,
            )
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Add a chart to a sheet, with its top-left corner on *cell*. *series* is
    /// a list of dicts with ``values``, ``categories`` and ``title``.
    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (chart_type, series, cell = "E2", title = None, x_title = None, y_title = None, legend = Some("r"), grouping = None, horizontal = false, width = 15.0, height = 7.5, sheet = None))]
    #[pyo3(
        text_signature = "($self, chart_type, series, cell=\"E2\", title=None, x_title=None, y_title=None, legend=\"r\", grouping=None, horizontal=False, width=15.0, height=7.5, sheet=None)"
    )]
    fn add_sheet_chart(
        &mut self,
        chart_type: &str,
        series: Vec<Bound<'_, PyDict>>,
        cell: &str,
        title: Option<String>,
        x_title: Option<String>,
        y_title: Option<String>,
        legend: Option<&str>,
        grouping: Option<&str>,
        horizontal: bool,
        width: f64,
        height: f64,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let value_error = PyErr::new::<pyo3::exceptions::PyValueError, _>;
        let (anchor, _) = validate_range_addr(cell).map_err(value_error)?;
        if !(width > 0.0 && width <= 100.0 && height > 0.0 && height <= 100.0) {
            return Err(value_error(
                "chart width and height must be 0..=100 cm".into(),
            ));
        }
        let key = self.inner.resolve_sheet_key(sheet).map_err(value_error)?;
        let series = series
            .iter()
            .map(|item| {
                Ok(vm::SheetChartSeries {
                    values: dict_str(item, "values")?
                        .ok_or_else(|| value_error("a series needs values".into()))?,
                    categories: dict_str(item, "categories")?.unwrap_or_default(),
                    title: dict_str(item, "title")?,
                })
            })
            .collect::<PyResult<Vec<_>>>()?;
        const EMU_PER_CM: f64 = 360_000.0;
        let options = vm::ChartOptions {
            horizontal,
            grouping: grouping.map(str::to_owned),
            x_title,
            y_title,
            legend: legend.map(str::to_owned),
            size_emu: ((width * EMU_PER_CM) as u64, (height * EMU_PER_CM) as u64),
        };
        self.inner
            .add_chart_on_sheet(&key, chart_type, series, anchor, title, options)
            .map_err(value_error)
    }

    /// Queue another category/value series for a chart created by `add_chart`.
    fn add_chart_series(
        &mut self,
        chart_part: &str,
        categories: &str,
        values: &str,
        title: Option<&str>,
    ) -> PyResult<()> {
        self.inner
            .add_chart_series(chart_part, categories, values, title)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded edit to an existing chart series name formula.
    fn set_chart_series_name_formula(
        &mut self,
        chart_part: &str,
        series_index: usize,
        name_formula: &str,
    ) -> PyResult<()> {
        self.inner
            .set_chart_series_name_formula(chart_part, series_index, name_formula)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded edit to an existing chart series marker symbol.
    fn set_chart_series_marker_symbol(
        &mut self,
        chart_part: &str,
        series_index: usize,
        symbol: &str,
    ) -> PyResult<()> {
        self.inner
            .set_chart_series_marker_symbol(chart_part, series_index, symbol)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded edit to an existing chart series marker size (2..=72).
    fn set_chart_series_marker_size(
        &mut self,
        chart_part: &str,
        series_index: usize,
        size: u32,
    ) -> PyResult<()> {
        self.inner
            .set_chart_series_marker_size(chart_part, series_index, size)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded edit to an existing chart series smooth flag.
    fn set_chart_series_smooth(
        &mut self,
        chart_part: &str,
        series_index: usize,
        smooth: bool,
    ) -> PyResult<()> {
        self.inner
            .set_chart_series_smooth(chart_part, series_index, smooth)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded edit to an existing chart series invert-if-negative flag.
    fn set_chart_series_invert_if_negative(
        &mut self,
        chart_part: &str,
        series_index: usize,
        enabled: bool,
    ) -> PyResult<()> {
        self.inner
            .set_chart_series_invert_if_negative(chart_part, series_index, enabled)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded edit to an existing chart series deletion flag.
    fn set_chart_series_deleted(
        &mut self,
        chart_part: &str,
        series_index: usize,
        deleted: bool,
    ) -> PyResult<()> {
        self.inner
            .set_chart_series_deleted(chart_part, series_index, deleted)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded update to cached category/value points of an existing
    /// chart series. Existing cache kind is preserved and formulas are not
    /// changed.
    fn set_chart_series_cache(
        &mut self,
        chart_part: &str,
        series_index: usize,
        categories: Option<Vec<String>>,
        values: Option<Vec<String>>,
    ) -> PyResult<()> {
        self.inner
            .set_chart_series_cache(chart_part, series_index, categories, values)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded edit to the existing solid RGB line color of one chart
    /// series. Theme colors and missing line properties are rejected.
    fn set_chart_series_line_color(
        &mut self,
        chart_part: &str,
        series_index: usize,
        color: &str,
    ) -> PyResult<()> {
        self.inner
            .set_chart_series_line_color(chart_part, series_index, color)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded edit to the existing solid RGB fill color of one chart
    /// series. Theme colors and missing fill properties are rejected.
    fn set_chart_series_fill_color(
        &mut self,
        chart_part: &str,
        series_index: usize,
        color: &str,
    ) -> PyResult<()> {
        self.inner
            .set_chart_series_fill_color(chart_part, series_index, color)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded edit to the first text run in an existing chart title.
    fn set_chart_title(&mut self, chart_part: &str, text: &str) -> PyResult<()> {
        self.inner
            .set_chart_title(chart_part, text)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded edit to an existing chart legend position.
    fn set_chart_legend_position(&mut self, chart_part: &str, position: &str) -> PyResult<()> {
        self.inner
            .set_chart_legend_position(chart_part, position)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded edit to an existing chart style (1 through 48).
    fn set_chart_style(&mut self, chart_part: &str, style: u32) -> PyResult<()> {
        self.inner
            .set_chart_style(chart_part, style)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded edit to an existing chart-axis title.
    fn set_chart_axis_title(
        &mut self,
        chart_part: &str,
        axis_index: usize,
        text: &str,
    ) -> PyResult<()> {
        self.inner
            .set_chart_axis_title(chart_part, axis_index, text)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded edit to the chart legend overlay flag.
    fn set_chart_legend_overlay(&mut self, chart_part: &str, overlay: bool) -> PyResult<()> {
        self.inner
            .set_chart_legend_overlay(chart_part, overlay)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded update to the first chart data-labels show-value flag.
    fn set_chart_data_labels_show_value(
        &mut self,
        chart_part: &str,
        show_value: bool,
    ) -> PyResult<()> {
        self.inner
            .set_chart_data_labels_show_value(chart_part, show_value)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded update to the first chart data-labels show-category flag.
    fn set_chart_data_labels_show_category(
        &mut self,
        chart_part: &str,
        show_category: bool,
    ) -> PyResult<()> {
        self.inner
            .set_chart_data_labels_show_category(chart_part, show_category)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded update to the first chart data-labels show-series-name flag.
    fn set_chart_data_labels_show_series_name(
        &mut self,
        chart_part: &str,
        show_series_name: bool,
    ) -> PyResult<()> {
        self.inner
            .set_chart_data_labels_show_series_name(chart_part, show_series_name)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded update to the first chart data-labels show-percent flag.
    fn set_chart_data_labels_show_percent(
        &mut self,
        chart_part: &str,
        show_percent: bool,
    ) -> PyResult<()> {
        self.inner
            .set_chart_data_labels_show_percent(chart_part, show_percent)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded update to the first chart data-labels leader-lines flag.
    fn set_chart_data_labels_show_leader_lines(
        &mut self,
        chart_part: &str,
        show_leader_lines: bool,
    ) -> PyResult<()> {
        self.inner
            .set_chart_data_labels_show_leader_lines(chart_part, show_leader_lines)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded update to the first chart data-labels bubble-size flag.
    fn set_chart_data_labels_show_bubble_size(
        &mut self,
        chart_part: &str,
        show_bubble_size: bool,
    ) -> PyResult<()> {
        self.inner
            .set_chart_data_labels_show_bubble_size(chart_part, show_bubble_size)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded update to the first chart data-labels legend-key flag.
    fn set_chart_data_labels_show_legend_key(
        &mut self,
        chart_part: &str,
        show_legend_key: bool,
    ) -> PyResult<()> {
        self.inner
            .set_chart_data_labels_show_legend_key(chart_part, show_legend_key)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded update to the first chart data-label position.
    fn set_chart_data_labels_position(&mut self, chart_part: &str, position: &str) -> PyResult<()> {
        self.inner
            .set_chart_data_labels_position(chart_part, position)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded update to the first chart data-label number format.
    fn set_chart_data_labels_number_format(
        &mut self,
        chart_part: &str,
        number_format: &str,
    ) -> PyResult<()> {
        self.inner
            .set_chart_data_labels_number_format(chart_part, number_format)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded update to the first chart data-label separator.
    fn set_chart_data_labels_separator(
        &mut self,
        chart_part: &str,
        separator: &str,
    ) -> PyResult<()> {
        self.inner
            .set_chart_data_labels_separator(chart_part, separator)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue an edit to an existing worksheet-backed Pivot cache source.
    /// Only the source sheet and/or A1 range is changed; cache records and
    /// PivotTable layout remain opaque and are not recalculated.
    fn set_pivot_worksheet_source(
        &mut self,
        cache_part: &str,
        sheet: Option<&str>,
        reference: Option<&str>,
    ) -> PyResult<()> {
        self.inner
            .set_pivot_worksheet_source(cache_part, sheet, reference)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a Pivot cache `refreshOnLoad` flag update without fetching or
    /// recalculating the cache.
    fn set_pivot_cache_refresh_on_load(&mut self, cache_part: &str, enabled: bool) -> PyResult<()> {
        self.inner
            .set_pivot_cache_refresh_on_load(cache_part, enabled)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded update to one existing Pivot cache field caption.
    fn set_pivot_cache_field_caption(
        &mut self,
        cache_part: &str,
        field_index: usize,
        caption: &str,
    ) -> PyResult<()> {
        self.inner
            .set_pivot_cache_field_caption(cache_part, field_index, caption)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded edit to an existing two-cell drawing anchor. All cell
    /// coordinates are 1-based; only two-cell anchors are supported.
    fn set_drawing_anchor(
        &mut self,
        drawing_part: &str,
        anchor_index: usize,
        from_row: u32,
        from_col: u32,
        to_row: u32,
        to_col: u32,
    ) -> PyResult<()> {
        self.inner
            .set_drawing_anchor(
                drawing_part,
                anchor_index,
                from_row,
                from_col,
                to_row,
                to_col,
            )
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded edit to an existing drawing anchor's non-visual shape name.
    fn set_drawing_shape_name(
        &mut self,
        drawing_part: &str,
        anchor_index: usize,
        name: &str,
    ) -> PyResult<()> {
        self.inner
            .set_drawing_shape_name(drawing_part, anchor_index, name)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded edit to a drawing anchor's alternative-text description.
    fn set_drawing_shape_description(
        &mut self,
        drawing_part: &str,
        anchor_index: usize,
        description: &str,
    ) -> PyResult<()> {
        self.inner
            .set_drawing_shape_description(drawing_part, anchor_index, description)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded edit to a drawing anchor's title metadata.
    fn set_drawing_shape_title(
        &mut self,
        drawing_part: &str,
        anchor_index: usize,
        title: &str,
    ) -> PyResult<()> {
        self.inner
            .set_drawing_shape_title(drawing_part, anchor_index, title)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded edit to an existing drawing shape's first text run.
    fn set_drawing_shape_text(
        &mut self,
        drawing_part: &str,
        anchor_index: usize,
        text: &str,
    ) -> PyResult<()> {
        self.inner
            .set_drawing_shape_text(drawing_part, anchor_index, text)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded edit to an existing DrawingML text run in a shape.
    fn set_drawing_shape_text_run(
        &mut self,
        drawing_part: &str,
        anchor_index: usize,
        run_index: usize,
        text: &str,
    ) -> PyResult<()> {
        self.inner
            .set_drawing_shape_text_run(drawing_part, anchor_index, run_index, text)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded update to an existing drawing anchor's hidden state.
    fn set_drawing_shape_hidden(
        &mut self,
        drawing_part: &str,
        anchor_index: usize,
        hidden: bool,
    ) -> PyResult<()> {
        self.inner
            .set_drawing_shape_hidden(drawing_part, anchor_index, hidden)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded update to an existing drawing shape's rotation in
    /// integer degrees from 0 through 359.
    fn set_drawing_shape_rotation(
        &mut self,
        drawing_part: &str,
        anchor_index: usize,
        degrees: i32,
    ) -> PyResult<()> {
        self.inner
            .set_drawing_shape_rotation(drawing_part, anchor_index, degrees)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded update to an existing drawing shape's horizontal or
    /// vertical flip state. At least one component must be supplied.
    fn set_drawing_shape_flip(
        &mut self,
        drawing_part: &str,
        anchor_index: usize,
        flip_horizontal: Option<bool>,
        flip_vertical: Option<bool>,
    ) -> PyResult<()> {
        self.inner
            .set_drawing_shape_flip(drawing_part, anchor_index, flip_horizontal, flip_vertical)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded update to an existing drawing shape's solid RGB fill.
    fn set_drawing_shape_fill(
        &mut self,
        drawing_part: &str,
        anchor_index: usize,
        color: &str,
    ) -> PyResult<()> {
        self.inner
            .set_drawing_shape_fill(drawing_part, anchor_index, color)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded update to an existing drawing shape's line color.
    fn set_drawing_shape_line_color(
        &mut self,
        drawing_part: &str,
        anchor_index: usize,
        color: &str,
    ) -> PyResult<()> {
        self.inner
            .set_drawing_shape_line_color(drawing_part, anchor_index, color)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded update to an existing drawing shape's line width in points.
    fn set_drawing_shape_line_width(
        &mut self,
        drawing_part: &str,
        anchor_index: usize,
        width_points: f64,
    ) -> PyResult<()> {
        self.inner
            .set_drawing_shape_line_width(drawing_part, anchor_index, width_points)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded update to an existing drawing shape's preset line dash.
    fn set_drawing_shape_line_dash(
        &mut self,
        drawing_part: &str,
        anchor_index: usize,
        dash: &str,
    ) -> PyResult<()> {
        self.inner
            .set_drawing_shape_line_dash(drawing_part, anchor_index, dash)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Queue a bounded update to an existing DrawingML preset geometry.
    fn set_drawing_shape_geometry(
        &mut self,
        drawing_part: &str,
        anchor_index: usize,
        preset: &str,
    ) -> PyResult<()> {
        self.inner
            .set_drawing_shape_geometry(drawing_part, anchor_index, preset)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Move a sheet to an absolute 0-based position among the workbook's sheets.
    ///
    /// Unlike openpyxl's ``Worksheet.move_sheet(offset)`` (a relative offset),
    /// *new_index* here is an absolute target position (0 = first), matching
    /// ``set_sheet``'s own ``index`` convention. Out-of-range values are clamped to
    /// the nearest end rather than raising. Does not check sheet protection --
    /// real Excel's per-sheet protection does not gate tab reordering.
    ///
    /// Raises ``ValueError`` if *name* doesn't exist.
    fn move_sheet(&mut self, name: &str, new_index: usize) -> PyResult<()> {
        self.inner
            .move_sheet(name, new_index)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Duplicate a sheet's cells, merges, hidden-row/col state, cell
    /// styles, cell number formats, whole-tab visibility state, and row
    /// heights/column widths into a brand-new sheet.
    ///
    /// Appended at the end of the workbook's sheets -- unlike openpyxl's own
    /// ``copy_worksheet`` (which places the copy immediately after the
    /// source), use :meth:`move_sheet` afterward if exact placement matters.
    /// Does not copy sheet protection status (the copy is always
    /// unprotected) and does not change the active sheet.
    ///
    /// Parameters
    /// ----------
    /// source_name:
    ///     The sheet to copy (case-insensitive).
    /// new_name:
    ///     The new sheet's name.
    ///
    /// Raises ``ValueError`` if *source_name* doesn't exist, or *new_name* is
    /// empty/whitespace-only or (case-insensitively) already names an
    /// existing sheet.
    fn copy_sheet(&mut self, source_name: &str, new_name: &str) -> PyResult<()> {
        self.inner
            .copy_sheet(source_name, new_name)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// A sheet's whole-tab visibility: ``"visible"``, ``"hidden"``, or
    /// ``"veryHidden"`` -- matching openpyxl's own ``ws.sheet_state`` string
    /// vocabulary exactly, no translation needed.
    ///
    /// Read-only for now: there's no ``set_sheet_state`` yet, and a loaded
    /// file's hidden/veryHidden sheet currently reverts to visible on save
    /// regardless of what this reports (no writer support -- no real fixture
    /// in this project has a hidden sheet to validate the writer shape
    /// against; see docs/openpyxl-gap-audit.md).
    ///
    /// Parameters
    /// ----------
    /// name:
    ///     The sheet to query (case-insensitive).
    ///
    /// Raises ``ValueError`` if *name* doesn't exist. Unlike openpyxl's own
    /// property (which can't fail -- it just reads an attribute off an
    /// already-resolved ``Worksheet`` object), an unknown name is a real
    /// error here rather than silently returning ``"visible"``.
    fn sheet_state(&self, name: &str) -> PyResult<String> {
        self.inner
            .sheet_state(name)
            .map(|s| s.as_str().to_string())
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Return the source XLSX ``sheetId`` for a sheet, or ``None`` for a newly
    /// created/ODS sheet. This is a stable document identity, not tab position.
    fn sheet_id(&self, name: &str) -> PyResult<Option<String>> {
        self.inner
            .sheet_id(name)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Resolve a source XLSX ``sheetId`` to its current lowercase sheet key.
    /// The result remains valid after a sheet rename or tab reorder.
    fn sheet_name_for_id(&self, sheet_id: &str) -> PyResult<String> {
        self.inner
            .sheet_name_for_id(sheet_id)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Every workbook-level defined name as ``{name: raw_text}`` (e.g.
    /// ``{"MyRange": "Sheet1!$A$1:$A$3"}``).
    ///
    /// *raw_text* is the exact formula-text content, **not** resolved into a
    /// sheet+address. Sheet-scoped and
    /// workbook-scoped names are not distinguished; on a name collision
    /// across scopes, whichever the reader encounters last wins.
    ///
    /// Independent of VBA's own ``Range(addr).Name = "x"`` runtime names —
    /// this reads what the *originally-loaded source file on disk*
    /// declares, not the VM's in-memory named-range table. Re-read on every
    /// call rather than cached, but always from the path passed to
    /// ``load_workbook``/``Vm.load_workbook_file`` — a later
    /// ``save_workbook(new_path)`` does not change what this reports, so it
    /// will not reflect a save that dropped ``<definedNames>`` (e.g. after
    /// ``rename_sheet``/``move_sheet``) or was written to a different path.
    ///
    /// Returns ``{}`` if no workbook is loaded. Raises ``ValueError`` if a
    /// workbook WAS loaded but its source file is no longer readable (this
    /// method re-reads the file on every call rather than caching).
    fn defined_names(&self) -> PyResult<std::collections::HashMap<String, String>> {
        self.inner
            .defined_names()
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Return the name of the currently active sheet.
    fn active_sheet(&self) -> &str {
        &self.inner.active_sheet
    }

    /// Return sheet names as the workbook shows them (original casing), in tab
    /// order. :meth:`sheet_names` returns lowercased lookup keys sorted
    /// alphabetically instead.
    fn sheet_titles(&self) -> Vec<String> {
        self.inner.sheet_titles()
    }

    /// Return all sheet names as lowercased lookup keys, sorted alphabetically.
    /// Use :meth:`sheet_titles` for display names in tab order.
    fn sheet_names(&self, py: Python<'_>) -> Py<PyAny> {
        let names = self.inner.sheet_names();
        names.into_pyobject(py).unwrap().into_any().unbind()
    }

    /// Return all non-empty cells in a specific sheet as ``{(row, col): value}``.
    fn get_sheet(&self, py: Python<'_>, name: &str) -> PyResult<Py<PyAny>> {
        let dict = PyDict::new(py);
        if let Some(sheet) = self.inner.get_sheet_cells(name) {
            for ((row, col), content) in sheet {
                if !matches!(content.value, Variant::Empty) {
                    let key = (*row, *col).into_pyobject(py)?.into_any().unbind();
                    dict.set_item(key, variant_to_py(py, &content.value))?;
                }
            }
        }
        Ok(dict.into_any().unbind())
    }

    /// Save all sheets to an .xlsx file. ``path`` should end with ``.xlsx``.
    fn save_workbook(&self, path: &str) -> PyResult<()> {
        save_workbook_impl(&self.inner, path).map_err(PyErr::new::<pyo3::exceptions::PyIOError, _>)
    }

    /// Save an XLSX without the final filesystem durability barrier. This can be
    /// faster for disposable/cache outputs, but a crash or power loss may leave
    /// the published file unwritten. Use ``save_workbook`` for durable output.
    fn save_workbook_fast(&self, path: &str) -> PyResult<()> {
        save_workbook_impl_with_sync(&self.inner, path, false)
            .map_err(PyErr::new::<pyo3::exceptions::PyIOError, _>)
    }

    /// Return the active sheet's non-empty cells as a **pandas DataFrame**.
    ///
    /// Row indices and column indices are 1-based integers (matching VBA / Excel
    /// convention).  The DataFrame index is the row number; columns are column
    /// numbers.  Empty cells are represented as ``None`` (``pd.NA``).
    ///
    /// Raises ``ImportError`` if pandas is not installed.
    fn cells_df(&self, py: Python<'_>) -> PyResult<Py<PyAny>> {
        let pd = py.import("pandas").map_err(|_| {
            PyErr::new::<pyo3::exceptions::PyImportError, _>(
                "pandas is required for cells_df(); install it with: pip install pandas",
            )
        })?;

        let cells = self.inner.cells();
        if cells.is_empty() {
            return pd
                .getattr("DataFrame")?
                .call0()
                .map(|df| df.into_any().unbind());
        }

        let max_row = cells.keys().map(|(r, _)| *r).max().unwrap_or(1);
        let max_col = cells.keys().map(|(_, c)| *c).max().unwrap_or(1);

        // Build a list-of-lists (row-major), None for missing cells.
        let none = py.None();
        let rows_list = pyo3::types::PyList::empty(py);
        for r in 1..=max_row {
            let row_list = pyo3::types::PyList::empty(py);
            for c in 1..=max_col {
                match cells.get(&(r, c)) {
                    Some(cell) if !matches!(cell.value, Variant::Empty) => {
                        row_list.append(variant_to_py(py, &cell.value))?;
                    }
                    _ => row_list.append(&none)?,
                }
            }
            rows_list.append(row_list)?;
        }

        let col_index: Vec<u32> = (1..=max_col).collect();
        let row_index: Vec<u32> = (1..=max_row).collect();

        let kwargs = PyDict::new(py);
        kwargs.set_item("columns", col_index)?;
        kwargs.set_item("index", row_index)?;
        pd.getattr("DataFrame")?
            .call((rows_list,), Some(&kwargs))
            .map(|df| df.into_any().unbind())
    }

    /// Read a rectangular range (e.g. ``"A1:C5"``), 1-based A1 notation.
    ///
    /// Returns a row-major nested list, ``None`` for empty cells — same
    /// per-cell typing as ``get_cell``. Multi-area addresses (``"A1:B2,D1:E2"``)
    /// and malformed/reversed addresses raise ``ValueError``.
    ///
    /// Parameters
    /// ----------
    /// addr:
    ///     A single-area A1 range, e.g. ``"A1:C5"`` or a bare cell like ``"B2"``.
    /// sheet:
    ///     Sheet to read from. Defaults to the active sheet; does **not**
    ///     change the active sheet when given.
    #[pyo3(signature = (addr, sheet = None))]
    fn get_range(&self, py: Python<'_>, addr: &str, sheet: Option<&str>) -> PyResult<Py<PyAny>> {
        let (start, end) =
            validate_range_addr(addr).map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let height = (end.0 - start.0 + 1) as usize;
        let width = (end.1 - start.1 + 1) as usize;
        if let Some(cells) = self.inner.get_sheet_cells(&key)
            && let Some(area) = height.checked_mul(width)
            && area >= cells.len()
            && area >= BULK_RANGE_MIN_CELLS
        {
            // A range covering at least as many positions as the sheet has
            // cells: one pass over the sheet's cells is cheaper than a hash
            // lookup per position, and borrowing the values avoids cloning
            // every string before it becomes a Python object. Same values as
            // `read_rect`, which reads the same `CellContent::value`s.
            let mut grid: Vec<Option<&Variant>> = vec![None; area];
            for (&(row, col), content) in cells {
                if (start.0..=end.0).contains(&row) && (start.1..=end.1).contains(&col) {
                    grid[(row - start.0) as usize * width + (col - start.1) as usize] =
                        Some(&content.value);
                }
            }
            let _paused = GcPause::new(py)?;
            let mut rows = Vec::with_capacity(height);
            for row in grid.chunks(width) {
                let items = row.iter().map(|value| match value {
                    Some(value) => variant_to_py(py, value),
                    None => py.None(),
                });
                rows.push(pyo3::types::PyList::new(py, items)?);
            }
            return Ok(pyo3::types::PyList::new(py, rows)?.into_any().unbind());
        }
        let grid = self.inner.read_rect(&key, start.0, start.1, end.0, end.1);
        grid_to_py(py, &grid)
    }

    /// Read the stored formula text for a rectangular range. The returned
    /// row-major grid contains ``None`` for value-only/empty cells and the
    /// original formula string for formula cells; calculated values are read
    /// separately with :meth:`get_range`.
    #[pyo3(signature = (addr, sheet = None))]
    fn get_range_formulas(
        &self,
        py: Python<'_>,
        addr: &str,
        sheet: Option<&str>,
    ) -> PyResult<Py<PyAny>> {
        let (start, end) =
            validate_range_addr(addr).map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let formulas = self
            .inner
            .read_formula_rect(&key, start.0, start.1, end.0, end.1);
        let rows = PyList::empty(py);
        for row in formulas {
            let cells = PyList::empty(py);
            for formula in row {
                match formula {
                    Some(formula) => cells.append(formula)?,
                    None => cells.append(py.None())?,
                }
            }
            rows.append(cells)?;
        }
        Ok(rows.into_any().unbind())
    }

    /// Positions of Excel error cells whose codes are not modeled by the VM.
    #[pyo3(signature = (sheet = None))]
    fn _opaque_error_cells(&self, sheet: Option<&str>) -> PyResult<Vec<(u32, u32)>> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        Ok(self.inner.opaque_error_cells(&key))
    }

    /// Write a rectangular range (e.g. ``"A1:C2"``), 1-based A1 notation.
    ///
    /// *values* must be a strictly rectangular (non-ragged) nested sequence
    /// whose shape exactly matches *addr*'s row×col shape, or ``ValueError``
    /// is raised naming both the expected and actual shape. ``None`` in the
    /// input means an empty cell. A string value starting with ``"="`` is
    /// stored literally, never promoted to a formula — use
    /// ``set_cell_formula``/``set_cell_formula_batch`` for that. Every value
    /// is converted and the shape is checked **before** any cell is
    /// touched — a validation failure leaves every existing cell unchanged.
    ///
    /// Writing into a non-anchor cell of a merged range, or into a protected
    /// sheet, is **not** blocked — this matches ``set_cell``'s existing
    /// behavior (see docs/openpyxl-gap-audit.md for why).
    ///
    /// Parameters
    /// ----------
    /// addr:
    ///     A single-area A1 range, e.g. ``"A1:C2"``.
    /// values:
    ///     A rectangular nested sequence matching *addr*'s shape.
    /// sheet:
    ///     Sheet to write to. Defaults to the active sheet; does **not**
    ///     change the active sheet when given.
    #[pyo3(signature = (addr, values, sheet = None))]
    fn set_range(
        &mut self,
        addr: &str,
        values: &Bound<'_, PyAny>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let (start, end) =
            validate_range_addr(addr).map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;

        // The whole grid is converted into a scratch buffer first -- nothing
        // in `self.inner` is touched until every value has converted
        // successfully AND the shape has been confirmed exact. This is what
        // makes "no partial write on validation failure" structurally true,
        // not just tested.
        let date1904 = self.inner.workbook_date1904();
        let mut grid: Vec<Vec<Variant>> = Vec::new();
        let mut row_lens: Vec<usize> = Vec::new();
        let mut date_cells: Vec<(u32, u32, &'static str)> = Vec::new();
        for (r, row_obj) in values.try_iter()?.enumerate() {
            let mut row: Vec<Variant> = Vec::new();
            for (c, cell_obj) in row_obj?.try_iter()?.enumerate() {
                let (value, date_format) = py_to_cell(&cell_obj?, date1904)?;
                if let Some(code) = date_format {
                    date_cells.push((start.0 + r as u32, start.1 + c as u32, code));
                }
                row.push(value);
            }
            row_lens.push(row.len());
            grid.push(row);
        }
        let expected = (end.0 - start.0 + 1, end.1 - start.1 + 1);
        check_grid_shape(expected, &row_lens)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;

        self.inner.write_rect(&key, start, &grid);
        self.apply_date_formats(&key, &date_cells);
        Ok(())
    }

    /// Write one row just past the sheet's used range (row 1 if the sheet is
    /// empty/all-empty; uses the true max used row, so it's correct on a
    /// sparse sheet). Returns the 1-based row number written.
    ///
    /// Same validate-then-commit and active-sheet-preservation guarantees as
    /// ``set_range``. Raises ``ValueError`` if *values* is empty.
    ///
    /// Parameters
    /// ----------
    /// values:
    ///     The row's values, written starting at column 1.
    /// sheet:
    ///     Sheet to append to. Defaults to the active sheet; does **not**
    ///     change the active sheet when given.
    #[pyo3(signature = (values, sheet = None))]
    fn append_row(&mut self, values: &Bound<'_, PyAny>, sheet: Option<&str>) -> PyResult<u32> {
        let date1904 = self.inner.workbook_date1904();
        let mut row: Vec<Variant> = Vec::new();
        let mut date_columns: Vec<(u32, &'static str)> = Vec::new();
        for (c, item) in values.try_iter()?.enumerate() {
            let (value, date_format) = py_to_cell(&item?, date1904)?;
            if let Some(code) = date_format {
                date_columns.push((c as u32 + 1, code));
            }
            row.push(value);
        }
        if row.is_empty() {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "append_row: values must not be empty",
            ));
        }
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let written = self.inner.append_row_values(&key, row);
        let date_cells: Vec<(u32, u32, &'static str)> = date_columns
            .into_iter()
            .map(|(col, code)| (written, col, code))
            .collect();
        self.apply_date_formats(&key, &date_cells);
        Ok(written)
    }

    /// Values-only iteration over a rectangular region, 1-based bounds.
    ///
    /// ``max_row``/``max_col`` default to the sheet's used range; on a sheet
    /// with no non-empty cells at all **and** no explicit ``max_row``,
    /// returns ``[]`` rather than one row of ``None``\ s. Returns plain
    /// nested lists — this does **not** claim openpyxl ``Cell``-object
    /// compatibility (no ``.value``/``.style``/etc attached, just the values).
    ///
    /// Parameters
    /// ----------
    /// min_row, min_col:
    ///     1-based lower bounds (default 1).
    /// max_row, max_col:
    ///     1-based upper bounds. Default to the sheet's used range.
    /// sheet:
    ///     Sheet to read from. Defaults to the active sheet; does **not**
    ///     change the active sheet when given.
    #[pyo3(signature = (min_row = 1, max_row = None, min_col = 1, max_col = None, sheet = None))]
    #[allow(clippy::too_many_arguments)]
    fn iter_rows(
        &self,
        py: Python<'_>,
        min_row: u32,
        max_row: Option<u32>,
        min_col: u32,
        max_col: Option<u32>,
        sheet: Option<&str>,
    ) -> PyResult<Py<PyAny>> {
        if min_row == 0 || min_col == 0 || max_row == Some(0) || max_col == Some(0) {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "row/column numbers must be >= 1",
            ));
        }
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let grid = self
            .inner
            .iter_rows_values(&key, min_row, max_row, min_col, max_col);
        grid_to_py(py, &grid)
    }

    /// Values-only, column-major iteration over a rectangular region —
    /// the transposed sibling of ``iter_rows``. Each returned inner list is
    /// one column's values, top to bottom.
    ///
    /// ``max_row``/``max_col`` default to the sheet's used range; on a sheet
    /// with no non-empty cells at all **and** no explicit ``max_col``,
    /// returns ``[]`` rather than one column of ``None``\ s. Returns plain
    /// nested lists — this does **not** claim openpyxl ``Cell``-object
    /// compatibility (no ``.value``/``.style``/etc attached, just the values).
    ///
    /// Parameters
    /// ----------
    /// min_row, min_col:
    ///     1-based lower bounds (default 1).
    /// max_row, max_col:
    ///     1-based upper bounds. Default to the sheet's used range.
    /// sheet:
    ///     Sheet to read from. Defaults to the active sheet; does **not**
    ///     change the active sheet when given.
    #[pyo3(signature = (min_row = 1, max_row = None, min_col = 1, max_col = None, sheet = None))]
    #[allow(clippy::too_many_arguments)]
    fn iter_cols(
        &self,
        py: Python<'_>,
        min_row: u32,
        max_row: Option<u32>,
        min_col: u32,
        max_col: Option<u32>,
        sheet: Option<&str>,
    ) -> PyResult<Py<PyAny>> {
        if min_row == 0 || min_col == 0 || max_row == Some(0) || max_col == Some(0) {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "row/column numbers must be >= 1",
            ));
        }
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let grid = self
            .inner
            .iter_cols_values(&key, min_row, max_row, min_col, max_col);
        grid_to_py(py, &grid)
    }

    /// Highest used row number, or ``None`` for a sheet with zero non-empty
    /// cells (never ``0``).
    #[pyo3(signature = (sheet = None))]
    fn max_row(&self, sheet: Option<&str>) -> PyResult<Option<u32>> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        Ok(self.inner.sheet_used_range(&key).map(|(_, (r2, _))| r2))
    }

    /// Highest used column number, or ``None`` for a sheet with zero
    /// non-empty cells (never ``0``).
    #[pyo3(signature = (sheet = None))]
    fn max_column(&self, sheet: Option<&str>) -> PyResult<Option<u32>> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        Ok(self.inner.sheet_used_range(&key).map(|(_, (_, c2))| c2))
    }

    /// The used range as an A1-style string (e.g. ``"B2:D10"``), or ``None``
    /// for a sheet with zero non-empty cells (never ``"A1:A1"``).
    ///
    /// Min-anchored, not A1-anchored: if the only populated cell is C3, this
    /// returns ``"C3:C3"``, not ``"A1:C3"``. Always includes the ``:`` even
    /// for a single-cell range.
    #[pyo3(signature = (sheet = None))]
    fn calculate_dimension(&self, sheet: Option<&str>) -> PyResult<Option<String>> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        Ok(self
            .inner
            .sheet_used_range(&key)
            .map(|((r1, c1), (r2, c2))| {
                format!(
                    "{}{}:{}{}",
                    xlsx_col_letters(c1),
                    r1,
                    xlsx_col_letters(c2),
                    r2
                )
            }))
    }

    /// Insert *amount* blank rows before 1-based row *idx*, shifting *idx* and
    /// everything below it down. Mirrors openpyxl's
    /// ``Worksheet.insert_rows(idx, amount=1)`` naming/value semantics.
    ///
    /// Formula cell-references naming *sheet*, workbook-wide, are updated to
    /// follow the shift — precisely:
    ///
    /// - an unqualified reference (``=A10``) shifts when its own cell lives ON
    ///   *sheet* (e.g. ``=A10`` becomes ``=A12`` when 2 rows are inserted
    ///   before row 5 on the sheet that formula is IN)
    /// - a sheet-qualified reference (``=Sheet2!A10``, ``='Sales 2026'!A10``)
    ///   shifts whenever it NAMES *sheet*, no matter which sheet hosts the
    ///   formula itself — a reference on Sheet3 to ``Sheet2!A10`` shifts when
    ///   *sheet* is Sheet2, even though it isn't Sheet3
    /// - a reference that lands inside a *deleted* band becomes ``#REF!`` on
    ///   :meth:`delete_rows` (the sheet qualifier, if any, is preserved —
    ///   only the coordinate becomes ``#REF!``)
    /// - cross-sheet formula evaluation is handled by workbook-wide
    ///   :meth:`recalculate`; :meth:`set_cell_formula` stores a qualified
    ///   formula with an Empty cached value until that recalculation runs
    /// - a formula that couldn't be parsed at all (external workbook
    ///   references like ``[Book2.xlsx]Sheet1!A1`` and anything else outside
    ///   same-workbook `A1` syntax) is left exactly as-is rather than
    ///   partially rewritten; 3D references (``Sheet1:Sheet3!A1``) are not
    ///   moved by an edit on one sheet
    ///
    /// Also shifts merged ranges, hidden-row markers, per-cell
    /// styles/number formats, and row heights on *sheet* the same way real
    /// Excel does; range-move (:meth:`move_range`) deliberately does not
    /// carry hidden-row markers or row heights along, since those belong to
    /// the row itself, not to the moved cell content. Does not recompute any
    /// cached formula value — call :meth:`recalculate` afterwards if you need
    /// fresh values
    /// (the workbook-wide qualified-reference path recalculates all sheets;
    /// the fast path for unqualified formulas remains active-sheet scoped).
    /// See docs/openpyxl-gap-audit.md and ROADMAP.md's known gaps.
    ///
    /// Parameters
    /// ----------
    /// idx:
    ///     1-based row number to insert before.
    /// amount:
    ///     Number of rows to insert (default 1).
    /// sheet:
    ///     Sheet to modify. Defaults to the active sheet; never changes which
    ///     sheet is active.
    ///
    /// Raises ``ValueError`` if *idx*/*amount* is 0, the edited band runs past
    /// Excel's own grid limit (1,048,576 rows), an insert would push
    /// non-empty cells (values, formulas, cell formats, comments, hyperlinks,
    /// merges or tables) off the end of the sheet, the sheet is protected, or
    /// *sheet* is unknown. Nothing is changed when it raises.
    #[pyo3(signature = (idx, amount = 1, sheet = None))]
    fn insert_rows(&mut self, idx: u32, amount: u32, sheet: Option<&str>) -> PyResult<()> {
        const MAX_ROW: u32 = 1_048_576;
        if idx == 0 || amount == 0 || idx > MAX_ROW || amount > MAX_ROW {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "idx and amount must be between 1 and 1_048_576",
            ));
        }
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .insert_rows_on_sheet(&key, idx, amount)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Delete *amount* rows starting at 1-based row *idx*, shifting everything
    /// below the deleted band up. Mirrors openpyxl's
    /// ``Worksheet.delete_rows(idx, amount=1)`` naming/value semantics.
    ///
    /// Formula references are updated workbook-wide the same way
    /// :meth:`insert_rows` documents in full — unqualified references on
    /// *sheet* itself, and any sheet-qualified reference naming *sheet* from
    /// anywhere in the workbook, both shift; a reference into the deleted
    /// band becomes ``#REF!``; cross-sheet formula evaluation remains
    /// unsupported. Also shifts merged ranges, hidden-row markers, per-cell
    /// styles/number formats, and row heights the same way :meth:`insert_rows`
    /// documents in full.
    ///
    /// Parameters
    /// ----------
    /// idx:
    ///     1-based row number to start deleting from.
    /// amount:
    ///     Number of rows to delete (default 1).
    /// sheet:
    ///     Sheet to modify. Defaults to the active sheet; never changes which
    ///     sheet is active.
    ///
    /// Raises ``ValueError`` if *idx*/*amount* is 0, the edited band runs past
    /// Excel's own grid limit (1,048,576 rows), an insert would push
    /// non-empty cells (values, formulas, cell formats, comments, hyperlinks,
    /// merges or tables) off the end of the sheet, the sheet is protected, or
    /// *sheet* is unknown. Nothing is changed when it raises.
    #[pyo3(signature = (idx, amount = 1, sheet = None))]
    fn delete_rows(&mut self, idx: u32, amount: u32, sheet: Option<&str>) -> PyResult<()> {
        const MAX_ROW: u32 = 1_048_576;
        if idx == 0 || amount == 0 || idx > MAX_ROW || amount > MAX_ROW {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "idx and amount must be between 1 and 1_048_576",
            ));
        }
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .delete_rows_on_sheet(&key, idx, amount)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Insert *amount* blank columns before 1-based column *idx*, shifting *idx*
    /// and everything to its right, right. Mirrors openpyxl's
    /// ``Worksheet.insert_cols(idx, amount=1)`` naming/value semantics.
    ///
    /// Formula references are updated workbook-wide the same way
    /// :meth:`insert_rows` documents in full, on the column axis. Also shifts
    /// merged ranges, hidden-column markers, per-cell styles/number formats,
    /// and column widths on *sheet* the same way real Excel does; range-move
    /// (:meth:`move_range`) deliberately does not carry hidden-column markers
    /// or column widths along, since those belong to the column itself, not
    /// to the moved cell content.
    ///
    /// Parameters
    /// ----------
    /// idx:
    ///     1-based column number to insert before.
    /// amount:
    ///     Number of columns to insert (default 1).
    /// sheet:
    ///     Sheet to modify. Defaults to the active sheet; never changes which
    ///     sheet is active.
    ///
    /// Raises ``ValueError`` if *idx*/*amount* is 0, the edited band runs past
    /// Excel's own grid limit (16,384 columns, i.e. ``XFD``), an insert would push
    /// non-empty cells (values, formulas, cell formats, comments, hyperlinks,
    /// merges or tables) off the end of the sheet, the sheet is protected, or
    /// *sheet* is unknown. Nothing is changed when it raises.
    #[pyo3(signature = (idx, amount = 1, sheet = None))]
    fn insert_cols(&mut self, idx: u32, amount: u32, sheet: Option<&str>) -> PyResult<()> {
        const MAX_COL: u32 = 16_384;
        if idx == 0 || amount == 0 || idx > MAX_COL || amount > MAX_COL {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "idx and amount must be between 1 and 16_384",
            ));
        }
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .insert_cols_on_sheet(&key, idx, amount)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Delete *amount* columns starting at 1-based column *idx*, shifting
    /// everything to the right of the deleted band left. Mirrors openpyxl's
    /// ``Worksheet.delete_cols(idx, amount=1)`` naming/value semantics.
    ///
    /// Formula references are updated workbook-wide the same way
    /// :meth:`insert_rows` documents in full, on the column axis (a reference
    /// into the deleted band becomes ``#REF!``). Also shifts merged ranges,
    /// hidden-column markers, per-cell styles/number formats, and column
    /// widths the same way :meth:`insert_cols` documents in full.
    ///
    /// Parameters
    /// ----------
    /// idx:
    ///     1-based column number to start deleting from.
    /// amount:
    ///     Number of columns to delete (default 1).
    /// sheet:
    ///     Sheet to modify. Defaults to the active sheet; never changes which
    ///     sheet is active.
    ///
    /// Raises ``ValueError`` if *idx*/*amount* is 0, the edited band runs past
    /// Excel's own grid limit (16,384 columns, i.e. ``XFD``), an insert would push
    /// non-empty cells (values, formulas, cell formats, comments, hyperlinks,
    /// merges or tables) off the end of the sheet, the sheet is protected, or
    /// *sheet* is unknown. Nothing is changed when it raises.
    #[pyo3(signature = (idx, amount = 1, sheet = None))]
    fn delete_cols(&mut self, idx: u32, amount: u32, sheet: Option<&str>) -> PyResult<()> {
        const MAX_COL: u32 = 16_384;
        if idx == 0 || amount == 0 || idx > MAX_COL || amount > MAX_COL {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "idx and amount must be between 1 and 16_384",
            ));
        }
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .delete_cols_on_sheet(&key, idx, amount)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Return every merged range on a sheet as A1-style strings (e.g.
    /// ``["B1:C1"]``).
    ///
    /// Order matches source-file/insertion order (a stable list, never
    /// re-sorted) — do not assume alphabetical or row-major order.
    ///
    /// Raises ``ValueError`` if *sheet* is unknown.
    #[pyo3(signature = (sheet = None))]
    fn merged_cells(&self, sheet: Option<&str>) -> PyResult<Vec<String>> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        Ok(self
            .inner
            .merged_ranges
            .get(&key)
            .map(|ranges| ranges.iter().map(merge_rect_to_a1).collect())
            .unwrap_or_default())
    }

    /// Every table defined on *sheet* (defaults to the active sheet), read-only.
    /// Each table is a dict:
    ///
    /// ``{"name": ..., "display_name": ..., "ref": "A1:C4", "header_row_count": 1,
    /// "totals_row_count": 0, "totals_row_shown": False, "style_name": ...,
    /// "auto_filter_ref": "A1:C4" or None, "autofilter_columns": [...], "columns": [...]}``
    ///
    /// Each column is ``{"id": ..., "name": ..., "totals_row_function": ...,
    /// "totals_row_label": ..., "calculated_column_formula": ...}`` — string fields
    /// are ``None`` when the attribute is absent in the source file.
    /// ``autofilter_columns`` is the table's own nested autofilter's active filter
    /// criteria (0.16.0-B2), same dict shape as :meth:`autofilter`'s own ``"columns"``
    /// key — set via :meth:`set_table_equality_filter` and friends, empty if
    /// ``auto_filter_ref`` is ``None`` or no criteria has been set yet.
    ///
    /// Structural editing (:meth:`create_table`/:meth:`edit_table`) is real, but
    /// structured references (``Table1[@Qty]``) are entirely out of scope —
    /// ``calculated_column_formula`` is the raw, unparsed formula text, never
    /// evaluated. An unmodified table survives every save unchanged regardless of
    /// whether this method is ever called.
    ///
    /// Raises ``ValueError`` if *sheet* is unknown.
    #[pyo3(signature = (sheet = None))]
    fn tables(&self, py: Python<'_>, sheet: Option<&str>) -> PyResult<Py<PyAny>> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let list = PyList::empty(py);
        for t in self.inner.tables.get(&key).into_iter().flatten() {
            let dict = PyDict::new(py);
            dict.set_item("name", &t.name)?;
            dict.set_item("display_name", &t.display_name)?;
            dict.set_item("ref", merge_rect_to_a1(&t.ref_range))?;
            dict.set_item("header_row_count", t.header_row_count)?;
            dict.set_item("totals_row_count", t.totals_row_count)?;
            dict.set_item("totals_row_shown", t.totals_row_shown)?;
            dict.set_item("style_name", t.style_name.as_deref())?;
            dict.set_item(
                "auto_filter_ref",
                t.auto_filter_ref.as_ref().map(merge_rect_to_a1),
            )?;
            let filter_cols = PyList::empty(py);
            for c in &t.autofilter_columns {
                filter_cols.append(filter_column_to_pydict(py, c)?)?;
            }
            dict.set_item("autofilter_columns", filter_cols)?;
            let cols = PyList::empty(py);
            for c in &t.columns {
                let cd = PyDict::new(py);
                cd.set_item("id", c.id.as_deref())?;
                cd.set_item("name", &c.name)?;
                cd.set_item("totals_row_function", c.totals_row_function.as_deref())?;
                cd.set_item("totals_row_label", c.totals_row_label.as_deref())?;
                cd.set_item(
                    "calculated_column_formula",
                    c.calculated_column_formula.as_deref(),
                )?;
                cols.append(cd)?;
            }
            dict.set_item("columns", cols)?;
            list.append(dict)?;
        }
        Ok(list.into_any().unbind())
    }

    /// Creates a merge over *addr*. Rejects a single-cell address (nothing
    /// would actually be merged) and rejects a merge that would overlap an
    /// existing one on the same sheet — two overlapping merges is invalid
    /// OOXML, not just a fidelity gap.
    ///
    /// Does **not** touch cell values — whatever is in the covered cells (if
    /// anything) stays exactly as it was.
    ///
    /// Raises ``ValueError`` on a bad, oversized, or single-cell address, an
    /// overlapping merge, or an unknown *sheet* name.
    #[pyo3(signature = (addr, sheet = None))]
    fn merge_cells(&mut self, addr: &str, sheet: Option<&str>) -> PyResult<()> {
        const MAX_ROW: u32 = 1_048_576;
        const MAX_COL: u32 = 16_384;
        let ((r1, c1), (r2, c2)) =
            validate_range_addr(addr).map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        // Same ceiling as sort_range -- an unbounded merge address writes a
        // real <mergeCell> spanning the whole sheet into the saved file.
        if r2 > MAX_ROW || c2 > MAX_COL {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                "range exceeds sheet bounds (max row {MAX_ROW}, max col {MAX_COL}), got row {r2}, col {c2}"
            )));
        }
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .merge_cells(&key, r1, c1, r2, c2)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Removes a merge whose range exactly matches *addr*. An inexact/
    /// partial match is rejected rather than silently no-opping.
    ///
    /// Raises ``ValueError`` on a bad or oversized address, no exact match,
    /// or an unknown *sheet* name.
    #[pyo3(signature = (addr, sheet = None))]
    fn unmerge_cells(&mut self, addr: &str, sheet: Option<&str>) -> PyResult<()> {
        const MAX_ROW: u32 = 1_048_576;
        const MAX_COL: u32 = 16_384;
        let ((r1, c1), (r2, c2)) =
            validate_range_addr(addr).map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        if r2 > MAX_ROW || c2 > MAX_COL {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                "range exceeds sheet bounds (max row {MAX_ROW}, max col {MAX_COL}), got row {r2}, col {c2}"
            )));
        }
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .unmerge_cells(&key, r1, c1, r2, c2)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Moves the range at *addr* by *rows* rows and *cols* columns (either
    /// may be negative, moving up/left) — 0.14.0-A4, same-sheet only.
    ///
    /// A reference (unqualified, or qualified naming this sheet) whose
    /// target cell falls inside *addr* follows the move to its new
    /// location, regardless of whether the referencing formula's own cell
    /// is inside or outside the moved range — matches real Excel's own
    /// "reference tracks cell identity" behavior, not a relative-offset
    /// rule. A range reference (e.g. inside a ``SUM``) with exactly one
    /// corner inside the moved area has unconfirmed behavior in real Excel
    /// (see ``internal_docs/range-move-0.14.0-a4-design.md``); rather than
    /// guess, the **whole** move is rejected and nothing changes.
    ///
    /// Source and destination may overlap — handled atomically, not with a
    /// naive cell-by-cell copy. A pre-existing cell at the destination that
    /// isn't itself part of the move is overwritten, matching real Excel's
    /// own paste behavior.
    ///
    /// Merged ranges, per-cell styles, and per-cell number formats inside
    /// *addr* move with it, using the same inside/outside/ambiguous-corner
    /// rules as formula references above (a merge with exactly one corner
    /// inside the moved area is rejected the same way an ambiguous range
    /// reference is). Does **not** move hidden-row/column markers, row
    /// heights, or column widths — those belong to the row/column itself,
    /// not to the moved cell content, matching real Excel's own paste
    /// behavior; see ROADMAP.md's 0.14.0-B. Cached values are left stale,
    /// same as every other structural edit — call recalculation yourself if
    /// you need fresh values.
    ///
    /// Cross-sheet moves are not supported this round (a qualified
    /// reference naming a *different* sheet is always left untouched, even
    /// if the mechanics above sound like they'd otherwise apply).
    ///
    /// Raises ``ValueError`` on a bad/oversized address, a destination that
    /// would fall outside the sheet, an unknown *sheet*, or the ambiguous
    /// range-reference case above.
    #[pyo3(signature = (addr, rows = 0, cols = 0, sheet = None))]
    fn move_range(
        &mut self,
        addr: &str,
        rows: i64,
        cols: i64,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        const MAX_ROW: u32 = 1_048_576;
        const MAX_COL: u32 = 16_384;
        let ((r1, c1), (r2, c2)) =
            validate_range_addr(addr).map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        if r2 > MAX_ROW || c2 > MAX_COL {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                "range exceeds sheet bounds (max row {MAX_ROW}, max col {MAX_COL}), got row {r2}, col {c2}"
            )));
        }
        let dest_r1 = r1 as i64 + rows;
        let dest_c1 = c1 as i64 + cols;
        let dest_r2 = r2 as i64 + rows;
        let dest_c2 = c2 as i64 + cols;
        if dest_r1 < 1 || dest_c1 < 1 {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "move destination is out of bounds (row/col must stay >= 1)".to_string(),
            ));
        }
        if dest_r2 > MAX_ROW as i64 || dest_c2 > MAX_COL as i64 {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                "move destination exceeds sheet bounds (max row {MAX_ROW}, max col {MAX_COL})"
            )));
        }
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .move_range_on_sheet(
                &key,
                formula::MoveRect { r1, c1, r2, c2 },
                dest_r1 as u32,
                dest_c1 as u32,
            )
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Sets every cell in *addr* to *format_code* (e.g. ``"#,##0.00"``, ``"m/d/yyyy"``,
    /// or a genuinely custom code like ``"0.00\"kg\""``) -- 0.15.0-A.
    ///
    /// An existing built-in (ids 0-49) or this file's own existing custom format is
    /// reused if *format_code* already matches one exactly; otherwise a new custom
    /// ``<numFmt>`` is minted on save. Every other style attribute on each cell (font,
    /// fill, border, alignment, protection) is preserved unchanged -- setting those is
    /// 0.15.0-B, not this method. Cells that already share a style index with cells
    /// OUTSIDE *addr* never have that shared index mutated in place: each touched cell
    /// gets a fresh or reused index of its own, so untouched cells elsewhere are
    /// unaffected, even if they happened to look identical before this call.
    ///
    /// Takes effect immediately for reads (:meth:`get_cell_number_format` reflects the
    /// new value right away), but the underlying ``xl/styles.xml`` write is deferred to
    /// :meth:`save_workbook` -- calling this without ever saving has no on-disk effect.
    ///
    /// A cell that never receives a value (via :meth:`set_cell` or otherwise) by the
    /// time you save has no persisted effect on disk, even though a read right after
    /// this call still reports the new format -- the writer only emits a ``<c>``
    /// element for a cell with actual content, a pre-existing limitation that predates
    /// this method (a loaded file's own genuinely empty, pre-formatted cell is dropped
    /// the same way on any save). See ROADMAP.md's known gaps.
    ///
    /// Parameters
    /// ----------
    /// addr:
    ///     A single-area A1 range, e.g. ``"B2:B100"``, or a single cell.
    /// format_code:
    ///     The number-format code to apply.
    /// sheet:
    ///     Sheet to modify. Defaults to the active sheet; does **not** change the
    ///     active sheet when given.
    ///
    /// Raises ``ValueError`` on a bad/oversized address or an unknown *sheet*.
    #[pyo3(signature = (addr, format_code, sheet = None))]
    fn set_number_format(
        &mut self,
        addr: &str,
        format_code: &str,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let ((r1, c1), (r2, c2)) =
            validate_range_addr(addr).map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .set_number_format_on_sheet(&key, r1, c1, r2, c2, format_code);
        Ok(())
    }

    /// Sets font/fill/border/alignment/protection properties, and/or an existing named
    /// style, on every cell in *addr* -- 0.15.0-B/C1. At least one of *font*/*fill*/
    /// *border*/*alignment*/*protection*/*named_style* must be given. Each of the five
    /// dict arguments carries only the properties you want to change; anything a dict
    /// doesn't mention is left exactly as that cell's current style already has it --
    /// e.g. ``font={"bold": True}`` on a cell with an existing colored, sized font
    /// changes only boldness, the color/size survive untouched. Calling this more than
    /// once on the same cell before a save accumulates: a ``fill=...`` call after an
    /// earlier ``font=...`` call keeps both.
    ///
    /// ``font`` keys: ``bold``, ``italic``, ``underline``, ``strike`` (all ``bool``),
    /// ``size`` (number), ``color`` (hex string), ``name`` (string).
    ///
    /// ``fill`` keys: ``type`` (only ``"solid"`` is implemented — gradient/pattern fills
    /// are a future milestone), ``color`` (hex string, required). Unlike the other four,
    /// a fill request REPLACES the cell's whole fill record rather than merging onto it
    /// (matches real Excel's own single-color fill picker).
    ///
    /// ``border`` keys: any of ``left``/``right``/``top``/``bottom``/``diagonal``, each
    /// itself a dict with ``style`` (string, e.g. ``"thin"``/``"thick"``) and/or
    /// ``color`` (hex string). Only the sides you name are touched.
    ///
    /// ``alignment`` keys: ``horizontal``, ``vertical`` (strings, e.g. ``"center"``),
    /// ``wrap_text`` (``bool``), ``indent`` (non-negative integer).
    ///
    /// ``protection`` keys: ``locked``, ``hidden`` (both ``bool``).
    ///
    /// ``named_style`` (0.15.0-C1): a style name already defined in the LOADED file's own
    /// ``<cellStyles>`` (e.g. ``"Hyperlink"``, in whatever language the file itself uses
    /// for it — real Japanese-locale files spell it ``"ハイパーリンク"``). Bakes that
    /// style's font/fill/border/number-format/alignment/protection directly onto the
    /// cell, matching real Excel's own behavior — resolved FIRST, before any of the other
    /// five arguments on the same call, which then apply on top of it if also given.
    /// Raises ``OSError`` from :meth:`save_workbook` (not immediately — resolution is
    /// deferred like every other style edit, and :meth:`save_workbook` maps every save
    /// failure to ``OSError`` regardless of cause) if the name doesn't exist in this
    /// file. Defining a brand-new named style that doesn't already exist is not
    /// supported — only applying one the file already has.
    ///
    /// Color strings are a 6-digit RGB hex (``"4472C4"``, alpha assumed fully opaque) or
    /// an 8-digit ARGB hex (``"FF4472C4"``), with or without a leading ``#``. Only
    /// literal colors are supported — a theme-relative color (Excel's own theme palette)
    /// can't be set this way; cloning a font/fill/border that already uses one and not
    /// touching that specific property preserves it unchanged.
    ///
    /// Same safety/deferred-write model as :meth:`set_number_format`: never mutates a
    /// style record shared with cells outside *addr*, and the underlying
    /// ``xl/styles.xml`` write is deferred to :meth:`save_workbook`.
    ///
    /// Parameters
    /// ----------
    /// addr:
    ///     A single-area A1 range, e.g. ``"A1:D1"``, or a single cell.
    /// font, fill, border, alignment, protection:
    ///     Optional dicts, see above.
    /// named_style:
    ///     Optional existing style name, see above. At least one of the six arguments
    ///     must be given.
    /// sheet:
    ///     Sheet to modify. Defaults to the active sheet; does **not** change the
    ///     active sheet when given.
    ///
    /// Raises ``ValueError`` on a bad/oversized address, an unknown *sheet*, no
    /// arguments given, an unsupported ``fill['type']``, a missing required key
    /// (``fill`` needs ``color``), or a malformed color string. Raises ``TypeError`` on
    /// a wrong-typed value within a dict. An unknown *named_style* is NOT caught here —
    /// see above, it surfaces as ``OSError`` from :meth:`save_workbook` instead.
    #[pyo3(signature = (addr, font=None, fill=None, border=None, alignment=None, protection=None, named_style=None, sheet=None))]
    #[allow(clippy::too_many_arguments)]
    fn set_style(
        &mut self,
        addr: &str,
        font: Option<&Bound<'_, PyDict>>,
        fill: Option<&Bound<'_, PyDict>>,
        border: Option<&Bound<'_, PyDict>>,
        alignment: Option<&Bound<'_, PyDict>>,
        protection: Option<&Bound<'_, PyDict>>,
        named_style: Option<&str>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        if font.is_none()
            && fill.is_none()
            && border.is_none()
            && alignment.is_none()
            && protection.is_none()
            && named_style.is_none()
        {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "set_style requires at least one of font/fill/border/alignment/protection/named_style",
            ));
        }
        let ((r1, c1), (r2, c2)) =
            validate_range_addr(addr).map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;

        let edit = StyleAttrEdit {
            font: font.map(extract_font_edit).transpose()?,
            fill: fill.map(extract_fill_edit).transpose()?,
            border: border.map(extract_border_edit).transpose()?,
            alignment: alignment.map(extract_alignment_edit).transpose()?,
            protection: protection.map(extract_protection_edit).transpose()?,
            named_style: named_style.map(str::to_string),
        };
        self.inner.set_style_on_sheet(&key, r1, c1, r2, c2, &edit);
        Ok(())
    }

    /// Return one cell's effective style as nested dicts with the same keys
    /// :meth:`set_style` accepts: ``font``, ``fill``, ``border``, ``alignment``
    /// and ``protection``. Theme colors read back as ``None``.
    ///
    /// Raises ``ValueError`` if *addr* is not one cell or *sheet* is unknown.
    #[pyo3(signature = (addr, sheet = None))]
    fn get_style(
        &mut self,
        py: Python<'_>,
        addr: &str,
        sheet: Option<&str>,
    ) -> PyResult<Py<PyAny>> {
        let ((row, col), end) =
            validate_range_addr(addr).map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        if end != (row, col) {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "get_style takes a single cell",
            ));
        }
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let format = self.inner.cell_format(&key, row, col);
        let argb = |rgb: Option<u32>| rgb.map(|rgb| format!("FF{rgb:06X}"));

        let font = PyDict::new(py);
        font.set_item("bold", format.bold)?;
        font.set_item("italic", format.italic)?;
        font.set_item("underline", format.underline)?;
        font.set_item("strike", format.strike)?;
        font.set_item("size", format.size)?;
        font.set_item("name", &format.name)?;
        font.set_item("color", argb(format.font_rgb))?;
        let fill = PyDict::new(py);
        fill.set_item(
            "type",
            if format.fill_rgb.is_some() {
                "solid"
            } else {
                "none"
            },
        )?;
        fill.set_item("color", argb(format.fill_rgb))?;
        let border = PyDict::new(py);
        for (name, side) in vm::formatting::BORDER_SIDES.iter().zip(&format.border) {
            let dict = PyDict::new(py);
            dict.set_item("style", &side.style)?;
            dict.set_item("color", argb(side.rgb))?;
            border.set_item(name, dict)?;
        }
        let alignment = PyDict::new(py);
        alignment.set_item("horizontal", &format.horizontal)?;
        alignment.set_item("vertical", &format.vertical)?;
        alignment.set_item("wrap_text", format.wrap)?;
        alignment.set_item("indent", format.indent)?;
        let protection = PyDict::new(py);
        protection.set_item("locked", format.locked)?;
        protection.set_item("hidden", format.hidden)?;

        let style = PyDict::new(py);
        style.set_item("font", font)?;
        style.set_item("fill", fill)?;
        style.set_item("border", border)?;
        style.set_item("alignment", alignment)?;
        style.set_item("protection", protection)?;
        Ok(style.into_any().unbind())
    }

    /// Sets 1-based *row*'s DEFAULT style (0.15.0-C2) — applies to any cell in *row*
    /// that carries no explicit style of its own; a cell's own :meth:`set_style` always
    /// wins over its row's default. Same argument shapes, safety model, and deferred-
    /// write behavior as :meth:`set_style` (font/fill/border/alignment/protection/
    /// named_style, literal-RGB-only colors, resolved at :meth:`save_workbook` time) —
    /// see that method's own docstring for the full per-argument reference. Out of
    /// scope: theme-relative color minting, copy-style, named-style creation — same
    /// exclusions as :meth:`set_style`.
    ///
    /// Parameters
    /// ----------
    /// row:
    ///     1-based row number.
    /// font, fill, border, alignment, protection:
    ///     Optional dicts, see :meth:`set_style`.
    /// named_style:
    ///     Optional existing style name, see :meth:`set_style`.
    /// sheet:
    ///     Sheet to modify. Defaults to the active sheet; does **not** change the
    ///     active sheet when given.
    ///
    /// Raises ``ValueError`` if *row* is 0 or exceeds Excel's own grid limit
    /// (1,048,576 rows), an unknown *sheet*, no arguments given, or a malformed
    /// font/fill/border/alignment/protection value — same validation as
    /// :meth:`set_style`.
    #[pyo3(signature = (row, font=None, fill=None, border=None, alignment=None, protection=None, named_style=None, sheet=None))]
    #[allow(clippy::too_many_arguments)]
    fn set_row_style(
        &mut self,
        row: u32,
        font: Option<&Bound<'_, PyDict>>,
        fill: Option<&Bound<'_, PyDict>>,
        border: Option<&Bound<'_, PyDict>>,
        alignment: Option<&Bound<'_, PyDict>>,
        protection: Option<&Bound<'_, PyDict>>,
        named_style: Option<&str>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        const MAX_ROW: u32 = 1_048_576;
        if font.is_none()
            && fill.is_none()
            && border.is_none()
            && alignment.is_none()
            && protection.is_none()
            && named_style.is_none()
        {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "set_row_style requires at least one of font/fill/border/alignment/protection/named_style",
            ));
        }
        if row == 0 || row > MAX_ROW {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "row must be between 1 and 1_048_576",
            ));
        }
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let edit = StyleAttrEdit {
            font: font.map(extract_font_edit).transpose()?,
            fill: fill.map(extract_fill_edit).transpose()?,
            border: border.map(extract_border_edit).transpose()?,
            alignment: alignment.map(extract_alignment_edit).transpose()?,
            protection: protection.map(extract_protection_edit).transpose()?,
            named_style: named_style.map(str::to_string),
        };
        self.inner.set_row_style_on_sheet(&key, row, &edit);
        Ok(())
    }

    /// Column-axis mirror of :meth:`set_row_style` — sets 1-based *col*'s DEFAULT style
    /// (0.15.0-C2). See that method's own docstring for the full argument reference.
    ///
    /// Raises ``ValueError`` if *col* is 0 or exceeds Excel's own grid limit
    /// (16,384 columns), an unknown *sheet*, no arguments given, or a malformed
    /// font/fill/border/alignment/protection value.
    #[pyo3(signature = (col, font=None, fill=None, border=None, alignment=None, protection=None, named_style=None, sheet=None))]
    #[allow(clippy::too_many_arguments)]
    fn set_column_style(
        &mut self,
        col: u32,
        font: Option<&Bound<'_, PyDict>>,
        fill: Option<&Bound<'_, PyDict>>,
        border: Option<&Bound<'_, PyDict>>,
        alignment: Option<&Bound<'_, PyDict>>,
        protection: Option<&Bound<'_, PyDict>>,
        named_style: Option<&str>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        const MAX_COL: u32 = 16_384;
        if font.is_none()
            && fill.is_none()
            && border.is_none()
            && alignment.is_none()
            && protection.is_none()
            && named_style.is_none()
        {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "set_column_style requires at least one of font/fill/border/alignment/protection/named_style",
            ));
        }
        if col == 0 || col > MAX_COL {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "col must be between 1 and 16_384",
            ));
        }
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let edit = StyleAttrEdit {
            font: font.map(extract_font_edit).transpose()?,
            fill: fill.map(extract_fill_edit).transpose()?,
            border: border.map(extract_border_edit).transpose()?,
            alignment: alignment.map(extract_alignment_edit).transpose()?,
            protection: protection.map(extract_protection_edit).transpose()?,
            named_style: named_style.map(str::to_string),
        };
        self.inner.set_column_style_on_sheet(&key, col, &edit);
        Ok(())
    }

    /// Copies *source*'s complete style (font, fill, border, number format, alignment,
    /// and protection — everything, matching Excel's own "Format Painter") onto every
    /// cell in *dest* -- 0.15.0-C1. Picks up whatever *source*'s style resolves to at
    /// save time, including a `set_style`/`set_number_format` edit made on *source*
    /// itself earlier in the same session, even if not yet saved — no need to save
    /// between editing *source* and copying it. No new style record is ever created:
    /// *dest* cells simply point at the same underlying style as *source*, exactly what
    /// multiple cells sharing one style already means in the file format.
    ///
    /// A later `copy_style`/`set_style`/`set_number_format` call targeting the same
    /// destination cell before the next save always wins over an earlier one on that
    /// cell — but between two DIFFERENT features touching the same cell before one save,
    /// `copy_style` always takes effect last regardless of call order (it's resolved
    /// after every other pending style edit at save time).
    ///
    /// Parameters
    /// ----------
    /// source:
    ///     A single cell address, e.g. ``"A1"``.
    /// dest:
    ///     A single-area A1 range, e.g. ``"A2:A20"``, or a single cell.
    /// sheet:
    ///     Sheet both *source* and *dest* are on. Defaults to the active sheet; does
    ///     **not** change the active sheet when given.
    ///
    /// Raises ``ValueError`` if *source* isn't exactly one cell, on a bad/oversized
    /// *dest* address, or an unknown *sheet*.
    #[pyo3(signature = (source, dest, sheet = None))]
    fn copy_style(&mut self, source: &str, dest: &str, sheet: Option<&str>) -> PyResult<()> {
        let (src_start, src_end) =
            validate_range_addr(source).map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        if src_start != src_end {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "copy_style's source must be exactly one cell",
            ));
        }
        let ((r1, c1), (r2, c2)) =
            validate_range_addr(dest).map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .copy_style_on_sheet(&key, src_start, r1, c1, r2, c2);
        Ok(())
    }

    /// Edits an existing table (0.16.0-A2) — rename, resize, restyle, totals-row
    /// show/hide, and column add/remove. Every parameter but *name* defaults to "don't
    /// change" — pass only what you want to edit.
    ///
    /// *name* matches the table's current ``display_name`` first, falling back to its
    /// legacy ``name`` — the two are normally identical; only ``display_name`` is ever
    /// changed by *display_name* here.
    ///
    /// *add_columns* only ever appends new, empty columns at the table's right edge
    /// (no mid-table insertion). *remove_columns* accepts any existing column by name,
    /// in any position — matching real Excel's own UI behavior, this **deletes every
    /// cell value in that column's full range within the table** (header row through
    /// totals row, not just the data rows) and shifts every column to its right left by
    /// one to close the gap. The whole call is validated before anything is touched: an
    /// unknown column name in *remove_columns* rejects the entire call, not just that
    /// one column.
    ///
    /// Not supported: structured references or calculated-column authoring (out of
    /// scope for all of 0.16.0-A — an existing calculated column's formula text is left
    /// untouched), mid-table column insertion, or removing/renaming the table's own
    /// ``name`` (only ``display_name`` is editable). See :meth:`create_table` for
    /// creating a new table.
    ///
    /// Parameters
    /// ----------
    /// name:
    ///     The table to edit, by its current ``display_name`` or ``name``.
    /// sheet:
    ///     Sheet the table is on. Defaults to the active sheet.
    /// display_name:
    ///     New display name, or ``None`` to leave unchanged.
    /// ref:
    ///     New bounding range, e.g. ``"A1:D10"``, or ``None`` to leave unchanged.
    /// style_name:
    ///     New table style name, or ``None`` to leave unchanged. There is no way to
    ///     clear an existing style back to "none" in this version.
    /// totals_row_shown:
    ///     Show/hide the totals row, or ``None`` to leave unchanged.
    /// add_columns:
    ///     Names of new columns to append at the right edge, in order.
    /// remove_columns:
    ///     Names of existing columns to remove, in any order — see the data-loss note
    ///     above.
    ///
    /// Raises ``ValueError`` if *sheet* is unknown, *name* doesn't match any table on
    /// it, *ref* is a bad address, or *remove_columns* names a column the table doesn't
    /// have.
    #[pyo3(signature = (name, sheet = None, display_name = None, r#ref = None, style_name = None, totals_row_shown = None, add_columns = None, remove_columns = None))]
    #[allow(clippy::too_many_arguments)]
    fn edit_table(
        &mut self,
        name: &str,
        sheet: Option<&str>,
        display_name: Option<&str>,
        r#ref: Option<&str>,
        style_name: Option<&str>,
        totals_row_shown: Option<bool>,
        add_columns: Option<Vec<String>>,
        remove_columns: Option<Vec<String>>,
    ) -> PyResult<()> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let ref_range = r#ref
            .map(validate_range_addr)
            .transpose()
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .edit_table_on_sheet(
                &key,
                name,
                display_name,
                ref_range,
                style_name,
                totals_row_shown,
                &add_columns.unwrap_or_default(),
                &remove_columns.unwrap_or_default(),
            )
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Creates a new table from scratch (0.16.0-A3). *ref*'s first (header) row must
    /// already hold the column names the new table will use — this call never writes
    /// any cell value itself, matching real Excel/``openpyxl``'s own "Insert Table"
    /// behavior over pre-existing headers. No ``columns=`` parameter: header text is
    /// read from the sheet, not supplied separately.
    ///
    /// At least one of *name*/*display_name* is required; the one you omit defaults to
    /// the other (real Excel allows them to differ — *display_name* is what structured
    /// references and the UI key on, *name* is a legacy identifier usually identical to
    /// it). *style_name* is left unset (no table style) if omitted.
    ///
    /// Not supported: structured references or calculated-column authoring (out of
    /// scope for all of 0.16.0-A), AutoFilter criteria (a bare, criteria-free
    /// ``<autoFilter>`` matching *ref* is always included structurally, matching real
    /// Excel/``openpyxl``'s own table shape — actual filtering is 0.16.0-B), or
    /// workbook-wide ``display_name`` uniqueness validation (not checked, matching
    /// :meth:`rename_sheet`'s own pre-existing lack of name-rule validation).
    ///
    /// Parameters
    /// ----------
    /// ref:
    ///     The table's full bounding range, header row included, e.g. ``"A1:C4"``.
    /// sheet:
    ///     Sheet to create the table on. Defaults to the active sheet.
    /// name:
    ///     Legacy table identifier. Defaults to *display_name* if omitted.
    /// display_name:
    ///     The name structured references and the UI use. Defaults to *name* if
    ///     omitted.
    /// style_name:
    ///     Table style name, or ``None`` for no style.
    ///
    /// Raises ``ValueError`` if *sheet* is unknown, *ref* is a bad address, neither
    /// *name* nor *display_name* is given, *ref* overlaps an existing table on the same
    /// sheet, or any cell in *ref*'s header row is blank.
    #[pyo3(signature = (r#ref, sheet = None, name = None, display_name = None, style_name = None))]
    fn create_table(
        &mut self,
        r#ref: &str,
        sheet: Option<&str>,
        name: Option<&str>,
        display_name: Option<&str>,
        style_name: Option<&str>,
    ) -> PyResult<()> {
        let ref_range =
            validate_range_addr(r#ref).map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .create_table_on_sheet(&key, ref_range, name, display_name, style_name)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Adds a data-validation rule to *sqref* (0.16.0-C), returning its index in that
    /// sheet's rule list (stable until removed via :meth:`remove_data_validation`).
    ///
    /// This creates/persists a valid rule DEFINITION for Excel itself to enforce on
    /// open — it does **not** evaluate the rule against any cell's current value,
    /// matching openpyxl's own non-evaluating behavior (this project's own
    /// ``VBA``-side ``Range.Validation`` statements are separately, immediately
    /// evaluated at runtime; this method has nothing to do with that).
    ///
    /// Parameters
    /// ----------
    /// sqref:
    ///     One or more single-area A1 ranges, space-separated (e.g. ``"A1:A10"`` or
    ///     ``"A1:A10 C1:C10"``), matching real Excel's own multi-area validation
    ///     target convention. Each area may be a single cell or a range.
    /// validation_type:
    ///     One of ``"list"``, ``"whole"``, ``"decimal"``, ``"date"``, ``"time"``,
    ///     ``"textLength"``, ``"custom"``.
    /// operator:
    ///     One of ``"between"``, ``"notBetween"``, ``"equal"``, ``"notEqual"``,
    ///     ``"greaterThan"``, ``"lessThan"``, ``"greaterThanOrEqual"``,
    ///     ``"lessThanOrEqual"`` — meaningful for every *validation_type* except
    ///     ``"list"``/``"custom"``, which ignore it. Not validated against
    ///     *validation_type* — persisted as given.
    /// formula1, formula2:
    ///     Raw, unevaluated formula/literal text (e.g. ``formula1='"Yes,No,Maybe"'``
    ///     for a literal ``list``, or ``formula1="10"`` for a ``whole``/``between``
    ///     lower bound). *formula2* is only meaningful for the ``between``/
    ///     ``notBetween`` operators.
    /// allow_blank:
    ///     Whether a blank cell passes validation regardless of the rule. Defaults
    ///     to ``True``, matching real Excel's own "New Validation" dialog default.
    /// prompt_title, prompt:
    ///     Optional input-message text shown when the cell is selected. The input
    ///     message is shown at all only when either is given.
    /// error_style:
    ///     One of ``"stop"``, ``"warning"``, ``"information"``. Error-blocking is
    ///     always enabled on an added rule (matching real Excel's own default) —
    ///     there is no way to add a rule with error-checking disabled.
    /// error_title, error:
    ///     Optional custom error-dialog text; the default (empty) title/message is
    ///     used when omitted.
    /// sheet:
    ///     Sheet to add the rule to. Defaults to the active sheet; does **not**
    ///     change the active sheet when given.
    ///
    /// Raises ``ValueError`` if *sqref* is empty or contains a bad/oversized address,
    /// or *sheet* is unknown.
    #[pyo3(signature = (
        sqref, validation_type, operator = None, formula1 = None, formula2 = None,
        allow_blank = true, prompt_title = None, prompt = None, error_style = None,
        error_title = None, error = None, sheet = None,
    ))]
    #[allow(clippy::too_many_arguments)]
    fn add_data_validation(
        &mut self,
        sqref: &str,
        validation_type: &str,
        operator: Option<&str>,
        formula1: Option<&str>,
        formula2: Option<&str>,
        allow_blank: bool,
        prompt_title: Option<&str>,
        prompt: Option<&str>,
        error_style: Option<&str>,
        error_title: Option<&str>,
        error: Option<&str>,
        sheet: Option<&str>,
    ) -> PyResult<usize> {
        let areas =
            parse_sqref_areas(sqref).map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let spec = reader::DataValidationSpec {
            validation_type: validation_type.to_string(),
            operator: operator.map(str::to_string),
            formula1: formula1.map(str::to_string),
            formula2: formula2.map(str::to_string),
            allow_blank,
            show_input_message: prompt_title.is_some() || prompt.is_some(),
            prompt_title: prompt_title.map(str::to_string),
            prompt: prompt.map(str::to_string),
            // Real Excel's own "New Validation" dialog defaults error-blocking ON even
            // before any custom title/message is set -- an added rule is presumed
            // meant to actually be enforced.
            show_error_message: true,
            error_style: error_style.map(str::to_string),
            error_title: error_title.map(str::to_string),
            error: error.map(str::to_string),
        };
        Ok(self.inner.add_data_validation_on_sheet(&key, areas, spec))
    }

    /// Removes the data-validation rule at *index* (from :meth:`add_data_validation`'s
    /// return value, or a position in :meth:`data_validations`' own listing) on *sheet*.
    ///
    /// Raises ``ValueError`` if *index* is out of range or *sheet* is unknown.
    #[pyo3(signature = (index, sheet = None))]
    fn remove_data_validation(&mut self, index: usize, sheet: Option<&str>) -> PyResult<()> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .remove_data_validation_on_sheet(&key, index)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Every data-validation rule on *sheet* (defaults to the active sheet),
    /// read-only, in list order (index in this list matches
    /// :meth:`remove_data_validation`'s own *index*). Each rule is a dict:
    ///
    /// ``{"validation_type": ..., "operator": ..., "formula1": ..., "formula2": ...,
    /// "allow_blank": ..., "prompt_title": ..., "prompt": ..., "error_style": ...,
    /// "error_title": ..., "error": ..., "sqref": ["A1:A10", ...]}``
    ///
    /// String/bool fields are ``None``/``False`` when the underlying attribute is
    /// absent. This method never evaluates a rule against any cell's value — see
    /// :meth:`add_data_validation`'s own docstring for that scope boundary.
    ///
    /// Raises ``ValueError`` if *sheet* is unknown.
    #[pyo3(signature = (sheet = None))]
    fn data_validations(&self, py: Python<'_>, sheet: Option<&str>) -> PyResult<Py<PyAny>> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let list = PyList::empty(py);
        for r in self.inner.data_validations.get(&key).into_iter().flatten() {
            let dict = PyDict::new(py);
            dict.set_item("validation_type", &r.validation_type)?;
            dict.set_item("operator", r.operator.as_deref())?;
            dict.set_item("formula1", r.formula1.as_deref())?;
            dict.set_item("formula2", r.formula2.as_deref())?;
            dict.set_item("allow_blank", r.allow_blank)?;
            dict.set_item("prompt_title", r.prompt_title.as_deref())?;
            dict.set_item("prompt", r.prompt.as_deref())?;
            dict.set_item("error_style", r.error_style.as_deref())?;
            dict.set_item("error_title", r.error_title.as_deref())?;
            dict.set_item("error", r.error.as_deref())?;
            dict.set_item(
                "sqref",
                r.sqref
                    .iter()
                    .map(|rect| format_sqref(std::slice::from_ref(rect)))
                    .collect::<Vec<_>>(),
            )?;
            list.append(dict)?;
        }
        Ok(list.into_any().unbind())
    }

    /// Turns on a standalone autofilter over *ref* (0.16.0-B) -- a bare
    /// ``<autoFilter>`` with dropdown arrows shown and no column filtered yet,
    /// matching real Excel's own state right after toggling "Filter" on. Replaces any
    /// existing autofilter on the same sheet outright (real Excel allows only one).
    ///
    /// This is the SAME file element a table's own nested ``<autoFilter>``
    /// (:meth:`create_table`) uses structurally, but a wholly independent one, keyed by
    /// sheet, not by table -- setting a table-embedded filter's actual criteria is
    /// separate future work, not this method.
    ///
    /// Parameters
    /// ----------
    /// ref:
    ///     The filtered range, header row included, e.g. ``"A1:C20"``.
    /// sheet:
    ///     Sheet to add the autofilter to. Defaults to the active sheet.
    ///
    /// Raises ``ValueError`` if *ref* is a bad address or *sheet* is unknown.
    #[pyo3(signature = (r#ref, sheet = None))]
    fn add_autofilter(&mut self, r#ref: &str, sheet: Option<&str>) -> PyResult<()> {
        let ref_range =
            validate_range_addr(r#ref).map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner.add_autofilter_on_sheet(&key, ref_range);
        Ok(())
    }

    /// Turns off *sheet*'s autofilter entirely (0.16.0-B) -- a no-op if none exists.
    /// Reveals every data row currently hidden inside the (former) filtered range,
    /// matching real Excel's own "Clear Filter" behavior. This can theoretically also
    /// reveal a row hidden for an unrelated reason if it happens to fall inside that
    /// range -- this project's hidden-row state carries no "hidden by filter" vs.
    /// "hidden by an explicit hide call" provenance, an accepted limitation, not fixed
    /// here.
    ///
    /// Raises ``ValueError`` if *sheet* is unknown.
    #[pyo3(signature = (sheet = None))]
    fn remove_autofilter(&mut self, sheet: Option<&str>) -> PyResult<()> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner.remove_autofilter_on_sheet(&key);
        Ok(())
    }

    /// Filters *col_offset* to only the rows whose value is one of *values* (0.16.0-B)
    /// -- real Excel's checkbox-list filter, exact text match against any value in the
    /// list. Replaces any existing criteria already set on the same column.
    ///
    /// Immediately re-evaluates and hides/shows every data row in the autofilter's
    /// range based on ALL currently-active columns together (not just this one) -- see
    /// the module-level note on :meth:`set_custom_filter` for why this can never be
    /// incremental, and why it is a one-shot action, not live re-evaluation as cell
    /// values later change.
    ///
    /// Parameters
    /// ----------
    /// col_offset:
    ///     0-based column offset relative to the autofilter's own range left edge (its
    ///     leftmost column is ``0``) -- NOT the same convention as VBA's
    ///     ``AutoFilter``/``Field``, which is 1-based.
    /// values:
    ///     The exact text values to keep. Compared against each cell's display text.
    /// sheet:
    ///     Sheet whose autofilter to modify. Defaults to the active sheet.
    ///
    /// Raises ``ValueError`` if *sheet* has no autofilter yet, *col_offset* is outside
    /// its range, or *sheet* is unknown.
    #[pyo3(signature = (col_offset, values, sheet = None))]
    fn set_equality_filter(
        &mut self,
        col_offset: u32,
        values: Vec<String>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .set_filter_column_on_sheet(&key, col_offset, reader::FilterCriteria::Values(values))
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Filters *col_offset* by one or two numeric/text comparisons (0.16.0-B) -- real
    /// Excel's "Number Filters"/"Text Filters" custom-comparison dialog. There is no
    /// single "between" operator in the real file format (that's a data-validation-only
    /// concept) -- a range like "between 10 and 20" is two conditions,
    /// ``operator="greaterThanOrEqual", value="10"`` AND
    /// ``operator2="lessThanOrEqual", value2="20"``.
    ///
    /// Comparisons try numeric first, falling back to text comparison when either side
    /// isn't a number.
    ///
    /// Immediately re-evaluates row visibility the same way :meth:`set_equality_filter`
    /// does — see that method's own docstring for the one-shot, all-columns-together
    /// semantics.
    ///
    /// Parameters
    /// ----------
    /// col_offset:
    ///     0-based column offset relative to the autofilter's own range left edge.
    /// operator:
    ///     One of ``"equal"``, ``"notEqual"``, ``"greaterThan"``, ``"greaterThanOrEqual"``,
    ///     ``"lessThan"``, ``"lessThanOrEqual"``.
    /// value:
    ///     The comparison value, as text (parsed as a number first if possible).
    /// and_:
    ///     When *operator2*/*value2* are also given, whether the two conditions combine
    ///     via AND (default) or OR.
    /// operator2, value2:
    ///     An optional second condition, same shape as *operator*/*value*.
    /// sheet:
    ///     Sheet whose autofilter to modify. Defaults to the active sheet.
    ///
    /// Raises ``ValueError`` if *sheet* has no autofilter yet, *col_offset* is outside
    /// its range, or *sheet* is unknown.
    #[pyo3(signature = (
        col_offset, operator, value, and_ = true, operator2 = None, value2 = None,
        sheet = None,
    ))]
    #[allow(clippy::too_many_arguments)]
    fn set_custom_filter(
        &mut self,
        col_offset: u32,
        operator: &str,
        value: &str,
        and_: bool,
        operator2: Option<&str>,
        value2: Option<&str>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .set_filter_column_on_sheet(
                &key,
                col_offset,
                reader::FilterCriteria::Custom {
                    op1: operator.to_string(),
                    val1: value.to_string(),
                    and: and_,
                    op2: operator2.map(str::to_string),
                    val2: value2.map(str::to_string),
                },
            )
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Filters *col_offset* to only blank cells (0.16.0-B) -- real Excel's "Blanks"
    /// checkbox in the filter dropdown. A cell with no value, or an empty-string
    /// result, both count as blank.
    ///
    /// Immediately re-evaluates row visibility the same way :meth:`set_equality_filter`
    /// does.
    ///
    /// Raises ``ValueError`` if *sheet* has no autofilter yet, *col_offset* is outside
    /// its range, or *sheet* is unknown.
    #[pyo3(signature = (col_offset, sheet = None))]
    fn set_blank_filter(&mut self, col_offset: u32, sheet: Option<&str>) -> PyResult<()> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .set_filter_column_on_sheet(&key, col_offset, reader::FilterCriteria::Blank)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Filters *col_offset* to its top (or bottom) *val* items, or top/bottom *val*
    /// percent (0.16.0-B) -- real Excel's "Top 10" filter. Computed once, immediately,
    /// from the column's current numeric values across the autofilter's data rows —
    /// not re-derived later if those values change.
    ///
    /// Immediately re-evaluates row visibility the same way :meth:`set_equality_filter`
    /// does.
    ///
    /// Parameters
    /// ----------
    /// col_offset:
    ///     0-based column offset relative to the autofilter's own range left edge.
    /// val:
    ///     The count (or percentage, when *percent* is ``True``) of items to keep.
    /// top:
    ///     ``True`` (default) for the top *val*, ``False`` for the bottom *val*.
    /// percent:
    ///     Whether *val* is a percentage of the column's row count rather than a raw
    ///     count. Defaults to ``False``.
    /// sheet:
    ///     Sheet whose autofilter to modify. Defaults to the active sheet.
    ///
    /// Raises ``ValueError`` if *sheet* has no autofilter yet, *col_offset* is outside
    /// its range, or *sheet* is unknown.
    #[pyo3(signature = (col_offset, val, top = true, percent = false, sheet = None))]
    fn set_top10_filter(
        &mut self,
        col_offset: u32,
        val: f64,
        top: bool,
        percent: bool,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .set_filter_column_on_sheet(
                &key,
                col_offset,
                reader::FilterCriteria::Top10 { top, percent, val },
            )
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Filters *col_offset* to dates matching one calendar bucket (0.16.0-B) -- real
    /// Excel's date-grouping filter (e.g. "all of January 2024"). Every field you
    /// give must match; an omitted field is a wildcard, so ``month=1`` alone matches
    /// every January regardless of year. At least one field must be given.
    ///
    /// Only one bucket per call — real multi-bucket date-group filters (e.g. "January
    /// OR February") are out of scope; call this once per bucket if that's ever
    /// needed, which replaces rather than adds (same "one filter per column" model as
    /// every other ``set_*_filter``).
    ///
    /// Immediately re-evaluates row visibility the same way :meth:`set_equality_filter`
    /// does.
    ///
    /// Parameters
    /// ----------
    /// col_offset:
    ///     0-based column offset relative to the autofilter's own range left edge.
    /// year, month, day, hour, minute, second:
    ///     The calendar fields to match. Omitted fields are wildcards.
    /// grouping:
    ///     The real file format's own ``dateTimeGrouping`` granularity label (e.g.
    ///     ``"month"``, ``"day"``, ``"year"``) -- persisted for round-trip fidelity,
    ///     not itself used to decide which fields matter (that's implied by which
    ///     fields you actually give).
    /// sheet:
    ///     Sheet whose autofilter to modify. Defaults to the active sheet.
    ///
    /// Raises ``ValueError`` if no field is given, *sheet* has no autofilter yet,
    /// *col_offset* is outside its range, or *sheet* is unknown.
    #[pyo3(signature = (
        col_offset, year = None, month = None, day = None, hour = None, minute = None,
        second = None, grouping = "day", sheet = None,
    ))]
    #[allow(clippy::too_many_arguments)]
    fn set_date_group_filter(
        &mut self,
        col_offset: u32,
        year: Option<i32>,
        month: Option<u32>,
        day: Option<u32>,
        hour: Option<u32>,
        minute: Option<u32>,
        second: Option<u32>,
        grouping: &str,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        if year.is_none()
            && month.is_none()
            && day.is_none()
            && hour.is_none()
            && minute.is_none()
            && second.is_none()
        {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "set_date_group_filter requires at least one of year/month/day/hour/minute/second",
            ));
        }
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let item = reader::DateGroupItem {
            year,
            month,
            day,
            hour,
            minute,
            second,
            date_time_grouping: grouping.to_string(),
        };
        self.inner
            .set_filter_column_on_sheet(
                &key,
                col_offset,
                reader::FilterCriteria::DateGroup(vec![item]),
            )
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Removes *col_offset*'s filter criteria (0.16.0-B), leaving the autofilter itself
    /// and every other column's criteria in place. A no-op if that column has no
    /// active criteria. Immediately re-evaluates row visibility from the remaining
    /// active columns, same one-shot semantics as :meth:`set_equality_filter`.
    ///
    /// Raises ``ValueError`` if *sheet* has no autofilter, or *sheet* is unknown.
    #[pyo3(signature = (col_offset, sheet = None))]
    fn clear_filter_column(&mut self, col_offset: u32, sheet: Option<&str>) -> PyResult<()> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .clear_filter_column_on_sheet(&key, col_offset)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Table-embedded mirror of :meth:`set_equality_filter` (0.16.0-B2) -- filters
    /// *table_name*'s own nested autofilter instead of a standalone worksheet-level
    /// one. Same one-shot, all-columns-together re-evaluation semantics.
    ///
    /// Raises ``ValueError`` if *table_name* doesn't exist, has no autofilter (e.g. a
    /// table created without one), *col_offset* is outside its range, or *sheet* is
    /// unknown.
    #[pyo3(signature = (table_name, col_offset, values, sheet = None))]
    fn set_table_equality_filter(
        &mut self,
        table_name: &str,
        col_offset: u32,
        values: Vec<String>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .set_table_filter_column_on_sheet(
                &key,
                table_name,
                col_offset,
                reader::FilterCriteria::Values(values),
            )
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Table-embedded mirror of :meth:`set_custom_filter` (0.16.0-B2). Same one-shot,
    /// all-columns-together re-evaluation semantics.
    ///
    /// Raises ``ValueError`` if *table_name* doesn't exist, has no autofilter,
    /// *col_offset* is outside its range, or *sheet* is unknown.
    #[pyo3(signature = (
        table_name, col_offset, operator, value, and_ = true, operator2 = None,
        value2 = None, sheet = None,
    ))]
    #[allow(clippy::too_many_arguments)]
    fn set_table_custom_filter(
        &mut self,
        table_name: &str,
        col_offset: u32,
        operator: &str,
        value: &str,
        and_: bool,
        operator2: Option<&str>,
        value2: Option<&str>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .set_table_filter_column_on_sheet(
                &key,
                table_name,
                col_offset,
                reader::FilterCriteria::Custom {
                    op1: operator.to_string(),
                    val1: value.to_string(),
                    and: and_,
                    op2: operator2.map(str::to_string),
                    val2: value2.map(str::to_string),
                },
            )
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Table-embedded mirror of :meth:`set_blank_filter` (0.16.0-B2).
    ///
    /// Raises ``ValueError`` if *table_name* doesn't exist, has no autofilter,
    /// *col_offset* is outside its range, or *sheet* is unknown.
    #[pyo3(signature = (table_name, col_offset, sheet = None))]
    fn set_table_blank_filter(
        &mut self,
        table_name: &str,
        col_offset: u32,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .set_table_filter_column_on_sheet(
                &key,
                table_name,
                col_offset,
                reader::FilterCriteria::Blank,
            )
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Table-embedded mirror of :meth:`set_top10_filter` (0.16.0-B2).
    ///
    /// Raises ``ValueError`` if *table_name* doesn't exist, has no autofilter,
    /// *col_offset* is outside its range, or *sheet* is unknown.
    #[pyo3(signature = (table_name, col_offset, val, top = true, percent = false, sheet = None))]
    #[allow(clippy::too_many_arguments)]
    fn set_table_top10_filter(
        &mut self,
        table_name: &str,
        col_offset: u32,
        val: f64,
        top: bool,
        percent: bool,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .set_table_filter_column_on_sheet(
                &key,
                table_name,
                col_offset,
                reader::FilterCriteria::Top10 { top, percent, val },
            )
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Table-embedded mirror of :meth:`set_date_group_filter` (0.16.0-B2). Only one
    /// bucket per call, same as the standalone method.
    ///
    /// Raises ``ValueError`` if no field is given, *table_name* doesn't exist, has no
    /// autofilter, *col_offset* is outside its range, or *sheet* is unknown.
    #[pyo3(signature = (
        table_name, col_offset, year = None, month = None, day = None, hour = None,
        minute = None, second = None, grouping = "day", sheet = None,
    ))]
    #[allow(clippy::too_many_arguments)]
    fn set_table_date_group_filter(
        &mut self,
        table_name: &str,
        col_offset: u32,
        year: Option<i32>,
        month: Option<u32>,
        day: Option<u32>,
        hour: Option<u32>,
        minute: Option<u32>,
        second: Option<u32>,
        grouping: &str,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        if year.is_none()
            && month.is_none()
            && day.is_none()
            && hour.is_none()
            && minute.is_none()
            && second.is_none()
        {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "set_table_date_group_filter requires at least one of year/month/day/hour/minute/second",
            ));
        }
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let item = reader::DateGroupItem {
            year,
            month,
            day,
            hour,
            minute,
            second,
            date_time_grouping: grouping.to_string(),
        };
        self.inner
            .set_table_filter_column_on_sheet(
                &key,
                table_name,
                col_offset,
                reader::FilterCriteria::DateGroup(vec![item]),
            )
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Table-embedded mirror of :meth:`clear_filter_column` (0.16.0-B2).
    ///
    /// Raises ``ValueError`` if *table_name* doesn't exist or has no autofilter, or
    /// *sheet* is unknown.
    #[pyo3(signature = (table_name, col_offset, sheet = None))]
    fn clear_table_filter_column(
        &mut self,
        table_name: &str,
        col_offset: u32,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .clear_table_filter_column_on_sheet(&key, table_name, col_offset)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// *sheet*'s standalone autofilter, read-only (0.16.0-B), or ``None`` if it has
    /// none. ``{"ref": "A1:C20", "columns": [...]}`` -- each column dict's exact keys
    /// depend on its filter type (``"type"`` is always present: one of ``"values"``,
    /// ``"custom"``, ``"blank"``, ``"top10"``, ``"date_group"``).
    ///
    /// This never evaluates a rule against any cell's value directly — the hidden-row
    /// STATE each ``set_*_filter``/``clear_filter_column`` call already computed is
    /// what actually governs visibility (see :meth:`hidden_rows`); this method only
    /// reports the stored filter criteria themselves.
    ///
    /// Raises ``ValueError`` if *sheet* is unknown.
    #[pyo3(signature = (sheet = None))]
    fn autofilter(&self, py: Python<'_>, sheet: Option<&str>) -> PyResult<Py<PyAny>> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let Some(af) = self.inner.autofilters.get(&key) else {
            return Ok(py.None());
        };
        let dict = PyDict::new(py);
        dict.set_item("ref", merge_rect_to_a1(&af.ref_range))?;
        let cols = PyList::empty(py);
        for c in &af.columns {
            cols.append(filter_column_to_pydict(py, c)?)?;
        }
        dict.set_item("columns", cols)?;
        Ok(dict.into_any().unbind())
    }

    /// Every hidden row number on a sheet, as a sorted list of 1-based row
    /// numbers (e.g. ``[5, 6, 9]``). Expanded, not interval-form.
    ///
    /// Raises ``ValueError`` if *sheet* is unknown.
    #[pyo3(signature = (sheet = None))]
    fn hidden_rows(&self, sheet: Option<&str>) -> PyResult<Vec<u32>> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        Ok(self.inner.hidden_rows_on_sheet(&key))
    }

    /// Column-axis mirror of :meth:`hidden_rows`.
    #[pyo3(signature = (sheet = None))]
    fn hidden_columns(&self, sheet: Option<&str>) -> PyResult<Vec<u32>> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        Ok(self.inner.hidden_columns_on_sheet(&key))
    }

    /// Hides or unhides a single row (1-based). Hiding an already-hidden row
    /// is a no-op; unhiding an already-visible row is a no-op.
    ///
    /// Raises ``ValueError`` if *row* is 0 or exceeds Excel's own grid limit
    /// (1,048,576 rows), or *sheet* is unknown.
    #[pyo3(signature = (row, hidden = true, sheet = None))]
    fn set_row_hidden(&mut self, row: u32, hidden: bool, sheet: Option<&str>) -> PyResult<()> {
        const MAX_ROW: u32 = 1_048_576;
        if row == 0 || row > MAX_ROW {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "row must be between 1 and 1_048_576",
            ));
        }
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner.set_row_hidden_on_sheet(&key, row, hidden);
        Ok(())
    }

    /// Column-axis mirror of :meth:`set_row_hidden`.
    ///
    /// Raises ``ValueError`` if *col* is 0 or exceeds Excel's own grid limit
    /// (16,384 columns), or *sheet* is unknown.
    #[pyo3(signature = (col, hidden = true, sheet = None))]
    fn set_column_hidden(&mut self, col: u32, hidden: bool, sheet: Option<&str>) -> PyResult<()> {
        const MAX_COL: u32 = 16_384;
        if col == 0 || col > MAX_COL {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "col must be between 1 and 16_384",
            ));
        }
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner.set_column_hidden_on_sheet(&key, col, hidden);
        Ok(())
    }

    /// A row's explicit height in points (P2), or ``None`` if it was never
    /// explicitly set (it uses the sheet's default row height, which this VM
    /// doesn't track as a queryable value). Set it with :meth:`set_row_height`.
    ///
    /// Raises ``ValueError`` if *sheet* is unknown.
    #[pyo3(signature = (row, sheet = None))]
    fn row_height(&self, row: u32, sheet: Option<&str>) -> PyResult<Option<f64>> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        Ok(self.inner.row_height_on_sheet(&key, row))
    }

    /// Column-axis mirror of :meth:`row_height` -- a column's explicit width
    /// in "characters" (the XLSX unit, font-relative), or ``None`` if never
    /// explicitly set. Set it with :meth:`set_column_width`.
    ///
    /// Raises ``ValueError`` if *sheet* is unknown.
    #[pyo3(signature = (col, sheet = None))]
    fn column_width(&self, col: u32, sheet: Option<&str>) -> PyResult<Option<f64>> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        Ok(self.inner.column_width_on_sheet(&key, col))
    }

    /// Sets 1-based *row*'s height in points (openpyxl's
    /// ``row_dimensions[row].height``), or restores the default height with
    /// ``None``. Saved as ``<row customHeight="1" ht="...">``.
    ///
    /// Raises ``ValueError`` if *row* is outside 1..=1,048,576, *height* is
    /// outside 0..=409 (Excel's limit), or *sheet* is unknown.
    #[pyo3(signature = (row, height, sheet = None))]
    fn set_row_height(
        &mut self,
        row: u32,
        height: Option<f64>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        if row == 0 || row > 1_048_576 {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "row must be between 1 and 1_048_576",
            ));
        }
        if let Some(h) = height
            && !(h.is_finite() && (0.0..=409.0).contains(&h))
        {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "height must be between 0 and 409 points",
            ));
        }
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner.set_row_height_on_sheet(&key, row, height);
        Ok(())
    }

    /// Sets the width, in characters, of a column (openpyxl's
    /// ``column_dimensions["B"].width``), or restores the default with ``None``.
    /// *col* is a 1-based number, a column letter (``"B"``), or a letter range
    /// (``"B:D"``). Saved as ``<col customWidth="1" width="...">``.
    ///
    /// Raises ``ValueError`` on a bad column, a *width* outside 0..=255
    /// (Excel's limit), or an unknown *sheet*.
    #[pyo3(signature = (col, width, sheet = None))]
    fn set_column_width(
        &mut self,
        col: &Bound<'_, PyAny>,
        width: Option<f64>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let (first, last) = parse_column_span(col)?;
        if let Some(w) = width
            && !(w.is_finite() && (0.0..=255.0).contains(&w))
        {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "width must be between 0 and 255 characters",
            ));
        }
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .set_column_width_on_sheet(&key, first, last, width);
        Ok(())
    }

    /// Freezes the rows above and the columns left of *cell* (openpyxl's
    /// ``ws.freeze_panes = "B2"``): ``"B2"`` freezes row 1 and column A,
    /// ``"A2"`` only row 1, ``"B1"`` only column A. ``None`` or ``"A1"``
    /// removes the freeze. Other view settings of the loaded sheet (zoom,
    /// selected tab) are kept.
    ///
    /// Raises ``ValueError`` if *cell* is not a single cell address or *sheet*
    /// is unknown.
    #[pyo3(signature = (cell, sheet = None))]
    fn set_freeze_panes(&mut self, cell: Option<&str>, sheet: Option<&str>) -> PyResult<()> {
        let top_left = match cell {
            None => None,
            Some(addr) => Some(single_cell_addr(addr)?),
        };
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner.set_freeze_panes_on_sheet(&key, top_left);
        Ok(())
    }

    /// The first scrollable cell of the sheet's frozen panes (e.g. ``"B2"``),
    /// or ``None`` when nothing is frozen. Reflects :meth:`set_freeze_panes`,
    /// otherwise the loaded file's own frozen view.
    ///
    /// Raises ``ValueError`` if *sheet* is unknown, ``OSError`` if the loaded
    /// file can no longer be read.
    #[pyo3(signature = (sheet = None))]
    fn freeze_panes(&self, sheet: Option<&str>) -> PyResult<Option<String>> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let top_left = self
            .inner
            .freeze_panes_on_sheet(&key)
            .map_err(PyErr::new::<pyo3::exceptions::PyOSError, _>)?;
        Ok(top_left.map(|(row, col)| {
            let mut buffer = [0u8; 17];
            xlsx_cell_ref(row, col, &mut buffer).to_string()
        }))
    }

    /// Sets page-setup options of *sheet* (openpyxl's ``ws.page_setup`` and
    /// ``ws.sheet_properties.pageSetUpPr.fitToPage``). Every argument left as
    /// ``None`` keeps its current value.
    ///
    /// - *orientation*: ``"portrait"`` or ``"landscape"``.
    /// - *paper_size*: Excel's paper-size number (1 = Letter, 9 = A4, 8 = A3).
    /// - *scale*: print scale in percent (10-400); turns fit-to-page off.
    /// - *fit_to_width* / *fit_to_height*: fit the print onto this many pages
    ///   wide / tall (0 = automatic); turns fit-to-page on.
    /// - *first_page_number*: number printed on the first page.
    /// - *page_order*: ``"downThenOver"`` or ``"overThenDown"``.
    /// - *black_and_white*, *draft*: print options of the same names.
    ///
    /// Raises ``ValueError`` on an invalid value or an unknown *sheet*.
    #[pyo3(signature = (*, orientation = None, paper_size = None, scale = None, fit_to_width = None, fit_to_height = None, first_page_number = None, page_order = None, black_and_white = None, draft = None, sheet = None))]
    #[allow(clippy::too_many_arguments)]
    fn set_page_setup(
        &mut self,
        orientation: Option<&str>,
        paper_size: Option<i64>,
        scale: Option<i64>,
        fit_to_width: Option<i64>,
        fit_to_height: Option<i64>,
        first_page_number: Option<i64>,
        page_order: Option<&str>,
        black_and_white: Option<bool>,
        draft: Option<bool>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let value_err = PyErr::new::<pyo3::exceptions::PyValueError, _>;
        let key = self.inner.resolve_sheet_key(sheet).map_err(value_err)?;
        if scale.is_some() && (fit_to_width.is_some() || fit_to_height.is_some()) {
            return Err(value_err(
                "give either scale or fit_to_width/fit_to_height, not both".to_string(),
            ));
        }
        let mut edits: Vec<(&str, Variant)> = Vec::new();
        if let Some(text) = orientation {
            let n = match text.to_ascii_lowercase().as_str() {
                "portrait" => 1,
                "landscape" => 2,
                _ => {
                    return Err(value_err(format!(
                        "orientation must be 'portrait' or 'landscape', got {text:?}"
                    )));
                }
            };
            edits.push(("orientation", Variant::Integer(n)));
        }
        if let Some(n) = paper_size {
            if !(1..=118).contains(&n) {
                return Err(value_err(format!("paper_size must be 1 to 118, got {n}")));
            }
            edits.push(("papersize", Variant::Integer(n)));
        }
        if let Some(n) = scale {
            edits.push(("zoom", Variant::Integer(n)));
        }
        for (prop, value) in [
            ("fittopageswide", fit_to_width),
            ("fittopagestall", fit_to_height),
        ] {
            if let Some(n) = value {
                if !(0..=32767).contains(&n) {
                    return Err(value_err(format!("fit_to_* must be 0 to 32767, got {n}")));
                }
                edits.push(("zoom", Variant::Boolean(false)));
                edits.push((prop, Variant::Integer(n)));
            }
        }
        if let Some(n) = first_page_number {
            edits.push(("firstpagenumber", Variant::Integer(n)));
        }
        if let Some(text) = page_order {
            let n = match text {
                "downThenOver" => 1,
                "overThenDown" => 2,
                _ => {
                    return Err(value_err(format!(
                        "page_order must be 'downThenOver' or 'overThenDown', got {text:?}"
                    )));
                }
            };
            edits.push(("order", Variant::Integer(n)));
        }
        if let Some(b) = black_and_white {
            edits.push(("blackandwhite", Variant::Boolean(b)));
        }
        if let Some(b) = draft {
            edits.push(("draft", Variant::Boolean(b)));
        }
        self.apply_page_setup_edits(&key, edits)
    }

    /// Sets the page margins of *sheet* in inches (openpyxl's
    /// ``ws.page_margins``). ``None`` keeps a margin as it is.
    ///
    /// Raises ``ValueError`` on a negative margin or an unknown *sheet*.
    #[pyo3(signature = (*, left = None, right = None, top = None, bottom = None, header = None, footer = None, sheet = None))]
    #[allow(clippy::too_many_arguments)]
    fn set_page_margins(
        &mut self,
        left: Option<f64>,
        right: Option<f64>,
        top: Option<f64>,
        bottom: Option<f64>,
        header: Option<f64>,
        footer: Option<f64>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let value_err = PyErr::new::<pyo3::exceptions::PyValueError, _>;
        let key = self.inner.resolve_sheet_key(sheet).map_err(value_err)?;
        let mut edits: Vec<(&str, Variant)> = Vec::new();
        for (prop, value) in [
            ("leftmargin", left),
            ("rightmargin", right),
            ("topmargin", top),
            ("bottommargin", bottom),
            ("headermargin", header),
            ("footermargin", footer),
        ] {
            if let Some(inches) = value {
                if !inches.is_finite() || !(0.0..=49.0).contains(&inches) {
                    return Err(value_err(format!(
                        "margins must be 0 to 49 inches, got {inches}"
                    )));
                }
                edits.push((prop, Variant::Float(inches * 72.0)));
            }
        }
        self.apply_page_setup_edits(&key, edits)
    }

    /// Sets the print options of *sheet* (openpyxl's ``ws.print_options``):
    /// print gridlines, print row/column headings, centre on the page.
    /// ``None`` keeps an option as it is.
    #[pyo3(signature = (*, grid_lines = None, headings = None, horizontal_centered = None, vertical_centered = None, sheet = None))]
    fn set_print_options(
        &mut self,
        grid_lines: Option<bool>,
        headings: Option<bool>,
        horizontal_centered: Option<bool>,
        vertical_centered: Option<bool>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let edits: Vec<(&str, Variant)> = [
            ("printgridlines", grid_lines),
            ("printheadings", headings),
            ("centerhorizontally", horizontal_centered),
            ("centervertically", vertical_centered),
        ]
        .into_iter()
        .filter_map(|(p, v)| v.map(|b| (p, Variant::Boolean(b))))
        .collect();
        self.apply_page_setup_edits(&key, edits)
    }

    /// Sets the page header and footer of *sheet* (openpyxl's
    /// ``ws.oddHeader.left.text`` and so on). Each section takes Excel's
    /// header text, codes included (``"&P / &N"`` for page numbers,
    /// ``"&D"`` for the date, ``"&A"`` for the sheet name). ``""`` clears a
    /// section, ``None`` keeps it.
    #[pyo3(signature = (*, left_header = None, center_header = None, right_header = None, left_footer = None, center_footer = None, right_footer = None, sheet = None))]
    #[allow(clippy::too_many_arguments)]
    fn set_header_footer(
        &mut self,
        left_header: Option<&str>,
        center_header: Option<&str>,
        right_header: Option<&str>,
        left_footer: Option<&str>,
        center_footer: Option<&str>,
        right_footer: Option<&str>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let edits: Vec<(&str, Variant)> = [
            ("leftheader", left_header),
            ("centerheader", center_header),
            ("rightheader", right_header),
            ("leftfooter", left_footer),
            ("centerfooter", center_footer),
            ("rightfooter", right_footer),
        ]
        .into_iter()
        .filter_map(|(p, v)| v.map(|t| (p, Variant::Str(t.into()))))
        .collect();
        self.apply_page_setup_edits(&key, edits)
    }

    /// Sets the print area of *sheet* (openpyxl's ``ws.print_area``), e.g.
    /// ``"A1:F40"`` or ``"A1:B5,D1:E5"``. ``None`` removes it. Saved as the
    /// sheet's ``_xlnm.Print_Area`` defined name.
    ///
    /// Raises ``ValueError`` on an invalid range or an unknown *sheet*.
    #[pyo3(signature = (area, sheet = None))]
    fn set_print_area(&mut self, area: Option<&str>, sheet: Option<&str>) -> PyResult<()> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.apply_page_setup_edits(
            &key,
            vec![("printarea", Variant::Str(area.unwrap_or("").into()))],
        )
    }

    /// Sets the rows and/or columns repeated on every printed page (openpyxl's
    /// ``ws.print_title_rows = "1:2"`` / ``ws.print_title_cols = "A:B"``).
    /// ``""`` removes them, ``None`` keeps them.
    ///
    /// Raises ``ValueError`` on an invalid range or an unknown *sheet*.
    #[pyo3(signature = (rows = None, cols = None, sheet = None))]
    fn set_print_titles(
        &mut self,
        rows: Option<&str>,
        cols: Option<&str>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let mut edits: Vec<(&str, Variant)> = Vec::new();
        if let Some(text) = rows {
            let text = text.trim();
            if !text.is_empty() && !is_whole_axis_span(text, true) {
                return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                    "rows must be a row span such as '1:2', got {text:?}"
                )));
            }
            edits.push(("printtitlerows", Variant::Str(text.into())));
        }
        if let Some(text) = cols {
            let text = text.trim();
            if !text.is_empty() && !is_whole_axis_span(text, false) {
                return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                    "cols must be a column span such as 'A:B', got {text:?}"
                )));
            }
            edits.push(("printtitlecolumns", Variant::Str(text.into())));
        }
        self.apply_page_setup_edits(&key, edits)
    }

    /// The page setup of *sheet* as set with :meth:`set_page_setup`,
    /// :meth:`set_page_margins`, :meth:`set_print_options`,
    /// :meth:`set_header_footer`, :meth:`set_print_area` and
    /// :meth:`set_print_titles` (or a macro's ``PageSetup``), else Excel's
    /// defaults. Margins are in inches; ``print_area`` / ``print_title_rows`` /
    /// ``print_title_cols`` are ``None`` when unset. A loaded file's own page
    /// setup is kept on save but not read back here.
    #[pyo3(signature = (sheet = None))]
    fn page_setup(&self, py: Python<'_>, sheet: Option<&str>) -> PyResult<Py<PyAny>> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let get = |p: &str| {
            self.inner
                .page_setup_property(&key, p)
                .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
        };
        let int = |v: Variant| match v {
            Variant::Integer(n) => Some(n),
            Variant::Float(f) => Some(f as i64),
            _ => None,
        };
        let float = |v: Variant| match v {
            Variant::Float(f) => f,
            Variant::Integer(n) => n as f64,
            _ => 0.0,
        };
        let text = |v: Variant| match v {
            Variant::Str(s) if !s.is_empty() => Some(s.to_string()),
            _ => None,
        };
        let truthy = |v: Variant| matches!(v, Variant::Boolean(true));
        let out = PyDict::new(py);
        let zoom = get("zoom")?;
        let fit = matches!(zoom, Variant::Boolean(false));
        out.set_item(
            "orientation",
            if int(get("orientation")?) == Some(2) {
                "landscape"
            } else {
                "portrait"
            },
        )?;
        out.set_item("paper_size", int(get("papersize")?))?;
        out.set_item("fit_to_page", fit)?;
        out.set_item("scale", if fit { None } else { int(zoom) })?;
        out.set_item("fit_to_width", int(get("fittopageswide")?).unwrap_or(0))?;
        out.set_item("fit_to_height", int(get("fittopagestall")?).unwrap_or(0))?;
        let first = int(get("firstpagenumber")?).filter(|&n| n != -4105);
        out.set_item("first_page_number", first)?;
        out.set_item(
            "page_order",
            if int(get("order")?) == Some(2) {
                "overThenDown"
            } else {
                "downThenOver"
            },
        )?;
        out.set_item("black_and_white", truthy(get("blackandwhite")?))?;
        out.set_item("draft", truthy(get("draft")?))?;
        for (name, prop) in [
            ("left", "leftmargin"),
            ("right", "rightmargin"),
            ("top", "topmargin"),
            ("bottom", "bottommargin"),
            ("header", "headermargin"),
            ("footer", "footermargin"),
        ] {
            out.set_item(format!("margin_{name}"), float(get(prop)?) / 72.0)?;
        }
        out.set_item("grid_lines", truthy(get("printgridlines")?))?;
        out.set_item("headings", truthy(get("printheadings")?))?;
        out.set_item("horizontal_centered", truthy(get("centerhorizontally")?))?;
        out.set_item("vertical_centered", truthy(get("centervertically")?))?;
        for prop in [
            "leftheader",
            "centerheader",
            "rightheader",
            "leftfooter",
            "centerfooter",
            "rightfooter",
        ] {
            let name = prop
                .replacen("header", "_header", 1)
                .replacen("footer", "_footer", 1);
            out.set_item(name, text(get(prop)?).unwrap_or_default())?;
        }
        out.set_item("print_area", text(get("printarea")?))?;
        out.set_item("print_title_rows", text(get("printtitlerows")?))?;
        out.set_item("print_title_cols", text(get("printtitlecolumns")?))?;
        Ok(out.into_any().unbind())
    }

    /// Sets the colour of *sheet*'s tab (openpyxl's
    /// ``ws.sheet_properties.tabColor``) as ``"RRGGBB"`` or ``"AARRGGBB"``
    /// hex. ``None`` removes it.
    ///
    /// Raises ``ValueError`` on an invalid colour or an unknown *sheet*.
    #[pyo3(signature = (color, sheet = None))]
    fn set_tab_color(&mut self, color: Option<&str>, sheet: Option<&str>) -> PyResult<()> {
        let value_err = PyErr::new::<pyo3::exceptions::PyValueError, _>;
        let key = self.inner.resolve_sheet_key(sheet).map_err(value_err)?;
        self.inner
            .set_tab_color_on_sheet(&key, color)
            .map_err(value_err)?;
        Ok(())
    }

    /// The tab colour of *sheet* as ``"AARRGGBB"``, or ``None``. Reflects
    /// :meth:`set_tab_color`, otherwise the loaded file's own colour (an
    /// ``rgb`` colour only; theme and indexed tab colours read as ``None``).
    #[pyo3(signature = (sheet = None))]
    fn tab_color(&self, sheet: Option<&str>) -> PyResult<Option<String>> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .tab_color_on_sheet(&key)
            .map_err(PyErr::new::<pyo3::exceptions::PyOSError, _>)
    }

    /// Shows or hides sheet *name* (openpyxl's ``ws.sheet_state = ...``):
    /// *state* is ``"visible"``, ``"hidden"`` or ``"veryHidden"``.
    ///
    /// Raises ``ValueError`` on an unknown state or sheet, when hiding the
    /// last visible sheet, or when hiding the active sheet (activate another
    /// one with :meth:`set_sheet` first, as in Excel).
    fn set_sheet_state(&mut self, name: &str, state: &str) -> PyResult<()> {
        let state = match state {
            "visible" => vm::SheetState::Visible,
            "hidden" => vm::SheetState::Hidden,
            "veryHidden" => vm::SheetState::VeryHidden,
            other => {
                return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                    "state must be 'visible', 'hidden' or 'veryHidden', got {other:?}"
                )));
            }
        };
        self.inner
            .set_sheet_state(name, state)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Adds or replaces the defined name *name* (openpyxl's
    /// ``wb.defined_names[name] = DefinedName(name, attr_text=...)``).
    /// *refers_to* is a formula with or without ``=``: ``"Sheet1!$A$1:$B$5"``,
    /// ``"0.08"``, ``"Sheet1!$A$1*2"``. With *sheet* the name is local to that
    /// sheet (openpyxl's ``ws.defined_names``).
    ///
    /// Raises ``ValueError`` on an invalid name, an empty formula, a built-in
    /// ``_xlnm.`` name or an unknown *sheet*.
    #[pyo3(signature = (name, refers_to, sheet = None))]
    fn set_defined_name(
        &mut self,
        name: &str,
        refers_to: &str,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        self.inner
            .set_defined_name(name, sheet, refers_to)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// Removes the defined name *name* (workbook scope, or local to *sheet*).
    /// Returns ``False`` when there was no such name.
    ///
    /// Raises ``ValueError`` if *sheet* is unknown, ``OSError`` if the loaded
    /// file can no longer be read.
    #[pyo3(signature = (name, sheet = None))]
    fn remove_defined_name(&mut self, name: &str, sheet: Option<&str>) -> PyResult<bool> {
        if let Some(sheet) = sheet {
            self.inner
                .resolve_sheet_key(Some(sheet))
                .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        }
        self.inner
            .remove_defined_name(name, sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyOSError, _>)
    }

    /// Protects *sheet* in the saved file (openpyxl's
    /// ``ws.protection.sheet = True``), as Excel's "Protect Sheet" does: locked
    /// cells can't be edited in Excel until it is unprotected. *password*
    /// (optional) is stored as Excel's legacy hash; *password_hash* passes an
    /// existing hash instead (as :meth:`sheet_protection` returns it).
    /// *allow* lists what users may still do, from ``"select_locked_cells"``,
    /// ``"select_unlocked_cells"``, ``"format_cells"``, ``"format_columns"``,
    /// ``"format_rows"``, ``"insert_columns"``, ``"insert_rows"``,
    /// ``"insert_hyperlinks"``, ``"delete_columns"``, ``"delete_rows"``,
    /// ``"sort"``, ``"auto_filter"``, ``"pivot_tables"``, ``"edit_objects"``,
    /// ``"edit_scenarios"``; the default is Excel's (selecting cells only).
    /// Which cells are locked is the cell style's ``protection`` (see
    /// :meth:`set_style`); every cell is locked by default.
    ///
    /// The legacy hash is what openpyxl writes; it hides the password but is
    /// not strong security. Macros run by this ``Vm`` are not blocked.
    ///
    /// Raises ``ValueError`` on an unknown action or sheet, or both
    /// *password* and *password_hash*.
    #[pyo3(signature = (password = None, *, allow = None, password_hash = None, sheet = None))]
    fn protect_sheet(
        &mut self,
        password: Option<&str>,
        allow: Option<Vec<String>>,
        password_hash: Option<&str>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let value_err = PyErr::new::<pyo3::exceptions::PyValueError, _>;
        let key = self.inner.resolve_sheet_key(sheet).map_err(value_err)?;
        let allow: Vec<String> = allow.unwrap_or_else(|| {
            vm::protection::DEFAULT_SHEET_ALLOW
                .iter()
                .map(|s| s.to_string())
                .collect()
        });
        let allow: Vec<&str> = allow.iter().map(String::as_str).collect();
        let spec = vm::protection::SheetProtectionSpec::new(password, password_hash, &allow)
            .map_err(value_err)?;
        self.inner
            .set_sheet_protection(&key, Some(spec))
            .map_err(value_err)
    }

    /// Removes *sheet*'s protection in the saved file (also one the loaded
    /// file had; no password is needed).
    #[pyo3(signature = (sheet = None))]
    fn unprotect_sheet(&mut self, sheet: Option<&str>) -> PyResult<()> {
        let value_err = PyErr::new::<pyo3::exceptions::PyValueError, _>;
        let key = self.inner.resolve_sheet_key(sheet).map_err(value_err)?;
        self.inner
            .set_sheet_protection(&key, None)
            .map_err(value_err)
    }

    /// *sheet*'s protection as it will be saved, or ``None`` when it is not
    /// protected: ``{"password_hash": "CC1A" | None, "allow": [...]}``.
    /// Reflects :meth:`protect_sheet`, otherwise the loaded file.
    #[pyo3(signature = (sheet = None))]
    fn sheet_protection(&self, py: Python<'_>, sheet: Option<&str>) -> PyResult<Option<Py<PyAny>>> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let Some(spec) = self
            .inner
            .sheet_protection(&key)
            .map_err(PyErr::new::<pyo3::exceptions::PyOSError, _>)?
        else {
            return Ok(None);
        };
        let out = PyDict::new(py);
        out.set_item("password_hash", spec.password_hash)?;
        out.set_item("allow", spec.allow)?;
        Ok(Some(out.into_any().unbind()))
    }

    /// Protects the workbook structure in the saved file (openpyxl's
    /// ``wb.security = WorkbookProtection(lockStructure=True, ...)``): with
    /// *structure*, sheets can't be added, deleted, moved, renamed, hidden or
    /// unhidden in Excel; with *windows*, the window layout is locked.
    /// *password* / *password_hash* as in :meth:`protect_sheet`.
    #[pyo3(signature = (password = None, *, structure = true, windows = false, password_hash = None))]
    fn protect_workbook(
        &mut self,
        password: Option<&str>,
        structure: bool,
        windows: bool,
        password_hash: Option<&str>,
    ) -> PyResult<()> {
        let spec = vm::protection::WorkbookProtectionSpec::new(
            password,
            password_hash,
            structure,
            windows,
        )
        .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner.set_workbook_protection(Some(spec));
        Ok(())
    }

    /// Removes the workbook protection in the saved file.
    fn unprotect_workbook(&mut self) {
        self.inner.set_workbook_protection(None);
    }

    /// The workbook protection as it will be saved, or ``None``:
    /// ``{"password_hash": ..., "structure": bool, "windows": bool}``.
    fn workbook_protection(&self, py: Python<'_>) -> PyResult<Option<Py<PyAny>>> {
        let Some(spec) = self
            .inner
            .workbook_protection()
            .map_err(PyErr::new::<pyo3::exceptions::PyOSError, _>)?
        else {
            return Ok(None);
        };
        let out = PyDict::new(py);
        out.set_item("password_hash", spec.password_hash)?;
        out.set_item("structure", spec.lock_structure)?;
        out.set_item("windows", spec.lock_windows)?;
        Ok(Some(out.into_any().unbind()))
    }

    /// Groups rows *start* to *end* (openpyxl's
    /// ``ws.row_dimensions.group(start, end, outline_level, hidden)``):
    /// they get outline level *outline_level* (1-7; 0 removes them from the
    /// outline). With *hidden*, the rows are hidden and the group shows as
    /// collapsed. *end* defaults to *start*.
    ///
    /// Raises ``ValueError`` on an invalid row, level or sheet.
    #[pyo3(signature = (start, end = None, outline_level = 1, hidden = false, sheet = None))]
    fn group_rows(
        &mut self,
        start: u32,
        end: Option<u32>,
        outline_level: u8,
        hidden: bool,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let value_err = PyErr::new::<pyo3::exceptions::PyValueError, _>;
        let key = self.inner.resolve_sheet_key(sheet).map_err(value_err)?;
        self.inner
            .set_outline_level(
                &key,
                false,
                start,
                end.unwrap_or(start),
                outline_level,
                hidden.then_some(true),
            )
            .map_err(value_err)
    }

    /// Groups columns *start* to *end* (openpyxl's
    /// ``ws.column_dimensions.group("B", "D", ...)``). Columns are 1-based
    /// ints or letters; *start* may also be a span such as ``"B:D"``.
    #[pyo3(signature = (start, end = None, outline_level = 1, hidden = false, sheet = None))]
    fn group_columns(
        &mut self,
        start: &Bound<'_, PyAny>,
        end: Option<&Bound<'_, PyAny>>,
        outline_level: u8,
        hidden: bool,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let value_err = PyErr::new::<pyo3::exceptions::PyValueError, _>;
        let (first, mut last) = parse_column_span(start)?;
        if let Some(end) = end {
            last = parse_column_span(end)?.1;
        }
        let key = self.inner.resolve_sheet_key(sheet).map_err(value_err)?;
        self.inner
            .set_outline_level(
                &key,
                true,
                first,
                last,
                outline_level,
                hidden.then_some(true),
            )
            .map_err(value_err)
    }

    /// Removes rows *start* to *end* from the outline and shows them.
    #[pyo3(signature = (start, end = None, sheet = None))]
    fn ungroup_rows(&mut self, start: u32, end: Option<u32>, sheet: Option<&str>) -> PyResult<()> {
        let value_err = PyErr::new::<pyo3::exceptions::PyValueError, _>;
        let key = self.inner.resolve_sheet_key(sheet).map_err(value_err)?;
        self.inner
            .set_outline_level(&key, false, start, end.unwrap_or(start), 0, Some(false))
            .map_err(value_err)
    }

    /// Removes columns *start* to *end* from the outline and shows them.
    #[pyo3(signature = (start, end = None, sheet = None))]
    fn ungroup_columns(
        &mut self,
        start: &Bound<'_, PyAny>,
        end: Option<&Bound<'_, PyAny>>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let value_err = PyErr::new::<pyo3::exceptions::PyValueError, _>;
        let (first, mut last) = parse_column_span(start)?;
        if let Some(end) = end {
            last = parse_column_span(end)?.1;
        }
        let key = self.inner.resolve_sheet_key(sheet).map_err(value_err)?;
        self.inner
            .set_outline_level(&key, true, first, last, 0, Some(false))
            .map_err(value_err)
    }

    /// The outline level (0-7) of *row* (openpyxl's
    /// ``ws.row_dimensions[row].outline_level``), including a loaded file's.
    #[pyo3(signature = (row, sheet = None))]
    fn row_outline_level(&mut self, row: u32, sheet: Option<&str>) -> PyResult<u8> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .outline_level(&key, false, row)
            .map_err(PyErr::new::<pyo3::exceptions::PyOSError, _>)
    }

    /// The outline level (0-7) of column *col* (int or letter).
    #[pyo3(signature = (col, sheet = None))]
    fn column_outline_level(
        &mut self,
        col: &Bound<'_, PyAny>,
        sheet: Option<&str>,
    ) -> PyResult<u8> {
        let (first, _) = parse_column_span(col)?;
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .outline_level(&key, true, first)
            .map_err(PyErr::new::<pyo3::exceptions::PyOSError, _>)
    }

    /// Sets document properties (openpyxl's ``wb.properties``), saved in
    /// ``docProps/core.xml``. ``None`` keeps a property, ``""`` removes it.
    /// *created*, *modified* and *last_printed* take a ``datetime`` (naive
    /// means UTC), a ``date`` or W3CDTF text (``"2024-03-15T09:30:00Z"``).
    /// Unlike openpyxl, *modified* is not stamped automatically on save.
    ///
    /// Raises ``ValueError`` on an invalid date.
    #[pyo3(signature = (*, title = None, subject = None, creator = None, keywords = None, description = None, last_modified_by = None, revision = None, category = None, content_status = None, identifier = None, language = None, version = None, created = None, modified = None, last_printed = None))]
    #[allow(clippy::too_many_arguments)]
    fn set_properties(
        &mut self,
        title: Option<&str>,
        subject: Option<&str>,
        creator: Option<&str>,
        keywords: Option<&str>,
        description: Option<&str>,
        last_modified_by: Option<&str>,
        revision: Option<&str>,
        category: Option<&str>,
        content_status: Option<&str>,
        identifier: Option<&str>,
        language: Option<&str>,
        version: Option<&str>,
        created: Option<&Bound<'_, PyAny>>,
        modified: Option<&Bound<'_, PyAny>>,
        last_printed: Option<&Bound<'_, PyAny>>,
    ) -> PyResult<()> {
        let value_err = PyErr::new::<pyo3::exceptions::PyValueError, _>;
        let mut edits: Vec<(&str, String)> = [
            ("title", title),
            ("subject", subject),
            ("creator", creator),
            ("keywords", keywords),
            ("description", description),
            ("last_modified_by", last_modified_by),
            ("revision", revision),
            ("category", category),
            ("content_status", content_status),
            ("identifier", identifier),
            ("language", language),
            ("version", version),
        ]
        .into_iter()
        .filter_map(|(name, value)| value.map(|v| (name, v.to_string())))
        .collect();
        for (name, value) in [
            ("created", created),
            ("modified", modified),
            ("last_printed", last_printed),
        ] {
            if let Some(value) = value {
                edits.push((name, w3cdtf_from_py(value)?));
            }
        }
        // Validate everything before storing anything.
        let mut trial = vm::Vm::new();
        for (name, value) in &edits {
            let value = (!value.is_empty()).then_some(value.as_str());
            trial
                .set_document_property(name, value)
                .map_err(value_err)?;
        }
        for (name, value) in &edits {
            let value = (!value.is_empty()).then_some(value.as_str());
            self.inner
                .set_document_property(name, value)
                .map_err(value_err)?;
        }
        Ok(())
    }

    /// The document properties the saved file will have (the loaded file's
    /// plus :meth:`set_properties` edits), by the same names; dates as
    /// W3CDTF text. Absent properties are left out.
    fn properties(&self) -> PyResult<std::collections::BTreeMap<String, String>> {
        self.inner
            .document_properties()
            .map_err(PyErr::new::<pyo3::exceptions::PyOSError, _>)
    }

    /// Sets view options of *sheet* (openpyxl's ``ws.sheet_view``): *zoom*
    /// (10-400 %), *show_grid_lines*, *show_headers* (row and column
    /// headings), *show_zeros*, *right_to_left*. ``None`` keeps an option.
    ///
    /// Raises ``ValueError`` on an invalid zoom or an unknown *sheet*.
    #[pyo3(signature = (*, zoom = None, show_grid_lines = None, show_headers = None, show_zeros = None, right_to_left = None, sheet = None))]
    fn set_sheet_view(
        &mut self,
        zoom: Option<i64>,
        show_grid_lines: Option<bool>,
        show_headers: Option<bool>,
        show_zeros: Option<bool>,
        right_to_left: Option<bool>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let value_err = PyErr::new::<pyo3::exceptions::PyValueError, _>;
        let key = self.inner.resolve_sheet_key(sheet).map_err(value_err)?;
        if let Some(n) = zoom
            && !(10..=400).contains(&n)
        {
            return Err(value_err(format!("zoom must be 10 to 400, got {n}")));
        }
        let mut edits: Vec<(&str, Variant)> = Vec::new();
        if let Some(n) = zoom {
            edits.push(("zoom", Variant::Integer(n)));
        }
        for (name, value) in [
            ("show_grid_lines", show_grid_lines),
            ("show_headers", show_headers),
            ("show_zeros", show_zeros),
            ("right_to_left", right_to_left),
        ] {
            if let Some(b) = value {
                edits.push((name, Variant::Boolean(b)));
            }
        }
        for (name, value) in edits {
            self.inner
                .set_sheet_view_option(&key, name, &value)
                .map_err(value_err)?;
        }
        Ok(())
    }

    /// The view options of *sheet*: ``zoom`` (int), ``show_grid_lines``,
    /// ``show_headers``, ``show_zeros``, ``right_to_left`` (bool). Reflects
    /// :meth:`set_sheet_view`, else the loaded file, else Excel's defaults.
    #[pyo3(signature = (sheet = None))]
    fn sheet_view(&self, py: Python<'_>, sheet: Option<&str>) -> PyResult<Py<PyAny>> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let options = self
            .inner
            .sheet_view_options(&key)
            .map_err(PyErr::new::<pyo3::exceptions::PyOSError, _>)?;
        let out = PyDict::new(py);
        for (name, value) in options {
            if name == "zoom" {
                out.set_item(name, value.parse::<i64>().unwrap_or(100))?;
            } else {
                out.set_item(name, value == "1")?;
            }
        }
        Ok(out.into_any().unbind())
    }

    /// Adds a manual page break after *row* and/or after column *col* (int
    /// or letter) — openpyxl's ``ws.row_breaks.append(Break(id=row))``.
    ///
    /// Raises ``ValueError`` when neither is given, on an out-of-range
    /// index, or an unknown *sheet*.
    #[pyo3(signature = (row = None, col = None, sheet = None))]
    fn add_page_break(
        &mut self,
        row: Option<u32>,
        col: Option<&Bound<'_, PyAny>>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        self.edit_page_break(row, col, sheet, true)
    }

    /// Removes a manual page break after *row* and/or column *col*.
    #[pyo3(signature = (row = None, col = None, sheet = None))]
    fn remove_page_break(
        &mut self,
        row: Option<u32>,
        col: Option<&Bound<'_, PyAny>>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        self.edit_page_break(row, col, sheet, false)
    }

    /// The manual page breaks of *sheet*: ``{"rows": [...], "cols": [...]}``
    /// (a break follows each listed row / column), including a loaded file's.
    #[pyo3(signature = (sheet = None))]
    fn page_breaks(&mut self, py: Python<'_>, sheet: Option<&str>) -> PyResult<Py<PyAny>> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let breaks = self
            .inner
            .page_breaks_on_sheet(&key)
            .map_err(PyErr::new::<pyo3::exceptions::PyOSError, _>)?;
        let out = PyDict::new(py);
        out.set_item("rows", breaks.rows.into_iter().collect::<Vec<_>>())?;
        out.set_item("cols", breaks.cols.into_iter().collect::<Vec<_>>())?;
        Ok(out.into_any().unbind())
    }

    /// Adds a hyperlink to *cell* (openpyxl's ``cell.hyperlink``), replacing any
    /// link already covering it. Give exactly one of *url* (an external address
    /// such as ``"https://example.com"`` or ``"mailto:a@example.com"``, saved as
    /// an external relationship) or *location* (a place in this workbook such
    /// as ``"Sheet2!A1"`` or a defined name). *tooltip* is the hover text. The
    /// cell's value is not changed: set it with :meth:`set_cell`, and style it
    /// with :meth:`set_style` if you want Excel's blue underline.
    ///
    /// Raises ``ValueError`` if *cell* is not a single cell, both or neither of
    /// *url*/*location* are given, or *sheet* is unknown.
    #[pyo3(signature = (cell, url = None, location = None, tooltip = None, display = None, sheet = None))]
    fn set_hyperlink(
        &mut self,
        cell: &str,
        url: Option<String>,
        location: Option<String>,
        tooltip: Option<String>,
        display: Option<String>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let target = match (url, location) {
            (Some(url), None) if !url.is_empty() => vm::HyperlinkTarget::Url(url),
            (None, Some(location)) if !location.is_empty() => {
                vm::HyperlinkTarget::Location(location.trim_start_matches('#').to_string())
            }
            _ => {
                return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                    "set_hyperlink needs exactly one non-empty url or location",
                ));
            }
        };
        let (row, col) = single_cell_addr(cell)?;
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner.set_hyperlink_on_sheet(
            &key,
            row,
            col,
            Some(vm::HyperlinkSpec {
                target,
                tooltip,
                display,
            }),
        );
        Ok(())
    }

    /// Removes any hyperlink covering *cell* on the next save. The cell's value
    /// and style are kept.
    ///
    /// Raises ``ValueError`` if *cell* is not a single cell or *sheet* is unknown.
    #[pyo3(signature = (cell, sheet = None))]
    fn remove_hyperlink(&mut self, cell: &str, sheet: Option<&str>) -> PyResult<()> {
        let (row, col) = single_cell_addr(cell)?;
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner.set_hyperlink_on_sheet(&key, row, col, None);
        Ok(())
    }

    /// Adds or replaces the note (openpyxl's ``cell.comment``, Excel's
    /// "New Note") on *cell*. *author* is shown in the note's status line.
    /// Existing notes elsewhere on the sheet are kept unchanged on save.
    ///
    /// Raises ``ValueError`` if *cell* is not a single cell or *sheet* is unknown.
    #[pyo3(signature = (cell, text, author = None, sheet = None))]
    fn set_comment(
        &mut self,
        cell: &str,
        text: String,
        author: Option<String>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let (row, col) = single_cell_addr(cell)?;
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner.set_comment_on_sheet(
            &key,
            row,
            col,
            Some(vm::CommentSpec {
                text,
                author: author.unwrap_or_default(),
            }),
        );
        Ok(())
    }

    /// Removes the note on *cell* on the next save. Does nothing if there is none.
    ///
    /// Raises ``ValueError`` if *cell* is not a single cell or *sheet* is unknown.
    #[pyo3(signature = (cell, sheet = None))]
    fn remove_comment(&mut self, cell: &str, sheet: Option<&str>) -> PyResult<()> {
        let (row, col) = single_cell_addr(cell)?;
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        if self.inner.comment_on_sheet(&key, row, col).is_some() {
            self.inner.set_comment_on_sheet(&key, row, col, None);
        }
        Ok(())
    }

    /// The note on *cell* as ``{"text": ..., "author": ...}``, or ``None``.
    /// Reflects unsaved :meth:`set_comment`/:meth:`remove_comment` calls.
    /// Rich-text runs are joined into plain text.
    #[pyo3(signature = (cell, sheet = None))]
    fn get_comment<'py>(
        &self,
        py: Python<'py>,
        cell: &str,
        sheet: Option<&str>,
    ) -> PyResult<Option<Bound<'py, PyDict>>> {
        let (row, col) = single_cell_addr(cell)?;
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .comment_on_sheet(&key, row, col)
            .map(|note| comment_dict(py, None, &note))
            .transpose()
    }

    /// Writes rich text into *cell*: text whose runs have their own fonts,
    /// like openpyxl's ``CellRichText``. The cell's value becomes the runs'
    /// joined text.
    ///
    /// *runs* is a string or a list whose items are strings (in the cell's
    /// own font) or dicts with ``"text"`` and any of ``"bold"``, ``"italic"``,
    /// ``"strike"``, ``"underline"`` (``True``/``"single"``, ``"double"``,
    /// ``"singleAccounting"``, ``"doubleAccounting"``), ``"color"``
    /// (``"FF0000"``/``"#FF0000"``/ARGB), ``"theme_color"``, ``"size"``,
    /// ``"font"`` (name), ``"vert_align"`` (``"superscript"``, ``"subscript"``,
    /// ``"baseline"``), ``"family"``, ``"charset"``, ``"scheme"``.
    ///
    /// Writing a plain value into the cell later drops the runs.
    ///
    /// Raises ``ValueError`` for an unknown key or bad value, an address that
    /// is not a single cell, or an unknown *sheet*.
    #[pyo3(signature = (cell, runs, sheet = None))]
    fn set_rich_text(
        &mut self,
        cell: &str,
        runs: &Bound<'_, PyAny>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let (row, col) = single_cell_addr(cell)?;
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let runs = py_text_runs(runs)?;
        self.inner
            .set_rich_text_on_sheet(&key, row, col, runs)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)
    }

    /// The rich-text runs of *cell* as a list of dicts (``"text"`` plus the
    /// font keys :meth:`set_rich_text` takes that are set), or ``None`` when
    /// the cell holds no rich text. Reads runs set in this session, and with
    /// *loaded* (the default) those of the loaded file.
    #[pyo3(signature = (cell, sheet = None, loaded = true))]
    fn get_rich_text<'py>(
        &self,
        py: Python<'py>,
        cell: &str,
        sheet: Option<&str>,
        loaded: bool,
    ) -> PyResult<Option<Bound<'py, PyList>>> {
        let (row, col) = single_cell_addr(cell)?;
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let Some(runs) = self
            .inner
            .rich_text_on_sheet(&key, row, col, loaded)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?
        else {
            return Ok(None);
        };
        let list = PyList::empty(py);
        for run in runs {
            list.append(text_run_dict(py, &run)?)?;
        }
        Ok(Some(list))
    }

    /// Adds a conditional-format rule to *sqref* (``"A1:A10"`` or several
    /// space-separated areas), like openpyxl's ``ws.conditional_formatting.add``.
    /// The loaded file's own rules are kept byte for byte.
    ///
    /// *kind* is the Excel rule type:
    ///
    /// * ``"cellIs"`` with *operator* (``"greaterThan"``/``">"``, ``"lessThan"``/``"<"``,
    ///   ``"greaterThanOrEqual"``/``">="``, ``"lessThanOrEqual"``/``"<="``,
    ///   ``"equal"``/``"=="``, ``"notEqual"``/``"!="``, ``"between"``, ``"notBetween"``)
    ///   and *formula* (plus *formula2* for the two range operators);
    /// * ``"expression"`` with *formula* written for the range's top-left cell,
    ///   e.g. ``"$B2>100"``;
    /// * ``"containsText"``, ``"notContainsText"``, ``"beginsWith"``, ``"endsWith"``
    ///   with *text*;
    /// * ``"duplicateValues"``, ``"uniqueValues"``;
    /// * ``"top10"`` with *rank* (default 10), *percent*, *bottom*;
    /// * ``"aboveAverage"`` (``above=False`` for below average);
    /// * ``"colorScale"`` with two or three *colors* (min, optional midpoint, max);
    /// * ``"dataBar"`` with *color*.
    ///
    /// All but the last two take a style: *font_color*, *fill_color*
    /// (``"FF0000"``/``"#FF0000"``/ARGB), *bold*, *italic*, *underline*.
    /// Formulas may start with ``=``.
    ///
    /// Raises ``ValueError`` for an unknown *kind*/*operator*, a missing argument,
    /// a bad color or address, or an unknown *sheet*.
    #[pyo3(signature = (
        sqref, kind, operator = None, formula = None, formula2 = None, text = None,
        rank = 10, percent = false, bottom = false, above = true, colors = None,
        color = None, font_color = None, fill_color = None, bold = false,
        italic = false, underline = false, stop_if_true = false, sheet = None
    ))]
    #[allow(clippy::too_many_arguments)]
    fn add_conditional_format(
        &mut self,
        sqref: &str,
        kind: &str,
        operator: Option<&str>,
        formula: Option<&str>,
        formula2: Option<&str>,
        text: Option<String>,
        rank: u32,
        percent: bool,
        bottom: bool,
        above: bool,
        colors: Option<Vec<String>>,
        color: Option<&str>,
        font_color: Option<&str>,
        fill_color: Option<&str>,
        bold: bool,
        italic: bool,
        underline: bool,
        stop_if_true: bool,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let value_error = |msg: String| PyErr::new::<pyo3::exceptions::PyValueError, _>(msg);
        let areas = parse_sqref_areas(sqref).map_err(value_error)?;
        let strip = |f: &str| f.strip_prefix('=').unwrap_or(f).to_string();
        let need_formula = || {
            formula
                .filter(|f| !f.trim().is_empty())
                .map(strip)
                .ok_or_else(|| value_error(format!("kind={kind:?} needs formula")))
        };
        let mut styled = true;
        let parsed = match kind {
            "cellIs" => {
                let op = match operator.unwrap_or("") {
                    ">" | "greaterThan" => "greaterThan",
                    "<" | "lessThan" => "lessThan",
                    ">=" | "greaterThanOrEqual" => "greaterThanOrEqual",
                    "<=" | "lessThanOrEqual" => "lessThanOrEqual",
                    "==" | "=" | "equal" => "equal",
                    "!=" | "<>" | "notEqual" => "notEqual",
                    "between" => "between",
                    "notBetween" => "notBetween",
                    other => {
                        return Err(value_error(format!("unknown cellIs operator {other:?}")));
                    }
                };
                let formula2 = if matches!(op, "between" | "notBetween") {
                    Some(
                        formula2
                            .filter(|f| !f.trim().is_empty())
                            .map(strip)
                            .ok_or_else(|| {
                                value_error(format!("operator {op:?} needs formula2"))
                            })?,
                    )
                } else {
                    None
                };
                vm::ConditionalFormatKind::CellIs {
                    operator: op.to_string(),
                    formula1: need_formula()?,
                    formula2,
                }
            }
            "expression" => vm::ConditionalFormatKind::Expression {
                formula: need_formula()?,
            },
            "containsText" | "notContainsText" | "beginsWith" | "endsWith" => {
                vm::ConditionalFormatKind::Text {
                    rule_type: kind.to_string(),
                    text: text.ok_or_else(|| value_error(format!("kind={kind:?} needs text")))?,
                }
            }
            "duplicateValues" => vm::ConditionalFormatKind::DuplicateValues,
            "uniqueValues" => vm::ConditionalFormatKind::UniqueValues,
            "top10" => {
                if rank == 0 {
                    return Err(value_error("rank must be at least 1".into()));
                }
                vm::ConditionalFormatKind::Top10 {
                    rank,
                    percent,
                    bottom,
                }
            }
            "aboveAverage" => vm::ConditionalFormatKind::AboveAverage {
                above,
                equal: false,
            },
            "colorScale" => {
                styled = false;
                let colors = colors.unwrap_or_default();
                if !(2..=3).contains(&colors.len()) {
                    return Err(value_error("colorScale needs 2 or 3 colors".into()));
                }
                vm::ConditionalFormatKind::ColorScale {
                    colors: colors
                        .iter()
                        .map(|c| normalize_color_hex(c))
                        .collect::<PyResult<_>>()?,
                }
            }
            "dataBar" => {
                styled = false;
                vm::ConditionalFormatKind::DataBar {
                    color: normalize_color_hex(color.unwrap_or("638EC6"))?,
                }
            }
            other => {
                return Err(value_error(format!(
                    "unknown conditional format kind {other:?}"
                )));
            }
        };
        let style = reader::ConditionalFormatStyle {
            bold,
            italic,
            underline,
            font_color: font_color.map(normalize_color_hex).transpose()?,
            fill_color: fill_color.map(normalize_color_hex).transpose()?,
        };
        let has_style =
            bold || italic || underline || style.font_color.is_some() || style.fill_color.is_some();
        if !styled && has_style {
            return Err(value_error(format!(
                "kind={kind:?} takes colors, not font/fill styles"
            )));
        }
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner.add_conditional_format_on_sheet(
            &key,
            vm::ConditionalFormatRule {
                sqref: areas,
                kind: parsed,
                // Excel needs a dxf on every styled rule, even an empty one.
                style: styled.then_some(style),
                stop_if_true,
            },
        );
        Ok(())
    }

    /// Inserts a picture with its top-left corner on *cell*, like openpyxl's
    /// ``ws.add_image``. *image* is a file path or the file's bytes (PNG, JPEG
    /// or GIF). *width*/*height* are in pixels and default to the image's own
    /// size; giving only one keeps the aspect ratio. *description* is the
    /// alt text. The sheet's existing charts and pictures are kept.
    ///
    /// Raises ``ValueError`` for an unsupported image, a bad *cell* or an
    /// unknown *sheet*, and ``OSError`` if the file cannot be read.
    #[pyo3(signature = (image, cell = "A1", width = None, height = None, description = None, sheet = None))]
    fn add_image(
        &mut self,
        image: &Bound<'_, PyAny>,
        cell: &str,
        width: Option<u32>,
        height: Option<u32>,
        description: Option<String>,
        sheet: Option<&str>,
    ) -> PyResult<()> {
        let data: Vec<u8> = if image.is_instance_of::<pyo3::types::PyBytes>()
            || image.is_instance_of::<pyo3::types::PyByteArray>()
        {
            image.extract()?
        } else {
            let path: std::path::PathBuf = image.extract()?;
            std::fs::read(&path).map_err(|e| {
                PyErr::new::<pyo3::exceptions::PyOSError, _>(format!("{}: {e}", path.display()))
            })?
        };
        let (format, natural_w, natural_h) = vm::image_format_and_size(&data)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let (width_px, height_px) = match (width, height) {
            (Some(w), Some(h)) => (w, h),
            (Some(w), None) => (w, scale_dimension(natural_h, w, natural_w)),
            (None, Some(h)) => (scale_dimension(natural_w, h, natural_h), h),
            (None, None) => (natural_w, natural_h),
        };
        if width_px == 0 || height_px == 0 {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "image width and height must be positive",
            ));
        }
        let (row, col) = single_cell_addr(cell)?;
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner.add_image_on_sheet(
            &key,
            vm::ImageSpec {
                data: std::sync::Arc::new(data),
                format,
                row,
                col,
                width_px,
                height_px,
                description,
            },
        );
        Ok(())
    }

    /// Removes every conditional-format rule on the sheet (the loaded file's
    /// and any added with :meth:`add_conditional_format`) on the next save.
    #[pyo3(signature = (sheet = None))]
    fn clear_conditional_formats(&mut self, sheet: Option<&str>) -> PyResult<()> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner.clear_conditional_formats_on_sheet(&key);
        Ok(())
    }

    /// Every note on the sheet, sorted by position, as dicts with ``cell``,
    /// ``text`` and ``author``.
    #[pyo3(signature = (sheet = None))]
    fn comments<'py>(
        &self,
        py: Python<'py>,
        sheet: Option<&str>,
    ) -> PyResult<Vec<Bound<'py, PyDict>>> {
        let key = self
            .inner
            .resolve_sheet_key(sheet)
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        self.inner
            .comments_on_sheet(&key)
            .iter()
            .map(|(pos, note)| comment_dict(py, Some(*pos), note))
            .collect()
    }

    /// Sort a rectangular range in place, like Excel's Sort dialog. Not
    /// from openpyxl (which has no sort primitive of its own).
    ///
    /// One key: ``sort_range("A1:C10", 2, descending=True, header=True)``
    /// (``key_col`` is the sheet's absolute column number). Several keys,
    /// most significant first: ``keys=[2, (3, True)]`` — each an absolute
    /// column number, or a ``(column, descending)`` pair. With
    /// ``left_to_right=True`` the columns are reordered instead and each key
    /// is an absolute *row* number; ``header=True`` then keeps the first
    /// column in place. ``match_case=True`` sorts lower case before upper
    /// case; otherwise text compares without case.
    ///
    /// Order follows Excel: numbers and dates, then text, then logicals,
    /// then errors; blank cells always last; equal keys keep their order.
    /// Formulas move with their rows, relative references adjusted as in
    /// Excel; cell formatting stays in place.
    ///
    /// Does **not** check sheet protection — matches ``set_range``'s bulk
    /// cell-value-write precedent.
    ///
    /// Raises ``ValueError`` on a bad address, a key outside *addr*, both or
    /// neither of *key_col* and *keys*, or an unknown *sheet* name.
    #[pyo3(signature = (
        addr,
        key_col = None,
        descending = false,
        header = false,
        sheet = None,
        *,
        keys = None,
        match_case = false,
        left_to_right = false
    ))]
    #[allow(clippy::too_many_arguments)]
    fn sort_range(
        &mut self,
        addr: &str,
        key_col: Option<u32>,
        descending: bool,
        header: bool,
        sheet: Option<&str>,
        keys: Option<Vec<Bound<'_, PyAny>>>,
        match_case: bool,
        left_to_right: bool,
    ) -> PyResult<()> {
        const MAX_ROW: u32 = 1_048_576;
        const MAX_COL: u32 = 16_384;
        let value_error = PyErr::new::<pyo3::exceptions::PyValueError, _>;
        let ((r1, c1), (r2, c2)) = validate_range_addr(addr).map_err(value_error)?;
        // Same ceiling as insert_rows/delete_rows -- validate_range_addr only
        // rejects 0 and reversed spans, not an absurdly large upper bound.
        // Unlike get_range/iter_rows (a large-but-harmless allocation), an
        // unbounded address here feeds a real write into the saved file.
        if r2 > MAX_ROW || c2 > MAX_COL {
            return Err(value_error(format!(
                "range exceeds sheet bounds (max row {MAX_ROW}, max col {MAX_COL}), got row {r2}, col {c2}"
            )));
        }
        let mut sort_keys: Vec<vm::SortKey> = Vec::new();
        match (key_col, keys) {
            (Some(index), None) => sort_keys.push(vm::SortKey {
                index,
                descending,
                ..vm::SortKey::default()
            }),
            (None, Some(keys)) if !keys.is_empty() => {
                for key in keys {
                    let (index, key_descending) = if let Ok(index) = key.extract::<u32>() {
                        (index, descending)
                    } else if let Ok(pair) = key.extract::<(u32, bool)>() {
                        pair
                    } else {
                        return Err(value_error(
                            "each key must be a column number or a (column, descending) pair"
                                .to_string(),
                        ));
                    };
                    sort_keys.push(vm::SortKey {
                        index,
                        descending: key_descending,
                        ..vm::SortKey::default()
                    });
                }
            }
            (Some(_), Some(_)) => {
                return Err(value_error(
                    "give either key_col or keys, not both".to_string(),
                ));
            }
            (None, _) => return Err(value_error("key_col or keys is required".to_string())),
        }
        let (low, high, what) = if left_to_right {
            (r1, r2, "row")
        } else {
            (c1, c2, "column")
        };
        for key in &sort_keys {
            if key.index < low || key.index > high {
                return Err(value_error(format!(
                    "sort key {what} {} is outside the range's {what} span {low}..={high}",
                    key.index
                )));
            }
        }
        let key = self.inner.resolve_sheet_key(sheet).map_err(value_error)?;
        let rect = vm::Rect {
            start_row: r1,
            start_col: c1,
            end_row: r2,
            end_col: c2,
        };
        self.inner.sort_block_on_sheet(
            &key,
            rect,
            &sort_keys,
            Some(header),
            left_to_right,
            match_case,
        );
        Ok(())
    }
}

/// Shared row-major `Vec<Vec<Variant>>` -> Python nested-list conversion for
/// `get_range`/`iter_rows`.
#[cfg(feature = "python")]
fn grid_to_py(py: Python<'_>, grid: &[Vec<Variant>]) -> PyResult<Py<PyAny>> {
    let rows = pyo3::types::PyList::empty(py);
    for row in grid {
        let py_row = pyo3::types::PyList::empty(py);
        for v in row {
            py_row.append(variant_to_py(py, v))?;
        }
        rows.append(py_row)?;
    }
    Ok(rows.into_any().unbind())
}

// ── Module-level functions ────────────────────────────────────────────────────

/// Diagnose a VBA macro against a workbook and return the stable diagnosis JSON
/// contract used by the CLI's ``diagnose`` command.
///
/// Unlike ``run_macro``, this uses strict worksheet/workbook resolution so a
/// missing reference is reported with a structured root cause instead of being
/// auto-created or silently treated as empty.
#[cfg(feature = "python")]
#[pyfunction]
#[pyo3(signature = (vba_code, macro_name, workbook_path))]
fn diagnose_macro(vba_code: &str, macro_name: &str, workbook_path: &str) -> PyResult<String> {
    contain_panic("diagnosing macro", || {
        let program = parser::parse(vba_code)
            .map_err(|e| PyErr::new::<pyo3::exceptions::PySyntaxError, _>(e.to_string()))?;
        let programs = vec![("python".to_string(), program)];
        let diagnosis = diagnose::run_diagnosis(&programs, workbook_path, macro_name)
            .map_err(PyErr::new::<pyo3::exceptions::PyIOError, _>)?;
        let location = diagnosis
            .span
            .map(|span| diagnostics::locate(vba_code, "<vba>", span));
        let copy_location = diagnosis
            .copy_span
            .map(|span| diagnostics::locate(vba_code, "<vba>", span));
        Ok(diagnose::to_json(
            &diagnosis,
            location.as_ref(),
            copy_location.as_ref(),
        ))
    })
}

/// Run a VBA macro string and return the resulting cells as ``{(row, col): value}``.
///
/// Parameters
/// ----------
/// vba_code : str
///     Full VBA source containing the target Sub.
/// macro_name : str
///     Name of the Sub to execute.
/// on_msgbox : str
///     ``"skip"`` (default) or ``"error"``.
/// timeout_ms : int, optional
///     Maximum execution time in milliseconds. Raises ``TimeoutError`` when
///     the VM's loop deadline is exceeded.
#[cfg(feature = "python")]
#[pyfunction]
#[pyo3(signature = (vba_code, macro_name, on_msgbox = "skip", timeout_ms = None))]
fn run_macro(
    py: Python<'_>,
    vba_code: &str,
    macro_name: &str,
    on_msgbox: &str,
    timeout_ms: Option<u64>,
) -> PyResult<Py<PyAny>> {
    let mut vm = PyVm::new(on_msgbox, timeout_ms)?;
    vm.run(vba_code, macro_name, None)?;
    vm.cells(py)
}

/// Read one worksheet's cell values into a list of row lists, without
/// building an editable workbook.
///
/// The result is exactly what ``load_workbook(path, sheet).get_range(...)``
/// returns for the sheet's used range starting at ``A1``: one list per row
/// from row 1 to the last used row, each as long as the last used column,
/// ``None`` for empty cells, ``int``/``float``/``str``/``bool``/``ExcelError``
/// otherwise (formula cells give their cached value). Styles, formulas,
/// merges and every other workbook feature are skipped, which makes this
/// several times faster than ``load_workbook`` for bulk data.
///
/// Parameters
/// ----------
/// path : str
///     Path to an ``.xlsx``, ``.xlsm`` or ``.ods`` file.
/// sheet : str, optional
///     Sheet name (case-insensitive). Defaults to the first sheet.
/// max_work_units : int, optional
///     Maximum conservative read-work budget. Defaults to 2 GiB-equivalent units.
/// timeout_ms : int, optional
///     Maximum read time in milliseconds.
/// cancellation : ReadCancellation, optional
///     Cooperative cancellation handle shared with another thread.
#[cfg(feature = "python")]
#[pyfunction]
#[pyo3(signature = (path, sheet = None, max_work_units = None, timeout_ms = None, cancellation = None))]
fn read_values(
    py: Python<'_>,
    path: &str,
    sheet: Option<&str>,
    max_work_units: Option<u64>,
    timeout_ms: Option<u64>,
    cancellation: Option<PyRef<'_, PyReadCancellation>>,
) -> PyResult<Py<PyAny>> {
    contain_panic("reading values", || {
        let options = reader::ReadOptions {
            max_work_units: max_work_units.or(Some(reader::DEFAULT_READ_MAX_WORK_UNITS)),
            timeout_ms,
            cancellation: cancellation.map(|value| value.flag.clone()),
            external_links: reader::ExternalLinksPolicy::Preserve,
            limits: reader::ReadLimits::default(),
        };
        options
            .validate()
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let values = py
            .detach(|| reader::fast_values::read_sheet_values(path, sheet, &options))
            .map_err(|error| {
                if error.starts_with("sheet not found:") || error == "Workbook has no sheets" {
                    PyErr::new::<pyo3::exceptions::PyValueError, _>(error)
                } else {
                    PyErr::new::<pyo3::exceptions::PyIOError, _>(error)
                }
            })?;
        // Building ~1M fresh lists would trigger the cyclic garbage collector
        // dozens of times, each pass walking every live container, including
        // the caller's earlier results. The rows built here hold only ints,
        // floats, strings and ExcelError values, so they cannot form cycles:
        // pause automatic collection while building them, as bulk loaders
        // commonly do, and restore the caller's setting afterwards.
        let _paused = GcPause::new(py)?;
        values_to_py(py, &values)
    })
}

/// Below this many positions `get_range` keeps the cached per-cell path.
#[cfg(feature = "python")]
const BULK_RANGE_MIN_CELLS: usize = 4096;

/// Pauses Python's automatic cyclic GC until dropped (also on error or
/// panic), restoring it only if it was enabled before.
#[cfg(feature = "python")]
struct GcPause<'py> {
    gc: Option<Bound<'py, PyModule>>,
}

#[cfg(feature = "python")]
impl<'py> GcPause<'py> {
    fn new(py: Python<'py>) -> PyResult<Self> {
        let gc = py.import("gc")?;
        if gc.call_method0("isenabled")?.is_truthy()? {
            gc.call_method0("disable")?;
            Ok(Self { gc: Some(gc) })
        } else {
            Ok(Self { gc: None })
        }
    }
}

#[cfg(feature = "python")]
impl Drop for GcPause<'_> {
    fn drop(&mut self) {
        if let Some(gc) = &self.gc {
            let _ = gc.call_method0("enable");
        }
    }
}

#[cfg(feature = "python")]
fn values_to_py(py: Python<'_>, values: &reader::fast_values::SheetValues) -> PyResult<Py<PyAny>> {
    use reader::fast_values::FastCell;
    {
        let cols = values.cols as usize;
        // One Python string per distinct shared string, reused by every cell
        // that refers to it.
        let mut shared: Vec<Option<Py<PyAny>>> = Vec::new();
        shared.resize_with(values.shared.len(), || None);
        let mut cells = values.cells.iter().peekable();
        let mut rows: Vec<Py<PyAny>> = Vec::with_capacity(values.rows as usize);
        let mut row_values: Vec<Py<PyAny>> = Vec::with_capacity(cols);
        for row in 1..=values.rows {
            row_values.clear();
            row_values.resize_with(cols, || py.None());
            while let Some((_, col, cell)) = cells.next_if(|(r, _, _)| *r == row) {
                let object = match cell {
                    FastCell::Int(n) => n.into_pyobject(py)?.into_any().unbind(),
                    FastCell::Float(f) => f.into_pyobject(py)?.into_any().unbind(),
                    // `read_values` is untyped: a date is its serial number.
                    FastCell::Date(f) if f.fract() == 0.0 && f.abs() < 9e15 => {
                        (*f as i64).into_pyobject(py)?.into_any().unbind()
                    }
                    FastCell::Date(f) => f.into_pyobject(py)?.into_any().unbind(),
                    FastCell::Shared(index) => shared[*index as usize]
                        .get_or_insert_with(|| {
                            pyo3::types::PyString::new(py, &values.shared[*index as usize])
                                .into_any()
                                .unbind()
                        })
                        .clone_ref(py),
                    FastCell::Slice { .. } | FastCell::Owned(_) => {
                        pyo3::types::PyString::new(py, values.text(cell))
                            .into_any()
                            .unbind()
                    }
                    FastCell::Bool(b) => variant_to_py(py, &Variant::Boolean(*b)),
                    FastCell::Error(e) => variant_to_py(py, &Variant::Error(e.clone())),
                };
                row_values[*col as usize - 1] = object;
            }
            rows.push(
                pyo3::types::PyList::new(py, row_values.drain(..))?
                    .into_any()
                    .unbind(),
            );
        }
        Ok(pyo3::types::PyList::new(py, rows)?.into_any().unbind())
    }
}

/// Load cell data from a spreadsheet file (.xlsx / .xlsm / .ods) into a new ``Vm``.
///
/// The VBA source code is **not** extracted from the file — pass it separately
/// to ``vm.run()``.
///
/// Parameters
/// ----------
/// path : str
///     Path to the spreadsheet file (.xlsx, .xlsm, or .ods).
/// sheet : str, optional
///     Sheet name to read. Defaults to the first sheet.
/// on_msgbox : str, optional
///     ``"skip"`` (default) or ``"error"``.
/// max_work_units : int, optional
///     Maximum conservative read-work budget. Defaults to 2 GiB-equivalent units.
/// timeout_ms : int, optional
///     Maximum workbook-read time in milliseconds.
/// cancellation : ReadCancellation, optional
///     Cooperative cancellation handle shared with another thread.
/// external_links : str, optional
///     ``"preserve"`` (default) keeps external-link parts for round-trip only;
///     ``"reject"`` fails closed; ``"drop"`` removes external-link parts on save.
#[cfg(feature = "python")]
#[pyfunction]
#[pyo3(signature = (path, sheet = None, on_msgbox = "skip", max_work_units = None, timeout_ms = None, cancellation = None, external_links = "preserve"))]
#[allow(clippy::too_many_arguments)]
fn load_workbook(
    path: &str,
    sheet: Option<&str>,
    on_msgbox: &str,
    max_work_units: Option<u64>,
    timeout_ms: Option<u64>,
    cancellation: Option<PyRef<'_, PyReadCancellation>>,
    external_links: &str,
) -> PyResult<PyVm> {
    contain_panic("loading workbook", || {
        let external_links = match external_links.to_ascii_lowercase().as_str() {
            "preserve" => reader::ExternalLinksPolicy::Preserve,
            "reject" => reader::ExternalLinksPolicy::Reject,
            "drop" => reader::ExternalLinksPolicy::Drop,
            _ => {
                return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                    "external_links must be 'preserve', 'reject', or 'drop'",
                ));
            }
        };
        let options = reader::ReadOptions {
            max_work_units: max_work_units.or(Some(reader::DEFAULT_READ_MAX_WORK_UNITS)),
            timeout_ms,
            cancellation: cancellation.map(|value| value.flag.clone()),
            external_links,
            limits: reader::ReadLimits::default(),
        };
        options
            .validate()
            .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        let workbook = reader::read_workbook_for_vm(path, &options)
            .map_err(PyErr::new::<pyo3::exceptions::PyIOError, _>)?;
        let sheets = workbook.sheets;

        if sheets.is_empty() {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "Workbook has no sheets",
            ));
        }

        let mut vm = Vm::new();
        vm.error_on_msgbox = on_msgbox == "error";
        vm.external_links_policy = external_links;
        vm.set_workbook_date1904(
            reader::xlsx_date1904_for_path(path)
                .map_err(PyErr::new::<pyo3::exceptions::PyIOError, _>)?,
        );
        vm.populate_from_loaded(sheets);
        vm.set_loaded_opaque_errors(workbook.opaque_errors);
        if reader::is_legacy_path(path) {
            vm.queue_loaded_number_formats_for_save();
        }
        vm.loaded_workbook_path = Some(path.to_string());
        vm.loaded_sheet_shells = workbook.sheet_shells;
        vm.set_loaded_outlines(workbook.sheet_outlines);
        vm.set_loaded_inline_rich_text(workbook.sheet_inline_rich);
        vm.load_sheet_code_names(path)
            .map_err(PyErr::new::<pyo3::exceptions::PyIOError, _>)?;
        vm.load_simple_defined_names(path)
            .map_err(PyErr::new::<pyo3::exceptions::PyIOError, _>)?;

        if let Some(s) = sheet {
            vm.set_active_sheet(&s.to_lowercase())
                .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
        }

        Ok(PyVm {
            inner: vm,
            timeout_ms: None,
            program_cache: None,
            last_termination_class: None,
            #[cfg(test)]
            program_parse_count: 0,
        })
    })
}

#[cfg(feature = "python")]
#[pyfunction]
fn hello() -> &'static str {
    "Hello from elixcee (Rust)!"
}

// ── save_workbook implementation ─────────────────────────────────────────────

/// Save all sheets in `vm` to a file. Supports `.xlsx` and `.ods`.
pub fn save_workbook(vm: &Vm, path: &str) -> Result<(), String> {
    save_workbook_impl(vm, path)
}

/// Save a headless batch result only after the generated workbook passes
/// elixcee's own reader roundtrip. This is the safe boundary for callers that
/// must not publish an artifact that the same runtime cannot reopen.
pub fn save_workbook_verified(vm: &Vm, path: &str) -> Result<(), String> {
    save_workbook_verified_impl(vm, path)
}

/// Save an XLSX without the final filesystem durability barrier. Intended for
/// disposable/cache outputs; durable callers should use [`save_workbook`].
pub fn save_workbook_fast(vm: &Vm, path: &str) -> Result<(), String> {
    save_workbook_impl_with_sync(vm, path, false)
}

/// Checks an ``.xlsx``/``.xlsm`` package for the structural problems that make
/// Excel offer to repair a file: missing parts or content types, dangling
/// relationships, malformed XML, invalid or duplicate sheet names, rows and
/// cells out of order, out-of-range shared-string and style indexes,
/// overlapping merges and tables, and worksheet elements out of schema order.
///
/// Returns a list of dicts with ``severity`` (``"error"`` or ``"warning"``),
/// ``part``, ``code`` and ``message``; an empty list means none of these
/// problems were found. Raises ``ValueError`` if the file is not a ZIP archive
/// and ``OSError`` if it cannot be read.
#[cfg(feature = "python")]
#[pyfunction]
#[pyo3(name = "validate")]
fn validate_workbook<'py>(py: Python<'py>, path: &str) -> PyResult<Vec<Bound<'py, PyDict>>> {
    if let Err(e) = std::fs::metadata(path) {
        return Err(PyErr::new::<pyo3::exceptions::PyOSError, _>(format!(
            "{path}: {e}"
        )));
    }
    let findings = py
        .detach(|| validate::validate_path(path))
        .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
    findings
        .into_iter()
        .map(|f| {
            let d = PyDict::new(py);
            d.set_item("severity", f.severity.as_str())?;
            d.set_item("part", f.part)?;
            d.set_item("code", f.code)?;
            d.set_item("message", f.message)?;
            Ok(d)
        })
        .collect()
}

/// Repairs a damaged ``.xlsx``/``.xlsm`` package and writes the result to
/// ``output`` (default: ``<name>.repaired.<ext>`` next to the input). The
/// input is never changed; an existing ``output`` is replaced only with
/// ``overwrite=True``.
///
/// Returns a dict: ``output`` (the path written), ``ok`` (no ``validate``
/// errors remain), ``errors_before`` (``None`` when the input was not even a
/// readable ZIP), ``errors``, ``actions`` (dicts with ``part``, ``code`` and
/// ``message`` for every change made) and ``remaining`` (``validate``
/// findings on the result). Raises ``ValueError`` when nothing could be
/// recovered or the output is the input, and ``OSError`` when a file cannot
/// be read or written.
#[cfg(feature = "python")]
#[pyfunction]
#[pyo3(name = "repair", signature = (path, output = None, overwrite = false))]
fn repair_workbook<'py>(
    py: Python<'py>,
    path: &str,
    output: Option<&str>,
    overwrite: bool,
) -> PyResult<Bound<'py, PyDict>> {
    if let Err(e) = std::fs::metadata(path) {
        return Err(PyErr::new::<pyo3::exceptions::PyOSError, _>(format!(
            "{path}: {e}"
        )));
    }
    let output = output
        .map(str::to_string)
        .unwrap_or_else(|| repair::default_output_path(path));
    let outcome = py
        .detach(|| repair::repair_path(path, &output, overwrite))
        .map_err(PyErr::new::<pyo3::exceptions::PyValueError, _>)?;
    let finding = |f: &validate::Finding| -> PyResult<Bound<'py, PyDict>> {
        let d = PyDict::new(py);
        d.set_item("severity", f.severity.as_str())?;
        d.set_item("part", &f.part)?;
        d.set_item("code", f.code)?;
        d.set_item("message", &f.message)?;
        Ok(d)
    };
    let actions = outcome
        .actions
        .iter()
        .map(|a| {
            let d = PyDict::new(py);
            d.set_item("part", &a.part)?;
            d.set_item("code", a.code)?;
            d.set_item("message", &a.message)?;
            Ok(d)
        })
        .collect::<PyResult<Vec<_>>>()?;
    let remaining = outcome
        .remaining
        .iter()
        .map(finding)
        .collect::<PyResult<Vec<_>>>()?;
    let errors = outcome.remaining_errors();
    let before = outcome.before.as_ref().map(|f| {
        f.iter()
            .filter(|f| f.severity == validate::Severity::Error)
            .count()
    });
    let result = PyDict::new(py);
    result.set_item("output", output)?;
    result.set_item("ok", errors == 0)?;
    result.set_item("errors_before", before)?;
    result.set_item("errors", errors)?;
    result.set_item("actions", actions)?;
    result.set_item("remaining", remaining)?;
    Ok(result)
}

#[cfg(feature = "python")]
#[pyfunction]
#[pyo3(signature = (path, sheet = None, include_row_numbers = false, max_rows = None, max_row_bytes = None, max_columns = None, timeout_ms = None, cancellation = None))]
#[allow(clippy::too_many_arguments)] // Public Python signature is append-only for compatibility.
fn open_stream(
    path: &str,
    sheet: Option<&str>,
    include_row_numbers: bool,
    max_rows: Option<usize>,
    max_row_bytes: Option<usize>,
    max_columns: Option<usize>,
    timeout_ms: Option<u64>,
    cancellation: Option<PyRef<'_, PyReadCancellation>>,
) -> PyResult<stream::PyStreamReader> {
    stream::stream_reader_from_path(
        path,
        sheet,
        include_row_numbers,
        max_rows,
        max_row_bytes,
        max_columns,
        timeout_ms,
        cancellation.map(|value| Arc::clone(&value.flag)),
    )
}

#[cfg(feature = "python")]
#[pyfunction]
#[pyo3(signature = (path, max_pending_bytes = None, max_rows = None, max_columns = None, *, sheet_name = None, column_widths = None, number_formats = None, header_bold = false, freeze_header = false, autofilter = false))]
#[allow(clippy::too_many_arguments)]
fn create_stream(
    path: &str,
    max_pending_bytes: Option<usize>,
    max_rows: Option<usize>,
    max_columns: Option<usize>,
    sheet_name: Option<String>,
    column_widths: Option<Vec<Option<f64>>>,
    number_formats: Option<Vec<Option<String>>>,
    header_bold: bool,
    freeze_header: bool,
    autofilter: bool,
) -> PyResult<stream::PyStreamWriter> {
    let format = stream::WriterFormat {
        sheet_name,
        column_widths,
        number_formats,
        header_bold,
        freeze_header,
        autofilter,
    };
    stream::stream_writer_from_path(path, max_pending_bytes, max_rows, max_columns, format)
}

/// Append-only output with separate per-row and cumulative work admission limits.
#[cfg(feature = "python")]
#[pyfunction]
#[pyo3(signature = (path, *, max_row_bytes = 16_777_216, max_work_bytes = 1_073_741_824, max_rows = 1_048_576, max_columns = 16_384, sheet_name = None, column_widths = None, number_formats = None, header_bold = false, freeze_header = false, autofilter = false))]
#[allow(clippy::too_many_arguments)]
fn create_stream_bounded(
    path: &str,
    max_row_bytes: usize,
    max_work_bytes: usize,
    max_rows: usize,
    max_columns: usize,
    sheet_name: Option<String>,
    column_widths: Option<Vec<Option<f64>>>,
    number_formats: Option<Vec<Option<String>>>,
    header_bold: bool,
    freeze_header: bool,
    autofilter: bool,
) -> PyResult<stream::PyStreamWriter> {
    let format = stream::WriterFormat {
        sheet_name,
        column_widths,
        number_formats,
        header_bold,
        freeze_header,
        autofilter,
    };
    stream::bounded_writer_from_path(
        path,
        max_row_bytes,
        max_work_bytes,
        max_rows,
        max_columns,
        format,
    )
}

fn save_workbook_impl(vm: &Vm, path: &str) -> Result<(), String> {
    save_workbook_impl_with_sync(vm, path, true)
}

fn save_workbook_impl_with_sync(vm: &Vm, path: &str, sync: bool) -> Result<(), String> {
    validate_output_extension(path)?;
    if path.to_lowercase().ends_with(".ods") {
        return save_ods_impl(vm, path);
    }
    save_xlsx_impl(vm, path, sync, false)
}

/// Save a batch output and require the package to be readable by elixcee's own
/// headless reader before publishing it. Ordinary saves retain their lower-overhead path.
fn save_workbook_verified_impl(vm: &Vm, path: &str) -> Result<(), String> {
    validate_output_extension(path)?;
    if path.to_lowercase().ends_with(".ods") {
        return save_ods_impl(vm, path);
    }
    save_xlsx_impl(vm, path, true, true)
}

/// Keep the file-format contract explicit: the writer must not silently emit
/// an XLSX payload under an unrelated extension.
fn validate_output_extension(path: &str) -> Result<(), String> {
    let supported = std::path::Path::new(path)
        .extension()
        .and_then(|extension| extension.to_str())
        .map(|extension| {
            extension.eq_ignore_ascii_case("xlsx")
                || extension.eq_ignore_ascii_case("xlsm")
                || extension.eq_ignore_ascii_case("ods")
        })
        .unwrap_or(false);
    if supported {
        Ok(())
    } else {
        Err("unsupported output extension; use .xlsx, .xlsm, or .ods".to_string())
    }
}

/// Refuse to follow an existing symbolic link anywhere in the output path.
/// Saving is a caller-authorized write, but silently following a link could
/// redirect that write outside the intended destination (including during an
/// in-place save). Missing paths are allowed; the writer creates them normally.
fn reject_symlink_output(path: &str) -> Result<(), String> {
    let mut current = std::path::PathBuf::new();
    let system_temp_dir = std::env::temp_dir();
    let canonical_system_temp_dir = system_temp_dir.canonicalize().ok();
    for component in std::path::Path::new(path).components() {
        current.push(component);
        match std::fs::symlink_metadata(&current) {
            Ok(metadata) if metadata.file_type().is_symlink() => {
                // macOS commonly exposes /tmp as a system-managed symlink to
                // /private/tmp (and /var as an alias for /private/var). These
                // are platform-managed aliases on the route to temp_dir(),
                // not caller-controlled redirects. Preserve normal temp-file
                // behavior while still rejecting every other path component.
                let is_standard_unix_temp_alias =
                    cfg!(unix) && current == std::path::Path::new("/tmp");
                let is_system_temp_alias = is_standard_unix_temp_alias
                    || (system_temp_dir.starts_with(&current)
                        && current
                            .canonicalize()
                            .ok()
                            .zip(canonical_system_temp_dir.as_ref())
                            .map(|(canonical_current, temp)| temp.starts_with(&canonical_current))
                            .unwrap_or(false));
                if !is_system_temp_alias {
                    return Err("refusing to overwrite a symbolic-link output path".to_string());
                }
            }
            Ok(_) => {}
            // Once a component is missing, no later component can be an
            // existing symlink in this output path; the writer will create it.
            Err(error) if error.kind() == std::io::ErrorKind::NotFound => return Ok(()),
            Err(error) => return Err(format!("cannot inspect output path: {error}")),
        }
    }
    Ok(())
}

/// Write an output artifact beside its destination and publish it with a
/// rename only after the complete byte stream has been flushed and synced.
/// Keeping the temporary file in the same directory preserves rename's
/// atomicity on platforms that support replacing an existing file atomically.
fn write_output_atomically(path: &str, data: &[u8]) -> Result<(), String> {
    use std::io::Write;

    let (temporary, write_result) = {
        let (temporary, mut file) = create_atomic_output_temp(path)?;
        let write_result = file
            .write_all(data)
            .and_then(|_| file.flush())
            .and_then(|_| file.sync_all());
        (temporary, write_result)
    }; // Close the file before cleanup or rename on native platforms.
    if let Err(error) = write_result {
        let _ = std::fs::remove_file(&temporary);
        return Err(format!("cannot write temporary output: {error}"));
    }
    publish_atomic_output(path, &temporary)
}

fn create_atomic_output_temp(path: &str) -> Result<(std::path::PathBuf, std::fs::File), String> {
    use std::fs::OpenOptions;

    reject_symlink_output(path)?;

    let output = std::path::Path::new(path);
    let parent = output.parent().unwrap_or_else(|| std::path::Path::new("."));
    let existing_permissions = match std::fs::symlink_metadata(output) {
        Ok(metadata) if metadata.file_type().is_file() => {
            if metadata.permissions().readonly() {
                return Err("refusing to overwrite a read-only output path".to_string());
            }
            Some(metadata.permissions())
        }
        _ => None,
    };
    let filename = output
        .file_name()
        .ok_or_else(|| "output path must name a file".to_string())?
        .to_string_lossy();
    let extension = output
        .extension()
        .and_then(|extension| extension.to_str())
        .unwrap_or("tmp");
    let prefix = format!(".{filename}.elixcee-tmp-{}", std::process::id());

    for attempt in 0..100u32 {
        let temporary = parent.join(format!("{prefix}-{attempt}.{extension}"));
        let mut options = OpenOptions::new();
        options.write(true).create_new(true);
        #[cfg(unix)]
        {
            use std::os::unix::fs::OpenOptionsExt;
            options.mode(0o600);
        }
        let file = match options.open(&temporary) {
            Ok(file) => file,
            Err(error) if error.kind() == std::io::ErrorKind::AlreadyExists => continue,
            Err(error) => return Err(format!("cannot create temporary output: {error}")),
        };

        if let Some(permissions) = existing_permissions.as_ref()
            && let Err(error) = file.set_permissions(permissions.clone())
        {
            let _ = std::fs::remove_file(&temporary);
            return Err(format!("cannot set temporary output permissions: {error}"));
        }
        return Ok((temporary, file));
    }

    Err("cannot allocate a unique temporary output path".to_string())
}

fn publish_atomic_output(path: &str, temporary: &std::path::Path) -> Result<(), String> {
    let output = std::path::Path::new(path);
    // std::fs::rename supports replacement on Windows too. Never delete the
    // destination first: failure must leave the original output intact.
    let result = reject_symlink_output(path)
        .and_then(|_| std::fs::rename(temporary, output).map_err(|error| error.to_string()));
    if let Err(error) = result {
        let _ = std::fs::remove_file(temporary);
        return Err(format!("cannot publish output: {error}"));
    }
    Ok(())
}

/// 0.10.0-D, slice D1: one worksheet's complete set of output identifiers, computed once
/// per save by `plan_worksheet_output` rather than independently re-derived at each of the
/// several places that used to compute `sheet{i+1}.xml`/`sheetId`/`r:id` on their own
/// (`build_xlsx_content_types`, `build_xlsx_workbook`, `build_xlsx_workbook_rels`, and the
/// per-sheet write loop in `save_xlsx_impl`).
///
/// `output_part_name` is the load-bearing field this slice exists for: an EXISTING sheet
/// (one with a `WorksheetOrigin.original_part_name`) keeps that exact part name regardless
/// of its position in this save's `<sheets>` order, rather than being renumbered to
/// `sheet{i+1}.xml` every time. This is what lets a worksheet-level `.rels` file — which
/// already survives keyed by its ORIGINAL part path via the generic passthrough mechanism,
/// untouched by this slice — land back next to the worksheet content it actually belongs
/// to, instead of the two silently drifting apart on any save where sheets aren't in
/// exactly their original left-to-right order. Restoring the `r:id` REFERENCE inside that
/// worksheet content (so `check_source_references()`'s `SOURCE_REFERENCE_LOSS` actually
/// clears) is 0.10.0-D's later slice D2, not this one — D1 only makes sure content and
/// `.rels` land at the same path again.
///
/// A NEW sheet (no origin) gets a freshly allocated `sheetN.xml` that can't collide with
/// any part name that ever existed in the source file, including a deleted sheet's — see
/// `plan_worksheet_output`'s own doc comment for why that matters even before deleted-sheet
/// part cleanup exists (that's a later D slice too).
struct WorksheetOutputPlan {
    sheet_key: String,
    display_name: String,
    sheet_id: String,
    /// Positional (`rId{1-based index in this save's sheet order}`) — unrelated to a
    /// sheet's origin identity, purely internal to this writer's own
    /// `workbook.xml`/`workbook.xml.rels` pair (see `build_xlsx_workbook`'s original doc
    /// comment on this point, predating this struct).
    workbook_rel_id: String,
    output_part_name: String,
    /// The sheet's own `_rels/sheetN.xml.rels` path, derived from `output_part_name`.
    /// `save_xlsx_impl`'s `rels_survived` check uses this to confirm the `.rels` actually
    /// made it into `passthrough` before splicing any relationship-backed element back —
    /// see `OpaqueWorksheetFragments::table_parts`'s doc comment.
    output_rels_name: String,
    /// Has a `WorksheetOrigin` with a real `original_part_name` — false for a sheet
    /// created purely in-VBA (`Sheets.Add`), which can never have relationship-backed
    /// content to restore. `D4` will also use this to decide whether a deleted sheet's
    /// exclusively-reachable target parts need cleaning up.
    is_existing: bool,
}

/// Extracts `N` from a `xl/worksheets/sheetN.xml`-shaped part name (any prefix that
/// literally matches this pattern; a non-standard worksheet part name, which ECMA-376
/// technically permits but no fixture in this repo has ever shown, simply doesn't
/// contribute a reserved number — safe, since `plan_worksheet_output`'s existing-sheet
/// path never re-derives a number from a name at all, only new-sheet allocation does).
fn parse_sheet_part_number(name: &str) -> Option<u32> {
    name.strip_prefix("xl/worksheets/sheet")?
        .strip_suffix(".xml")?
        .parse()
        .ok()
}

/// Same shape as `parse_sheet_part_number`, for `xl/tables/tableN.xml` (0.16.0-A3) —
/// `create_table`'s freshly-minted table parts must never collide with a number that
/// already exists in the source, mirroring the sheet-numbering policy's own "never reuse
/// a number that ever existed" rule (see `plan_worksheet_output`'s own doc comment).
fn parse_table_part_number(name: &str) -> Option<u32> {
    name.strip_prefix("xl/tables/table")?
        .strip_suffix(".xml")?
        .parse()
        .ok()
}

/// `part` -> its own `_rels/<file>.rels` sibling path, the fixed relative-path rule every
/// OOXML part's own `.rels` file follows (a `_rels` sibling directory of the part, named
/// `<part-filename>.rels`) -- a `.rels` file is never itself a relationship TARGET, it's
/// discovered by this naming convention. Used both for a worksheet's own output rels name
/// (0.10.0-D1) and, generically, by `deleted_sheet_prunable_parts`'s reachability walk
/// (0.10.0-D4) -- the name predates the second use but the logic needed no change.
fn part_rels_name(part_name: &str) -> String {
    match part_name.rsplit_once('/') {
        Some((dir, file)) => format!("{dir}/_rels/{file}.rels"),
        None => format!("_rels/{part_name}.rels"),
    }
}

/// Builds one `WorksheetOutputPlan` per sheet in `sheet_names` (this save's real order,
/// `Vm::sheet_order`). `reserved_part_numbers` is every `sheetN.xml` number that ever
/// existed in the source file (see `save_xlsx_impl`'s own doc comment on
/// `reserved_sheet_part_numbers` for why deleted sheets' numbers must be included too) —
/// empty for a from-scratch `Vm` or an `.ods` source, in which case a new sheet's number
/// is derived from surviving origins' own part names instead (there's no raw source file
/// to scan, but existing sheets can still have origins from an earlier load).
fn plan_worksheet_output(
    sheet_names: &[String],
    origins: &std::collections::HashMap<String, WorksheetOrigin>,
    reserved_part_numbers: &[u32],
) -> Vec<WorksheetOutputPlan> {
    let mut reserved: Vec<u32> = reserved_part_numbers.to_vec();
    if reserved.is_empty() {
        reserved.extend(
            origins
                .values()
                .filter_map(|o| o.original_part_name.as_deref())
                .filter_map(parse_sheet_part_number),
        );
    }
    let mut next_fresh_part_n = reserved.into_iter().max().unwrap_or(0);

    let max_original_id: u32 = sheet_names
        .iter()
        .filter_map(|name| origins.get(name))
        .filter_map(|o| o.original_sheet_id.as_deref())
        .filter_map(|id| id.parse::<u32>().ok())
        .max()
        .unwrap_or(0);
    let mut next_fresh_id = max_original_id;

    sheet_names
        .iter()
        .enumerate()
        .map(|(i, sheet_key)| {
            let origin = origins.get(sheet_key);
            let output_part_name = match origin.and_then(|o| o.original_part_name.clone()) {
                Some(part) => part,
                None => {
                    next_fresh_part_n += 1;
                    format!("xl/worksheets/sheet{next_fresh_part_n}.xml")
                }
            };
            let sheet_id = match origin.and_then(|o| o.original_sheet_id.clone()) {
                Some(id) => id,
                None => {
                    next_fresh_id += 1;
                    next_fresh_id.to_string()
                }
            };
            let display_name = origin
                .and_then(|o| o.original_display_name.clone())
                .unwrap_or_else(|| sheet_key.clone());
            WorksheetOutputPlan {
                sheet_key: sheet_key.clone(),
                display_name,
                sheet_id,
                workbook_rel_id: format!("rId{}", i + 1),
                output_rels_name: part_rels_name(&output_part_name),
                is_existing: origin.and_then(|o| o.original_part_name.as_ref()).is_some(),
                output_part_name,
            }
        })
        .collect()
}

/// The directory a `.rels` file's own relative `Target` attributes are resolved against
/// -- e.g. `"xl/worksheets/_rels/sheet1.xml.rels"` -> `"xl/worksheets/"`, `"_rels/.rels"`
/// (the package root's own rels, no owning part) -> `""`. Mirrors
/// `compat/oracle-excel-com/mechanical_check.py`'s `_rels_target_dir`.
fn rels_target_dir(rels_name: &str) -> &str {
    match rels_name.rfind("/_rels/") {
        Some(idx) => &rels_name[..idx + 1],
        None => "",
    }
}

/// One-hop internal relationship targets declared by the `.rels` part named `rels_name`,
/// resolved to normalized part paths. Empty if `rels_name` is absent from `raw_entries`
/// or not valid UTF-8. Doesn't filter `TargetMode="External"` (the raw
/// `reader::workbook_rels_decls` parse doesn't carry that attribute at all) -- harmless
/// here, same as in `carry_over_rels`'s existing use of the same parse: an external
/// target (a URL, not a part path) never matches any real `raw_entries` key, so it just
/// never affects set membership against real parts.
fn direct_rel_targets(
    raw_entries: &std::collections::HashMap<String, Vec<u8>>,
    rels_name: &str,
) -> std::collections::HashSet<String> {
    let Some(text) = raw_entries
        .get(rels_name)
        .and_then(|bytes| std::str::from_utf8(bytes).ok())
    else {
        return Default::default();
    };
    let base = rels_target_dir(rels_name);
    reader::workbook_rels_decls(text)
        .into_iter()
        .map(|(_, target)| normalize_part_path(&format!("{base}{target}")))
        .collect()
}

/// BFS over `raw_entries`' package relationship graph, starting from `roots` (each
/// reached via its own `part_rels_name()` sibling, per OPC convention). Returns every
/// part transitively reachable, INCLUDING the roots themselves and every `.rels` file
/// walked along the way -- a `.rels` file isn't a relationship target, but "belongs to"
/// the part that owns it for pruning purposes (see `deleted_sheet_prunable_parts`).
///
/// `exclude` is filtered at EVERY hop, not just the roots: a deleted sheet's own
/// worksheet part can be re-discovered via more than one path in the source's graph (its
/// own edge in `xl/_rels/workbook.xml.rels`, but also indirectly via `_rels/.rels` ->
/// `xl/workbook.xml` -> that same unfiltered `.rels`) -- filtering only the seed set
/// stops the first path but not the second, silently reintroducing the deleted sheet (and
/// everything reachable from it) as "reachable elsewhere". Mirrors
/// `compat/oracle-excel-com/mechanical_check.py`'s `_reachable_closure` exactly (verified
/// independently in Python before this was written -- see that file's Case N self-test,
/// which caught this exact bug first).
fn reachable_closure(
    raw_entries: &std::collections::HashMap<String, Vec<u8>>,
    roots: impl IntoIterator<Item = String>,
    exclude: &std::collections::HashSet<String>,
) -> std::collections::HashSet<String> {
    let mut seen: std::collections::HashSet<String> =
        roots.into_iter().filter(|p| !exclude.contains(p)).collect();
    let mut queue: Vec<String> = seen.iter().cloned().collect();
    while let Some(part) = queue.pop() {
        let rels_name = part_rels_name(&part);
        if raw_entries.contains_key(&rels_name) {
            seen.insert(rels_name.clone());
            for target in direct_rel_targets(raw_entries, &rels_name) {
                if exclude.contains(&target) || seen.contains(&target) {
                    continue;
                }
                seen.insert(target.clone());
                queue.push(target);
            }
        }
    }
    seen
}

/// 0.10.0-D4: the set of `raw_entries` part names that should be pruned from output
/// because they are reachable ONLY from a sheet no longer present in `sheet_order` --
/// computed purely from the source's own relationship graph, independent of anything
/// already decided about `passthrough`. Empty if no sheet was deleted.
///
/// A part reachable from a deleted sheet AND from anything else (a surviving sheet, or a
/// workbook-level relationship via `xl/_rels/workbook.xml.rels` or the root
/// `_rels/.rels`) is never included -- shared parts must survive regardless of how many
/// referencing sheets are gone. Closes ROADMAP.md Known gaps item 15: before this, a
/// deleted sheet's own `.rels` (and whatever it exclusively pointed at) survived as an
/// orphan, invisible to `mechanical_check.py`'s structural checks alone -- see
/// `compat/oracle-excel-com/mechanical_check.py`'s `check_deleted_sheet_cleanup`, the
/// dedicated checker written and self-test-verified before this function, per this
/// project's fixture/design-doc-recorded hard gate.
fn deleted_sheet_prunable_parts(
    raw_entries: &std::collections::HashMap<String, Vec<u8>>,
    worksheet_origins: &std::collections::HashMap<String, WorksheetOrigin>,
    sheet_order: &[String],
) -> std::collections::HashSet<String> {
    let deleted_parts: std::collections::HashSet<String> = worksheet_origins
        .iter()
        .filter(|(key, _)| !sheet_order.iter().any(|s| s == *key))
        .filter_map(|(_, origin)| origin.original_part_name.clone())
        .collect();
    if deleted_parts.is_empty() {
        return Default::default();
    }
    let surviving_parts: std::collections::HashSet<String> = worksheet_origins
        .iter()
        .filter(|(key, _)| sheet_order.iter().any(|s| s == *key))
        .filter_map(|(_, origin)| origin.original_part_name.clone())
        .collect();

    let mut elsewhere_roots: Vec<String> = surviving_parts.into_iter().collect();
    elsewhere_roots.extend(direct_rel_targets(
        raw_entries,
        "xl/_rels/workbook.xml.rels",
    ));
    elsewhere_roots.extend(direct_rel_targets(raw_entries, "_rels/.rels"));
    let reachable_elsewhere = reachable_closure(raw_entries, elsewhere_roots, &deleted_parts);

    let reachable_from_deleted = reachable_closure(
        raw_entries,
        deleted_parts.iter().cloned(),
        &Default::default(),
    );

    reachable_from_deleted
        .difference(&reachable_elsewhere)
        .filter(|p| raw_entries.contains_key(p.as_str()))
        .cloned()
        .collect()
}

/// Parts this writer always regenerates from `Vm` state — everything else read
/// from a passthrough source is copied through byte-for-byte (Milestone: safe
/// round-trip). Pattern-matched rather than checking against `sheet{i+1}.xml`
/// for `i in 0..sheet_names.len()`: a real workbook can have non-sequential
/// worksheet part names (e.g. sheets deleted, leaving `sheet2.xml`/
/// `sheet3.xml` as survivors) — keying exclusion off *this writer's own*
/// sequential naming would leave such a stale original part sitting alongside
/// the freshly-regenerated `sheet1.xml`. See `docs/xlsx-architecture.md`.
fn is_writer_owned_part(name: &str) -> bool {
    matches!(
        name,
        "[Content_Types].xml"
            | "_rels/.rels"
            | "xl/workbook.xml"
            | "xl/_rels/workbook.xml.rels"
            | "xl/sharedStrings.xml"
            | "xl/styles.xml"
    ) || (name.starts_with("xl/worksheets/")
        && name.ends_with(".xml")
        && !name["xl/worksheets/".len()..].contains('/'))
}

/// Returns whether a source package contains relationship-backed chart/drawing or
/// pivot content whose references this writer cannot yet rewrite after a structural
/// edit. Failing before the temporary output is created is intentionally conservative:
/// silently dropping an owner element would leave the user's edit looking successful
/// while changing the workbook's visible objects.
fn has_unrewritable_structural_ooxml_refs(
    raw_entries: &std::collections::HashMap<String, Vec<u8>>,
    allow_sheet_rename: bool,
) -> bool {
    let has_drawing_owner = raw_entries.iter().any(|(name, bytes)| {
        name.starts_with("xl/worksheets/")
            && name.ends_with(".xml")
            && (bytes.windows(b"<drawing".len()).any(|w| w == b"<drawing")
                || bytes
                    .windows(b"<legacyDrawing".len())
                    .any(|w| w == b"<legacyDrawing"))
    });
    let has_pivot_owner = raw_entries.get("xl/workbook.xml").is_some_and(|bytes| {
        bytes
            .windows(b"<pivotCaches".len())
            .any(|w| w == b"<pivotCaches")
    });
    let has_chart_or_pivot_relationship = raw_entries.iter().any(|(name, bytes)| {
        name.ends_with(".rels")
            && (bytes.windows(b"/chart".len()).any(|w| w == b"/chart")
                || bytes.windows(b"/pivot".len()).any(|w| w == b"/pivot"))
    });
    (has_pivot_owner && !allow_sheet_rename)
        || (has_drawing_owner && has_chart_or_pivot_relationship && !allow_sheet_rename)
}

/// Rewrites sheet-qualified references in chart `<c:f>` formula elements while
/// leaving every other chart XML byte untouched. An unparseable formula is
/// rejected rather than text-spliced heuristically.
fn rewrite_chart_sheet_refs(
    xml: &str,
    renames: &std::collections::HashMap<String, String>,
) -> Result<String, String> {
    if renames.is_empty() {
        return Ok(xml.to_string());
    }
    let mut out = String::with_capacity(xml.len());
    let mut cursor = 0;
    while let Some(open_rel) = xml[cursor..].find("<c:f>") {
        let open = cursor + open_rel;
        out.push_str(&xml[cursor..open + "<c:f>".len()]);
        let content_start = open + "<c:f>".len();
        let close_rel = xml[content_start..]
            .find("</c:f>")
            .ok_or_else(|| "chart formula element is unterminated".to_string())?;
        let close = content_start + close_rel;
        let mut formula = xml[content_start..close].to_string();
        for (old_key, new_name) in renames {
            if let Some(rewritten) =
                crate::formula::rename_sheet_references(&format!("={formula}"), old_key, new_name)?
            {
                formula = rewritten;
            }
        }
        out.push_str(&formula);
        out.push_str("</c:f>");
        cursor = close + "</c:f>".len();
    }
    out.push_str(&xml[cursor..]);
    Ok(out)
}

fn render_chart_title(text: &str) -> String {
    format!(
        "<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:pPr><a:defRPr/></a:pPr><a:r><a:t>{}</a:t></a:r></a:p></c:rich></c:tx></c:title>",
        xml_escape(text)
    )
}

fn chart_cache_value(value: &Variant) -> String {
    match value {
        Variant::Integer(value) => value.to_string(),
        Variant::Float(value) => value.to_string(),
        Variant::Str(value) => value.clone().into(),
        Variant::Boolean(value) => value.to_string(),
        Variant::Date(value) => value.to_string(),
        Variant::Error(value) => value.as_str().to_string(),
        Variant::Empty | Variant::Null => String::new(),
        Variant::Array(_) | Variant::VbaArray(_) | Variant::Record(_) => String::new(),
    }
}

fn chart_numeric_cache_value(value: &Variant) -> String {
    match value {
        Variant::Integer(value) => value.to_string(),
        Variant::Float(value) => value.to_string(),
        Variant::Boolean(value) => if *value { "1" } else { "0" }.to_string(),
        Variant::Date(value) => value.to_string(),
        Variant::Str(_)
        | Variant::Error(_)
        | Variant::Empty
        | Variant::Null
        | Variant::Array(_)
        | Variant::VbaArray(_)
        | Variant::Record(_) => String::new(),
    }
}

fn render_chart_cache(values: &[Variant], numeric: bool) -> String {
    let points = values
        .iter()
        .enumerate()
        .filter_map(|(index, value)| {
            let rendered = if numeric {
                chart_numeric_cache_value(value)
            } else {
                chart_cache_value(value)
            };
            // Excel omits a point for a blank (or, in a number cache, non-numeric)
            // cell; an empty `<c:v/>` in a numCache makes Excel repair the file.
            if rendered.is_empty() {
                return None;
            }
            Some(format!(
                "<c:pt idx=\"{index}\"><c:v>{}</c:v></c:pt>",
                xml_escape(&rendered)
            ))
        })
        .collect::<String>();
    let body = format!("<c:ptCount val=\"{}\"/>{points}", values.len());
    if numeric {
        format!("<c:numCache><c:formatCode>General</c:formatCode>{body}</c:numCache>")
    } else {
        format!("<c:strCache>{body}</c:strCache>")
    }
}

fn render_chart_reference(formula: &str, values: &[Variant], numeric: bool) -> String {
    let cache = render_chart_cache(values, numeric);
    if numeric {
        format!(
            "<c:numRef><c:f>{}</c:f>{cache}</c:numRef>",
            xml_escape(formula)
        )
    } else {
        format!(
            "<c:strRef><c:f>{}</c:f>{cache}</c:strRef>",
            xml_escape(formula)
        )
    }
}

fn render_created_chart_xml(chart: &vm::ChartCreation, chart_index: usize) -> String {
    let title = chart
        .title
        .as_deref()
        .map(render_chart_title)
        .unwrap_or_else(|| "<c:autoTitleDeleted val=\"1\"/>".to_string());
    let kind = chart.chart_type.as_str();
    let options = &chart.options;
    let scatter = kind == "scatter";
    let mut series = String::new();
    let marker = if kind == "line" {
        "<c:marker><c:symbol val=\"none\"/></c:marker>"
    } else {
        ""
    };
    let category_axis_id = 10_000 + chart_index * 2;
    let value_axis_id = category_axis_id + 1;
    let mut append_series = |index: usize,
                             categories: &str,
                             values: &str,
                             name: Option<&str>,
                             category_cache: &[Variant],
                             value_cache: &[Variant]| {
        let series_name = match name {
            Some(text) if text.starts_with('=') => format!(
                "<c:tx><c:strRef><c:f>{}</c:f></c:strRef></c:tx>",
                xml_escape(&text[1..])
            ),
            Some(text) => format!("<c:tx><c:v>{}</c:v></c:tx>", xml_escape(text)),
            None => "<c:tx><c:v>Series 1</c:v></c:tx>".to_string(),
        };
        // Literal colors: a workbook created here has no theme part.
        let color = ["4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47"][index % 6];
        let fill = format!("<a:solidFill><a:srgbClr val=\"{color}\"/></a:solidFill>");
        let series_shape = match kind {
            "bar" => format!(
                "<c:spPr>{fill}<a:ln><a:noFill/></a:ln></c:spPr><c:invertIfNegative val=\"0\"/>"
            ),
            "area" => format!("<c:spPr>{fill}</c:spPr>"),
            // Markers only, as openpyxl's default scatter chart looks in Excel.
            "scatter" => format!(
                "<c:spPr><a:ln><a:noFill/></a:ln></c:spPr><c:marker><c:symbol val=\"circle\"/><c:spPr>{fill}</c:spPr></c:marker>"
            ),
            "pie" | "doughnut" => String::new(),
            _ => format!("<c:spPr><a:ln w=\"28575\">{fill}</a:ln></c:spPr>"),
        };
        let value_ref = render_chart_reference(values, value_cache, true);
        let data = if scatter {
            let x = if categories.is_empty() {
                String::new()
            } else {
                format!(
                    "<c:xVal>{}</c:xVal>",
                    render_chart_reference(categories, category_cache, true)
                )
            };
            format!("{x}<c:yVal>{value_ref}</c:yVal>")
        } else if categories.is_empty() {
            format!("<c:val>{value_ref}</c:val>")
        } else {
            format!(
                "<c:cat>{}</c:cat><c:val>{value_ref}</c:val>",
                render_chart_reference(categories, category_cache, false)
            )
        };
        series.push_str(&format!(
            "<c:ser><c:idx val=\"{index}\"/><c:order val=\"{index}\"/>{series_name}{series_shape}{marker}{data}</c:ser>",
        ));
    };
    append_series(
        0,
        &chart.categories,
        &chart.values,
        chart.first_title.as_deref(),
        &chart.category_cache,
        &chart.value_cache,
    );
    for (index, extra) in chart.additional_series.iter().enumerate() {
        append_series(
            index + 1,
            &extra.categories,
            &extra.values,
            extra.title.as_deref(),
            &extra.category_cache,
            &extra.value_cache,
        );
    }
    let grouping = options.grouping.as_deref();
    let overlap = if grouping.is_some() { 100 } else { 0 };
    let ids = format!("<c:axId val=\"{category_axis_id}\"/><c:axId val=\"{value_axis_id}\"/>");
    let plot_chart = match kind {
        "bar" => format!(
            "<c:barChart><c:barDir val=\"{}\"/><c:grouping val=\"{}\"/><c:varyColors val=\"0\"/>{series}<c:gapWidth val=\"150\"/><c:overlap val=\"{overlap}\"/>{ids}</c:barChart>",
            if options.horizontal { "bar" } else { "col" },
            grouping.unwrap_or("clustered"),
        ),
        "area" => format!(
            "<c:areaChart><c:grouping val=\"{}\"/>{series}{ids}</c:areaChart>",
            grouping.unwrap_or("standard")
        ),
        "pie" => format!("<c:pieChart><c:varyColors val=\"1\"/>{series}</c:pieChart>"),
        "doughnut" => format!(
            "<c:doughnutChart><c:varyColors val=\"1\"/>{series}<c:firstSliceAng val=\"0\"/><c:holeSize val=\"50\"/></c:doughnutChart>"
        ),
        "scatter" => format!(
            "<c:scatterChart><c:scatterStyle val=\"lineMarker\"/><c:varyColors val=\"0\"/>{series}{ids}</c:scatterChart>"
        ),
        "radar" => format!(
            "<c:radarChart><c:radarStyle val=\"marker\"/><c:varyColors val=\"0\"/>{series}{ids}</c:radarChart>"
        ),
        _ => format!(
            "<c:lineChart><c:grouping val=\"{}\"/><c:varyColors val=\"0\"/>{series}{ids}</c:lineChart>",
            grouping.unwrap_or("standard")
        ),
    };
    let axis = |tag: &str, id: usize, cross: usize, position: &str, title: &Option<String>| {
        let title = title.as_deref().map(render_chart_title).unwrap_or_default();
        let gridlines = if id == value_axis_id {
            "<c:majorGridlines/>"
        } else {
            ""
        };
        format!(
            "<c:{tag}><c:axId val=\"{id}\"/><c:scaling><c:orientation val=\"minMax\"/></c:scaling><c:delete val=\"0\"/><c:axPos val=\"{position}\"/>{gridlines}{title}<c:tickLblPos val=\"nextTo\"/><c:crossAx val=\"{cross}\"/><c:crosses val=\"autoZero\"/></c:{tag}>"
        )
    };
    let axes = if matches!(kind, "pie" | "doughnut") {
        String::new()
    } else {
        let (x_position, y_position) = if options.horizontal {
            ("l", "b")
        } else {
            ("b", "l")
        };
        axis(
            if scatter { "valAx" } else { "catAx" },
            category_axis_id,
            value_axis_id,
            x_position,
            &options.x_title,
        ) + &axis(
            "valAx",
            value_axis_id,
            category_axis_id,
            y_position,
            &options.y_title,
        )
    };
    let legend = options
        .legend
        .as_deref()
        .map(|position| {
            format!("<c:legend><c:legendPos val=\"{position}\"/><c:overlay val=\"0\"/></c:legend>")
        })
        .unwrap_or_default();
    format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><c:chart>{title}<c:plotArea><c:layout/>{plot_chart}{axes}</c:plotArea>{legend}<c:plotVisOnly val=\"1\"/><c:dispBlanksAs val=\"gap\"/></c:chart></c:chartSpace>"
    )
}

/// A `oneCellAnchor` graphic frame for a chart added by sheet.
fn sheet_chart_anchor_xml(chart: &vm::ChartCreation, shape_id: u32, rid: u32) -> String {
    let (cx, cy) = chart.options.size_emu;
    format!(
        concat!(
            "<xdr:oneCellAnchor xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" ",
            "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" ",
            "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">",
            "<xdr:from><xdr:col>{col}</xdr:col><xdr:colOff>0</xdr:colOff>",
            "<xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>",
            "<xdr:ext cx=\"{cx}\" cy=\"{cy}\"/>",
            "<xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr>",
            "<xdr:cNvPr id=\"{id}\" name=\"Chart {id}\"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>",
            "<xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm>",
            "<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\">",
            "<c:chart xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" r:id=\"rId{rid}\"/>",
            "</a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor>"
        ),
        col = chart.from_col - 1,
        row = chart.from_row - 1,
        cx = cx,
        cy = cy,
        id = shape_id,
        rid = rid,
    )
}

fn append_created_chart_to_drawing(
    xml: &str,
    relationship_id: &str,
    chart_part: &str,
    chart: &vm::ChartCreation,
    chart_index: usize,
) -> Result<String, String> {
    let from_row = chart.from_row - 1;
    let from_col = chart.from_col - 1;
    let to_row = chart.to_row;
    let to_col = chart.to_col;
    let name = format!("elixcee chart {chart_part}");
    let anchor = format!(
        "<xdr:twoCellAnchor><xdr:from><xdr:col>{from_col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{from_row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>{to_col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{to_row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr><xdr:cNvPr id=\"{}\" name=\"{}\"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm><a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"><c:chart xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"{}\"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>",
        10_000 + chart_index,
        xml_escape(&name),
        xml_escape(relationship_id),
    );
    let pos = xml
        .rfind("</xdr:wsDr>")
        .ok_or_else(|| "drawing part is missing </xdr:wsDr>".to_string())?;
    let mut output = xml.to_string();
    output.insert_str(pos, &anchor);
    Ok(output)
}

fn append_created_chart_relationship(
    xml: &str,
    relationship_id: &str,
    chart_part: &str,
) -> Result<String, String> {
    if reader::relationship_ids(xml)
        .iter()
        .any(|id| id == relationship_id)
    {
        return Err(format!(
            "drawing relationship id already exists: {relationship_id}"
        ));
    }
    if xml.contains(&format!(
        "Target=\"../{}\"",
        chart_part.strip_prefix("xl/").unwrap_or(chart_part)
    )) {
        return Err(format!(
            "drawing relationship target already exists: {chart_part}"
        ));
    }
    let target = chart_part.strip_prefix("xl/").unwrap_or(chart_part);
    let rel = format!(
        "<Relationship Id=\"{}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart\" Target=\"../{}\"/>",
        xml_escape(relationship_id),
        xml_escape(target),
    );
    let pos = xml
        .rfind("</Relationships>")
        .ok_or_else(|| "drawing relationships are missing </Relationships>".to_string())?;
    let mut output = xml.to_string();
    output.insert_str(pos, &rel);
    Ok(output)
}

/// A created chart uses no chart style or color parts. It used to point at
/// `style1.xml`/`colors1.xml`, which a workbook without an Excel-authored
/// chart does not have, and which belong to another chart when it does.
fn render_created_chart_relationships() -> String {
    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"/>".to_string()
}

/// Rewrite one or more existing chart series' category/value formulas without
/// touching the surrounding chart XML. Series indexes are zero-based and are
/// counted by `<c:ser>` order. Missing series or missing references are hard
/// errors; silently adding a partial series would produce a misleading chart.
fn rewrite_chart_series_formulas(
    xml: &str,
    edits: &std::collections::HashMap<usize, vm::ChartSeriesEdit>,
) -> Result<String, String> {
    fn next_series_open(xml: &str, cursor: usize) -> Option<usize> {
        let exact = xml[cursor..].find("<c:ser>").map(|offset| cursor + offset);
        let attributed = xml[cursor..].find("<c:ser ").map(|offset| cursor + offset);
        match (exact, attributed) {
            (Some(left), Some(right)) => Some(left.min(right)),
            (Some(position), None) | (None, Some(position)) => Some(position),
            (None, None) => None,
        }
    }

    fn replace_reference(
        series: &mut String,
        container: &str,
        formula: &str,
    ) -> Result<(), String> {
        let open = series
            .find(container)
            .ok_or_else(|| format!("chart series is missing {container} reference"))?;
        let content_start = open + container.len();
        let closing = match container {
            "<c:tx>" => "</c:tx>",
            "<c:cat>" => "</c:cat>",
            "<c:val>" => "</c:val>",
            _ => return Err(format!("unsupported chart container {container}")),
        };
        let close_rel = series[content_start..]
            .find(closing)
            .ok_or_else(|| format!("chart series {container} reference is unterminated"))?;
        let close = content_start + close_rel;
        let fragment = &series[content_start..close];
        let formula_open = fragment
            .find("<c:f>")
            .ok_or_else(|| format!("chart series {container} reference is missing <c:f>"))?;
        let value_start = content_start + formula_open + "<c:f>".len();
        let value_end_rel = series[value_start..]
            .find("</c:f>")
            .ok_or_else(|| "chart series formula element is unterminated".to_string())?;
        let value_end = value_start + value_end_rel;
        series.replace_range(value_start..value_end, &xml_escape(formula));
        Ok(())
    }

    fn replace_marker_attr(
        series: &mut String,
        element: &str,
        value: &str,
        missing_message: &str,
    ) -> Result<(), String> {
        let element_open = series
            .find(element)
            .ok_or_else(|| "chart series marker is missing".to_string())?;
        let tag_end = series[element_open..]
            .find('>')
            .map(|offset| element_open + offset)
            .ok_or_else(|| "chart series marker symbol is unterminated".to_string())?;
        let tag = &series[element_open..=tag_end];
        let value_start = tag
            .find("val=\"")
            .map(|offset| element_open + offset + "val=\"".len())
            .ok_or_else(|| missing_message.to_string())?;
        let value_end = series[value_start..]
            .find('\"')
            .map(|offset| value_start + offset)
            .ok_or_else(|| "chart series marker symbol is unterminated".to_string())?;
        series.replace_range(value_start..value_end, value);
        Ok(())
    }

    let mut out = xml.to_string();
    for (&series_index, edit) in edits {
        let mut cursor = 0;
        let mut selected = None;
        for current in 0..=series_index {
            let open = next_series_open(&out, cursor)
                .ok_or_else(|| format!("chart series index {series_index} is out of range"))?;
            let close_rel = out[open..]
                .find("</c:ser>")
                .ok_or_else(|| "chart series element is unterminated".to_string())?;
            let close = open + close_rel + "</c:ser>".len();
            if current == series_index {
                selected = Some((open, close));
                break;
            }
            cursor = close;
        }
        let (open, close) = selected.expect("series selection loop always selects its index");
        let mut series = out[open..close].to_string();
        if let Some(formula) = edit.name.as_deref() {
            replace_reference(&mut series, "<c:tx>", formula)?;
        }
        if let Some(formula) = edit.categories.as_deref() {
            replace_reference(&mut series, "<c:cat>", formula)?;
        }
        if let Some(formula) = edit.values.as_deref() {
            replace_reference(&mut series, "<c:val>", formula)?;
        }
        if let Some(symbol) = edit.marker_symbol.as_deref() {
            replace_marker_attr(
                &mut series,
                "<c:symbol",
                symbol,
                "chart marker symbol is missing val",
            )?;
        }
        if let Some(size) = edit.marker_size {
            replace_marker_attr(
                &mut series,
                "<c:size",
                &size.to_string(),
                "chart marker size is missing val",
            )?;
        }
        if let Some(smooth) = edit.smooth {
            replace_marker_attr(
                &mut series,
                "<c:smooth",
                if smooth { "1" } else { "0" },
                "chart series smooth is missing val",
            )?;
        }
        if let Some(enabled) = edit.invert_if_negative {
            replace_marker_attr(
                &mut series,
                "<c:invertIfNegative",
                if enabled { "1" } else { "0" },
                "chart series invert-if-negative is missing val",
            )?;
        }
        if let Some(deleted) = edit.deleted {
            replace_marker_attr(
                &mut series,
                "<c:delete",
                if deleted { "1" } else { "0" },
                "chart series delete is missing val",
            )?;
        }
        out.replace_range(open..close, &series);
    }
    Ok(out)
}

/// Rewrite the existing solid RGB line color for selected chart series. The
/// series and its `<c:spPr>/<a:ln>/<a:solidFill>/<a:srgbClr>` chain must exist;
/// theme, gradient, and missing style data are rejected to avoid silently
/// changing chart appearance in an unsupported way.
fn rewrite_chart_series_line_colors(
    xml: &str,
    edits: &std::collections::HashMap<usize, String>,
) -> Result<String, String> {
    fn next_series_open(xml: &str, cursor: usize) -> Option<usize> {
        let exact = xml[cursor..].find("<c:ser>").map(|offset| cursor + offset);
        let attributed = xml[cursor..].find("<c:ser ").map(|offset| cursor + offset);
        match (exact, attributed) {
            (Some(left), Some(right)) => Some(left.min(right)),
            (Some(position), None) | (None, Some(position)) => Some(position),
            (None, None) => None,
        }
    }

    let mut ordered: Vec<_> = edits.iter().collect();
    ordered.sort_by_key(|(index, _)| std::cmp::Reverse(**index));
    let mut out = xml.to_string();
    for (&series_index, color) in ordered {
        let mut cursor = 0;
        let mut selected = None;
        for current in 0..=series_index {
            let open = next_series_open(&out, cursor)
                .ok_or_else(|| format!("chart series index {series_index} is out of range"))?;
            let close_rel = out[open..]
                .find("</c:ser>")
                .ok_or_else(|| "chart series element is unterminated".to_string())?;
            let close = open + close_rel + "</c:ser>".len();
            if current == series_index {
                selected = Some((open, close));
                break;
            }
            cursor = close;
        }
        let (open, close) = selected.expect("series selection loop always selects its index");
        let series = &out[open..close];
        let sp_pr = series
            .find("<c:spPr")
            .ok_or_else(|| "chart series is missing <c:spPr>".to_string())?;
        let sp_pr_end = sp_pr
            + series[sp_pr..]
                .find('>')
                .ok_or_else(|| "chart series <c:spPr> is unterminated".to_string())?;
        let sp_pr_close = series[sp_pr_end..]
            .find("</c:spPr>")
            .map(|offset| sp_pr_end + offset)
            .ok_or_else(|| "chart series <c:spPr> is unterminated".to_string())?;
        let sp_pr_body = &series[sp_pr_end..sp_pr_close];
        let line = sp_pr_body
            .find("<a:ln")
            .ok_or_else(|| "chart series is missing <a:ln>".to_string())?;
        let line_end = line
            + sp_pr_body[line..]
                .find("</a:ln>")
                .ok_or_else(|| "chart series <a:ln> is unterminated".to_string())?;
        let line_body = &sp_pr_body[line..line_end];
        let solid = line_body
            .find("<a:solidFill")
            .ok_or_else(|| "chart series line is missing <a:solidFill>".to_string())?;
        let color_rel = line_body[solid..]
            .find("<a:srgbClr")
            .ok_or_else(|| "chart series line is missing <a:srgbClr>".to_string())?;
        let color_start = sp_pr_end + line + solid + color_rel;
        let tag_end = color_start
            + series[color_start..]
                .find('>')
                .ok_or_else(|| "chart series RGB color is unterminated".to_string())?;
        let tag = &series[color_start..=tag_end];
        let attr_rel = tag
            .find("val=")
            .ok_or_else(|| "chart series RGB color is missing val".to_string())?;
        let value_start = open + color_start + attr_rel + "val=".len();
        let quote = out.as_bytes()[value_start];
        if quote != b'"' && quote != b'\'' {
            return Err("chart series RGB color val attribute is malformed".to_string());
        }
        let value_end = out[value_start + 1..]
            .find(quote as char)
            .map(|rel| value_start + 1 + rel)
            .ok_or_else(|| "chart series RGB color val attribute is unterminated".to_string())?;
        out.replace_range(value_start + 1..value_end, color);
    }
    Ok(out)
}

/// Rewrite the existing solid RGB fill color for selected chart series. Only
/// literal RGB fills are accepted; theme and gradient fills remain opaque.
fn rewrite_chart_series_fill_colors(
    xml: &str,
    edits: &std::collections::HashMap<usize, String>,
) -> Result<String, String> {
    fn next_series_open(xml: &str, cursor: usize) -> Option<usize> {
        let exact = xml[cursor..].find("<c:ser>").map(|offset| cursor + offset);
        let attributed = xml[cursor..].find("<c:ser ").map(|offset| cursor + offset);
        match (exact, attributed) {
            (Some(left), Some(right)) => Some(left.min(right)),
            (Some(position), None) | (None, Some(position)) => Some(position),
            (None, None) => None,
        }
    }

    let mut ordered: Vec<_> = edits.iter().collect();
    ordered.sort_by_key(|(index, _)| std::cmp::Reverse(**index));
    let mut out = xml.to_string();
    for (&series_index, color) in ordered {
        let mut cursor = 0;
        let mut selected = None;
        for current in 0..=series_index {
            let open = next_series_open(&out, cursor)
                .ok_or_else(|| format!("chart series index {series_index} is out of range"))?;
            let close_rel = out[open..]
                .find("</c:ser>")
                .ok_or_else(|| "chart series element is unterminated".to_string())?;
            let close = open + close_rel + "</c:ser>".len();
            if current == series_index {
                selected = Some((open, close));
                break;
            }
            cursor = close;
        }
        let (open, close) = selected.expect("series selection loop always selects its index");
        let series = &out[open..close];
        let sp_pr = series
            .find("<c:spPr")
            .ok_or_else(|| "chart series is missing <c:spPr>".to_string())?;
        let sp_pr_end = sp_pr
            + series[sp_pr..]
                .find('>')
                .ok_or_else(|| "chart series <c:spPr> is unterminated".to_string())?;
        let sp_pr_close = series[sp_pr_end..]
            .find("</c:spPr>")
            .map(|offset| sp_pr_end + offset)
            .ok_or_else(|| "chart series <c:spPr> is unterminated".to_string())?;
        let body = &series[sp_pr_end..sp_pr_close];
        let color_start = sp_pr_end
            + body
                .find("<a:solidFill")
                .ok_or_else(|| "chart series fill is missing <a:solidFill>".to_string())?;
        let color_start = color_start
            + series[color_start..]
                .find("<a:srgbClr")
                .ok_or_else(|| "chart series fill is missing <a:srgbClr>".to_string())?;
        let tag_end = color_start
            + series[color_start..]
                .find('>')
                .ok_or_else(|| "chart series fill RGB color is unterminated".to_string())?;
        let tag = &series[color_start..=tag_end];
        let attr_rel = tag
            .find("val=")
            .ok_or_else(|| "chart series fill RGB color is missing val".to_string())?;
        let value_start = open + color_start + attr_rel + "val=".len();
        let quote = out.as_bytes()[value_start];
        if quote != b'"' && quote != b'\'' {
            return Err("chart series fill RGB color val attribute is malformed".to_string());
        }
        let value_end = out[value_start + 1..]
            .find(quote as char)
            .map(|rel| value_start + 1 + rel)
            .ok_or_else(|| {
                "chart series fill RGB color val attribute is unterminated".to_string()
            })?;
        out.replace_range(value_start + 1..value_end, color);
    }
    Ok(out)
}

/// Rewrite cached points for selected chart series. The existing cache kind
/// (`strCache` or `numCache`) is preserved; when absent, it is inferred from
/// the reference kind. Only point count and values change, keeping formula
/// references and all surrounding chart XML opaque.
fn rewrite_chart_series_caches(
    xml: &str,
    edits: &std::collections::HashMap<usize, vm::ChartSeriesEdit>,
) -> Result<String, String> {
    fn next_series_open(xml: &str, cursor: usize) -> Option<usize> {
        let exact = xml[cursor..].find("<c:ser>").map(|offset| cursor + offset);
        let attributed = xml[cursor..].find("<c:ser ").map(|offset| cursor + offset);
        match (exact, attributed) {
            (Some(left), Some(right)) => Some(left.min(right)),
            (Some(position), None) | (None, Some(position)) => Some(position),
            (None, None) => None,
        }
    }

    fn replace_cache(series: &str, container: &str, values: &[String]) -> Result<String, String> {
        let container_open = series
            .find(container)
            .ok_or_else(|| format!("chart series is missing {container} reference"))?;
        let body_start = container_open + container.len();
        let container_close = series[body_start..]
            .find("</c:cat>")
            .or_else(|| series[body_start..].find("</c:val>"))
            .map(|offset| body_start + offset)
            .ok_or_else(|| "chart series cache container is unterminated".to_string())?;
        let body = &series[body_start..container_close];
        let cache_kind = if body.contains("<c:strCache") {
            Some(("<c:strCache", "strCache", "</c:strRef>"))
        } else if body.contains("<c:numCache") {
            Some(("<c:numCache", "numCache", "</c:numRef>"))
        } else if body.contains("<c:strRef") {
            Some(("<c:strCache", "strCache", "</c:strRef>"))
        } else if body.contains("<c:numRef") {
            Some(("<c:numCache", "numCache", "</c:numRef>"))
        } else {
            None
        };
        let (cache_open, cache_name, ref_close_tag) = cache_kind
            .ok_or_else(|| "chart series reference is missing a cacheable formula".to_string())?;
        let point_values = || {
            values
                .iter()
                .enumerate()
                // a blank (or, in a number cache, non-numeric) cell has no point,
                // as in Excel's own caches
                .filter(|(_, value)| {
                    !value.is_empty()
                        && (cache_name != "numCache" || value.trim().parse::<f64>().is_ok())
                })
                .map(|(index, value)| {
                    format!(
                        "<c:pt idx=\"{index}\"><c:v>{}</c:v></c:pt>",
                        xml_escape(value)
                    )
                })
                .collect::<String>()
        };
        if !body.contains(cache_open) {
            let insert_at = body
                .find(ref_close_tag)
                .ok_or_else(|| "chart series reference is unterminated".to_string())?;
            let cache = format!(
                "<c:{cache_name}><c:ptCount val=\"{}\"/>{}</c:{cache_name}>",
                values.len(),
                point_values()
            );
            let mut new_body = String::with_capacity(body.len() + cache.len());
            new_body.push_str(&body[..insert_at]);
            new_body.push_str(&cache);
            new_body.push_str(&body[insert_at..]);
            let mut out = String::with_capacity(series.len() + cache.len());
            out.push_str(&series[..body_start]);
            out.push_str(&new_body);
            out.push_str(&series[container_close..]);
            return Ok(out);
        }
        let (cache_open, cache_close_tag) = if body.contains("<c:strCache") {
            ("<c:strCache", "</c:strCache>")
        } else if body.contains("<c:numCache") {
            ("<c:numCache", "</c:numCache>")
        } else {
            return Err(format!("chart series {container} is missing a cache"));
        };
        let cache_start = body
            .find(cache_open)
            .ok_or_else(|| format!("chart series {container} cache is missing"))?;
        let cache_tag_end = body[cache_start..]
            .find('>')
            .map(|offset| cache_start + offset + 1)
            .ok_or_else(|| "chart series cache is unterminated".to_string())?;
        let cache_tag = &body[cache_start..cache_tag_end];
        if cache_tag.trim_end().ends_with("/>") {
            let opening_tag = cache_tag
                .trim_end()
                .strip_suffix("/>")
                .expect("checked self-closing cache tag")
                .to_string()
                + ">";
            let expanded = format!(
                "{opening_tag}<c:ptCount val=\"{}\"/>{}</c:{cache_name}>",
                values.len(),
                point_values()
            );
            let mut new_body = String::with_capacity(body.len() + expanded.len());
            new_body.push_str(&body[..cache_start]);
            new_body.push_str(&expanded);
            new_body.push_str(&body[cache_tag_end..]);
            let mut out = String::with_capacity(series.len() + expanded.len());
            out.push_str(&series[..body_start]);
            out.push_str(&new_body);
            out.push_str(&series[container_close..]);
            return Ok(out);
        }
        let cache_end = body[cache_tag_end..]
            .find(cache_close_tag)
            .map(|offset| cache_tag_end + offset)
            .ok_or_else(|| "chart series cache is unterminated".to_string())?;
        let cache_body = &body[cache_tag_end..cache_end];
        let (count_start, count_end, count_tag) =
            if let Some(count_start) = cache_body.find("<c:ptCount") {
                let count_end = cache_body[count_start..]
                    .find('>')
                    .map(|offset| count_start + offset + 1)
                    .ok_or_else(|| "chart series ptCount is unterminated".to_string())?;
                (
                    count_start,
                    count_end,
                    reader::with_attr(
                        &cache_body[count_start..count_end],
                        "val",
                        &values.len().to_string(),
                    ),
                )
            } else {
                (0, 0, format!("<c:ptCount val=\"{}\"/>", values.len()))
            };
        let points = point_values();
        let mut new_cache_body = String::with_capacity(cache_body.len() + points.len());
        new_cache_body.push_str(&cache_body[..count_start]);
        new_cache_body.push_str(&count_tag);
        new_cache_body.push_str(&points);
        new_cache_body.push_str(if count_end == 0 {
            cache_body
        } else {
            &cache_body[count_end..]
        });

        let mut new_body = String::with_capacity(body.len() + points.len());
        new_body.push_str(&body[..cache_tag_end]);
        new_body.push_str(&new_cache_body);
        new_body.push_str(&body[cache_end..]);

        let mut out = String::with_capacity(series.len() + points.len());
        out.push_str(&series[..body_start]);
        out.push_str(&new_body);
        out.push_str(&series[container_close..]);
        Ok(out)
    }

    fn selected_series(xml: &str, series_index: usize) -> Result<(usize, usize), String> {
        let mut cursor = 0;
        for current in 0..=series_index {
            let open = next_series_open(xml, cursor)
                .ok_or_else(|| format!("chart series index {series_index} is out of range"))?;
            let close_rel = xml[open..]
                .find("</c:ser>")
                .ok_or_else(|| "chart series element is unterminated".to_string())?;
            let close = open + close_rel + "</c:ser>".len();
            if current == series_index {
                return Ok((open, close));
            }
            cursor = close;
        }
        unreachable!()
    }

    let mut ordered: Vec<_> = edits.iter().collect();
    ordered.sort_by_key(|(index, _)| std::cmp::Reverse(**index));
    let mut out = xml.to_string();
    for (&series_index, edit) in ordered {
        let (open, close) = selected_series(&out, series_index)?;
        let mut series = out[open..close].to_string();
        if let Some(values) = edit.category_cache.as_ref() {
            series = replace_cache(&series, "<c:cat>", values)?;
        }
        if let Some(values) = edit.value_cache.as_ref() {
            series = replace_cache(&series, "<c:val>", values)?;
        }
        out.replace_range(open..close, &series);
    }
    Ok(out)
}

/// Rewrites only the first text run in the first `<c:title>` element. The
/// surrounding title formatting and all chart XML outside that text node are
/// kept byte-for-byte unchanged.
fn rewrite_chart_title(xml: &str, text: &str) -> Result<String, String> {
    let title_start = xml.find("<c:title").filter(|&position| {
        xml.as_bytes()
            .get(position + b"<c:title".len())
            .is_some_and(|byte| *byte == b'>' || byte.is_ascii_whitespace())
    });
    let Some(title_start) = title_start else {
        let plot_area = xml
            .find("<c:plotArea")
            .filter(|&position| {
                xml.as_bytes()
                    .get(position + b"<c:plotArea".len())
                    .is_some_and(|byte| *byte == b'>' || byte.is_ascii_whitespace())
            })
            .ok_or_else(|| {
                "chart title element is missing and plotArea is unavailable".to_string()
            })?;
        let title = render_chart_title(text);
        let mut out = String::with_capacity(xml.len() + title.len());
        out.push_str(&xml[..plot_area]);
        out.push_str(&title);
        out.push_str(&xml[plot_area..]);
        return Ok(out);
    };
    let title_open_end = xml[title_start..]
        .find('>')
        .map(|offset| title_start + offset + 1)
        .ok_or_else(|| "chart title element is unterminated".to_string())?;
    let title_end = xml[title_open_end..]
        .find("</c:title>")
        .map(|offset| title_open_end + offset)
        .ok_or_else(|| "chart title element is unterminated".to_string())?;
    let body = &xml[title_open_end..title_end];
    let text_open = body
        .find("<a:t>")
        .ok_or_else(|| "chart title text element is missing".to_string())?;
    let text_start = text_open + "<a:t>".len();
    let text_end = body[text_start..]
        .find("</a:t>")
        .map(|offset| text_start + offset)
        .ok_or_else(|| "chart title text element is unterminated".to_string())?;
    let mut out = String::with_capacity(xml.len() + text.len());
    out.push_str(&xml[..title_open_end]);
    out.push_str(&body[..text_start]);
    out.push_str(&xml_escape(text));
    out.push_str(&body[text_end..]);
    out.push_str(&xml[title_end..]);
    Ok(out)
}

/// Rewrite the required `val` attribute of the first chart legend-position
/// element, preserving the remainder of the chart XML.
fn rewrite_chart_legend_position(xml: &str, position: &str) -> Result<String, String> {
    let open = xml.find("<c:legendPos").filter(|&position| {
        xml.as_bytes()
            .get(position + b"<c:legendPos".len())
            .is_some_and(|byte| *byte == b'>' || byte.is_ascii_whitespace())
    });
    let Some(open) = open else {
        let plot_area = xml
            .find("<c:plotArea")
            .filter(|&position| {
                xml.as_bytes()
                    .get(position + b"<c:plotArea".len())
                    .is_some_and(|byte| *byte == b'>' || byte.is_ascii_whitespace())
            })
            .ok_or_else(|| {
                "chart legend position element is missing and plotArea is unavailable".to_string()
            })?;
        let legend = format!("<c:legend><c:legendPos val=\"{position}\"/><c:layout/></c:legend>");
        let mut out = String::with_capacity(xml.len() + legend.len());
        out.push_str(&xml[..plot_area]);
        out.push_str(&legend);
        out.push_str(&xml[plot_area..]);
        return Ok(out);
    };
    let end = xml[open..]
        .find('>')
        .map(|offset| open + offset + 1)
        .ok_or_else(|| "chart legend position element is unterminated".to_string())?;
    let tag = &xml[open..end];
    let val = "val=";
    let attr = tag
        .find(val)
        .ok_or_else(|| "chart legend position is missing val attribute".to_string())?;
    let value_start = attr + val.len();
    let quote = tag.as_bytes()[value_start];
    if quote != b'"' && quote != b'\'' {
        return Err("chart legend position val attribute is malformed".to_string());
    }
    let value_end = tag[value_start + 1..]
        .find(quote as char)
        .map(|offset| value_start + 1 + offset)
        .ok_or_else(|| "chart legend position val attribute is unterminated".to_string())?;
    let mut replacement = tag.to_string();
    replacement.replace_range(value_start + 1..value_end, position);
    let mut out = String::with_capacity(xml.len());
    out.push_str(&xml[..open]);
    out.push_str(&replacement);
    out.push_str(&xml[end..]);
    Ok(out)
}

/// Rewrites or adds the first legend's `overlay` flag, preserving its other
/// children and the rest of the chart XML.
fn rewrite_chart_legend_overlay(xml: &str, overlay: bool) -> Result<String, String> {
    let legend_open = xml.find("<c:legend").filter(|&position| {
        xml.as_bytes()
            .get(position + b"<c:legend".len())
            .is_some_and(|byte| *byte == b'>' || byte.is_ascii_whitespace())
    });
    let Some(legend_open) = legend_open else {
        return Err("chart legend overlay requires an existing legend".to_string());
    };
    let legend_end = legend_open
        + xml[legend_open..]
            .find("</c:legend>")
            .ok_or_else(|| "chart legend element is unterminated".to_string())?
        + "</c:legend>".len();
    let fragment = &xml[legend_open..legend_end];
    let value = if overlay { "1" } else { "0" };
    let rewritten = if let Some(open_rel) = fragment.find("<c:overlay") {
        let open = open_rel;
        let end = open
            + fragment[open..]
                .find('>')
                .ok_or_else(|| "chart legend overlay element is unterminated".to_string())?
            + 1;
        let tag = &fragment[open..end];
        let attr = tag
            .find("val=")
            .ok_or_else(|| "chart legend overlay is missing val attribute".to_string())?;
        let value_start = attr + "val=".len();
        let quote = tag.as_bytes()[value_start];
        if quote != b'"' && quote != b'\'' {
            return Err("chart legend overlay val attribute is malformed".to_string());
        }
        let value_end = tag[value_start + 1..]
            .find(quote as char)
            .map(|offset| value_start + 1 + offset)
            .ok_or_else(|| "chart legend overlay val attribute is unterminated".to_string())?;
        let mut replacement = tag.to_string();
        replacement.replace_range(value_start + 1..value_end, value);
        let mut out = fragment.to_string();
        out.replace_range(open..end, &replacement);
        out
    } else {
        let close = fragment
            .rfind("</c:legend>")
            .ok_or_else(|| "chart legend element is malformed".to_string())?;
        let tag = format!("<c:overlay val=\"{value}\"/>");
        let mut out = String::with_capacity(fragment.len() + tag.len());
        out.push_str(&fragment[..close]);
        out.push_str(&tag);
        out.push_str(&fragment[close..]);
        out
    };
    let mut out = xml.to_string();
    out.replace_range(legend_open..legend_end, &rewritten);
    Ok(out)
}

/// Schema order of the `Group_DLbls` children of `CT_DLbls` (ECMA-376
/// Part 1, 21.2.2.49). Excel validates chart parts strictly, so a child
/// inserted out of order -- or written as an attribute, which `CT_DLbls`
/// does not define -- is either ignored or triggers repair on open.
const DLBLS_CHILD_ORDER: [&str; 13] = [
    "numFmt",
    "spPr",
    "txPr",
    "dLblPos",
    "showLegendKey",
    "showVal",
    "showCatName",
    "showSerName",
    "showPercent",
    "showBubbleSize",
    "separator",
    "showLeaderLines",
    "leaderLines",
];

/// Finds `<c:{name}` in `body` at or after `from`, requiring a tag boundary
/// so `<c:dLbl` never matches `<c:dLbls` and `<c:showVal` never matches a
/// longer name.
fn find_chart_child(body: &str, from: usize, name: &str) -> Option<usize> {
    let needle = format!("<c:{name}");
    let mut cursor = from;
    while let Some(rel) = body[cursor..].find(&needle) {
        let open = cursor + rel;
        if body
            .as_bytes()
            .get(open + needle.len())
            .is_some_and(|byte| matches!(byte, b'>' | b'/') || byte.is_ascii_whitespace())
        {
            return Some(open);
        }
        cursor = open + needle.len();
    }
    None
}

/// Replaces (or inserts in schema order) one `Group_DLbls` child of the first
/// `<c:dLbls>` element. Per-point `<c:dLbl>` overrides precede the group and
/// carry their own copies of the same child names, so the search starts after
/// the last of them and they are preserved untouched.
fn set_chart_data_labels_child(xml: &str, name: &str, element: &str) -> Result<String, String> {
    let open = find_chart_child(xml, 0, "dLbls")
        .ok_or_else(|| "chart data-labels element is missing".to_string())?;
    let open_end = xml[open..]
        .find('>')
        .map(|offset| open + offset + 1)
        .ok_or_else(|| "chart data-labels element is unterminated".to_string())?;
    if xml[..open_end].ends_with("/>") {
        let mut out = xml.to_string();
        out.replace_range(open_end - 2..open_end, &format!(">{element}</c:dLbls>"));
        return Ok(out);
    }
    let close = xml[open_end..]
        .find("</c:dLbls>")
        .map(|offset| open_end + offset)
        .ok_or_else(|| "chart data-labels element is malformed".to_string())?;
    let body = &xml[open_end..close];
    let group_start = body
        .rfind("</c:dLbl>")
        .map_or(0, |at| at + "</c:dLbl>".len());

    let mut rewritten = body.to_string();
    if let Some(child) = find_chart_child(body, group_start, name) {
        let tag_end = body[child..]
            .find('>')
            .map(|offset| child + offset + 1)
            .ok_or_else(|| format!("chart data-label {name} is unterminated"))?;
        let child_end = if body[..tag_end].ends_with("/>") {
            tag_end
        } else {
            let closing = format!("</c:{name}>");
            body[tag_end..]
                .find(&closing)
                .map(|offset| tag_end + offset + closing.len())
                .ok_or_else(|| format!("chart data-label {name} is unterminated"))?
        };
        rewritten.replace_range(child..child_end, element);
    } else {
        let rank = DLBLS_CHILD_ORDER
            .iter()
            .position(|candidate| *candidate == name)
            .ok_or_else(|| format!("{name} is not a chart data-labels child"))?;
        let insert_at = DLBLS_CHILD_ORDER[rank + 1..]
            .iter()
            .chain(std::iter::once(&"extLst"))
            .filter_map(|later| find_chart_child(body, group_start, later))
            .min()
            .unwrap_or(body.len());
        rewritten.insert_str(insert_at, element);
    }
    let mut out = xml.to_string();
    out.replace_range(open_end..close, &rewritten);
    Ok(out)
}

/// Sets one boolean `Group_DLbls` child (`showVal`, `showCatName`, ...) of
/// the first chart data-labels element.
fn rewrite_chart_data_labels_flag(
    xml: &str,
    attribute: &str,
    enabled: bool,
) -> Result<String, String> {
    let value = if enabled { "1" } else { "0" };
    set_chart_data_labels_child(xml, attribute, &format!("<c:{attribute} val=\"{value}\"/>"))
}

fn rewrite_chart_data_labels_show_value(xml: &str, show_value: bool) -> Result<String, String> {
    rewrite_chart_data_labels_flag(xml, "showVal", show_value)
}

/// Rewrites or adds the first chart data-labels position element.
fn rewrite_chart_data_labels_position(xml: &str, position: &str) -> Result<String, String> {
    if !matches!(
        position,
        "bestFit" | "b" | "ctr" | "inBase" | "inEnd" | "l" | "outEnd" | "r" | "t"
    ) {
        return Err("chart data-label position is outside the OOXML vocabulary".to_string());
    }
    set_chart_data_labels_child(xml, "dLblPos", &format!("<c:dLblPos val=\"{position}\"/>"))
}

/// Rewrites or adds the first chart data-label number format. The format is
/// written with `sourceLinked="0"`, since an explicit format is by definition
/// no longer linked to the source cells.
fn rewrite_chart_data_labels_number_format(
    xml: &str,
    number_format: &str,
) -> Result<String, String> {
    if number_format.is_empty()
        || number_format.len() > 4096
        || number_format.chars().any(|c| c.is_control())
    {
        return Err("chart data-label number format is invalid".to_string());
    }
    set_chart_data_labels_child(
        xml,
        "numFmt",
        &format!(
            "<c:numFmt formatCode=\"{}\" sourceLinked=\"0\"/>",
            xml_escape(number_format)
        ),
    )
}

/// Rewrites or adds the first chart data-label separator. `c:separator` is an
/// `xsd:string` element, so the text is element content, not a `val`.
fn rewrite_chart_data_labels_separator(xml: &str, separator: &str) -> Result<String, String> {
    if separator.is_empty() || separator.len() > 1024 || separator.chars().any(|c| c.is_control()) {
        return Err("chart data-label separator is invalid".to_string());
    }
    set_chart_data_labels_child(
        xml,
        "separator",
        &format!("<c:separator>{}</c:separator>", xml_escape(separator)),
    )
}

/// Rewrites or adds the chart-space style number while preserving all other
/// chart XML, including series, titles, legends, and extension content.
fn rewrite_chart_style(xml: &str, style: u32) -> Result<String, String> {
    if !(1..=48).contains(&style) {
        return Err("chart style must be in the range 1..=48".to_string());
    }
    let open = xml.find("<c:style").filter(|&position| {
        xml.as_bytes()
            .get(position + b"<c:style".len())
            .is_some_and(|byte| *byte == b'>' || byte.is_ascii_whitespace())
    });
    if let Some(open) = open {
        let end = xml[open..]
            .find('>')
            .map(|offset| open + offset + 1)
            .ok_or_else(|| "chart style element is unterminated".to_string())?;
        let tag = &xml[open..end];
        let attr = tag
            .find("val=")
            .ok_or_else(|| "chart style is missing val attribute".to_string())?;
        let value_start = attr + "val=".len();
        let quote = tag.as_bytes()[value_start];
        if quote != b'"' && quote != b'\'' {
            return Err("chart style val attribute is malformed".to_string());
        }
        let value_end = tag[value_start + 1..]
            .find(quote as char)
            .map(|offset| value_start + 1 + offset)
            .ok_or_else(|| "chart style val attribute is unterminated".to_string())?;
        let mut replacement = tag.to_string();
        replacement.replace_range(value_start + 1..value_end, &style.to_string());
        let mut out = String::with_capacity(xml.len());
        out.push_str(&xml[..open]);
        out.push_str(&replacement);
        out.push_str(&xml[end..]);
        return Ok(out);
    }
    let chart = [xml.find("<c:chart>"), xml.find("<c:chart ")]
        .into_iter()
        .flatten()
        .min()
        .ok_or_else(|| "chart style element is missing and chart is unavailable".to_string())?;
    let style_tag = format!("<c:style val=\"{style}\"/>");
    let mut out = String::with_capacity(xml.len() + style_tag.len());
    out.push_str(&xml[..chart]);
    out.push_str(&style_tag);
    out.push_str(&xml[chart..]);
    Ok(out)
}

/// Rewrites the first text run of one existing chart axis title. Axis index is
/// zero-based across the chart's cat/val/date/ser axes in document order.
fn rewrite_chart_axis_titles(
    xml: &str,
    edits: &std::collections::HashMap<usize, String>,
) -> Result<String, String> {
    let axis_names = ["catAx", "valAx", "dateAx", "serAx"];
    let mut axes = Vec::new();
    for name in axis_names {
        let mut cursor = 0;
        let open_tag = format!("<c:{name}");
        let close_tag = format!("</c:{name}>");
        while let Some(rel) = xml[cursor..].find(&open_tag) {
            let open = cursor + rel;
            if xml
                .as_bytes()
                .get(open + open_tag.len())
                .is_some_and(|byte| *byte == b'>' || byte.is_ascii_whitespace())
            {
                let close = open
                    + xml[open..]
                        .find(&close_tag)
                        .ok_or_else(|| format!("chart {name} element is unterminated"))?
                    + close_tag.len();
                axes.push((open, close));
            }
            cursor = open + open_tag.len();
        }
    }
    axes.sort_by_key(|(open, _)| *open);
    let mut ordered: Vec<_> = edits.iter().collect();
    ordered.sort_by_key(|(index, _)| std::cmp::Reverse(**index));
    let mut out = xml.to_string();
    for (&axis_index, text) in ordered {
        let (open, close) = axes
            .get(axis_index)
            .copied()
            .ok_or_else(|| format!("chart axis index {axis_index} is out of range"))?;
        let fragment = &out[open..close];
        let rewritten = if fragment.contains("<c:title") {
            rewrite_chart_title(fragment, text)?
        } else {
            let title = render_chart_title(text);
            let insertion = [
                fragment.find("<c:numFmt"),
                fragment.find("<c:majorTickMark"),
                fragment.find("<c:minorTickMark"),
                fragment.find("<c:tickLblPos"),
                fragment.find("<c:crossAx"),
                fragment.rfind("</c:"),
            ]
            .into_iter()
            .flatten()
            .min()
            .ok_or_else(|| format!("chart axis index {axis_index} is malformed"))?;
            let mut added = String::with_capacity(fragment.len() + title.len());
            added.push_str(&fragment[..insertion]);
            added.push_str(&title);
            added.push_str(&fragment[insertion..]);
            added
        };
        out.replace_range(open..close, &rewritten);
    }
    Ok(out)
}

/// Rewrite selected two-cell drawing anchors while preserving shape XML,
/// relationship IDs, and all extension content. Public VM coordinates have
/// already been validated as 1-based; OOXML markers are zero-based.
fn rewrite_drawing_anchors(
    xml: &str,
    edits: &std::collections::HashMap<usize, vm::DrawingAnchorEdit>,
) -> Result<String, String> {
    fn next_anchor_open(xml: &str, cursor: usize) -> Option<usize> {
        let exact = xml[cursor..]
            .find("<xdr:twoCellAnchor>")
            .map(|offset| cursor + offset);
        let attributed = xml[cursor..]
            .find("<xdr:twoCellAnchor ")
            .map(|offset| cursor + offset);
        match (exact, attributed) {
            (Some(left), Some(right)) => Some(left.min(right)),
            (Some(position), None) | (None, Some(position)) => Some(position),
            (None, None) => None,
        }
    }

    fn replace_child_text(fragment: &str, element: &str, value: &str) -> Result<String, String> {
        let open = fragment
            .find(element)
            .ok_or_else(|| format!("drawing anchor is missing {element}"))?;
        let content_start = open + element.len();
        let closing = element.replace('<', "</");
        let close = content_start
            + fragment[content_start..]
                .find(&closing)
                .ok_or_else(|| format!("drawing anchor {element} is unterminated"))?;
        let mut out = String::with_capacity(fragment.len() + value.len());
        out.push_str(&fragment[..content_start]);
        out.push_str(value);
        out.push_str(&fragment[close..]);
        Ok(out)
    }

    fn replace_marker(anchor: &str, marker: &str, row: u32, col: u32) -> Result<String, String> {
        let open = anchor
            .find(marker)
            .ok_or_else(|| format!("drawing anchor is missing {marker}"))?;
        let content_start = open + marker.len();
        let closing = marker.replace('<', "</");
        let close = content_start
            + anchor[content_start..]
                .find(&closing)
                .ok_or_else(|| format!("drawing anchor {marker} is unterminated"))?;
        let marker_body = &anchor[content_start..close];
        let marker_body = replace_child_text(marker_body, "<xdr:col>", &col.to_string())?;
        let marker_body = replace_child_text(&marker_body, "<xdr:row>", &row.to_string())?;
        let mut out = String::with_capacity(anchor.len());
        out.push_str(&anchor[..content_start]);
        out.push_str(&marker_body);
        out.push_str(&anchor[close..]);
        Ok(out)
    }

    let mut ordered: Vec<_> = edits.iter().collect();
    ordered.sort_by_key(|(index, _)| std::cmp::Reverse(**index));
    let mut out = xml.to_string();
    for (&anchor_index, edit) in ordered {
        let mut cursor = 0;
        let mut selected = None;
        for current in 0..=anchor_index {
            let open = next_anchor_open(&out, cursor)
                .ok_or_else(|| format!("drawing anchor index {anchor_index} is out of range"))?;
            let close_rel = out[open..]
                .find("</xdr:twoCellAnchor>")
                .ok_or_else(|| "drawing twoCellAnchor is unterminated".to_string())?;
            let close = open + close_rel + "</xdr:twoCellAnchor>".len();
            if current == anchor_index {
                selected = Some((open, close));
                break;
            }
            cursor = close;
        }
        let (open, close) = selected.expect("anchor selection loop always selects its index");
        let anchor = &out[open..close];
        let anchor = replace_marker(anchor, "<xdr:from>", edit.from_row - 1, edit.from_col - 1)?;
        let anchor = replace_marker(&anchor, "<xdr:to>", edit.to_row - 1, edit.to_col - 1)?;
        out.replace_range(open..close, &anchor);
    }
    Ok(out)
}

/// Rewrites only the selected drawing anchor's non-visual shape name.
fn rewrite_drawing_shape_attribute(
    xml: &str,
    edits: &std::collections::HashMap<usize, String>,
    attribute: &str,
) -> Result<String, String> {
    let mut ordered: Vec<_> = edits.iter().collect();
    ordered.sort_by_key(|(index, _)| std::cmp::Reverse(**index));
    let mut out = xml.to_string();
    for (&anchor_index, name) in ordered {
        let mut cursor = 0;
        let mut selected = None;
        for current in 0..=anchor_index {
            let candidates = [
                ("<xdr:twoCellAnchor>", "</xdr:twoCellAnchor>"),
                ("<xdr:twoCellAnchor ", "</xdr:twoCellAnchor>"),
                ("<xdr:oneCellAnchor>", "</xdr:oneCellAnchor>"),
                ("<xdr:oneCellAnchor ", "</xdr:oneCellAnchor>"),
                ("<xdr:absoluteAnchor>", "</xdr:absoluteAnchor>"),
                ("<xdr:absoluteAnchor ", "</xdr:absoluteAnchor>"),
            ];
            let (open, closing) = candidates
                .iter()
                .filter_map(|(opening, closing)| {
                    out[cursor..]
                        .find(opening)
                        .map(|offset| (cursor + offset, *closing))
                })
                .min_by_key(|(position, _)| *position)
                .ok_or_else(|| format!("drawing anchor index {anchor_index} is out of range"))?;
            let close_rel = out[open..]
                .find(closing)
                .ok_or_else(|| "drawing anchor is unterminated".to_string())?;
            let close = open + close_rel + closing.len();
            if current == anchor_index {
                selected = Some((open, close));
                break;
            }
            cursor = close;
        }
        let (open, close) = selected.expect("anchor selection loop always selects its index");
        let anchor = &out[open..close];
        let c_nv_pr = anchor
            .find("<xdr:cNvPr")
            .ok_or_else(|| "drawing anchor is missing <xdr:cNvPr>".to_string())?;
        let tag_end = c_nv_pr
            + anchor[c_nv_pr..]
                .find('>')
                .ok_or_else(|| "drawing cNvPr element is unterminated".to_string())?;
        let mut tag = anchor[c_nv_pr..=tag_end].to_string();
        let attr = format!("{attribute}=");
        if let Some(attr_rel) = tag.find(&attr) {
            let value_start = attr_rel + attr.len();
            let quote = tag.as_bytes()[value_start];
            if quote != b'"' && quote != b'\'' {
                return Err(format!("drawing cNvPr {attribute} attribute is malformed"));
            }
            let value_end = tag[value_start + 1..]
                .find(quote as char)
                .map(|rel| value_start + 1 + rel)
                .ok_or_else(|| format!("drawing cNvPr {attribute} attribute is unterminated"))?;
            tag.replace_range(value_start + 1..value_end, &xml_escape(name));
        } else if matches!(attribute, "descr" | "title" | "hidden") {
            let insert_at = tag
                .rfind("/>")
                .or_else(|| tag.rfind('>'))
                .ok_or_else(|| "drawing cNvPr element is malformed".to_string())?;
            tag.insert_str(insert_at, &format!(" {attribute}=\"{}\"", xml_escape(name)));
        } else {
            return Err(format!("drawing cNvPr is missing {attribute} attribute"));
        }
        let mut replacement = anchor.to_string();
        replacement.replace_range(c_nv_pr..=tag_end, &tag);
        out.replace_range(open..close, &replacement);
    }
    Ok(out)
}

/// Rewrites only existing DrawingML text runs in selected anchors. This is
/// deliberately limited to existing `<a:t>` content so shape structure and
/// unrelated rich-text runs remain opaque and unchanged.
fn rewrite_drawing_shape_text(
    xml: &str,
    edits: &std::collections::HashMap<usize, String>,
) -> Result<String, String> {
    let indexed = edits
        .iter()
        .map(|(&anchor_index, text)| ((anchor_index, 0), text.clone()))
        .collect();
    rewrite_drawing_shape_text_runs(xml, &indexed)
}

fn rewrite_drawing_shape_text_runs(
    xml: &str,
    edits: &std::collections::HashMap<(usize, usize), String>,
) -> Result<String, String> {
    let mut ordered: Vec<_> = edits.iter().collect();
    ordered.sort_by_key(|((anchor_index, run_index), _)| {
        std::cmp::Reverse((*anchor_index, *run_index))
    });
    let mut out = xml.to_string();
    for (&(anchor_index, run_index), text) in ordered {
        let mut cursor = 0;
        let mut selected = None;
        for current in 0..=anchor_index {
            let candidates = [
                ("<xdr:twoCellAnchor>", "</xdr:twoCellAnchor>"),
                ("<xdr:twoCellAnchor ", "</xdr:twoCellAnchor>"),
                ("<xdr:oneCellAnchor>", "</xdr:oneCellAnchor>"),
                ("<xdr:oneCellAnchor ", "</xdr:oneCellAnchor>"),
                ("<xdr:absoluteAnchor>", "</xdr:absoluteAnchor>"),
                ("<xdr:absoluteAnchor ", "</xdr:absoluteAnchor>"),
            ];
            let (open, closing) = candidates
                .iter()
                .filter_map(|(opening, closing)| {
                    out[cursor..]
                        .find(opening)
                        .map(|offset| (cursor + offset, *closing))
                })
                .min_by_key(|(position, _)| *position)
                .ok_or_else(|| format!("drawing anchor index {anchor_index} is out of range"))?;
            let close_rel = out[open..]
                .find(closing)
                .ok_or_else(|| "drawing anchor is unterminated".to_string())?;
            let close = open + close_rel + closing.len();
            if current == anchor_index {
                selected = Some((open, close));
                break;
            }
            cursor = close;
        }
        let (open, close) = selected.expect("anchor selection loop always selects its index");
        let anchor = &out[open..close];
        let mut text_open = None;
        let mut search_from = 0;
        for _ in 0..=run_index {
            let relative = anchor[search_from..].find("<a:t>").ok_or_else(|| {
                format!("drawing shape text run index {run_index} is out of range")
            })?;
            let absolute = search_from + relative;
            text_open = Some(absolute);
            search_from = absolute + "<a:t>".len();
        }
        let text_open = text_open.expect("text run selection loop always selects its index");
        let content_start = text_open + "<a:t>".len();
        let content_end = content_start
            + anchor[content_start..]
                .find("</a:t>")
                .ok_or_else(|| "drawing shape text run is unterminated".to_string())?;
        let mut replacement = anchor.to_string();
        replacement.replace_range(content_start..content_end, &xml_escape(text));
        out.replace_range(open..close, &replacement);
    }
    Ok(out)
}

/// Rewrites only an existing DrawingML transform rotation on the selected
/// document-order drawing anchors. The transform is intentionally not created
/// when absent because its geometry is required for a valid shape.
fn rewrite_drawing_shape_rotation(
    xml: &str,
    edits: &std::collections::HashMap<usize, i32>,
) -> Result<String, String> {
    let mut ordered: Vec<_> = edits.iter().collect();
    ordered.sort_by_key(|(index, _)| std::cmp::Reverse(**index));
    let mut out = xml.to_string();
    for (&anchor_index, degrees) in ordered {
        let mut cursor = 0;
        let mut selected = None;
        for current in 0..=anchor_index {
            let candidates = [
                ("<xdr:twoCellAnchor>", "</xdr:twoCellAnchor>"),
                ("<xdr:twoCellAnchor ", "</xdr:twoCellAnchor>"),
                ("<xdr:oneCellAnchor>", "</xdr:oneCellAnchor>"),
                ("<xdr:oneCellAnchor ", "</xdr:oneCellAnchor>"),
                ("<xdr:absoluteAnchor>", "</xdr:absoluteAnchor>"),
                ("<xdr:absoluteAnchor ", "</xdr:absoluteAnchor>"),
            ];
            let (open, closing) = candidates
                .iter()
                .filter_map(|(opening, closing)| {
                    out[cursor..]
                        .find(opening)
                        .map(|offset| (cursor + offset, *closing))
                })
                .min_by_key(|(position, _)| *position)
                .ok_or_else(|| format!("drawing anchor index {anchor_index} is out of range"))?;
            let close_rel = out[open..]
                .find(closing)
                .ok_or_else(|| "drawing anchor is unterminated".to_string())?;
            let close = open + close_rel + closing.len();
            if current == anchor_index {
                selected = Some((open, close));
                break;
            }
            cursor = close;
        }
        let (open, close) = selected.expect("anchor selection loop always selects its index");
        let anchor = &out[open..close];
        let xfrm = anchor
            .find("<a:xfrm")
            .ok_or_else(|| "drawing shape is missing <a:xfrm>".to_string())?;
        let tag_end = xfrm
            + anchor[xfrm..]
                .find('>')
                .ok_or_else(|| "drawing shape transform is unterminated".to_string())?;
        let mut tag = anchor[xfrm..=tag_end].to_string();
        let value = i64::from(*degrees) * 60_000;
        if let Some(attr_rel) = tag.find("rot=") {
            let value_start = attr_rel + "rot=".len();
            let quote = tag.as_bytes()[value_start];
            if quote != b'"' && quote != b'\'' {
                return Err("drawing shape transform rot attribute is malformed".to_string());
            }
            let value_end = tag[value_start + 1..]
                .find(quote as char)
                .map(|rel| value_start + 1 + rel)
                .ok_or_else(|| {
                    "drawing shape transform rot attribute is unterminated".to_string()
                })?;
            tag.replace_range(value_start + 1..value_end, &value.to_string());
        } else {
            let insert_at = tag
                .rfind("/>")
                .or_else(|| tag.rfind('>'))
                .ok_or_else(|| "drawing shape transform is malformed".to_string())?;
            tag.insert_str(insert_at, &format!(" rot=\"{value}\""));
        }
        let mut replacement = anchor.to_string();
        replacement.replace_range(xfrm..=tag_end, &tag);
        out.replace_range(open..close, &replacement);
    }
    Ok(out)
}

fn rewrite_drawing_shape_flip(
    xml: &str,
    edits: &std::collections::HashMap<usize, vm::DrawingShapeFlipEdit>,
) -> Result<String, String> {
    let mut ordered: Vec<_> = edits.iter().collect();
    ordered.sort_by_key(|(index, _)| std::cmp::Reverse(**index));
    let mut out = xml.to_string();
    for (&anchor_index, (flip_h, flip_v)) in ordered {
        let mut cursor = 0;
        let mut selected = None;
        for current in 0..=anchor_index {
            let candidates = [
                ("<xdr:twoCellAnchor>", "</xdr:twoCellAnchor>"),
                ("<xdr:twoCellAnchor ", "</xdr:twoCellAnchor>"),
                ("<xdr:oneCellAnchor>", "</xdr:oneCellAnchor>"),
                ("<xdr:oneCellAnchor ", "</xdr:oneCellAnchor>"),
                ("<xdr:absoluteAnchor>", "</xdr:absoluteAnchor>"),
                ("<xdr:absoluteAnchor ", "</xdr:absoluteAnchor>"),
            ];
            let (open, closing) = candidates
                .iter()
                .filter_map(|(opening, closing)| {
                    out[cursor..]
                        .find(opening)
                        .map(|offset| (cursor + offset, *closing))
                })
                .min_by_key(|(position, _)| *position)
                .ok_or_else(|| format!("drawing anchor index {anchor_index} is out of range"))?;
            let close_rel = out[open..]
                .find(closing)
                .ok_or_else(|| "drawing anchor is unterminated".to_string())?;
            let close = open + close_rel + closing.len();
            if current == anchor_index {
                selected = Some((open, close));
                break;
            }
            cursor = close;
        }
        let (open, close) = selected.expect("anchor selection loop always selects its index");
        let anchor = &out[open..close];
        let xfrm = anchor
            .find("<a:xfrm")
            .ok_or_else(|| "drawing shape is missing <a:xfrm>".to_string())?;
        let tag_end = xfrm
            + anchor[xfrm..]
                .find('>')
                .ok_or_else(|| "drawing shape transform is unterminated".to_string())?;
        let mut tag = anchor[xfrm..=tag_end].to_string();
        for (attribute, value) in [("flipH", *flip_h), ("flipV", *flip_v)] {
            let Some(value) = value else { continue };
            let value = if value { "1" } else { "0" };
            if let Some(attr_rel) = tag.find(&format!("{attribute}=")) {
                let value_start = attr_rel + attribute.len() + 1;
                let quote = tag.as_bytes()[value_start];
                if quote != b'"' && quote != b'\'' {
                    return Err(format!(
                        "drawing shape transform {attribute} attribute is malformed"
                    ));
                }
                let value_end = tag[value_start + 1..]
                    .find(quote as char)
                    .map(|rel| value_start + 1 + rel)
                    .ok_or_else(|| {
                        format!("drawing shape transform {attribute} attribute is unterminated")
                    })?;
                tag.replace_range(value_start + 1..value_end, value);
            } else {
                let insert_at = tag
                    .rfind("/>")
                    .or_else(|| tag.rfind('>'))
                    .ok_or_else(|| "drawing shape transform is malformed".to_string())?;
                tag.insert_str(insert_at, &format!(" {attribute}=\"{value}\""));
            }
        }
        let mut replacement = anchor.to_string();
        replacement.replace_range(xfrm..=tag_end, &tag);
        out.replace_range(open..close, &replacement);
    }
    Ok(out)
}

/// Rewrites the first solid RGB fill in the selected document-order drawing
/// anchors. If the shape has no solid fill, a minimal one is added to its
/// existing shape-properties element; no geometry or relationship is inferred.
fn rewrite_drawing_shape_fill(
    xml: &str,
    edits: &std::collections::HashMap<usize, String>,
) -> Result<String, String> {
    let mut ordered: Vec<_> = edits.iter().collect();
    ordered.sort_by_key(|(index, _)| std::cmp::Reverse(**index));
    let mut out = xml.to_string();
    for (&anchor_index, color) in ordered {
        let mut cursor = 0;
        let mut selected = None;
        for current in 0..=anchor_index {
            let candidates = [
                ("<xdr:twoCellAnchor>", "</xdr:twoCellAnchor>"),
                ("<xdr:twoCellAnchor ", "</xdr:twoCellAnchor>"),
                ("<xdr:oneCellAnchor>", "</xdr:oneCellAnchor>"),
                ("<xdr:oneCellAnchor ", "</xdr:oneCellAnchor>"),
                ("<xdr:absoluteAnchor>", "</xdr:absoluteAnchor>"),
                ("<xdr:absoluteAnchor ", "</xdr:absoluteAnchor>"),
            ];
            let (open, closing) = candidates
                .iter()
                .filter_map(|(opening, closing)| {
                    out[cursor..]
                        .find(opening)
                        .map(|offset| (cursor + offset, *closing))
                })
                .min_by_key(|(position, _)| *position)
                .ok_or_else(|| format!("drawing anchor index {anchor_index} is out of range"))?;
            let close_rel = out[open..]
                .find(closing)
                .ok_or_else(|| "drawing anchor is unterminated".to_string())?;
            let close = open + close_rel + closing.len();
            if current == anchor_index {
                selected = Some((open, close));
                break;
            }
            cursor = close;
        }
        let (open, close) = selected.expect("anchor selection loop always selects its index");
        let anchor = &out[open..close];
        let sp_pr = anchor
            .find("<xdr:spPr")
            .ok_or_else(|| "drawing shape is missing <xdr:spPr>".to_string())?;
        let sp_pr_end = sp_pr
            + anchor[sp_pr..]
                .find('>')
                .ok_or_else(|| "drawing shape properties are unterminated".to_string())?;
        let solid_fill = anchor[sp_pr_end..]
            .find("<a:solidFill")
            .map(|offset| sp_pr_end + offset);
        let mut replacement = anchor.to_string();
        if let Some(solid_fill) = solid_fill {
            let color_start = solid_fill
                + anchor[solid_fill..]
                    .find("<a:srgbClr")
                    .ok_or_else(|| "drawing solid fill is missing <a:srgbClr>".to_string())?;
            let tag_end = color_start
                + anchor[color_start..]
                    .find('>')
                    .ok_or_else(|| "drawing RGB color is unterminated".to_string())?;
            let tag = &anchor[color_start..=tag_end];
            let attr_rel = tag
                .find("val=")
                .ok_or_else(|| "drawing RGB color is missing val".to_string())?;
            let value_start = color_start + attr_rel + "val=".len();
            let quote = anchor.as_bytes()[value_start];
            if quote != b'"' && quote != b'\'' {
                return Err("drawing RGB color val attribute is malformed".to_string());
            }
            let value_end = anchor[value_start + 1..]
                .find(quote as char)
                .map(|rel| value_start + 1 + rel)
                .ok_or_else(|| "drawing RGB color val attribute is unterminated".to_string())?;
            replacement.replace_range(value_start + 1..value_end, &color[2..]);
        } else {
            let close_tag = anchor[sp_pr_end..]
                .find("</xdr:spPr>")
                .map(|offset| sp_pr_end + offset)
                .ok_or_else(|| "drawing shape properties are unterminated".to_string())?;
            replacement.insert_str(
                close_tag,
                &format!(
                    "<a:solidFill><a:srgbClr val=\"{}\"/></a:solidFill>",
                    &color[2..]
                ),
            );
        }
        out.replace_range(open..close, &replacement);
    }
    Ok(out)
}

fn rewrite_drawing_shape_line_color(
    xml: &str,
    edits: &std::collections::HashMap<usize, String>,
) -> Result<String, String> {
    let mut ordered: Vec<_> = edits.iter().collect();
    ordered.sort_by_key(|(index, _)| std::cmp::Reverse(**index));
    let mut out = xml.to_string();
    for (&anchor_index, color) in ordered {
        let mut cursor = 0;
        let mut selected = None;
        for current in 0..=anchor_index {
            let candidates = [
                ("<xdr:twoCellAnchor>", "</xdr:twoCellAnchor>"),
                ("<xdr:twoCellAnchor ", "</xdr:twoCellAnchor>"),
                ("<xdr:oneCellAnchor>", "</xdr:oneCellAnchor>"),
                ("<xdr:oneCellAnchor ", "</xdr:oneCellAnchor>"),
                ("<xdr:absoluteAnchor>", "</xdr:absoluteAnchor>"),
                ("<xdr:absoluteAnchor ", "</xdr:absoluteAnchor>"),
            ];
            let (open, closing) = candidates
                .iter()
                .filter_map(|(opening, closing)| {
                    out[cursor..]
                        .find(opening)
                        .map(|offset| (cursor + offset, *closing))
                })
                .min_by_key(|(position, _)| *position)
                .ok_or_else(|| format!("drawing anchor index {anchor_index} is out of range"))?;
            let close_rel = out[open..]
                .find(closing)
                .ok_or_else(|| "drawing anchor is unterminated".to_string())?;
            let close = open + close_rel + closing.len();
            if current == anchor_index {
                selected = Some((open, close));
                break;
            }
            cursor = close;
        }
        let (open, close) = selected.expect("anchor selection loop always selects its index");
        let anchor = &out[open..close];
        let line = anchor
            .find("<a:ln")
            .ok_or_else(|| "drawing shape is missing <a:ln>".to_string())?;
        let line_end = line
            + anchor[line..]
                .find("</a:ln>")
                .ok_or_else(|| "drawing shape line is unterminated".to_string())?;
        let line_body = &anchor[line..line_end];
        let color_rel = line_body
            .find("<a:srgbClr")
            .ok_or_else(|| "drawing shape line is missing <a:srgbClr>".to_string())?;
        let color_start = line + color_rel;
        let tag_end = color_start
            + anchor[color_start..]
                .find('>')
                .ok_or_else(|| "drawing line RGB color is unterminated".to_string())?;
        let tag = &anchor[color_start..=tag_end];
        let attr_rel = tag
            .find("val=")
            .ok_or_else(|| "drawing line RGB color is missing val".to_string())?;
        let value_start = color_start + attr_rel + "val=".len();
        let quote = anchor.as_bytes()[value_start];
        if quote != b'"' && quote != b'\'' {
            return Err("drawing line RGB color val attribute is malformed".to_string());
        }
        let value_end = anchor[value_start + 1..]
            .find(quote as char)
            .map(|rel| value_start + 1 + rel)
            .ok_or_else(|| "drawing line RGB color val attribute is unterminated".to_string())?;
        let mut replacement = anchor.to_string();
        replacement.replace_range(value_start + 1..value_end, &color[2..]);
        out.replace_range(open..close, &replacement);
    }
    Ok(out)
}

fn rewrite_drawing_shape_line_width(
    xml: &str,
    edits: &std::collections::HashMap<usize, u32>,
) -> Result<String, String> {
    let mut ordered: Vec<_> = edits.iter().collect();
    ordered.sort_by_key(|(index, _)| std::cmp::Reverse(**index));
    let mut out = xml.to_string();
    for (&anchor_index, width) in ordered {
        let mut cursor = 0;
        let mut selected = None;
        for current in 0..=anchor_index {
            let candidates = [
                ("<xdr:twoCellAnchor>", "</xdr:twoCellAnchor>"),
                ("<xdr:twoCellAnchor ", "</xdr:twoCellAnchor>"),
                ("<xdr:oneCellAnchor>", "</xdr:oneCellAnchor>"),
                ("<xdr:oneCellAnchor ", "</xdr:oneCellAnchor>"),
                ("<xdr:absoluteAnchor>", "</xdr:absoluteAnchor>"),
                ("<xdr:absoluteAnchor ", "</xdr:absoluteAnchor>"),
            ];
            let (open, closing) = candidates
                .iter()
                .filter_map(|(opening, closing)| {
                    out[cursor..]
                        .find(opening)
                        .map(|offset| (cursor + offset, *closing))
                })
                .min_by_key(|(position, _)| *position)
                .ok_or_else(|| format!("drawing anchor index {anchor_index} is out of range"))?;
            let close_rel = out[open..]
                .find(closing)
                .ok_or_else(|| "drawing anchor is unterminated".to_string())?;
            let close = open + close_rel + closing.len();
            if current == anchor_index {
                selected = Some((open, close));
                break;
            }
            cursor = close;
        }
        let (open, close) = selected.expect("anchor selection loop always selects its index");
        let anchor = &out[open..close];
        let line = anchor
            .find("<a:ln")
            .ok_or_else(|| "drawing shape is missing <a:ln>".to_string())?;
        let tag_end = line
            + anchor[line..]
                .find('>')
                .ok_or_else(|| "drawing shape line is unterminated".to_string())?;
        let tag = &anchor[line..=tag_end];
        let attr_rel = tag.find("w=");
        let mut replacement = anchor.to_string();
        if let Some(attr_rel) = attr_rel {
            let value_start = line + attr_rel + 2;
            let quote = anchor.as_bytes()[value_start];
            if quote != b'"' && quote != b'\'' {
                return Err("drawing line width w attribute is malformed".to_string());
            }
            let value_end = anchor[value_start + 1..]
                .find(quote as char)
                .map(|rel| value_start + 1 + rel)
                .ok_or_else(|| "drawing line width w attribute is unterminated".to_string())?;
            replacement.replace_range(value_start + 1..value_end, &width.to_string());
        } else {
            let insert_at = tag_end;
            replacement.insert_str(insert_at, &format!(" w=\"{width}\""));
        }
        out.replace_range(open..close, &replacement);
    }
    Ok(out)
}

fn rewrite_drawing_shape_line_dash(
    xml: &str,
    edits: &std::collections::HashMap<usize, String>,
) -> Result<String, String> {
    let mut ordered: Vec<_> = edits.iter().collect();
    ordered.sort_by_key(|(index, _)| std::cmp::Reverse(**index));
    let mut out = xml.to_string();
    for (&anchor_index, dash) in ordered {
        let mut cursor = 0;
        let mut selected = None;
        for current in 0..=anchor_index {
            let candidates = [
                ("<xdr:twoCellAnchor>", "</xdr:twoCellAnchor>"),
                ("<xdr:twoCellAnchor ", "</xdr:twoCellAnchor>"),
                ("<xdr:oneCellAnchor>", "</xdr:oneCellAnchor>"),
                ("<xdr:oneCellAnchor ", "</xdr:oneCellAnchor>"),
                ("<xdr:absoluteAnchor>", "</xdr:absoluteAnchor>"),
                ("<xdr:absoluteAnchor ", "</xdr:absoluteAnchor>"),
            ];
            let (open, closing) = candidates
                .iter()
                .filter_map(|(opening, closing)| {
                    out[cursor..]
                        .find(opening)
                        .map(|offset| (cursor + offset, *closing))
                })
                .min_by_key(|(position, _)| *position)
                .ok_or_else(|| format!("drawing anchor index {anchor_index} is out of range"))?;
            let close_rel = out[open..]
                .find(closing)
                .ok_or_else(|| "drawing anchor is unterminated".to_string())?;
            let close = open + close_rel + closing.len();
            if current == anchor_index {
                selected = Some((open, close));
                break;
            }
            cursor = close;
        }
        let (open, close) = selected.expect("anchor selection loop always selects its index");
        let anchor = &out[open..close];
        let line = anchor
            .find("<a:ln")
            .ok_or_else(|| "drawing shape is missing <a:ln>".to_string())?;
        let line_end = line
            + anchor[line..]
                .find("</a:ln>")
                .ok_or_else(|| "drawing shape line is unterminated".to_string())?;
        let line_body = &anchor[line..line_end];
        let dash_start = line_body
            .find("<a:prstDash")
            .ok_or_else(|| "drawing shape line is missing <a:prstDash>".to_string())?;
        let dash_start = line + dash_start;
        let tag_end = dash_start
            + anchor[dash_start..]
                .find('>')
                .ok_or_else(|| "drawing preset dash is unterminated".to_string())?;
        let tag = &anchor[dash_start..=tag_end];
        let attr_rel = tag
            .find("val=")
            .ok_or_else(|| "drawing preset dash is missing val".to_string())?;
        let value_start = dash_start + attr_rel + "val=".len();
        let quote = anchor.as_bytes()[value_start];
        if quote != b'"' && quote != b'\'' {
            return Err("drawing preset dash val attribute is malformed".to_string());
        }
        let value_end = anchor[value_start + 1..]
            .find(quote as char)
            .map(|rel| value_start + 1 + rel)
            .ok_or_else(|| "drawing preset dash val attribute is unterminated".to_string())?;
        let mut replacement = anchor.to_string();
        replacement.replace_range(value_start + 1..value_end, dash);
        out.replace_range(open..close, &replacement);
    }
    Ok(out)
}

/// Rewrites only the `prst` attribute of an existing DrawingML preset
/// geometry. Custom geometry and missing geometry are rejected.
fn rewrite_drawing_shape_geometry(
    xml: &str,
    edits: &std::collections::HashMap<usize, String>,
) -> Result<String, String> {
    let mut ordered: Vec<_> = edits.iter().collect();
    ordered.sort_by_key(|(index, _)| std::cmp::Reverse(**index));
    let mut out = xml.to_string();
    for (&anchor_index, preset) in ordered {
        let mut cursor = 0;
        let mut selected = None;
        for current in 0..=anchor_index {
            let candidates = [
                ("<xdr:twoCellAnchor>", "</xdr:twoCellAnchor>"),
                ("<xdr:twoCellAnchor ", "</xdr:twoCellAnchor>"),
                ("<xdr:oneCellAnchor>", "</xdr:oneCellAnchor>"),
                ("<xdr:oneCellAnchor ", "</xdr:oneCellAnchor>"),
                ("<xdr:absoluteAnchor>", "</xdr:absoluteAnchor>"),
                ("<xdr:absoluteAnchor ", "</xdr:absoluteAnchor>"),
            ];
            let (open, closing) = candidates
                .iter()
                .filter_map(|(opening, closing)| {
                    out[cursor..]
                        .find(opening)
                        .map(|offset| (cursor + offset, *closing))
                })
                .min_by_key(|(position, _)| *position)
                .ok_or_else(|| format!("drawing anchor index {anchor_index} is out of range"))?;
            let close_rel = out[open..]
                .find(closing)
                .ok_or_else(|| "drawing anchor is unterminated".to_string())?;
            let close = open + close_rel + closing.len();
            if current == anchor_index {
                selected = Some((open, close));
                break;
            }
            cursor = close;
        }
        let (open, close) = selected.expect("anchor selection loop always selects its index");
        let anchor = &out[open..close];
        let geometry = anchor
            .find("<a:prstGeom")
            .ok_or_else(|| "drawing shape is missing <a:prstGeom>".to_string())?;
        let tag_end = geometry
            + anchor[geometry..]
                .find('>')
                .ok_or_else(|| "drawing preset geometry is unterminated".to_string())?;
        let tag = &anchor[geometry..=tag_end];
        let attr_rel = tag
            .find("prst=")
            .ok_or_else(|| "drawing preset geometry is missing prst".to_string())?;
        let value_start = open + geometry + attr_rel + "prst=".len();
        let quote = out.as_bytes()[value_start];
        if quote != b'"' && quote != b'\'' {
            return Err("drawing preset geometry prst attribute is malformed".to_string());
        }
        let value_end = out[value_start + 1..]
            .find(quote as char)
            .map(|rel| value_start + 1 + rel)
            .ok_or_else(|| "drawing preset geometry prst attribute is unterminated".to_string())?;
        out.replace_range(value_start + 1..value_end, preset);
    }
    Ok(out)
}

/// Rewrites only the worksheet source sheet attribute in pivot cache definitions.
/// Pivot cache contents and table-based sources are left byte-for-byte unchanged.
fn rewrite_pivot_cache_sheet_refs(
    xml: &str,
    renames: &std::collections::HashMap<String, String>,
) -> Result<String, String> {
    if renames.is_empty() {
        return Ok(xml.to_string());
    }
    let mut out = String::with_capacity(xml.len());
    let mut cursor = 0;
    while let Some(open_rel) = xml[cursor..].find("<worksheetSource") {
        let open = cursor + open_rel;
        out.push_str(&xml[cursor..open]);
        let end_rel = xml[open..]
            .find('>')
            .ok_or_else(|| "pivot worksheetSource element is unterminated".to_string())?;
        let end = open + end_rel + 1;
        let mut tag = xml[open..end].to_string();
        if let Some(attr_rel) = tag.find("sheet=") {
            let value_start = attr_rel + "sheet=".len();
            let quote = tag.as_bytes().get(value_start).copied().ok_or_else(|| {
                "pivot worksheetSource sheet attribute is unterminated".to_string()
            })?;
            if quote != b'"' && quote != b'\'' {
                return Err("pivot worksheetSource sheet attribute is malformed".to_string());
            }
            let value_end = tag[value_start + 1..]
                .find(quote as char)
                .map(|rel| value_start + 1 + rel)
                .ok_or_else(|| {
                    "pivot worksheetSource sheet attribute is unterminated".to_string()
                })?;
            let old_name = reader::xml_unescape(&tag[value_start + 1..value_end]);
            if let Some(new_name) = renames.get(&old_name.to_lowercase()) {
                tag.replace_range(value_start + 1..value_end, &xml_escape(new_name));
            }
        }
        out.push_str(&tag);
        cursor = end;
    }
    out.push_str(&xml[cursor..]);
    Ok(out)
}

/// Rewrites the first worksheet-backed Pivot cache source's `sheet` and/or
/// `ref` attributes. Table-backed sources and cache records remain untouched.
fn rewrite_pivot_worksheet_source(
    xml: &str,
    edit: &vm::PivotWorksheetSourceEdit,
) -> Result<String, String> {
    let cache_start = xml
        .find("<cacheSource")
        .ok_or_else(|| "Pivot cache is missing <cacheSource>".to_string())?;
    let cache_end = cache_start
        + xml[cache_start..]
            .find("</cacheSource>")
            .ok_or_else(|| "Pivot cacheSource element is unterminated".to_string())?;
    let source_start_rel = xml[cache_start..]
        .find("<worksheetSource")
        .ok_or_else(|| "Pivot cache is missing <worksheetSource>".to_string())?;
    let source_start = cache_start + source_start_rel;
    if source_start >= cache_end {
        return Err("Pivot cache is missing worksheet-backed source".to_string());
    }
    let source_end_rel = xml[source_start..]
        .find('>')
        .ok_or_else(|| "Pivot worksheetSource element is unterminated".to_string())?;
    let source_end = source_start + source_end_rel + 1;
    let mut tag = xml[source_start..source_end].to_string();

    fn replace_attr(tag: &mut String, name: &str, value: &str) -> Result<(), String> {
        let attr_rel = tag
            .find(&format!("{name}="))
            .ok_or_else(|| format!("Pivot worksheetSource is missing {name} attribute"))?;
        let value_start = attr_rel + name.len() + 1;
        let quote = tag
            .as_bytes()
            .get(value_start)
            .copied()
            .ok_or_else(|| format!("Pivot worksheetSource {name} attribute is unterminated"))?;
        if quote != b'"' && quote != b'\'' {
            return Err(format!(
                "Pivot worksheetSource {name} attribute is malformed"
            ));
        }
        let value_end = tag[value_start + 1..]
            .find(quote as char)
            .map(|rel| value_start + 1 + rel)
            .ok_or_else(|| format!("Pivot worksheetSource {name} attribute is unterminated"))?;
        tag.replace_range(value_start + 1..value_end, &xml_escape(value));
        Ok(())
    }

    if let Some(sheet) = edit.sheet.as_deref() {
        replace_attr(&mut tag, "sheet", sheet)?;
    }
    if let Some(reference) = edit.reference.as_deref() {
        replace_attr(&mut tag, "ref", reference)?;
    }
    let mut out = xml.to_string();
    out.replace_range(source_start..source_end, &tag);
    Ok(out)
}

/// Rewrites the root Pivot cache definition's `refreshOnLoad` flag. This is a
/// request for a later Excel-side refresh, not a headless cache refresh.
fn rewrite_pivot_cache_refresh_on_load(xml: &str, enabled: bool) -> Result<String, String> {
    let root_start = xml
        .find("<pivotCacheDefinition")
        .ok_or_else(|| "Pivot cache is missing <pivotCacheDefinition>".to_string())?;
    let root_end = root_start
        + xml[root_start..]
            .find('>')
            .ok_or_else(|| "Pivot cache definition element is unterminated".to_string())?
        + 1;
    let mut tag = xml[root_start..root_end].to_string();
    let value = if enabled { "1" } else { "0" };
    if let Some(attr_rel) = tag.find("refreshOnLoad=") {
        let value_start = attr_rel + "refreshOnLoad=".len();
        let quote = tag
            .as_bytes()
            .get(value_start)
            .copied()
            .ok_or_else(|| "Pivot refreshOnLoad attribute is unterminated".to_string())?;
        if quote != b'"' && quote != b'\'' {
            return Err("Pivot refreshOnLoad attribute is malformed".to_string());
        }
        let value_end = tag[value_start + 1..]
            .find(quote as char)
            .map(|rel| value_start + 1 + rel)
            .ok_or_else(|| "Pivot refreshOnLoad attribute is unterminated".to_string())?;
        tag.replace_range(value_start + 1..value_end, value);
    } else {
        let insert_at = tag
            .strip_suffix('>')
            .map(str::len)
            .ok_or_else(|| "Pivot cache definition element is malformed".to_string())?;
        tag.insert_str(insert_at, &format!(" refreshOnLoad=\"{value}\""));
    }
    let mut out = xml.to_string();
    out.replace_range(root_start..root_end, &tag);
    Ok(out)
}

/// Rewrites selected `cacheField@name` captions while leaving shared items,
/// records, and field ordering untouched.
fn rewrite_pivot_cache_field_captions(
    xml: &str,
    edits: &std::collections::HashMap<usize, String>,
) -> Result<String, String> {
    let fields_start = xml
        .find("<cacheFields")
        .ok_or_else(|| "Pivot cache is missing <cacheFields>".to_string())?;
    let fields_end = fields_start
        + xml[fields_start..]
            .find("</cacheFields>")
            .ok_or_else(|| "Pivot cacheFields element is unterminated".to_string())?
        + "</cacheFields>".len();
    let mut out = xml.to_string();
    let mut ordered: Vec<_> = edits.iter().collect();
    ordered.sort_by_key(|(index, _)| std::cmp::Reverse(**index));
    for (&field_index, caption) in ordered {
        let fields = &out[fields_start..fields_end];
        let mut cursor = 0;
        let mut selected = None;
        for current in 0..=field_index {
            let exact = fields[cursor..]
                .find("<cacheField>")
                .map(|offset| cursor + offset);
            let attributed = fields[cursor..]
                .find("<cacheField ")
                .map(|offset| cursor + offset);
            let open = match (exact, attributed) {
                (Some(left), Some(right)) => left.min(right),
                (Some(position), None) | (None, Some(position)) => position,
                (None, None) => {
                    return Err(format!(
                        "Pivot cache field index {field_index} is out of range"
                    ));
                }
            };
            let end = fields[open..]
                .find('>')
                .map(|offset| open + offset + 1)
                .ok_or_else(|| "Pivot cacheField element is unterminated".to_string())?;
            if current == field_index {
                selected = Some((open, end));
                break;
            }
            cursor = end;
        }
        let (open, end) = selected.expect("field selection loop always selects its index");
        let mut tag = fields[open..end].to_string();
        let attr = "name=";
        let attr_rel = tag
            .find(attr)
            .ok_or_else(|| "Pivot cacheField is missing name attribute".to_string())?;
        let value_start = attr_rel + attr.len();
        let quote = tag.as_bytes()[value_start];
        if quote != b'"' && quote != b'\'' {
            return Err("Pivot cacheField name attribute is malformed".to_string());
        }
        let value_end = tag[value_start + 1..]
            .find(quote as char)
            .map(|rel| value_start + 1 + rel)
            .ok_or_else(|| "Pivot cacheField name attribute is unterminated".to_string())?;
        tag.replace_range(value_start + 1..value_end, &xml_escape(caption));
        let absolute_open = fields_start + open;
        let absolute_end = fields_start + end;
        out.replace_range(absolute_open..absolute_end, &tag);
    }
    Ok(out)
}

/// Parses `rels_part` out of `raw_entries` (a source's raw zip contents) and returns
/// every `(Type, Target)` relationship whose target both (a) survived into `passthrough`
/// and (b) isn't already one of `skip_types` -- the types this writer emits its own
/// relationship for elsewhere, which would otherwise get a duplicate. `target_base` is
/// prepended before resolving (`"xl/"` for `xl/_rels/workbook.xml.rels`, whose targets
/// are relative to `xl/`; `""` for `_rels/.rels`, whose targets are already relative to
/// the package root). See `save_xlsx_impl`'s `carried_rels`/`carried_root_rels` doc
/// comments for why this exists at all: a writer-owned `.rels` file that's regenerated
/// from a fixed template (not derived from the source) silently drops any relationship
/// the template doesn't know about, orphaning an otherwise-correctly-passed-through part
/// -- confirmed live against real Excel, which refuses to open the result outright.
fn carry_over_rels(
    raw_entries: &std::collections::HashMap<String, Vec<u8>>,
    rels_part: &str,
    target_base: &str,
    passthrough_names: &std::collections::HashSet<String>,
    skip_types: &[&str],
) -> Vec<(String, String)> {
    let Some(rels_xml) = raw_entries
        .get(rels_part)
        .and_then(|bytes| std::str::from_utf8(bytes).ok())
    else {
        return Vec::new();
    };
    reader::workbook_rels_decls(rels_xml)
        .into_iter()
        .filter(|(ty, _)| !skip_types.contains(&ty.as_str()))
        .filter(|(_, target)| {
            // An absolute target ("/xl/chartsheets/sheet1.xml") names the part
            // from the package root.
            let resolved = match target.strip_prefix('/') {
                Some(absolute) => normalize_part_path(absolute),
                None => normalize_part_path(&format!("{}{}", target_base, target)),
            };
            passthrough_names.contains(&resolved)
        })
        .collect()
}

/// Rewrites relationship ids inside the raw workbook-level external-reference owner.
/// The writer assigns fresh ids after its own worksheet/sharedStrings/styles/vba entries;
/// preserving the source r:id could therefore create a dangling or misbound reference.
/// Returning None for an unresolved source id deliberately omits the unsupported owner.
fn rewrite_external_references_xml(
    raw_owner: &str,
    source_rels_xml: &str,
    carried_rels: &[(String, String)],
    first_carried_id: usize,
) -> Option<String> {
    let source = reader::workbook_rels_decls_with_ids(source_rels_xml);
    let mut replacements = std::collections::HashMap::new();
    let mut generated_ids = std::collections::HashSet::new();
    for (index, (ty, target)) in carried_rels.iter().enumerate() {
        let generated_id = format!("rId{}", first_carried_id + index);
        generated_ids.insert(generated_id.clone());
        replacements.insert((ty.as_str(), target.as_str()), generated_id);
    }
    let mut out = raw_owner.to_string();
    for (source_id, ty, target) in source {
        let Some(new_id) = replacements.get(&(ty.as_str(), target.as_str())) else {
            if raw_owner.contains(&format!(":id=\"{source_id}\"")) {
                return None;
            }
            continue;
        };
        for prefix in ["r:id=\"", "rel:id=\""] {
            let old = format!("{prefix}{source_id}\"");
            let new = format!("{prefix}{new_id}\"");
            out = out.replace(&old, &new);
        }
    }
    // Every relationship id referenced by the owner must now be a generated id.
    let mut remainder = out.as_str();
    while let Some(start) = remainder.find(":id=\"") {
        let value_start = start + ":id=\"".len();
        let end = remainder[value_start..].find('"')?;
        let id = &remainder[value_start..value_start + end];
        if !generated_ids.contains(id) {
            return None;
        }
        remainder = &remainder[value_start + end + 1..];
    }
    Some(out)
}

/// Confirms that every relationship id in an owner element resolves to an internal
/// target that will still be present in the output package. This is intentionally a
/// structural check only; it does not fetch or interpret external targets.
fn relationship_owner_graph_is_connected(
    owner_xml: &str,
    root_rels_xml: &str,
    rels_name: &str,
    relationship_parts: &std::collections::HashMap<String, String>,
    surviving_parts: &std::collections::HashSet<String>,
) -> bool {
    let mut pending = vec![];
    let mut visited_rels = std::collections::HashSet::new();
    let visit = |current_rels_name: &str,
                 rels_xml: &str,
                 owner: Option<&str>,
                 pending: &mut Vec<String>,
                 visited_rels: &mut std::collections::HashSet<String>| {
        if !visited_rels.insert(current_rels_name.to_string()) {
            return true;
        }
        let declarations = reader::workbook_rels_decls_with_ids(rels_xml);
        let mut by_id = std::collections::HashMap::new();
        for (id, _ty, target) in declarations {
            if by_id.insert(id, target).is_some() {
                return false;
            }
        }
        let mut ids = vec![];
        if let Some(owner_xml) = owner {
            let mut remainder = owner_xml;
            while let Some(start) = remainder.find(":id=\"") {
                let value_start = start + ":id=\"".len();
                let Some(end) = remainder[value_start..].find('"') else {
                    return false;
                };
                ids.push(remainder[value_start..value_start + end].to_string());
                remainder = &remainder[value_start + end + 1..];
            }
        } else {
            ids.extend(by_id.keys().cloned());
        }
        for id in ids {
            let Some(target) = by_id.get(&id) else {
                return false;
            };
            if target.starts_with("http://") || target.starts_with("https://") {
                continue;
            }
            // `resolve_part_target` also handles package-absolute targets
            // (`/xl/drawings/...`, as openpyxl writes them).
            let resolved = reader::resolve_part_target(rels_target_dir(current_rels_name), target);
            if !surviving_parts.contains(&resolved) {
                return false;
            }
            pending.push(resolved);
        }
        true
    };
    if !visit(
        rels_name,
        root_rels_xml,
        Some(owner_xml),
        &mut pending,
        &mut visited_rels,
    ) {
        return false;
    }
    while let Some(part) = pending.pop() {
        let rels_path = part_rels_name(&part);
        if let Some(rels_xml) = relationship_parts.get(&rels_path)
            && !visit(&rels_path, rels_xml, None, &mut pending, &mut visited_rels)
        {
            return false;
        }
    }
    true
}

/// Rewrites `container_xml` (the raw `<definedNames>...</definedNames>` blob already
/// cleared to pass through -- see the deletion/move gate right above this function's only
/// call site) for every sheet rename in `renames`, splicing each `<definedName>` element's
/// value via `formula::rewrite_defined_name_for_renames` instead of leaving stale text or
/// dropping the whole container. `CT_DefinedNames` has no attributes of its own (confirmed
/// against the real XSD -- just a sequence of `<definedName>` children), so the wrapper tag
/// is always emitted plain; `None` if nothing survives (every child individually dropped) or
/// if `container_xml` has no `<definedName>` children to rewrite (malformed/empty -- passed
/// through unchanged is wrong once a rename makes rewriting necessary, but there's nothing
/// here to rewrite, so the caller's fallback of just not using this path is equivalent).
///
/// `extract_defined_name_elements`'s spans are raw XML text, not the value a formula parser
/// understands (e.g. a concatenation `&` is `&amp;` on the wire) -- unescaped via
/// `reader::xml_unescape` before handing to `formula::rewrite_defined_name_for_renames`, and
/// a genuinely rewritten result is escaped back via `xml_escape` before splicing in. An
/// unchanged value is spliced back RAW (not round-tripped through unescape+escape), so a
/// source file's own escaping style (e.g. `&#38;` vs `&amp;`, both valid XML for the same
/// character) survives byte-for-byte when nothing about it needed to change.
/// `<definedNames>` for names read from an `.xls` (no workbook.xml to copy).
fn binary_source_defined_names_xml(names: &[reader::XlsxDefinedName]) -> Option<String> {
    if names.is_empty() {
        return None;
    }
    let mut xml = String::from("<definedNames>");
    for name in names {
        xml.push_str("<definedName name=\"");
        xml.push_str(&xml_escape(&name.name));
        xml.push('"');
        if let Some(sheet) = name.local_sheet_id {
            xml.push_str(&format!(" localSheetId=\"{sheet}\""));
        }
        xml.push('>');
        xml.push_str(&xml_escape(&name.raw_text));
        xml.push_str("</definedName>");
    }
    xml.push_str("</definedNames>");
    Some(xml)
}

/// `container_xml` (a `<definedNames>` blob, if any) with each `(name,
/// localSheetId, text)` edit applied: a source name with the same name and
/// scope is dropped, and `Some(text)` adds the new one.
fn merge_defined_names(
    container_xml: Option<&str>,
    edits: &[(String, Option<usize>, Option<String>)],
) -> Option<String> {
    let same = |el: &str, name: &str, local: Option<usize>| {
        let el_name = attr_values(el, "name").first().copied().unwrap_or("");
        let el_local = attr_values(el, "localSheetId")
            .first()
            .and_then(|v| v.parse::<usize>().ok());
        reader::xml_unescape(el_name).eq_ignore_ascii_case(name) && el_local == local
    };
    let mut out = String::new();
    if let Some(xml) = container_xml {
        for (el, _) in reader::extract_defined_name_elements(xml) {
            if !edits.iter().any(|(n, l, _)| same(&el, n, *l)) {
                out.push_str(&el);
            }
        }
    }
    let mut written: Vec<(String, Option<usize>)> = Vec::new();
    for (name, local, text) in edits.iter().rev() {
        let key = (name.to_lowercase(), *local);
        if written.contains(&key) {
            continue;
        }
        written.push(key);
        let Some(text) = text else { continue };
        out.push_str(&format!("<definedName name=\"{}\"", xml_escape(name)));
        if let Some(i) = local {
            out.push_str(&format!(" localSheetId=\"{i}\""));
        }
        out.push_str(&format!(">{}</definedName>", xml_escape(text)));
    }
    if out.is_empty() {
        None
    } else {
        Some(format!("<definedNames>{out}</definedNames>"))
    }
}

fn rewrite_defined_names_xml(
    container_xml: &str,
    renames: &std::collections::HashMap<String, String>,
) -> Option<String> {
    let elements = reader::extract_defined_name_elements(container_xml);
    if elements.is_empty() {
        return None;
    }
    let mut rebuilt = String::new();
    for (el, (text_start, text_end)) in &elements {
        let raw_value = &el[*text_start..*text_end];
        let unescaped = reader::xml_unescape(raw_value);
        match formula::rewrite_defined_name_for_renames(&unescaped, renames) {
            formula::DefinedNameRewrite::Unchanged => rebuilt.push_str(el),
            formula::DefinedNameRewrite::Rewritten(new_value) => {
                rebuilt.push_str(&el[..*text_start]);
                rebuilt.push_str(&xml_escape(&new_value));
                rebuilt.push_str(&el[*text_end..]);
            }
            formula::DefinedNameRewrite::Drop => {}
        }
    }
    if rebuilt.is_empty() {
        None
    } else {
        Some(format!("<definedNames>{}</definedNames>", rebuilt))
    }
}

/// Brings a source `<definedNames>` blob in line with the workbook's sheets
/// as they are now: replays `edits` (row/column inserts and deletes, in
/// order) over each name's references, points each `localSheetId` at its
/// sheet's position in `new_positions`, drops a sheet-scoped name whose sheet
/// is gone, and turns a name referring to a `deleted` sheet into `#REF!`, as
/// Excel does. `source_keys[i]` is the current key of the sheet that source
/// `localSheetId="i"` meant. `None` if no name survives.
fn remap_defined_names_xml(
    container_xml: &str,
    source_keys: &[String],
    new_positions: &std::collections::HashMap<&str, usize>,
    deleted: &[&str],
    edits: &[(String, formula::RefAxis, formula::StructuralEdit)],
) -> Option<String> {
    let elements = reader::extract_defined_name_elements(container_xml);
    if elements.is_empty() {
        return Some(container_xml.to_string());
    }
    let mut rebuilt = String::new();
    for (el, (text_start, text_end)) in &elements {
        let open_tag = &el[..*text_start];
        let mut open_tag = open_tag.to_string();
        if let Some(local) = attr_values(el, "localSheetId")
            .first()
            .and_then(|v| v.trim().parse::<usize>().ok())
        {
            let Some(position) = source_keys
                .get(local)
                .and_then(|key| new_positions.get(key.as_str()))
            else {
                // The sheet this name belongs to was deleted.
                continue;
            };
            if *position != local {
                open_tag = open_tag.replacen(
                    &format!("localSheetId=\"{local}\""),
                    &format!("localSheetId=\"{position}\""),
                    1,
                );
            }
        }
        let raw_value = &el[*text_start..*text_end];
        let mut value = reader::xml_unescape(raw_value);
        let mut changed = false;
        for (sheet_key, axis, edit) in edits {
            if let Some(shifted) =
                formula::shift_defined_name_value(&value, sheet_key, *axis, *edit)
            {
                value = shifted;
                changed = true;
            }
        }
        if deleted
            .iter()
            .any(|key| formula::defined_name_references_sheet(&value, key))
        {
            value = "#REF!".to_string();
            changed = true;
        }
        // Excel removes a print area or print-title band that was deleted
        // rather than keep a `#REF!` one, which it would refuse to load.
        let built_in = attr_values(el, "name")
            .first()
            .is_some_and(|name| name.starts_with("_xlnm."));
        if built_in && changed && value.contains("#REF!") {
            let kept: Vec<&str> = value
                .split(',')
                .filter(|item| !item.contains("#REF!"))
                .collect();
            if kept.is_empty() {
                continue;
            }
            value = kept.join(",");
        }
        rebuilt.push_str(&open_tag);
        if changed {
            rebuilt.push_str(&xml_escape(&value));
        } else {
            rebuilt.push_str(raw_value);
        }
        rebuilt.push_str(&el[*text_end..]);
    }
    if rebuilt.is_empty() {
        None
    } else {
        Some(format!("<definedNames>{rebuilt}</definedNames>"))
    }
}

fn save_xlsx_impl(vm: &Vm, path: &str, sync: bool, verify_readback: bool) -> Result<(), String> {
    use std::collections::HashMap;
    use std::io::Read;
    use std::io::Write;

    if vm.cancellation_requested() {
        return Err("CANCELED: workbook save was canceled".to_string());
    }

    // Real tab order, not `vm.sheet_names()`'s alphabetical order — a
    // workbook's physical sheet order (part naming, `<sheets>` order,
    // sheetId assignment) must match the source, not a sort. Found via a
    // synthetic "Zebra"/"Alpha" fixture that round-tripped as "Alpha"/
    // "Zebra". `sheet_order` is `Vm`'s parallel, insertion-ordered sheet
    // list; see its doc comment for how it's kept in sync with `sheets`.
    let sheet_names = vm.sheet_order.clone();

    // Shared strings get their indices as the worksheets are written (sheet
    // by sheet, row-major), so each string cell is looked up once. The
    // index borrows the cells' own strings.
    let mut str_index = StrIndex::default();
    let mut source_shared_strings_xml: Option<String> = None;

    let passthrough_source = vm.loaded_workbook_path.as_deref().filter(|p| {
        let l = p.to_lowercase();
        l.ends_with(".xlsx") || l.ends_with(".xlsm")
    });
    let is_xlsm_output = path.to_lowercase().ends_with(".xlsm");

    let mut passthrough: Vec<(String, Vec<u8>)> = Vec::new();
    let mut passthrough_source_names: Vec<String> = Vec::new();
    let mut source_archive_for_save: Option<zip::ZipArchive<std::fs::File>> = None;
    let mut defer_source_shared_strings = false;
    let mut source_phonetic_strings: std::collections::HashMap<String, String> =
        std::collections::HashMap::new();
    let mut has_vba = false;
    let mut carried_overrides: Vec<(String, String)> = Vec::new();
    // Other workbook-level relationships (theme, calcChain, etc.) whose target part
    // survives as a passthrough entry -- see the loop below for why this is needed at
    // all: a part being copied through byte-for-byte does NOT mean anything still
    // references it. Excel found and confirmed this live (a real .xlsm's own
    // theme/theme1.xml, copied through correctly, refused to open at all once its
    // workbook.xml.rels relationship vanished -- an orphaned part, not just a stale
    // one). (Type, Target) pairs; Target is re-relativized against "xl/" by
    // build_xlsx_workbook_rels, matching how workbook.xml.rels' own Target values work.
    let mut carried_rels: Vec<(String, String)> = Vec::new();
    let mut source_workbook_rels_xml: Option<String> = None;
    let mut source_relationship_parts: std::collections::HashMap<String, String> =
        std::collections::HashMap::new();
    let mut original_drawing_relationship_max: std::collections::HashMap<String, u32> =
        std::collections::HashMap::new();
    let mut surviving_source_parts = std::collections::HashSet::new();
    // Same idea as `carried_rels`, but for the root `_rels/.rels` file (docProps/core.xml,
    // docProps/app.xml, ...) -- see `carried_rels`'s own comment below for why this is
    // needed at all.
    let mut carried_root_rels: Vec<(String, String)> = Vec::new();
    // xl/styles.xml is writer-owned (never enters the generic `passthrough` loop
    // below, via `is_writer_owned_part`) but, unlike the other writer-owned parts,
    // its CONTENT is conditionally passed through rather than always regenerated
    // from the hardcoded `XLSX_STYLES` minimal stylesheet -- these raw bytes are the
    // starting point either way, byte-for-byte when nothing touched styles (still true
    // for every VBA statement -- `Range.Interior.Color =`/`.NumberFormat =` remain
    // explicit no-ops), or as `resolve_pending_number_formats`'s input when
    // `set_number_format` (0.15.0-A) has pending edits. See `docs/xlsx-architecture.md`.
    let mut passthrough_styles: Option<Vec<u8>> = None;
    // Original worksheet XML text, keyed by lowercased sheet name (matching
    // `worksheet_origins`'/`sheet_names()`'s own key space) — the source for
    // 0.10.0-B's opaque-fragment passthrough (see `write_xlsx_sheet`'s
    // `root_attrs`/`sheet_views` params). Only populated for sheets with a known
    // `WorksheetOrigin` whose `original_part_name` resolves to a real passthrough
    // entry; a new sheet (no origin) or an .ods source (no `raw_entries` at all)
    // falls back to `write_xlsx_sheet`'s hardcoded minimal defaults.
    // Worksheet source XML is consumed one sheet at a time during output. Keeping
    // ownership here (rather than cloning fragments) lets completed sheets release
    // their full source text before the next sheet is streamed.
    let mut sheet_source_xml: HashMap<String, String> = HashMap::new();
    // Original xl/workbook.xml text -- the source for 0.10.0-C's opaque-fragment
    // passthrough (see `OpaqueWorkbookFragments`), same mechanism as `sheet_source_xml`
    // above but for the single, fixed-path workbook part rather than per-sheet parts.
    let mut workbook_source_xml: Option<String> = None;
    // Every "xl/worksheets/sheetN.xml" part number that ever existed in the SOURCE file
    // -- not just the sheets that survived to this save. A fresh worksheet part name
    // (0.10.0-D's WorksheetOutputPlan, see below) must never collide with one of these,
    // including a deleted sheet's original number -- a deliberate, permanent policy
    // (never reuse a freed number), not merely a stopgap made moot by D4's pruning below:
    // reuse would let a stale, not-yet-understood future reference collide with a
    // brand-new sheet, which pruning's own "reachable elsewhere" analysis cannot rule out
    // for parts this writer has never modeled at all.
    let mut reserved_sheet_part_numbers: Vec<u32> = Vec::new();
    // Same policy as `reserved_sheet_part_numbers`, for `xl/tables/tableN.xml`
    // (0.16.0-A3's `create_table`) -- empty for a from-scratch `Vm` (nothing to reserve).
    let mut reserved_table_part_numbers: Vec<u32> = Vec::new();
    // Every part name in the source package, so freshly created comments/VML
    // parts never reuse a name (even one this save drops).
    let mut source_part_names: std::collections::HashSet<String> = std::collections::HashSet::new();
    let allow_sheet_rename = vm.ooxml_structural_edit_dirty && vm.sheet_rename_only;
    let has_chart_series_edits = !vm.chart_series_edits.is_empty();
    let has_chart_creations = !vm.chart_creations.is_empty();
    let has_chart_series_line_color_edits = !vm.chart_series_line_color_edits.is_empty();
    let has_chart_series_fill_color_edits = !vm.chart_series_fill_color_edits.is_empty();
    let has_chart_title_edits = !vm.chart_title_edits.is_empty();
    let has_chart_legend_position_edits = !vm.chart_legend_position_edits.is_empty();
    let has_chart_style_edits = !vm.chart_style_edits.is_empty();
    let has_chart_axis_title_edits = !vm.chart_axis_title_edits.is_empty();
    let has_chart_legend_overlay_edits = !vm.chart_legend_overlay_edits.is_empty();
    let has_chart_data_labels_edits = !vm.chart_data_labels_edits.is_empty();
    let has_pivot_source_edits = !vm.pivot_source_edits.is_empty();
    let has_drawing_anchor_edits = !vm.drawing_anchor_edits.is_empty();
    let has_drawing_shape_name_edits = !vm.drawing_shape_name_edits.is_empty();
    let has_drawing_shape_description_edits = !vm.drawing_shape_description_edits.is_empty();
    let has_drawing_shape_title_edits = !vm.drawing_shape_title_edits.is_empty();
    let has_drawing_shape_text_edits = !vm.drawing_shape_text_edits.is_empty();
    let has_drawing_shape_text_run_edits = !vm.drawing_shape_text_run_edits.is_empty();
    let has_drawing_shape_hidden_edits = !vm.drawing_shape_hidden_edits.is_empty();
    let has_drawing_shape_rotation_edits = !vm.drawing_shape_rotation_edits.is_empty();
    let has_drawing_shape_flip_edits = !vm.drawing_shape_flip_edits.is_empty();
    let has_drawing_shape_fill_edits = !vm.drawing_shape_fill_edits.is_empty();
    let has_drawing_shape_line_edits = !vm.drawing_shape_line_edits.is_empty();
    let has_drawing_shape_line_width_edits = !vm.drawing_shape_line_width_edits.is_empty();
    let has_drawing_shape_line_dash_edits = !vm.drawing_shape_line_dash_edits.is_empty();
    let has_drawing_shape_geometry_edits = !vm.drawing_shape_geometry_edits.is_empty();
    // Keep writer-owned static package parts regenerated. A source raw copy can
    // carry source-only defaults or relationship-id ordering that is valid in
    // isolation but diverges from the writer's carried relationship contract.
    // The stricter path is also required by the paired ZIP-part gate.
    let defer_source_static_parts = false;

    if let Some(source_path) = passthrough_source {
        let source_file = std::fs::File::open(source_path).map_err(|e| e.to_string())?;
        let mut source_archive = zip::ZipArchive::new(source_file).map_err(|e| e.to_string())?;
        reader::validate_raw_zip_archive(&mut source_archive)?;
        let mut raw_entries =
            reader::read_raw_zip_entries_with_shells(&mut source_archive, &vm.loaded_sheet_shells)?;
        source_archive_for_save = Some(source_archive);
        for chart_part in vm.chart_series_edits.keys() {
            if !raw_entries.contains_key(chart_part) {
                return Err(format!(
                    "chart series edit rejected: source workbook has no {chart_part}"
                ));
            }
        }
        for chart in &vm.chart_creations {
            if !raw_entries.contains_key(&chart.drawing_part) {
                return Err(format!(
                    "chart creation rejected: source workbook has no {}",
                    chart.drawing_part
                ));
            }
            let rels = part_rels_name(&chart.drawing_part);
            if !raw_entries.contains_key(&rels) {
                return Err(format!(
                    "chart creation rejected: drawing has no relationship part {}",
                    rels
                ));
            }
        }
        for chart_part in vm.chart_series_line_color_edits.keys() {
            if !raw_entries.contains_key(chart_part) {
                return Err(format!(
                    "chart series line color edit rejected: source workbook has no {chart_part}"
                ));
            }
        }
        for chart_part in vm.chart_series_fill_color_edits.keys() {
            if !raw_entries.contains_key(chart_part) {
                return Err(format!(
                    "chart series fill color edit rejected: source workbook has no {chart_part}"
                ));
            }
        }
        for chart_part in vm.chart_title_edits.keys() {
            if !raw_entries.contains_key(chart_part) {
                return Err(format!(
                    "chart title edit rejected: source workbook has no {chart_part}"
                ));
            }
        }
        for chart_part in vm.chart_legend_position_edits.keys() {
            if !raw_entries.contains_key(chart_part) {
                return Err(format!(
                    "chart legend position edit rejected: source workbook has no {chart_part}"
                ));
            }
        }
        for chart_part in vm.chart_style_edits.keys() {
            if !raw_entries.contains_key(chart_part) {
                return Err(format!(
                    "chart style edit rejected: source workbook has no {chart_part}"
                ));
            }
        }
        for chart_part in vm.chart_axis_title_edits.keys() {
            if !raw_entries.contains_key(chart_part) {
                return Err(format!(
                    "chart axis title edit rejected: source workbook has no {chart_part}"
                ));
            }
        }
        for chart_part in vm.chart_legend_overlay_edits.keys() {
            if !raw_entries.contains_key(chart_part) {
                return Err(format!(
                    "chart legend overlay edit rejected: source workbook has no {chart_part}"
                ));
            }
        }
        for chart_part in vm.chart_data_labels_edits.keys() {
            if !raw_entries.contains_key(chart_part) {
                return Err(format!(
                    "chart data-labels edit rejected: source workbook has no {chart_part}"
                ));
            }
        }
        for cache_part in vm.pivot_source_edits.keys() {
            if !raw_entries.contains_key(cache_part) {
                return Err(format!(
                    "Pivot source edit rejected: source workbook has no {cache_part}"
                ));
            }
        }
        for drawing_part in vm.drawing_anchor_edits.keys() {
            if !raw_entries.contains_key(drawing_part) {
                return Err(format!(
                    "drawing anchor edit rejected: source workbook has no {drawing_part}"
                ));
            }
        }
        for drawing_part in vm.drawing_shape_name_edits.keys() {
            if !raw_entries.contains_key(drawing_part) {
                return Err(format!(
                    "drawing shape edit rejected: source workbook has no {drawing_part}"
                ));
            }
        }
        for drawing_part in vm.drawing_shape_description_edits.keys() {
            if !raw_entries.contains_key(drawing_part) {
                return Err(format!(
                    "drawing shape edit rejected: source workbook has no {drawing_part}"
                ));
            }
        }
        for drawing_part in vm.drawing_shape_title_edits.keys() {
            if !raw_entries.contains_key(drawing_part) {
                return Err(format!(
                    "drawing shape edit rejected: source workbook has no {drawing_part}"
                ));
            }
        }
        for drawing_part in vm.drawing_shape_text_edits.keys() {
            if !raw_entries.contains_key(drawing_part) {
                return Err(format!(
                    "drawing shape text edit rejected: source workbook has no {drawing_part}"
                ));
            }
        }
        for drawing_part in vm.drawing_shape_text_run_edits.keys() {
            if !raw_entries.contains_key(drawing_part) {
                return Err(format!(
                    "drawing shape text run edit rejected: source workbook has no {drawing_part}"
                ));
            }
        }
        for drawing_part in vm.drawing_shape_hidden_edits.keys() {
            if !raw_entries.contains_key(drawing_part) {
                return Err(format!(
                    "drawing hidden edit rejected: source workbook has no {drawing_part}"
                ));
            }
        }
        for drawing_part in vm.drawing_shape_rotation_edits.keys() {
            if !raw_entries.contains_key(drawing_part) {
                return Err(format!(
                    "drawing shape rotation edit rejected: source workbook has no {drawing_part}"
                ));
            }
        }
        for drawing_part in vm.drawing_shape_flip_edits.keys() {
            if !raw_entries.contains_key(drawing_part) {
                return Err(format!(
                    "drawing shape flip edit rejected: source workbook has no {drawing_part}"
                ));
            }
        }
        for drawing_part in vm.drawing_shape_fill_edits.keys() {
            if !raw_entries.contains_key(drawing_part) {
                return Err(format!(
                    "drawing shape fill edit rejected: source workbook has no {drawing_part}"
                ));
            }
        }
        for drawing_part in vm.drawing_shape_line_edits.keys() {
            if !raw_entries.contains_key(drawing_part) {
                return Err(format!(
                    "drawing shape line edit rejected: source workbook has no {drawing_part}"
                ));
            }
        }
        for drawing_part in vm.drawing_shape_line_width_edits.keys() {
            if !raw_entries.contains_key(drawing_part) {
                return Err(format!(
                    "drawing shape line-width edit rejected: source workbook has no {drawing_part}"
                ));
            }
        }
        for drawing_part in vm.drawing_shape_line_dash_edits.keys() {
            if !raw_entries.contains_key(drawing_part) {
                return Err(format!(
                    "drawing shape line-dash edit rejected: source workbook has no {drawing_part}"
                ));
            }
        }
        for drawing_part in vm.drawing_shape_geometry_edits.keys() {
            if !raw_entries.contains_key(drawing_part) {
                return Err(format!(
                    "drawing shape geometry edit rejected: source workbook has no {drawing_part}"
                ));
            }
        }
        if let Some(source_archive) = source_archive_for_save.as_mut()
            && let Ok(mut entry) = source_archive.by_name("xl/sharedStrings.xml")
        {
            // Compared with the new index once the worksheets are written.
            let mut bytes = Vec::new();
            entry.read_to_end(&mut bytes).map_err(|e| e.to_string())?;
            source_shared_strings_xml = Some(reader::decode_xml_part(bytes)?);
        }
        if vm.ooxml_structural_edit_dirty
            && has_unrewritable_structural_ooxml_refs(&raw_entries, allow_sheet_rename)
        {
            return Err(
                "OOXML structural edit rejected: chart/drawing or pivot references cannot yet be rewritten safely; save without the structural edit or use a workbook without these objects".to_string(),
            );
        }
        has_vba = is_xlsm_output && raw_entries.keys().any(|n| n.starts_with("xl/vbaProject"));
        // These parts are writer-owned or parsed into dedicated structures. Move
        // them out of the raw map instead of cloning them while retaining the map.
        passthrough_styles = raw_entries.remove("xl/styles.xml");
        workbook_source_xml = raw_entries
            .remove("xl/workbook.xml")
            .and_then(|bytes| reader::decode_xml_part(bytes).ok());
        reserved_sheet_part_numbers = raw_entries
            .keys()
            .filter_map(|name| parse_sheet_part_number(name))
            .collect();
        reserved_table_part_numbers = raw_entries
            .keys()
            .filter_map(|name| parse_table_part_number(name))
            .collect();
        source_part_names = raw_entries.keys().cloned().collect();

        let (defaults, overrides) = raw_entries
            .remove("[Content_Types].xml")
            .and_then(|b| reader::decode_xml_part(b).ok())
            .map(|xml| reader::content_type_decls(&xml))
            .unwrap_or_default();

        // 0.10.0-D4: a deleted sheet's exclusively-reachable parts (its own worksheet
        // .rels, and whatever THAT points at, transitively) must never enter
        // `passthrough` at all -- computed here, before the loop below, so both this
        // loop's `carried_overrides` and the `carry_over_rels` calls after it (which
        // filter to targets present `&passthrough`) automatically treat a pruned part as
        // gone, with no separate cleanup pass needed.
        let prunable_parts =
            deleted_sheet_prunable_parts(&raw_entries, &vm.worksheet_origins, &sheet_names);

        // Worksheet XML is writer-owned after its opaque fragments have been
        // captured. Move it out only after the deletion graph has consumed the
        // raw entry names, avoiding a second copy while preserving that analysis.
        for (sheet_key, origin) in &vm.worksheet_origins {
            if let Some(part) = &origin.original_part_name
                && let Some(bytes) = raw_entries.remove(part)
                && let Ok(text) = reader::decode_xml_part(bytes)
            {
                sheet_source_xml.insert(sheet_key.clone(), text);
            }
        }

        // 0.16.0-A2: `edit_table`/structural-edit shifts record `TableEditOp`s against
        // the table's own `source_part` rather than mutating `xl/tables/*.xml` directly
        // (surgical patch, not reserialize -- see `TableDef::pending_edits`'s doc
        // comment). Keyed by part path since each table part is 1:1 with one `TableDef`.
        let table_edits: std::collections::HashMap<&str, &[reader::TableEditOp]> = vm
            .tables
            .values()
            .flatten()
            .filter(|t| !t.pending_edits.is_empty() && !t.source_part.is_empty())
            .map(|t| (t.source_part.as_str(), t.pending_edits.as_slice()))
            .collect();
        let mut table_source_archive = if table_edits.is_empty() {
            None
        } else {
            let source_file = std::fs::File::open(source_path).map_err(|e| e.to_string())?;
            let mut archive = zip::ZipArchive::new(source_file).map_err(|e| e.to_string())?;
            reader::validate_raw_zip_archive(&mut archive)?;
            Some(archive)
        };
        let drop_external_links = vm.external_links_policy == reader::ExternalLinksPolicy::Drop;
        let passthrough_names: std::collections::HashSet<String> = raw_entries
            .keys()
            .filter(|name| !is_writer_owned_part(name))
            .filter(|name| is_xlsm_output || !name.starts_with("xl/vbaProject"))
            .filter(|name| !prunable_parts.contains(*name))
            .filter(|name| !(drop_external_links && name.starts_with("xl/externalLinks/")))
            .cloned()
            .collect();
        surviving_source_parts.extend(passthrough_names.iter().cloned());
        // Carry relationship metadata before consuming `raw_entries`; the byte payloads
        // themselves are moved into `passthrough` below, avoiding a second in-memory copy.
        carried_rels.extend(carry_over_rels(
            &raw_entries,
            "xl/_rels/workbook.xml.rels",
            "xl/",
            &passthrough_names,
            &[
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings",
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles",
                "http://schemas.microsoft.com/office/2006/relationships/vbaProject",
            ],
        ));
        if drop_external_links {
            carried_rels.retain(|(ty, _)| !ty.ends_with("/externalLink"));
        }
        carried_root_rels.extend(carry_over_rels(
            &raw_entries,
            "_rels/.rels",
            "",
            &passthrough_names,
            &["http://schemas.openxmlformats.org/package/2006/relationships/officeDocument"],
        ));

        // Relationship connectivity and pruning have consumed the source bytes by this
        // point. Move each relationship XML into its dedicated map instead of cloning it;
        // the raw map keeps only an empty marker so the final writer can reopen the source
        // ZIP for every unchanged relationship part.
        for name in passthrough_names
            .iter()
            .filter(|name| name.ends_with(".rels"))
        {
            if let Some(bytes) = raw_entries.get_mut(name) {
                let owned = std::mem::take(bytes);
                if let Ok(xml) = reader::decode_xml_part(owned) {
                    source_relationship_parts.insert(name.clone(), xml);
                }
            }
        }
        source_workbook_rels_xml = raw_entries
            .remove("xl/_rels/workbook.xml.rels")
            .and_then(|bytes| reader::decode_xml_part(bytes).ok());

        for (name, bytes) in raw_entries {
            if is_writer_owned_part(&name) {
                continue;
            }
            // Excel's own "Save As .xlsx" behavior: a macro project never
            // survives into a workbook declared non-macro-enabled.
            if !is_xlsm_output && name.starts_with("xl/vbaProject") {
                continue;
            }
            if prunable_parts.contains(&name) {
                continue;
            }
            if drop_external_links && name.starts_with("xl/externalLinks/") {
                continue;
            }
            let bytes = match table_edits.get(name.as_str()) {
                Some(edits) => {
                    let source_bytes = if bytes.is_empty() {
                        let archive = table_source_archive
                            .as_mut()
                            .expect("table edits have a source archive");
                        let mut source_bytes = Vec::new();
                        reader::copy_raw_zip_entry(archive, &name, &mut source_bytes)?;
                        source_bytes
                    } else {
                        bytes
                    };
                    let xml = String::from_utf8_lossy(&source_bytes);
                    reader::apply_table_edits(&xml, edits).into_bytes()
                }
                None => bytes,
            };
            let bytes = if (allow_sheet_rename
                || has_chart_series_edits
                || has_chart_series_line_color_edits
                || has_chart_series_fill_color_edits
                || has_chart_title_edits
                || has_chart_legend_position_edits
                || has_chart_style_edits
                || has_chart_axis_title_edits
                || has_chart_legend_overlay_edits
                || has_chart_data_labels_edits)
                && name.starts_with("xl/charts/")
            {
                let bytes = if bytes.is_empty() {
                    reader::read_raw_zip_entry_if_present(source_path, &name)?
                        .ok_or_else(|| format!("chart part disappeared from source ZIP: {name}"))?
                } else {
                    bytes
                };
                let mut chart = String::from_utf8(bytes).map_err(|_| {
                    format!("chart part is not UTF-8 and cannot be safely rewritten: {name}")
                })?;
                if allow_sheet_rename {
                    chart = rewrite_chart_sheet_refs(&chart, &vm.sheet_renames_since_load)?;
                }
                if let Some(edits) = vm.chart_series_edits.get(&name) {
                    chart = rewrite_chart_series_formulas(&chart, edits)?;
                    chart = rewrite_chart_series_caches(&chart, edits)?;
                }
                if let Some(edits) = vm.chart_series_line_color_edits.get(&name) {
                    chart = rewrite_chart_series_line_colors(&chart, edits)?;
                }
                if let Some(edits) = vm.chart_series_fill_color_edits.get(&name) {
                    chart = rewrite_chart_series_fill_colors(&chart, edits)?;
                }
                if let Some(edit) = vm.chart_title_edits.get(&name) {
                    chart = rewrite_chart_title(&chart, &edit.text)?;
                }
                if let Some(edit) = vm.chart_legend_position_edits.get(&name) {
                    chart = rewrite_chart_legend_position(&chart, &edit.position)?;
                }
                if let Some(edit) = vm.chart_style_edits.get(&name) {
                    chart = rewrite_chart_style(&chart, edit.style)?;
                }
                if let Some(edits) = vm.chart_axis_title_edits.get(&name) {
                    chart = rewrite_chart_axis_titles(&chart, edits)?;
                }
                if let Some(edit) = vm.chart_legend_overlay_edits.get(&name) {
                    chart = rewrite_chart_legend_overlay(&chart, edit.overlay)?;
                }
                if let Some(edit) = vm.chart_data_labels_edits.get(&name) {
                    if let Some(show_value) = edit.show_value {
                        chart = rewrite_chart_data_labels_show_value(&chart, show_value)?;
                    }
                    if let Some(show_category) = edit.show_category {
                        chart =
                            rewrite_chart_data_labels_flag(&chart, "showCatName", show_category)?;
                    }
                    if let Some(show_series_name) = edit.show_series_name {
                        chart = rewrite_chart_data_labels_flag(
                            &chart,
                            "showSerName",
                            show_series_name,
                        )?;
                    }
                    if let Some(show_percent) = edit.show_percent {
                        chart =
                            rewrite_chart_data_labels_flag(&chart, "showPercent", show_percent)?;
                    }
                    if let Some(show_leader_lines) = edit.show_leader_lines {
                        chart = rewrite_chart_data_labels_flag(
                            &chart,
                            "showLeaderLines",
                            show_leader_lines,
                        )?;
                    }
                    if let Some(show_bubble_size) = edit.show_bubble_size {
                        chart = rewrite_chart_data_labels_flag(
                            &chart,
                            "showBubbleSize",
                            show_bubble_size,
                        )?;
                    }
                    if let Some(show_legend_key) = edit.show_legend_key {
                        chart = rewrite_chart_data_labels_flag(
                            &chart,
                            "showLegendKey",
                            show_legend_key,
                        )?;
                    }
                    if let Some(position) = edit.position.as_deref() {
                        chart = rewrite_chart_data_labels_position(&chart, position)?;
                    }
                    if let Some(number_format) = edit.number_format.as_deref() {
                        chart = rewrite_chart_data_labels_number_format(&chart, number_format)?;
                    }
                    if let Some(separator) = edit.separator.as_deref() {
                        chart = rewrite_chart_data_labels_separator(&chart, separator)?;
                    }
                }
                chart.into_bytes()
            } else if (allow_sheet_rename || has_pivot_source_edits)
                && name.starts_with("xl/pivotCache/")
            {
                let bytes = if bytes.is_empty() {
                    reader::read_raw_zip_entry_if_present(source_path, &name)?.ok_or_else(|| {
                        format!("pivot cache part disappeared from source ZIP: {name}")
                    })?
                } else {
                    bytes
                };
                let mut pivot = String::from_utf8(bytes).map_err(|_| {
                    format!("pivot cache part is not UTF-8 and cannot be safely rewritten: {name}")
                })?;
                if allow_sheet_rename {
                    pivot = rewrite_pivot_cache_sheet_refs(&pivot, &vm.sheet_renames_since_load)?;
                }
                if let Some(edit) = vm.pivot_source_edits.get(&name) {
                    if edit.sheet.is_some() || edit.reference.is_some() {
                        pivot = rewrite_pivot_worksheet_source(&pivot, edit)?;
                    }
                    if let Some(enabled) = edit.refresh_on_load {
                        pivot = rewrite_pivot_cache_refresh_on_load(&pivot, enabled)?;
                    }
                    if !edit.field_captions.is_empty() {
                        pivot = rewrite_pivot_cache_field_captions(&pivot, &edit.field_captions)?;
                    }
                }
                pivot.into_bytes()
            } else if (has_chart_creations
                || has_drawing_anchor_edits
                || has_drawing_shape_name_edits
                || has_drawing_shape_description_edits
                || has_drawing_shape_title_edits
                || has_drawing_shape_text_edits
                || has_drawing_shape_text_run_edits
                || has_drawing_shape_hidden_edits
                || has_drawing_shape_rotation_edits
                || has_drawing_shape_flip_edits
                || has_drawing_shape_fill_edits
                || has_drawing_shape_line_edits
                || has_drawing_shape_line_width_edits
                || has_drawing_shape_line_dash_edits
                || has_drawing_shape_geometry_edits)
                && (vm
                    .chart_creations
                    .iter()
                    .any(|chart| chart.drawing_part == name)
                    || vm.drawing_anchor_edits.contains_key(&name)
                    || vm.drawing_shape_name_edits.contains_key(&name)
                    || vm.drawing_shape_description_edits.contains_key(&name)
                    || vm.drawing_shape_title_edits.contains_key(&name)
                    || vm.drawing_shape_text_edits.contains_key(&name)
                    || vm.drawing_shape_text_run_edits.contains_key(&name)
                    || vm.drawing_shape_hidden_edits.contains_key(&name)
                    || vm.drawing_shape_rotation_edits.contains_key(&name)
                    || vm.drawing_shape_flip_edits.contains_key(&name)
                    || vm.drawing_shape_fill_edits.contains_key(&name)
                    || vm.drawing_shape_line_edits.contains_key(&name)
                    || vm.drawing_shape_line_width_edits.contains_key(&name)
                    || vm.drawing_shape_line_dash_edits.contains_key(&name)
                    || vm.drawing_shape_geometry_edits.contains_key(&name))
                && name.starts_with("xl/drawings/")
                && name.ends_with(".xml")
                && !name.contains("/_rels/")
            {
                let bytes = if bytes.is_empty() {
                    reader::read_raw_zip_entry_if_present(source_path, &name)?.ok_or_else(|| {
                        format!("drawing part disappeared from source ZIP: {name}")
                    })?
                } else {
                    bytes
                };
                let drawing = String::from_utf8(bytes).map_err(|_| {
                    format!("drawing part is not UTF-8 and cannot be safely rewritten: {name}")
                })?;
                let drawing = if let Some(edits) = vm.drawing_anchor_edits.get(&name) {
                    rewrite_drawing_anchors(&drawing, edits)?
                } else {
                    drawing
                };
                let drawing = if let Some(edits) = vm.drawing_shape_name_edits.get(&name) {
                    rewrite_drawing_shape_attribute(&drawing, edits, "name")?
                } else {
                    drawing
                };
                let drawing = if let Some(edits) = vm.drawing_shape_description_edits.get(&name) {
                    rewrite_drawing_shape_attribute(&drawing, edits, "descr")?
                } else {
                    drawing
                };
                let drawing = if let Some(edits) = vm.drawing_shape_title_edits.get(&name) {
                    rewrite_drawing_shape_attribute(&drawing, edits, "title")?
                } else {
                    drawing
                };
                let drawing = if let Some(edits) = vm.drawing_shape_text_edits.get(&name) {
                    rewrite_drawing_shape_text(&drawing, edits)?
                } else {
                    drawing
                };
                let drawing = if let Some(edits) = vm.drawing_shape_text_run_edits.get(&name) {
                    rewrite_drawing_shape_text_runs(&drawing, edits)?
                } else {
                    drawing
                };
                let drawing = if let Some(edits) = vm.drawing_shape_hidden_edits.get(&name) {
                    let edits = edits
                        .iter()
                        .map(|(&index, &hidden)| {
                            (index, if hidden { "1" } else { "0" }.to_string())
                        })
                        .collect();
                    rewrite_drawing_shape_attribute(&drawing, &edits, "hidden")?
                } else {
                    drawing
                };
                let drawing = if let Some(edits) = vm.drawing_shape_rotation_edits.get(&name) {
                    rewrite_drawing_shape_rotation(&drawing, edits)?
                } else {
                    drawing
                };
                let drawing = if let Some(edits) = vm.drawing_shape_flip_edits.get(&name) {
                    rewrite_drawing_shape_flip(&drawing, edits)?
                } else {
                    drawing
                };
                let drawing = if let Some(edits) = vm.drawing_shape_fill_edits.get(&name) {
                    rewrite_drawing_shape_fill(&drawing, edits)?
                } else {
                    drawing
                };
                let drawing = if let Some(edits) = vm.drawing_shape_line_edits.get(&name) {
                    rewrite_drawing_shape_line_color(&drawing, edits)?
                } else {
                    drawing
                };
                let drawing = if let Some(edits) = vm.drawing_shape_line_width_edits.get(&name) {
                    rewrite_drawing_shape_line_width(&drawing, edits)?
                } else {
                    drawing
                };
                let drawing = if let Some(edits) = vm.drawing_shape_line_dash_edits.get(&name) {
                    rewrite_drawing_shape_line_dash(&drawing, edits)?
                } else {
                    drawing
                };
                let drawing = if let Some(edits) = vm.drawing_shape_geometry_edits.get(&name) {
                    rewrite_drawing_shape_geometry(&drawing, edits)?
                } else {
                    drawing
                };
                let mut drawing = drawing;
                for (global_index, chart) in vm
                    .chart_creations
                    .iter()
                    .enumerate()
                    .filter(|(_, chart)| chart.drawing_part == name)
                {
                    let chart_part = format!("xl/charts/chart-new-{}.xml", global_index + 1);
                    let rels_name = part_rels_name(&name);
                    let rels = source_relationship_parts
                        .get(&rels_name)
                        .ok_or_else(|| format!("drawing relationships are missing: {rels_name}"))?;
                    let same_drawing_before = vm.chart_creations[..global_index]
                        .iter()
                        .filter(|previous| previous.drawing_part == chart.drawing_part)
                        .count();
                    let base_max = *original_drawing_relationship_max
                        .entry(rels_name.clone())
                        .or_insert_with(|| {
                            reader::relationship_ids(rels)
                                .iter()
                                .filter_map(|id| {
                                    id.strip_prefix("rId").and_then(|n| n.parse::<u32>().ok())
                                })
                                .max()
                                .unwrap_or(0)
                        });
                    let next_id = base_max + same_drawing_before as u32 + 1;
                    drawing = append_created_chart_to_drawing(
                        &drawing,
                        &format!("rId{next_id}"),
                        &chart_part,
                        chart,
                        global_index,
                    )?;
                }
                drawing.into_bytes()
            } else {
                bytes
            };
            // Analysis/structural XML remains in memory. Other parts are copied
            // on demand from the source ZIP at the final output stage, avoiding
            // a second resident payload.
            let needed_for_save = name == "[Content_Types].xml"
                || name == "xl/workbook.xml"
                || name == "xl/styles.xml"
                || (allow_sheet_rename
                    && ((name.starts_with("xl/charts/") && name.ends_with(".xml"))
                        || (name.starts_with("xl/pivotCache/") && name.ends_with(".xml"))))
                || ((has_chart_series_edits
                    || has_chart_series_line_color_edits
                    || has_chart_series_fill_color_edits
                    || has_chart_title_edits
                    || has_chart_legend_position_edits
                    || has_chart_style_edits
                    || has_chart_axis_title_edits
                    || has_chart_legend_overlay_edits
                    || has_chart_data_labels_edits)
                    && name.starts_with("xl/charts/")
                    && name.ends_with(".xml"))
                || (has_pivot_source_edits
                    && name.starts_with("xl/pivotCache/")
                    && name.ends_with(".xml"))
                || ((has_chart_creations
                    || has_drawing_anchor_edits
                    || has_drawing_shape_name_edits
                    || has_drawing_shape_description_edits
                    || has_drawing_shape_title_edits
                    || has_drawing_shape_text_edits
                    || has_drawing_shape_text_run_edits
                    || has_drawing_shape_hidden_edits
                    || has_drawing_shape_rotation_edits
                    || has_drawing_shape_flip_edits
                    || has_drawing_shape_fill_edits
                    || has_drawing_shape_line_edits
                    || has_drawing_shape_line_width_edits
                    || has_drawing_shape_line_dash_edits
                    || has_drawing_shape_geometry_edits)
                    && (vm.chart_creations.iter().any(|chart| chart.drawing_part == name)
                        || vm.drawing_anchor_edits.contains_key(&name)
                        || vm.drawing_shape_name_edits.contains_key(&name)
                        || vm.drawing_shape_description_edits.contains_key(&name)
                        || vm.drawing_shape_title_edits.contains_key(&name)
                        || vm.drawing_shape_text_edits.contains_key(&name)
                        || vm.drawing_shape_text_run_edits.contains_key(&name)
                        || vm.drawing_shape_hidden_edits.contains_key(&name)
                        || vm.drawing_shape_rotation_edits.contains_key(&name)
                        || vm.drawing_shape_flip_edits.contains_key(&name)
                        || vm.drawing_shape_fill_edits.contains_key(&name)
                        || vm.drawing_shape_line_edits.contains_key(&name)
                        || vm.drawing_shape_line_width_edits.contains_key(&name)
                        || vm.drawing_shape_line_dash_edits.contains_key(&name))
                    && name.starts_with("xl/drawings/")
                    && name.ends_with(".xml"))
                || (name.starts_with("xl/worksheets/") && !name.contains("/_rels/"))
                // An untouched table can be copied directly from the source ZIP;
                // retain its XML only when a surgical TableEditOp needs to patch it.
                || (name.starts_with("xl/tables/") && table_edits.contains_key(name.as_str()));
            if needed_for_save {
                passthrough.push((name.clone(), bytes));
            } else {
                passthrough_source_names.push(name.clone());
            }

            // Resolve this part's real declared content type from the source's
            // own [Content_Types].xml — exact Override first, then extension
            // Default — instead of guessing. xml/rels extensions are already
            // covered by this writer's own baseline <Default> entries below.
            let part_name = format!("/{}", name);
            let resolved = overrides
                .iter()
                .find(|(p, _)| p == &part_name)
                .map(|(_, ct)| ct.clone())
                .or_else(|| {
                    let ext = name.rsplit('.').next().unwrap_or("");
                    if ext == "xml" || ext == "rels" {
                        None
                    } else {
                        defaults
                            .iter()
                            .find(|(e, _)| e == ext)
                            .map(|(_, ct)| ct.clone())
                    }
                })
                .or_else(|| {
                    // Defensive fallback for a malformed/incomplete source —
                    // an Override, not a blanket <Default Extension="bin">,
                    // which would also mis-declare a sibling part like
                    // xl/printerSettings/printerSettings1.bin.
                    if name.starts_with("xl/vbaProject") {
                        Some("application/vnd.ms-office.vbaProject".to_string())
                    } else {
                        None
                    }
                });
            if let Some(ct) = resolved {
                carried_overrides.push((part_name, ct));
            }
        }

        // Add newly-created charts after the source pass so their parts and the
        // patched Drawing relationship XML are written through the same
        // passthrough channel as other surgical OOXML edits.
        for (index, chart) in vm.chart_creations.iter().enumerate() {
            let chart_part = format!("xl/charts/chart-new-{}.xml", index + 1);
            passthrough.push((
                chart_part.clone(),
                render_created_chart_xml(chart, index).into_bytes(),
            ));
            if surviving_source_parts.contains("xl/charts/style1.xml")
                && surviving_source_parts.contains("xl/charts/colors1.xml")
            {
                let chart_rels_name = format!("xl/charts/_rels/chart-new-{}.xml.rels", index + 1);
                let chart_rels = render_created_chart_relationships();
                source_relationship_parts.insert(chart_rels_name.clone(), chart_rels.clone());
                passthrough.push((chart_rels_name, chart_rels.into_bytes()));
            }
            // The created chart is part of this output, so the worksheet's `<drawing>`
            // owner check below must see it as a surviving target. Without this the
            // Drawing's new chart relationship looks dangling and the sheet loses its
            // `<drawing r:id>` element, hiding every chart and image in that Drawing.
            surviving_source_parts.insert(chart_part.clone());
            carried_overrides.push((
                format!("/{chart_part}"),
                "application/vnd.openxmlformats-officedocument.drawingml.chart+xml".to_string(),
            ));
            let rels_name = part_rels_name(&chart.drawing_part);
            let rels = source_relationship_parts
                .get(&rels_name)
                .ok_or_else(|| format!("drawing relationships are missing: {rels_name}"))?;
            let same_drawing_before = vm.chart_creations[..index]
                .iter()
                .filter(|previous| previous.drawing_part == chart.drawing_part)
                .count();
            let base_max = *original_drawing_relationship_max
                .entry(rels_name.clone())
                .or_insert_with(|| {
                    reader::relationship_ids(rels)
                        .iter()
                        .filter_map(|id| id.strip_prefix("rId").and_then(|n| n.parse::<u32>().ok()))
                        .max()
                        .unwrap_or(0)
                });
            let next_id = base_max + same_drawing_before as u32 + 1;
            let updated_rels =
                append_created_chart_relationship(rels, &format!("rId{next_id}"), &chart_part)?;
            source_relationship_parts.insert(rels_name.clone(), updated_rels.clone());
            passthrough_source_names.retain(|name| name != &rels_name);
            passthrough.retain(|(name, _)| name != &rels_name);
            passthrough.push((rels_name, updated_rels.into_bytes()));
        }

        // Any OTHER relationship (theme, calcChain, docProps, ...) whose target survived
        // as a passthrough part -- skip the types this writer already emits its own
        // relationship for, or every passthrough part would get a duplicate, conflicting
        // relationship pointing at the same target. Applied to BOTH rels files that
        // matter here: xl/_rels/workbook.xml.rels (targets relative to "xl/") and
        // _rels/.rels (targets relative to the package root, no prefix) -- the root rels
        // file is just as writer-owned/hardcoded as the workbook one (XLSX_ROOT_RELS),
        // and orphaned docProps/core.xml + docProps/app.xml relationships were found
        // missing the exact same way theme/calcChain were.
        // Deterministic, reviewable output order.
        passthrough.sort_by(|a, b| a.0.cmp(&b.0));
        passthrough_source_names.sort();
        carried_overrides.sort_by(|a, b| a.0.cmp(&b.0));
        carried_rels.sort_by(|a, b| a.1.cmp(&b.1));
        carried_root_rels.sort_by(|a, b| a.1.cmp(&b.1));
    }

    // Document properties set through the API: regenerate docProps/core.xml
    // from the source's values plus the edits, and make sure the package
    // declares it.
    if !vm.document_property_edits.is_empty() {
        const CORE: &str = "docProps/core.xml";
        let source_core = match passthrough.iter().position(|(name, _)| name == CORE) {
            Some(i) => Some(passthrough.remove(i).1),
            None => match passthrough_source {
                Some(source) if passthrough_source_names.iter().any(|name| name == CORE) => {
                    passthrough_source_names.retain(|name| name != CORE);
                    reader::read_raw_zip_entry_if_present(source, CORE)?
                }
                _ => None,
            },
        };
        let mut props = source_core
            .map(|bytes| vm::doc_props::parse_core_properties(&String::from_utf8_lossy(&bytes)))
            .unwrap_or_default();
        vm::doc_props::apply_edits(&mut props, &vm.document_property_edits);
        passthrough.push((
            CORE.to_string(),
            vm::doc_props::core_properties_xml(&props).into_bytes(),
        ));
        passthrough.sort_by(|a, b| a.0.cmp(&b.0));
        if !carried_overrides
            .iter()
            .any(|(part, _)| part == "/docProps/core.xml")
        {
            carried_overrides.push((
                "/docProps/core.xml".to_string(),
                vm::doc_props::CORE_PROPERTIES_CONTENT_TYPE.to_string(),
            ));
            carried_overrides.sort_by(|a, b| a.0.cmp(&b.0));
        }
        if !carried_root_rels
            .iter()
            .any(|(ty, _)| ty == vm::doc_props::CORE_PROPERTIES_REL_TYPE)
        {
            carried_root_rels.push((
                vm::doc_props::CORE_PROPERTIES_REL_TYPE.to_string(),
                CORE.to_string(),
            ));
        }
    }

    let worksheet_plans = plan_worksheet_output(
        &sheet_names,
        &vm.worksheet_origins,
        &reserved_sheet_part_numbers,
    );

    // Snapshot of which `.rels` parts genuinely survived from the SOURCE, taken before
    // 0.16.0-A3's new-table synthesis below mutates `passthrough` -- `rels_survived`
    // (below, per sheet) must consult this, not live `passthrough`, or synthesizing a
    // worksheet's FIRST-EVER `.rels` for a brand-new table would also flip on
    // `drawing`/`legacyDrawing`/pre-existing-`tableParts` restoration for that same sheet
    // even when the ORIGINAL source had no `.rels` for those to safely reference (a
    // malformed-source edge case, but exactly the dangling-`r:id` failure mode
    // `rels_survived`'s own gate exists to prevent).
    // 0.16.0-A3: `create_table` leaves a new `TableDef` with `source_part` empty -- the
    // signal 0.16.0-A2 already established for "no raw bytes to patch". Assign each one a
    // fresh `xl/tables/tableN.xml` part number here (walking `worksheet_plans`' own stable
    // order, then each sheet's table `Vec` in order -- deterministic, same policy as sheet
    // numbering), synthesize its full XML from scratch (`reader::render_table_xml` -- safe
    // only because a brand-new table has no existing unknown bytes to lose), register its
    // content type, and wire up its owning sheet's worksheet `.rels`/`<tableParts>` -- two
    // genuinely new code paths (no worksheet-level `.rels` WRITE path existed anywhere in
    // this project before; `<tableParts>` previously only ever passed an EXISTING block
    // through unconditionally, never synthesized or merged one).
    let mut next_fresh_table_n = reserved_table_part_numbers.into_iter().max().unwrap_or(0);
    let mut new_table_parts_by_sheet: HashMap<String, Vec<String>> = HashMap::new();
    for plan in &worksheet_plans {
        let Some(tables) = vm.tables.get(&plan.sheet_key) else {
            continue;
        };
        for table in tables.iter().filter(|t| t.source_part.is_empty()) {
            next_fresh_table_n += 1;
            let table_part_name = format!("xl/tables/table{next_fresh_table_n}.xml");
            passthrough.push((
                table_part_name.clone(),
                reader::render_table_xml(table, next_fresh_table_n).into_bytes(),
            ));
            carried_overrides.push((
                format!("/{table_part_name}"),
                "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml".to_string(),
            ));

            // Relative to the `.rels` file's own directory (`xl/worksheets/_rels/`),
            // matching this project's existing convention for every other relationship
            // this writer emits (`build_xlsx_workbook_rels`, `plan_worksheet_output`) --
            // not `openpyxl`'s own absolute-path convention (`/xl/tables/tableN.xml`),
            // which is equally valid OPC but inconsistent with what's already here.
            let target = format!("../tables/table{next_fresh_table_n}.xml");
            let next_rid = append_worksheet_relationship(
                &mut passthrough,
                &mut passthrough_source_names,
                &source_relationship_parts,
                &plan.output_rels_name,
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/table",
                &target,
                false,
            );

            new_table_parts_by_sheet
                .entry(plan.sheet_key.clone())
                .or_default()
                .push(format!(
                    "<tablePart xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/\
                     2006/relationships\" r:id=\"rId{next_rid}\"/>"
                ));
        }
    }
    // Hyperlinks created by `set_hyperlink` with an external URL each need their
    // own `TargetMode="External"` relationship in the owning sheet's `.rels`,
    // minted the same way as a new table's above. Location-only links need none.
    let mut new_hyperlinks_by_sheet: HashMap<String, Vec<String>> = HashMap::new();
    for plan in &worksheet_plans {
        let Some(edits) = vm.hyperlink_edits.get(&plan.sheet_key) else {
            continue;
        };
        let mut cells: Vec<_> = edits.iter().collect();
        cells.sort_unstable_by_key(|(pos, _)| **pos);
        for (&(row, col), edit) in cells {
            let Some(link) = edit else {
                continue;
            };
            let mut buffer = [0u8; 17];
            let cell = xlsx_cell_ref(row, col, &mut buffer).to_string();
            let mut element = format!("<hyperlink ref=\"{cell}\"");
            match &link.target {
                vm::HyperlinkTarget::Url(url) => {
                    let rid = append_worksheet_relationship(
                        &mut passthrough,
                        &mut passthrough_source_names,
                        &source_relationship_parts,
                        &plan.output_rels_name,
                        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
                        url,
                        true,
                    );
                    element.push_str(&format!(
                        " xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"rId{rid}\""
                    ));
                }
                vm::HyperlinkTarget::Location(location) => {
                    element.push_str(&format!(" location=\"{}\"", xml_escape(location)));
                }
            }
            if let Some(tooltip) = &link.tooltip {
                element.push_str(&format!(" tooltip=\"{}\"", xml_attr_text_escape(tooltip)));
            }
            if let Some(display) = &link.display {
                element.push_str(&format!(" display=\"{}\"", xml_attr_text_escape(display)));
            }
            element.push_str("/>");
            new_hyperlinks_by_sheet
                .entry(plan.sheet_key.clone())
                .or_default()
                .push(element);
        }
    }
    // Notes (`set_comment`). A sheet whose source has no comments part gets a
    // fresh `xl/commentsN.xml` + `xl/drawings/vmlDrawingN.vml` pair wired up
    // through its `.rels` and a new `<legacyDrawing>`. A sheet that already has
    // notes keeps both parts: edited cells' `<comment>`/`<v:shape>` entries are
    // replaced and everything else is kept byte for byte.
    let mut new_legacy_drawing_by_sheet: HashMap<String, String> = HashMap::new();
    let mut comment_sheets_merged: std::collections::HashSet<String> =
        std::collections::HashSet::new();
    // VML shape ids are `idmap data * 1024 + k` and must not collide across the
    // workbook's drawings, so a new drawing's idmap block starts after every
    // block an existing VML part already claims.
    let mut next_vml_idmap: Option<u32> = None;
    let mut claim_vml_idmap = |passthrough: &[(String, Vec<u8>)]| -> u32 {
        let next = next_vml_idmap.get_or_insert_with(|| {
            let mut texts: Vec<String> = passthrough
                .iter()
                .filter(|(name, _)| name.ends_with(".vml"))
                .map(|(_, bytes)| String::from_utf8_lossy(bytes).into_owned())
                .collect();
            if let Some(source) = passthrough_source {
                for name in source_part_names.iter().filter(|n| n.ends_with(".vml")) {
                    if let Ok(Some(bytes)) = reader::read_raw_zip_entry_if_present(source, name) {
                        texts.push(String::from_utf8_lossy(&bytes).into_owned());
                    }
                }
            }
            texts
                .iter()
                .flat_map(|xml| vml_idmap_blocks(xml))
                .max()
                .unwrap_or(0)
                + 1
        });
        let claimed = *next;
        *next += 1;
        claimed
    };
    let fresh_part_number = |prefix: &str, suffix: &str, passthrough: &[(String, Vec<u8>)]| {
        (1u32..)
            .find(|n| {
                let name = format!("{prefix}{n}{suffix}");
                !source_part_names.contains(&name)
                    && !passthrough.iter().any(|(existing, _)| *existing == name)
            })
            .expect("unbounded range")
    };
    for plan in &worksheet_plans {
        let Some(edits) = vm.comment_edits.get(&plan.sheet_key) else {
            continue;
        };
        if edits.is_empty() {
            continue;
        }
        let mut edits: Vec<((u32, u32), Option<&vm::CommentSpec>)> = edits
            .iter()
            .map(|(pos, note)| (*pos, note.as_ref()))
            .collect();
        edits.sort_unstable_by_key(|(pos, _)| *pos);
        let rels_xml = source_relationship_parts.get(&plan.output_rels_name);
        let source_has_legacy_drawing = sheet_source_xml
            .get(&plan.sheet_key)
            .is_some_and(|xml| reader::extract_raw_element(xml, "legacyDrawing").is_some());
        let existing_pair = rels_xml.and_then(|rels| {
            let base = rels_target_dir(&plan.output_rels_name).to_string();
            let comments = reader::xlsx_rels(rels, "/comments").into_values().next()?;
            let vml = reader::xlsx_rels(rels, "/vmlDrawing")
                .into_values()
                .next()?;
            Some((
                reader::resolve_part_target(&base, &comments),
                reader::resolve_part_target(&base, &vml),
            ))
        });
        match (plan.is_existing && source_has_legacy_drawing, existing_pair) {
            (true, Some((comments_part, vml_part))) => {
                let read_part = |name: &str| -> Result<String, String> {
                    if let Some((_, bytes)) = passthrough.iter().find(|(n, _)| n == name) {
                        return Ok(String::from_utf8_lossy(bytes).into_owned());
                    }
                    let source = passthrough_source.ok_or_else(|| {
                        format!("cannot edit notes: source part {name} is unavailable")
                    })?;
                    let bytes =
                        reader::read_raw_zip_entry_if_present(source, name)?.ok_or_else(|| {
                            format!("cannot edit notes: source part {name} is missing")
                        })?;
                    Ok(String::from_utf8_lossy(&bytes).into_owned())
                };
                let comments_xml = merge_comments_xml(&read_part(&comments_part)?, &edits)?;
                let vml_xml = merge_vml_drawing(&read_part(&vml_part)?, &edits);
                for (name, bytes) in [
                    (comments_part, comments_xml.into_bytes()),
                    (vml_part, vml_xml.into_bytes()),
                ] {
                    passthrough_source_names.retain(|n| *n != name);
                    match passthrough.iter_mut().find(|(n, _)| *n == name) {
                        Some(entry) => entry.1 = bytes,
                        None => passthrough.push((name, bytes)),
                    }
                }
                comment_sheets_merged.insert(plan.sheet_key.clone());
            }
            (true, None) => {
                return Err(format!(
                    "cannot add notes to sheet '{}': it already has a legacy VML drawing \
                     (form controls) without a comments part",
                    vm.sheet_display_name(&plan.sheet_key)
                ));
            }
            (false, _) => {
                if edits.iter().all(|(_, note)| note.is_none()) {
                    continue;
                }
                let comments_n = fresh_part_number("xl/comments", ".xml", &passthrough);
                let comments_part = format!("xl/comments{comments_n}.xml");
                passthrough.push((
                    comments_part.clone(),
                    render_comments_xml(&edits).into_bytes(),
                ));
                let vml_n = fresh_part_number("xl/drawings/vmlDrawing", ".vml", &passthrough);
                let vml_part = format!("xl/drawings/vmlDrawing{vml_n}.vml");
                passthrough.push((
                    vml_part.clone(),
                    render_vml_drawing(claim_vml_idmap(&passthrough), &edits).into_bytes(),
                ));
                carried_overrides.push((
                    format!("/{comments_part}"),
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"
                        .to_string(),
                ));
                carried_overrides.push((
                    format!("/{vml_part}"),
                    "application/vnd.openxmlformats-officedocument.vmlDrawing".to_string(),
                ));
                append_worksheet_relationship(
                    &mut passthrough,
                    &mut passthrough_source_names,
                    &source_relationship_parts,
                    &plan.output_rels_name,
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments",
                    &format!("../comments{comments_n}.xml"),
                    false,
                );
                let vml_rid = append_worksheet_relationship(
                    &mut passthrough,
                    &mut passthrough_source_names,
                    &source_relationship_parts,
                    &plan.output_rels_name,
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing",
                    &format!("../drawings/vmlDrawing{vml_n}.vml"),
                    false,
                );
                new_legacy_drawing_by_sheet.insert(
                    plan.sheet_key.clone(),
                    format!(
                        "<legacyDrawing xmlns:r=\"http://schemas.openxmlformats.org/\
                         officeDocument/2006/relationships\" r:id=\"rId{vml_rid}\"/>"
                    ),
                );
            }
        }
    }
    // Pictures (`add_image`). Each image becomes `xl/media/imageN.<ext>`. A sheet
    // without a drawing gets a new `xl/drawings/drawingN.xml` (+ rels) and a
    // `<drawing>` element; a sheet that has one gets the anchors appended to
    // it, keeping its charts and shapes as they are.
    let mut new_drawing_by_sheet: HashMap<String, String> = HashMap::new();
    let mut image_sheets_merged: std::collections::HashSet<String> =
        std::collections::HashSet::new();
    let mut sheet_chart_count = 0;
    for plan in &worksheet_plans {
        let images = vm
            .new_images
            .get(&plan.sheet_key)
            .map_or(&[][..], Vec::as_slice);
        let charts = vm
            .new_charts
            .get(&plan.sheet_key)
            .map_or(&[][..], Vec::as_slice);
        if images.is_empty() && charts.is_empty() {
            continue;
        }
        let rels_xml = source_relationship_parts.get(&plan.output_rels_name);
        let source_has_drawing = sheet_source_xml
            .get(&plan.sheet_key)
            .is_some_and(|xml| reader::extract_raw_element(xml, "drawing").is_some());
        let existing_drawing = rels_xml
            .and_then(|rels| reader::xlsx_rels(rels, "/drawing").into_values().next())
            .map(|target| {
                reader::resolve_part_target(rels_target_dir(&plan.output_rels_name), &target)
            })
            .filter(|_| plan.is_existing && source_has_drawing);
        let (drawing_part, drawing_xml) = match &existing_drawing {
            Some(part) => {
                let xml = match passthrough.iter().find(|(n, _)| n == part) {
                    Some((_, bytes)) => String::from_utf8_lossy(bytes).into_owned(),
                    None => {
                        let source = passthrough_source.ok_or_else(|| {
                            format!("cannot add images or charts: {part} is unavailable")
                        })?;
                        let bytes = reader::read_raw_zip_entry_if_present(source, part)?
                            .ok_or_else(|| {
                                format!("cannot add images or charts: {part} is missing")
                            })?;
                        String::from_utf8_lossy(&bytes).into_owned()
                    }
                };
                (part.clone(), xml)
            }
            None => {
                let n = fresh_part_number("xl/drawings/drawing", ".xml", &passthrough);
                (
                    format!("xl/drawings/drawing{n}.xml"),
                    concat!(
                        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n",
                        "<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" ",
                        "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"></xdr:wsDr>\n"
                    )
                    .to_string(),
                )
            }
        };
        let drawing_rels_name = part_rels_name(&drawing_part);
        let mut anchors = String::new();
        for (shape_id, image) in (drawing_shape_max_id(&drawing_xml) + 1..).zip(images) {
            let ext = image.format;
            // One number across extensions, like Excel (image1.png, image2.gif).
            let media_n = (1u32..)
                .find(|n| {
                    let stem = format!("xl/media/image{n}.");
                    !source_part_names.iter().any(|name| name.starts_with(&stem))
                        && !passthrough.iter().any(|(name, _)| name.starts_with(&stem))
                })
                .expect("unbounded range");
            let media_part = format!("xl/media/image{media_n}.{ext}");
            passthrough.push((media_part.clone(), image.data.as_ref().clone()));
            surviving_source_parts.insert(media_part.clone());
            carried_overrides.push((format!("/{media_part}"), format!("image/{}", image.format)));
            let rid = append_worksheet_relationship(
                &mut passthrough,
                &mut passthrough_source_names,
                &source_relationship_parts,
                &drawing_rels_name,
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
                &format!("../media/image{media_n}.{ext}"),
                false,
            );
            anchors.push_str(&image_anchor_xml(image, shape_id, rid));
        }
        let first_chart_id = drawing_shape_max_id(&drawing_xml) + images.len() as u32 + 1;
        for (shape_id, chart) in (first_chart_id..).zip(charts) {
            let chart_n = fresh_part_number("xl/charts/chart", ".xml", &passthrough);
            let chart_part = format!("xl/charts/chart{chart_n}.xml");
            // Axis ids only need to differ within one chart part.
            sheet_chart_count += 1;
            passthrough.push((
                chart_part.clone(),
                render_created_chart_xml(chart, sheet_chart_count).into_bytes(),
            ));
            surviving_source_parts.insert(chart_part.clone());
            carried_overrides.push((
                format!("/{chart_part}"),
                "application/vnd.openxmlformats-officedocument.drawingml.chart+xml".to_string(),
            ));
            let rid = append_worksheet_relationship(
                &mut passthrough,
                &mut passthrough_source_names,
                &source_relationship_parts,
                &drawing_rels_name,
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart",
                &format!("../charts/chart{chart_n}.xml"),
                false,
            );
            anchors.push_str(&sheet_chart_anchor_xml(chart, shape_id, rid));
        }
        let drawing_xml = insert_before_root_close(&drawing_xml, &anchors).ok_or_else(|| {
            format!("cannot add images or charts: {drawing_part} has no wsDr root")
        })?;
        passthrough_source_names.retain(|n| *n != drawing_part);
        match passthrough.iter_mut().find(|(n, _)| *n == drawing_part) {
            Some(entry) => entry.1 = drawing_xml.into_bytes(),
            None => passthrough.push((drawing_part.clone(), drawing_xml.into_bytes())),
        }
        if existing_drawing.is_some() {
            image_sheets_merged.insert(plan.sheet_key.clone());
        } else if source_has_drawing {
            return Err(format!(
                "cannot add images or charts to sheet '{}': its existing drawing could not be found",
                vm.sheet_display_name(&plan.sheet_key)
            ));
        } else {
            surviving_source_parts.insert(drawing_part.clone());
            carried_overrides.push((
                format!("/{drawing_part}"),
                "application/vnd.openxmlformats-officedocument.drawing+xml".to_string(),
            ));
            let rid = append_worksheet_relationship(
                &mut passthrough,
                &mut passthrough_source_names,
                &source_relationship_parts,
                &plan.output_rels_name,
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing",
                &format!("../{}", drawing_part.trim_start_matches("xl/")),
                false,
            );
            new_drawing_by_sheet.insert(
                plan.sheet_key.clone(),
                format!(
                    "<drawing xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/\
                     2006/relationships\" r:id=\"rId{rid}\"/>"
                ),
            );
        }
    }
    // A new table only patches the rels of its owning sheet. Once those rels are
    // known, defer every other worksheet rels payload even when the workbook has
    // a new table elsewhere.
    let rels_needing_patch: std::collections::HashSet<&str> = worksheet_plans
        .iter()
        .filter(|plan| {
            new_table_parts_by_sheet.contains_key(&plan.sheet_key)
                || new_legacy_drawing_by_sheet.contains_key(&plan.sheet_key)
                || new_drawing_by_sheet.contains_key(&plan.sheet_key)
                || vm
                    .hyperlink_edits
                    .get(&plan.sheet_key)
                    .is_some_and(|edits| {
                        edits
                            .values()
                            .flatten()
                            .any(|link| matches!(link.target, vm::HyperlinkTarget::Url(_)))
                    })
        })
        .map(|plan| plan.output_rels_name.as_str())
        .collect();
    let mut retained_passthrough = Vec::with_capacity(passthrough.len());
    for (name, bytes) in passthrough.drain(..) {
        let defer = name.starts_with("xl/worksheets/_rels/")
            && name.ends_with(".rels")
            && !rels_needing_patch.contains(name.as_str());
        if defer {
            passthrough_source_names.push(name);
        } else {
            retained_passthrough.push((name, bytes));
        }
    }
    passthrough = retained_passthrough;
    let mut originally_survived_rels: std::collections::HashSet<String> =
        passthrough.iter().map(|(name, _)| name.clone()).collect();
    originally_survived_rels.extend(
        passthrough_source_names
            .iter()
            .filter(|name| name.ends_with(".rels"))
            .cloned(),
    );
    // Re-sort: new/patched entries above were appended, not inserted in order.
    passthrough.sort_by(|a, b| a.0.cmp(&b.0));
    carried_overrides.sort_by(|a, b| a.0.cmp(&b.0));

    let (temporary, file) = create_atomic_output_temp(path)?;
    let mut temporary_guard = TemporaryOutputGuard::new(temporary.clone());
    // ZIP headers and streamed XML produce many small writes. Bound the buffer
    // independently of workbook size and flush it before syncing/publishing.
    // Data descriptors avoid seeking back to patch each local header, which
    // would otherwise flush BufWriter before the buffer is full.
    let mut zip = zip_out::ZipOut::new(std::io::BufWriter::with_capacity(64 * 1024, file));
    // Level 2: with zlib-rs, level 1 (its "quick" strategy) costs nearly the
    // same CPU but writes about 50% more bytes. Large worksheets use level 3
    // on helper threads (below).
    let deflated = zip_out::Method::Deflated(2);

    if !defer_source_static_parts {
        zip.start_file("[Content_Types].xml", deflated)
            .map_err(|e| e.to_string())?;
        zip.write_all(
            build_xlsx_content_types(&worksheet_plans, is_xlsm_output, &carried_overrides)
                .as_bytes(),
        )
        .map_err(|e| e.to_string())?;
    }

    if !defer_source_static_parts {
        zip.start_file("_rels/.rels", deflated)
            .map_err(|e| e.to_string())?;
        zip.write_all(build_xlsx_root_rels(&carried_root_rels).as_bytes())
            .map_err(|e| e.to_string())?;
    }

    // .and_then(ensure_r_prefix_bound): a source is free to bind the relationships
    // namespace to any prefix (e.g. `xmlns:rel="..."` + `rel:id="..."`, equally valid
    // OOXML) -- but build_xlsx_workbook's <sheet r:id="..."> below always hardcodes the
    // literal `r:` prefix. Carrying such a source's root attrs through unchanged would
    // leave `r:` unbound in the output, an XML error every strict consumer rejects. See
    // ensure_r_prefix_bound's own doc comment for the real report this fixes.
    let workbook_root_attrs = workbook_source_xml
        .as_deref()
        .and_then(|xml| reader::extract_root_attrs(xml, "workbook"))
        .map(|attrs| {
            reader::ensure_r_prefix_bound(&attrs)
                .map(reader::ensure_default_ns_bound)
                .unwrap_or_else(|| reader::transitional_root_attrs(&attrs))
        });
    let workbook_pr = workbook_source_xml
        .as_deref()
        .and_then(|xml| reader::extract_raw_element(xml, "workbookPr"))
        // A source with no workbook.xml (.xlsb, .xls) still keeps its date system.
        .or_else(|| {
            (workbook_source_xml.is_none() && vm.workbook_date1904())
                .then(|| r#"<workbookPr date1904="1"/>"#.to_string())
        });
    let book_views = workbook_source_xml
        .as_deref()
        .and_then(|xml| reader::extract_raw_element(xml, "bookViews"));
    let workbook_protection = match &vm.workbook_protection {
        Some(spec) => spec.as_ref().map(|spec| spec.to_xml()),
        None => workbook_source_xml
            .as_deref()
            .and_then(|xml| reader::extract_raw_element(xml, "workbookProtection")),
    };
    let calc_pr = workbook_source_xml
        .as_deref()
        .and_then(|xml| reader::extract_raw_element(xml, "calcPr"));
    let external_references = if vm.external_links_policy == reader::ExternalLinksPolicy::Drop {
        None
    } else {
        workbook_source_xml
            .as_deref()
            .and_then(|xml| reader::extract_raw_element(xml, "externalReferences"))
            .and_then(|owner| {
                let rels = source_workbook_rels_xml.as_deref()?;
                let first_carried_id = worksheet_plans.len() + 3 + usize::from(has_vba);
                rewrite_external_references_xml(&owner, rels, &carried_rels, first_carried_id)
            })
    };
    let pivot_caches = workbook_source_xml
        .as_deref()
        .and_then(|xml| reader::extract_raw_element(xml, "pivotCaches"))
        .and_then(|owner| {
            if vm.ooxml_structural_edit_dirty && !allow_sheet_rename {
                return None;
            }
            let rels = source_workbook_rels_xml.as_deref()?;
            let first_carried_id = worksheet_plans.len() + 3 + usize::from(has_vba);
            if !relationship_owner_graph_is_connected(
                &owner,
                rels,
                "xl/_rels/workbook.xml.rels",
                &source_relationship_parts,
                &surviving_source_parts,
            ) {
                return None;
            }
            rewrite_external_references_xml(&owner, rels, &carried_rels, first_carried_id)
        });
    let ext_lst = workbook_source_xml
        .as_deref()
        .and_then(|xml| reader::extract_raw_element(xml, "extLst"));
    // Source names pass through, with sheet renames applied to their text and
    // then `remap_defined_names_xml` replaying row/column edits, pointing each
    // positional `localSheetId` at its sheet's new tab position, dropping a
    // deleted sheet's own names and turning references to it into `#REF!`.
    let defined_names_raw = match workbook_source_xml.as_deref() {
        Some(xml) => reader::extract_raw_element(xml, "definedNames").map(|xml| xml.to_owned()),
        // An .xls source: write the names it was loaded with.
        None => binary_source_defined_names_xml(&vm.binary_source_defined_names),
    };
    let defined_names = if vm.sheet_renames_since_load.is_empty() {
        defined_names_raw
    } else {
        defined_names_raw
            .as_deref()
            .and_then(|xml| rewrite_defined_names_xml(xml, &vm.sheet_renames_since_load))
    };
    // Chart sheets, dialog sheets and Excel 4.0 macro sheets are not loaded
    // into the Vm, but their parts are carried through: put their `<sheet>`
    // entries back where they were so tab order, `localSheetId` and
    // `activeTab` keep pointing at the same sheets.
    let other_sheets = match (
        workbook_source_xml.as_deref(),
        source_workbook_rels_xml.as_deref(),
    ) {
        (Some(wb), Some(rels)) => source_non_worksheet_sheets(
            wb,
            rels,
            &worksheet_plans,
            &vm.worksheet_origins,
            &carried_rels,
            worksheet_plans.len() + 3 + usize::from(has_vba),
        ),
        _ => Vec::new(),
    };
    let sheet_order_out = merged_sheet_order(worksheet_plans.len(), &other_sheets);
    let defined_names = defined_names.and_then(|xml| {
        let source_keys: Vec<String> = match workbook_source_xml.as_deref() {
            Some(wb) => reader::xlsx_workbook_sheet_names(wb)
                .into_iter()
                .map(|name| {
                    let key = name.to_lowercase();
                    match vm.sheet_renames_since_load.get(&key) {
                        Some(current) => current.to_lowercase(),
                        None => key,
                    }
                })
                .collect(),
            None => vm.binary_source_sheet_order.clone(),
        };
        // Positions in the written `<sheets>`, which counts the carried
        // chart, dialog and macro sheets.
        let new_positions: HashMap<&str, usize> = sheet_order_out
            .iter()
            .enumerate()
            .map(|(position, entry)| match *entry {
                SheetsEntry::Worksheet(i) => (worksheet_plans[i].sheet_key.as_str(), position),
                SheetsEntry::Other(i) => (other_sheets[i].key.as_str(), position),
            })
            .collect();
        let deleted: Vec<&str> = vm
            .worksheet_origins
            .keys()
            .filter(|key| !vm.sheet_order.contains(*key))
            .map(String::as_str)
            .collect();
        remap_defined_names_xml(
            &xml,
            &source_keys,
            &new_positions,
            &deleted,
            &vm.defined_name_structural_edits,
        )
    });
    // Names a macro added (`Names.Add`, `Range.Name`) and `PageSetup.PrintArea`
    // / `PrintTitleRows` replace a source name of the same name and scope.
    let sheet_index = |key: &str| {
        let plan = worksheet_plans.iter().position(|p| p.sheet_key == key)?;
        sheet_order_out
            .iter()
            .position(|entry| *entry == SheetsEntry::Worksheet(plan))
    };
    let mut name_edits: Vec<(String, Option<usize>, Option<String>)> = Vec::new();
    for added in &vm.added_names {
        let local = match &added.local_sheet {
            Some(key) => match sheet_index(key) {
                Some(i) => Some(i),
                None => continue,
            },
            None => None,
        };
        name_edits.push((added.name.clone(), local, Some(added.refers_to.clone())));
    }
    for removed in &vm.removed_names {
        let local = match &removed.local_sheet {
            Some(key) => match sheet_index(key) {
                Some(i) => Some(i),
                None => continue,
            },
            None => None,
        };
        name_edits.push((removed.name.clone(), local, None));
    }
    for (key, name, text) in vm.print_defined_names() {
        if let Some(i) = sheet_index(&key) {
            name_edits.push((name, Some(i), text));
        }
    }
    let defined_names = if name_edits.is_empty() {
        defined_names
    } else {
        merge_defined_names(defined_names.as_deref(), &name_edits)
    };
    let workbook_fragments = OpaqueWorkbookFragments {
        root_attrs: workbook_root_attrs.as_deref(),
        sheet_states: Some(&vm.sheet_states),
        workbook_pr: workbook_pr.as_deref(),
        workbook_protection: workbook_protection.as_deref(),
        book_views: book_views.as_deref(),
        pivot_caches: pivot_caches.as_deref(),
        external_references: external_references.as_deref(),
        defined_names: defined_names.as_deref(),
        calc_pr: calc_pr.as_deref(),
        ext_lst: ext_lst.as_deref(),
    };

    zip.start_file("xl/workbook.xml", deflated)
        .map_err(|e| e.to_string())?;
    zip.write_all(
        build_xlsx_workbook(&worksheet_plans, &other_sheets, &workbook_fragments).as_bytes(),
    )
    .map_err(|e| e.to_string())?;
    // Every workbook fragment now owns its own extracted text; the original
    // workbook XML no longer needs to remain resident while sheets are written.
    drop(workbook_source_xml);

    zip.start_file("xl/_rels/workbook.xml.rels", deflated)
        .map_err(|e| e.to_string())?;
    zip.write_all(build_xlsx_workbook_rels(&worksheet_plans, has_vba, &carried_rels).as_bytes())
        .map_err(|e| e.to_string())?;

    // `set_number_format` (0.15.0-A) resolution -- see `resolve_pending_number_formats`'s
    // own doc comment. `styles_source` is exactly the same starting document the final
    // `xl/styles.xml` write below always used; resolving here (before the per-sheet loop)
    // rather than at that write site is what lets each sheet's own `<c s="N">` emission
    // below see the EFFECTIVE (possibly-edited) index instead of `vm.cell_style_indices`'
    // original one.
    let mut cf_dxf_slots: Vec<(String, usize)> = Vec::new();
    let mut cf_dxf_base = 0u32;
    let (new_styles_bytes, effective_style_indices, effective_row_styles, effective_column_styles) = {
        let styles_source = passthrough_styles
            .as_deref()
            .unwrap_or_else(|| XLSX_STYLES.as_bytes());
        let mut new_styles_bytes: Option<Vec<u8>> = None;
        let mut effective_style_indices: Option<StyleIndexMap> = None;
        if let Some((new_xml, indices)) = resolve_pending_number_formats(vm, styles_source) {
            new_styles_bytes = Some(new_xml.into_bytes());
            effective_style_indices = Some(indices);
        }
        // `set_style` (0.15.0-B) resolution, CHAINED after the number-format pass above (see
        // `resolve_pending_style_attrs`'s own doc comment for why an independent second pass
        // starting fresh from `styles_source` would silently discard whichever of the two
        // features ran first on a cell touched by both).
        {
            let chained_source: &[u8] = new_styles_bytes.as_deref().unwrap_or(styles_source);
            let chained_indices: &StyleIndexMap = effective_style_indices
                .as_ref()
                .unwrap_or(&vm.cell_style_indices);
            if let Some((new_xml, indices)) =
                resolve_pending_style_attrs(vm, chained_source, chained_indices)?
            {
                new_styles_bytes = Some(new_xml.into_bytes());
                effective_style_indices = Some(indices);
            }
        }
        // `copy_style` (0.15.0-C1) resolution, CHAINED after the two passes above -- pure
        // index aliasing (see `resolve_pending_style_copies`'s own doc comment). Never
        // produces new styles.xml bytes, so `new_styles_bytes` is deliberately left
        // untouched here.
        {
            let chained_indices: &StyleIndexMap = effective_style_indices
                .as_ref()
                .unwrap_or(&vm.cell_style_indices);
            if let Some(indices) = resolve_pending_style_copies(vm, chained_indices) {
                effective_style_indices = Some(indices);
            }
        }
        // `set_row_style`/`set_column_style` (0.15.0-C2) resolution, CHAINED LAST -- shares
        // the same font/fill/border/cellXf tables `resolve_pending_style_attrs` may have
        // already grown above (see `resolve_pending_row_column_styles`'s own doc comment).
        let mut effective_row_styles: Option<RowStyleIndexMap> = None;
        let mut effective_column_styles: Option<ColumnStyleRangeMap> = None;
        {
            let chained_source: &[u8] = new_styles_bytes.as_deref().unwrap_or(styles_source);
            if let Some((new_xml, rows, cols)) = resolve_pending_row_column_styles(
                vm,
                chained_source,
                &vm.row_styles,
                &vm.column_styles,
            )? {
                new_styles_bytes = Some(new_xml.into_bytes());
                effective_row_styles = Some(rows);
                effective_column_styles = Some(cols);
            }
        }

        // `add_conditional_format`: each new rule with a style gets a fresh
        // `<dxf>` appended to `<dxfs>`, so existing `dxfId`s stay valid.
        let mut dxfs = Vec::new();
        for plan in &worksheet_plans {
            for (i, rule) in vm
                .new_conditional_formats
                .get(&plan.sheet_key)
                .into_iter()
                .flatten()
                .enumerate()
            {
                if let Some(style) = &rule.style {
                    cf_dxf_slots.push((plan.sheet_key.clone(), i));
                    dxfs.push(render_dxf(style));
                }
            }
        }
        if !dxfs.is_empty() {
            let chained_source: &[u8] = new_styles_bytes.as_deref().unwrap_or(styles_source);
            let (new_xml, base) = append_dxfs(&String::from_utf8_lossy(chained_source), &dxfs)?;
            new_styles_bytes = Some(new_xml.into_bytes());
            cf_dxf_base = base;
        }

        (
            new_styles_bytes,
            effective_style_indices,
            effective_row_styles,
            effective_column_styles,
        )
    };
    let cf_dxf_ids: HashMap<(String, usize), u32> = cf_dxf_slots
        .into_iter()
        .enumerate()
        .map(|(n, slot)| (slot, cf_dxf_base + n as u32))
        .collect();
    let defer_source_styles =
        new_styles_bytes.is_none() && passthrough_source.is_some() && passthrough_styles.is_some();
    if defer_source_styles {
        // Style resolution has completed; avoid retaining the source stylesheet
        // while the worksheet XML is being streamed.
        drop(passthrough_styles);
    }

    for plan in &worksheet_plans {
        let sheet_name = &plan.sheet_key;
        let source_xml_owned = sheet_source_xml.remove(&sheet_name.to_lowercase());
        let source_xml = source_xml_owned.as_deref();
        let style_override = effective_style_indices
            .as_ref()
            .and_then(|m| m.get(&sheet_name.to_lowercase()));
        let row_style_override = effective_row_styles
            .as_ref()
            .and_then(|m| m.get(&sheet_name.to_lowercase()));
        let column_style_override = effective_column_styles
            .as_ref()
            .and_then(|m| m.get(&sheet_name.to_lowercase()))
            .map(|v| v.as_slice());
        // .and_then(ensure_r_prefix_bound): same reasoning as workbook_root_attrs above --
        // this sheet's own tableParts/drawing/legacyDrawing/hyperlinks r:id restoration
        // below always hardcodes the literal `r:` prefix, so the source's root attrs must
        // guarantee that prefix is actually bound before being reused verbatim.
        let root_attrs = source_xml
            .and_then(|xml| reader::extract_root_attrs(xml, "worksheet"))
            .map(|attrs| {
                reader::ensure_r_prefix_bound(&attrs)
                    .map(reader::ensure_default_ns_bound)
                    .unwrap_or_else(|| reader::transitional_root_attrs(&attrs))
            });
        let sheet_pr = source_xml.and_then(|xml| reader::extract_raw_element(xml, "sheetPr"));
        let sheet_views = source_xml.and_then(|xml| reader::extract_raw_element(xml, "sheetViews"));
        let sheet_views = match vm.freeze_panes_override(&sheet_name.to_lowercase()) {
            Some(top_left) => sheet_views_with_freeze(sheet_views.as_deref(), top_left),
            None => sheet_views,
        };
        let sheet_views = match vm.sheet_view_edits.get(&plan.sheet_key) {
            Some(edits) if !edits.is_empty() => Some(vm::sheet_view::sheet_views_with(
                sheet_views.as_deref(),
                edits,
            )),
            _ => sheet_views,
        };
        let mut sheet_format_pr =
            source_xml.and_then(|xml| reader::extract_raw_element(xml, "sheetFormatPr"));
        // Outline levels: the Vm's when it holds them (it read or edited them),
        // else the source's own, re-read from its XML.
        let source_outline;
        let outline: Option<&vm::outline::SheetOutline> = match vm.outlines.get(&plan.sheet_key) {
            Some(outline) => {
                // `outlineLevelRow/Col` size Excel's outline bar; keep them in step.
                if !outline.is_empty() || sheet_format_pr.is_some() {
                    let mut xml = sheet_format_pr
                        .take()
                        .unwrap_or_else(|| "<sheetFormatPr defaultRowHeight=\"15\"/>".to_string());
                    for (attr, level) in [
                        ("outlineLevelRow", outline.max_row_level()),
                        ("outlineLevelCol", outline.max_col_level()),
                    ] {
                        xml = if level > 0 {
                            vm::page_setup::set_attr(&xml, attr, &level.to_string())
                        } else {
                            remove_xml_attr(&xml, attr)
                        };
                    }
                    sheet_format_pr = Some(xml);
                }
                Some(outline)
            }
            None => {
                source_outline = source_xml.and_then(vm::outline::SheetOutline::from_sheet_xml);
                source_outline.as_ref()
            }
        };
        let auto_filter = source_xml.and_then(|xml| reader::extract_raw_element(xml, "autoFilter"));
        let sheet_protection = match vm.sheet_protections.get(&plan.sheet_key) {
            Some(spec) => spec.as_ref().map(|spec| spec.to_xml()),
            None => source_xml.and_then(|xml| reader::extract_raw_element(xml, "sheetProtection")),
        };
        let phonetic_pr = source_xml.and_then(|xml| reader::extract_raw_element(xml, "phoneticPr"));
        let mut conditional_formatting = if vm.conditional_formats_cleared.contains(&plan.sheet_key)
        {
            Vec::new()
        } else {
            source_xml
                .map(|xml| reader::extract_all_raw_elements(xml, "conditionalFormatting"))
                .unwrap_or_default()
        };
        if let Some(rules) = vm.new_conditional_formats.get(&plan.sheet_key) {
            let mut priority = conditional_formatting
                .iter()
                .flat_map(|block| attr_values(block, "priority"))
                .filter_map(|p| p.parse::<u32>().ok())
                .max()
                .unwrap_or(0);
            for (i, rule) in rules.iter().enumerate() {
                priority += 1;
                let dxf_id = cf_dxf_ids.get(&(plan.sheet_key.clone(), i)).copied();
                conditional_formatting.push(render_conditional_formatting(rule, priority, dxf_id));
            }
        }
        let data_validations =
            source_xml.and_then(|xml| reader::extract_raw_element(xml, "dataValidations"));
        let page_margins =
            source_xml.and_then(|xml| reader::extract_raw_element(xml, "pageMargins"));
        // <pageSetup> is unlike every other opaque fragment above: CT_PageSetup genuinely
        // CAN carry an r:id (referencing a printerSettings part) per the real XSD, even
        // though no fixture in this repo has ever shown that shape. A plain (no r:id)
        // pageSetup has no relationship dependency at all and is always safe to restore
        // verbatim, regardless of rels_survived; one WITH r:id is left unrestored until a
        // real fixture justifies wiring up the same rels_survived gate the elements below
        // use (this project's own hard gate: no writer code for a shape without fixture
        // evidence).
        let page_setup = source_xml
            .and_then(|xml| reader::extract_raw_element(xml, "pageSetup"))
            .filter(|el| !reader::root_tag_has_rid(el));
        let print_options =
            source_xml.and_then(|xml| reader::extract_raw_element(xml, "printOptions"));
        let header_footer =
            source_xml.and_then(|xml| reader::extract_raw_element(xml, "headerFooter"));
        let (row_breaks, col_breaks) = match vm.page_breaks.get(&plan.sheet_key) {
            Some(breaks) => (breaks.to_xml(false), breaks.to_xml(true)),
            None => (
                source_xml.and_then(|xml| reader::extract_raw_element(xml, "rowBreaks")),
                source_xml.and_then(|xml| reader::extract_raw_element(xml, "colBreaks")),
            ),
        };
        // `ws.PageSetup.X = v` / `ws.Tab.Color = v` merge over the source's own.
        let (page_margins, page_setup, print_options, header_footer, fit_to_page) = match vm
            .page_setup_xml(
                &plan.sheet_key,
                page_margins.as_deref(),
                page_setup.as_deref(),
                print_options.as_deref(),
                header_footer.as_deref(),
            ) {
            Some(edited) => (
                edited.page_margins,
                edited.page_setup,
                edited.print_options,
                edited.header_footer,
                edited.fit_to_page,
            ),
            None => (page_margins, page_setup, print_options, header_footer, None),
        };
        let sheet_pr = vm::page_setup::sheet_pr_with(
            sheet_pr.as_deref(),
            fit_to_page,
            vm.tab_colors
                .get(&plan.sheet_key)
                .map(|color| color.as_deref()),
        );
        // A relationship-backed element may only be restored when this sheet's own
        // .rels genuinely survived into THIS output -- `is_existing` alone only means
        // the sheet HAD an origin, not that its `.rels` specifically made it into
        // `passthrough` (worksheet-level `.rels` files are ordinary passthrough parts,
        // not writer-owned -- see `is_writer_owned_part`'s own doc comment). Splicing a
        // relationship-backed element back over a `.rels` that didn't survive would emit
        // a dangling `r:id`, a real Excel repair warning.
        let rels_survived =
            plan.is_existing && originally_survived_rels.contains(&plan.output_rels_name);
        let relationship_owners_safe =
            rels_survived && (!vm.ooxml_structural_edit_dirty || allow_sheet_rename);
        let rels_xml = source_relationship_parts.get(&plan.output_rels_name);
        // Location-only hyperlinks are always kept; r:id-bearing ones only when
        // rels_survived (see extract_hyperlinks' own doc comment).
        let mut hyperlinks = source_xml
            .map(|xml| reader::extract_hyperlinks(xml, rels_survived))
            .unwrap_or_default();
        if let Some(edits) = vm.hyperlink_edits.get(&plan.sheet_key) {
            // A cell touched by `set_hyperlink`/`remove_hyperlink` drops every
            // source link whose `ref` range contains it.
            hyperlinks.retain(|element| {
                let Some(r) = reader::span_attr_str(element, "ref") else {
                    return true;
                };
                let Ok(((r1, c1), (r2, c2))) = validate_range_addr(&r) else {
                    return true;
                };
                !edits
                    .keys()
                    .any(|&(row, col)| r1 <= row && row <= r2 && c1 <= col && col <= c2)
            });
            if let Some(created) = new_hyperlinks_by_sheet.get(&plan.sheet_key) {
                hyperlinks.extend(created.iter().cloned());
            }
        }
        let (existing_table_parts, drawing, legacy_drawing) = if rels_survived {
            (
                source_xml.and_then(|xml| reader::extract_raw_element(xml, "tableParts")),
                source_xml
                    .and_then(|xml| reader::extract_raw_element(xml, "drawing"))
                    .filter(|owner| {
                        relationship_owners_safe && {
                            rels_xml.is_some_and(|rels| {
                                relationship_owner_graph_is_connected(
                                    owner,
                                    rels,
                                    &plan.output_rels_name,
                                    &source_relationship_parts,
                                    &surviving_source_parts,
                                )
                            })
                        }
                    }),
                source_xml
                    .and_then(|xml| reader::extract_raw_element(xml, "legacyDrawing"))
                    .filter(|owner| {
                        relationship_owners_safe && {
                            rels_xml.is_some_and(|rels| {
                                relationship_owner_graph_is_connected(
                                    owner,
                                    rels,
                                    &plan.output_rels_name,
                                    &source_relationship_parts,
                                    &surviving_source_parts,
                                )
                            })
                        }
                    }),
            )
        } else {
            (None, None, None)
        };
        if comment_sheets_merged.contains(&plan.sheet_key) && legacy_drawing.is_none() {
            return Err(format!(
                "cannot save note edits on sheet '{}': its existing notes cannot be kept \
                 after this workbook's structural edits",
                vm.sheet_display_name(&plan.sheet_key)
            ));
        }
        if image_sheets_merged.contains(&plan.sheet_key) && drawing.is_none() {
            return Err(format!(
                "cannot save images on sheet '{}': its existing drawing cannot be kept \
                 after this workbook's structural edits",
                vm.sheet_display_name(&plan.sheet_key)
            ));
        }
        let drawing = match new_drawing_by_sheet.remove(&plan.sheet_key) {
            Some(created) => Some(created),
            None => drawing,
        };
        let legacy_drawing = match new_legacy_drawing_by_sheet.remove(&plan.sheet_key) {
            Some(created) => Some(created),
            None => legacy_drawing,
        };
        // 0.16.0-A3: merge in any freshly-created table's `<tablePart>` regardless of
        // `rels_survived` -- that gate protects restoring EXISTING relationship-backed
        // content whose `.rels` didn't survive; a newly-created table's `.rels` entry was
        // just synthesized above specifically to back it, so there's nothing dangling.
        let new_table_parts = new_table_parts_by_sheet
            .get(&plan.sheet_key)
            .map(|v| v.as_slice())
            .unwrap_or_default();
        let merged_table_parts = if new_table_parts.is_empty() {
            existing_table_parts.clone()
        } else {
            let mut children = existing_table_parts
                .as_deref()
                .map(|x| reader::extract_records(x, "tableParts", "tablePart"))
                .unwrap_or_default();
            children.extend(new_table_parts.iter().cloned());
            Some(format!(
                "<tableParts count=\"{}\">{}</tableParts>",
                children.len(),
                children.concat()
            ))
        };
        let table_parts = merged_table_parts;
        let fragments = OpaqueWorksheetFragments {
            root_attrs: root_attrs.as_deref(),
            sheet_pr: sheet_pr.as_deref(),
            sheet_views: sheet_views.as_deref(),
            sheet_format_pr: sheet_format_pr.as_deref(),
            outline,
            sheet_protection: sheet_protection.as_deref(),
            auto_filter: auto_filter.as_deref(),
            phonetic_pr: phonetic_pr.as_deref(),
            conditional_formatting: &conditional_formatting,
            data_validations: data_validations.as_deref(),
            hyperlinks: &hyperlinks,
            page_margins: page_margins.as_deref(),
            page_setup: page_setup.as_deref(),
            print_options: print_options.as_deref(),
            header_footer: header_footer.as_deref(),
            row_breaks: row_breaks.as_deref(),
            col_breaks: col_breaks.as_deref(),
            table_parts: table_parts.as_deref(),
            drawing: drawing.as_deref(),
            legacy_drawing: legacy_drawing.as_deref(),
        };

        // Large worksheets are compressed on helper threads while their XML
        // is generated (see `zip_out::ParallelEntry`), so they can afford a
        // stronger level: level 3 roughly halves the output of level 1.
        let large = !cfg!(target_family = "wasm")
            && vm
                .get_sheet_cells(sheet_name)
                .is_some_and(|cells| cells.len() >= PIPELINED_SHEET_MIN_CELLS);
        let mut write_sheet = |sink: &mut dyn std::io::Write| -> std::io::Result<()> {
            // Batch XML fragments before compression as well as compressed
            // bytes before filesystem writes. Memory remains bounded.
            let sheet_writer = CancellableWriter {
                cancellation: vm.cancellation_flag(),
                inner: std::io::BufWriter::with_capacity(64 * 1024, sink),
            };
            let mut sheet_sink = ZipXmlSink(sheet_writer);
            write_xlsx_sheet(
                vm,
                sheet_name,
                &mut str_index,
                &fragments,
                style_override,
                row_style_override,
                column_style_override,
                &mut sheet_sink,
            )?;
            // Unlike flush(), into_inner() drains our buffer without forcing
            // a compressor sync-flush.
            sheet_sink
                .0
                .inner
                .into_inner()
                .map_err(|e| e.into_error())?;
            Ok(())
        };
        if large {
            let mut entry = zip
                .start_parallel(
                    plan.output_part_name.as_str(),
                    3,
                    zip_out::deflate_threads(),
                    zip_out::SHEET_CHUNK_BYTES,
                )
                .map_err(|e| e.to_string())?;
            write_sheet(&mut entry).map_err(|e| e.to_string())?;
            zip = entry.finish().map_err(|e| e.to_string())?;
        } else {
            zip.start_file(plan.output_part_name.as_str(), deflated)
                .map_err(|e| e.to_string())?;
            write_sheet(&mut zip).map_err(|e| e.to_string())?;
        }
    }

    if let Some(xml) = source_shared_strings_xml.take() {
        let source_strings = reader::xlsx_shared_strings_for_stream(&xml);
        defer_source_shared_strings =
            shared_string_table_matches_index(&source_strings, &str_index);
        if !defer_source_shared_strings {
            source_phonetic_strings = reader::xlsx_phonetic_shared_strings(&xml);
        }
    }
    if !defer_source_shared_strings {
        zip.start_file("xl/sharedStrings.xml", deflated)
            .map_err(|e| e.to_string())?;
        let strings_writer = CancellableWriter {
            cancellation: vm.cancellation_flag(),
            inner: std::io::BufWriter::with_capacity(64 * 1024, &mut zip),
        };
        let mut strings_sink = strings_writer;
        write_xlsx_shared_strings_from_index(
            &mut strings_sink,
            &str_index,
            &source_phonetic_strings,
        )
        .map_err(|e| e.to_string())?;
        strings_sink.inner.into_inner().map_err(|e| e.to_string())?;
    }

    if let Some(bytes) = new_styles_bytes.as_deref() {
        zip.start_file("xl/styles.xml", deflated)
            .map_err(|e| e.to_string())?;
        zip.write_all(bytes).map_err(|e| e.to_string())?;
    } else if defer_source_styles {
        // Deferred into the single source archive pass below, together with the
        // other untouched entries. ZIP entry order is not semantically relevant.
    } else {
        zip.start_file("xl/styles.xml", deflated)
            .map_err(|e| e.to_string())?;
        zip.write_all(XLSX_STYLES.as_bytes())
            .map_err(|e| e.to_string())?;
    }

    // Consume retained passthrough XML as it is written. This keeps the save-time
    // tail from holding every analysis payload after the worksheet stream is done.
    for (name, bytes) in passthrough.drain(..) {
        zip.start_file(name.as_str(), deflated)
            .map_err(|e| e.to_string())?;
        zip.write_all(&bytes).map_err(|e| e.to_string())?;
    }

    // Untouched passthrough payloads are copied from the already validated source
    // archive as complete ZIP entries. This avoids both allocation and
    // decompression/recompression CPU while preserving exact bytes and metadata.
    // Entries that need rewriting remain in the loop above.
    if (defer_source_static_parts
        || defer_source_shared_strings
        || defer_source_styles
        || !passthrough_source_names.is_empty())
        && let Some(source_archive) = source_archive_for_save.as_mut()
    {
        if defer_source_static_parts {
            let source_entry = source_archive
                .by_name_raw(b"[Content_Types].xml")
                .map_err(|e| e.to_string())?;
            zip.raw_copy_file(source_entry).map_err(|e| e.to_string())?;
            let source_entry = source_archive
                .by_name_raw(b"_rels/.rels")
                .map_err(|e| e.to_string())?;
            zip.raw_copy_file(source_entry).map_err(|e| e.to_string())?;
        }
        if defer_source_shared_strings {
            let source_entry = source_archive
                .by_name_raw(b"xl/sharedStrings.xml")
                .map_err(|e| e.to_string())?;
            zip.raw_copy_file(source_entry).map_err(|e| e.to_string())?;
        }
        if defer_source_styles {
            let source_entry = source_archive
                .by_name_raw(b"xl/styles.xml")
                .map_err(|e| e.to_string())?;
            zip.raw_copy_file(source_entry).map_err(|e| e.to_string())?;
        }
        for name in &passthrough_source_names {
            let source_entry = source_archive
                .by_name_raw(name.as_bytes())
                .map_err(|e| e.to_string())?;
            zip.raw_copy_file(source_entry).map_err(|e| e.to_string())?;
        }
    }

    // Release the source handle before publishing the destination. This is
    // required for in-place saves on platforms that do not allow renaming over
    // an open source file (notably Windows).
    drop(source_archive_for_save);
    let mut file = zip.finish().map_err(|e| e.to_string())?;
    file.flush().map_err(|e| e.to_string())?;
    if sync {
        file.get_ref().sync_all().map_err(|e| e.to_string())?;
    }
    drop(file);
    if vm.cancellation_requested() {
        let _ = std::fs::remove_file(&temporary);
        return Err("CANCELED: workbook save was canceled before publish".to_string());
    }
    if let Err(error) = validate_xlsx_archive_before_publish(&temporary) {
        let _ = std::fs::remove_file(&temporary);
        return Err(format!("output validation failed: {error}"));
    }
    if verify_readback {
        let mut verifier = Vm::new();
        if let Err(error) = verifier.load_workbook_file(temporary.to_string_lossy().as_ref()) {
            let _ = std::fs::remove_file(&temporary);
            return Err(format!("output readback validation failed: {error}"));
        }
    }
    publish_atomic_output(path, &temporary)?;
    temporary_guard.disarm();
    Ok(())
}

/// Validate the closed temporary OOXML package before atomic publication. This is
/// deliberately a structural gate, not an Excel compatibility oracle: it verifies
/// that the ZIP central directory and the package's required roots are readable, while
/// the existing reader/oracle suites remain responsible for semantic validation.
fn validate_xlsx_archive_before_publish(path: &std::path::Path) -> Result<(), String> {
    use std::io::Read;

    let file = std::fs::File::open(path).map_err(|error| error.to_string())?;
    let mut archive = zip::ZipArchive::new(file).map_err(|error| error.to_string())?;
    for required in ["[Content_Types].xml", "xl/workbook.xml"] {
        let mut entry = archive
            .by_name(required)
            .map_err(|error| format!("missing {required}: {error}"))?;
        let mut bytes = Vec::new();
        entry
            .read_to_end(&mut bytes)
            .map_err(|error| format!("cannot read {required}: {error}"))?;
        if bytes.is_empty() {
            return Err(format!("required part {required} is empty"));
        }
    }
    Ok(())
}

fn build_xlsx_root_rels(carried_root_rels: &[(String, String)]) -> String {
    let mut out = String::from(concat!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n",
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">\n",
        "<Relationship Id=\"rId1\" ",
        "Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" ",
        "Target=\"xl/workbook.xml\"/>\n",
    ));
    for (i, (ty, target)) in carried_root_rels.iter().enumerate() {
        out.push_str(&format!(
            "<Relationship Id=\"rId{}\" Type=\"{}\" Target=\"{}\"/>\n",
            i + 2,
            xml_escape(ty),
            xml_escape(target)
        ));
    }
    out.push_str("</Relationships>\n");
    out
}

// `<cellStyles>`'s presence and its "Normal" entry match real `openpyxl.Workbook()`'s own
// from-scratch default `xl/styles.xml` byte-for-byte (verified directly against a real
// openpyxl-authored file, not assumed) -- schema position is after `<cellXfs>`, matching
// `CT_Stylesheet`'s real child sequence (`cellStyleXfs, cellXfs, cellStyles, dxfs, ...`).
// Without it, `openpyxl.load_workbook()` raises `UserWarning: Workbook contains no default
// style` on reopen (known gap 30) -- schema-legal, non-fatal, but a spurious warning for
// every from-scratch `Vm()` save with no style edits at all.
pub(crate) const XLSX_STYLES: &str = concat!(
    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n",
    "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">\n",
    "<fonts><font/></fonts>\n",
    "<fills><fill><patternFill/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills>\n",
    "<borders><border/></borders>\n",
    "<cellStyleXfs><xf/></cellStyleXfs>\n",
    "<cellXfs><xf/></cellXfs>\n",
    "<cellStyles><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles>\n",
    "</styleSheet>\n",
);

/// Resolves `vm.pending_number_formats` (`set_number_format`, 0.15.0-A) against
/// `starting_styles` -- a loaded file's real `xl/styles.xml` bytes, or `XLSX_STYLES` for a
/// from-scratch `Vm()`; `save_xlsx_impl` picks whichever applies before calling this, the
/// same `.unwrap_or_else(...)` resolution it always used, just no longer assumed to be the
/// final answer. Returns `None` when there's nothing pending, so the caller can write
/// `starting_styles` back byte-for-byte unchanged, exactly as every save did before
/// `set_number_format` existed -- calling this at all, let alone its cost, is entirely
/// skipped in the common case.
///
/// Never mutates an existing `<xf>` record in place: every edited cell gets a fresh or
/// reused index found via `reader::with_num_fmt_id` + a byte-comparison dedup against
/// every `<xf>` seen so far (conservative -- can under-dedupe on attribute-order
/// differences, never over-dedupes two genuinely different records into one), since a
/// `cellXf` index can be shared by cells this call was never asked to touch ("no
/// shared-style mutation", 0.15.0's own safety requirement). `<fonts>`/`<fills>`/
/// `<borders>`/`<cellStyleXfs>` are never parsed or altered; only `<numFmts>` (appended
/// to, never rewritten) and `<cellXfs>` (existing entries copied byte-for-byte, new ones
/// appended) change.
///
/// Returns an effective per-sheet style-index overlay alongside the new document text;
/// only sheets participating in any pending cell-style operation are cloned. Unchanged
/// sheets fall back to `vm.cell_style_indices` during emission. The VM map itself is never
/// mutated here (`save_xlsx_impl` takes `&Vm`, not `&mut Vm`), so repeated saves remain
/// deterministic.
fn resolve_pending_number_formats(
    vm: &Vm,
    starting_styles: &[u8],
) -> Option<(String, StyleIndexMap)> {
    if vm.pending_number_formats.values().all(|m| m.is_empty()) {
        return None;
    }
    let xml = String::from_utf8_lossy(starting_styles).into_owned();

    let cell_xfs_container = reader::extract_raw_element(&xml, "cellXfs");
    let mut xfs = reader::extract_cell_xfs(&xml);
    if xfs.is_empty() {
        // No <cellXfs> at all, or an empty/self-closing one -- every cell's `s` still
        // defaults to index 0, so synthesize the same bare record `XLSX_STYLES` itself
        // ships, rather than leaving index 0 with nothing to clone from.
        xfs.push("<xf/>".to_string());
    }

    let mut custom_formats = reader::custom_number_formats(&xml);
    let numfmts_container = reader::extract_raw_element(&xml, "numFmts");
    let mut new_numfmt_entries = String::new();

    let pending_sheets = pending_cell_style_sheets(vm);
    let mut effective =
        clone_pending_cell_style_sheets(vm, &vm.cell_style_indices, &pending_sheets);

    for (sheet_key, edits) in &vm.pending_number_formats {
        if edits.is_empty() {
            continue;
        }
        let sheet_indices = effective.entry(sheet_key.clone()).or_default();
        for (&(row, col), format_code) in edits {
            let num_fmt_id = match reader::resolve_number_format_id(format_code, &custom_formats) {
                reader::ResolvedNumFmt::Existing(id) => id,
                reader::ResolvedNumFmt::New(id) => {
                    custom_formats.insert(id, format_code.clone());
                    new_numfmt_entries.push_str(&format!(
                        "<numFmt numFmtId=\"{id}\" formatCode=\"{}\"/>",
                        xml_escape(format_code)
                    ));
                    id
                }
            };
            let current_index = sheet_indices.get(&(row, col)).copied().unwrap_or(0) as usize;
            let current_xf = xfs
                .get(current_index)
                .cloned()
                .unwrap_or_else(|| "<xf/>".to_string());
            let candidate = reader::with_num_fmt_id(&current_xf, num_fmt_id);
            let new_index = match xfs.iter().position(|xf| xf == &candidate) {
                Some(i) => i as u32,
                None => {
                    xfs.push(candidate);
                    (xfs.len() - 1) as u32
                }
            };
            sheet_indices.insert((row, col), new_index);
        }
    }

    let new_cell_xfs = format!(
        "<cellXfs count=\"{}\">{}</cellXfs>",
        xfs.len(),
        xfs.concat()
    );
    let mut new_xml = match &cell_xfs_container {
        Some(container) => xml.replacen(container.as_str(), &new_cell_xfs, 1),
        // CT_StyleSheet requires <cellXfs> in every real file; defensive fallback only.
        None => xml.replacen("</styleSheet>", &format!("{new_cell_xfs}</styleSheet>"), 1),
    };

    if !new_numfmt_entries.is_empty() {
        // `custom_formats` now holds every pre-existing custom entry plus every one
        // minted this call -- its length is exactly the new <numFmts count="...">.
        let final_count = custom_formats.len();
        new_xml = match &numfmts_container {
            Some(container) => {
                let inner_start = container.find('>').map(|i| i + 1).unwrap_or(0);
                let inner_end = container.rfind("</numFmts>").unwrap_or(container.len());
                let inner = &container[inner_start..inner_end];
                let rebuilt = format!(
                    "<numFmts count=\"{final_count}\">{inner}{new_numfmt_entries}</numFmts>"
                );
                new_xml.replacen(container.as_str(), &rebuilt, 1)
            }
            None => {
                let block =
                    format!("<numFmts count=\"{final_count}\">{new_numfmt_entries}</numFmts>");
                // Schema order: numFmts is the very first child of <styleSheet>, before
                // <fonts> -- inserted right before it rather than appended at the end.
                new_xml.replacen("<fonts", &format!("{block}<fonts"), 1)
            }
        };
    }

    Some((new_xml, effective))
}

/// Resolves `vm.pending_style_attrs` (`set_style`, 0.15.0-B) against `starting_styles` and
/// `starting_indices` -- unlike `resolve_pending_number_formats`, these are NOT always
/// `vm.cell_style_indices`/the raw passthrough bytes: `save_xlsx_impl` chains this call
/// AFTER `resolve_pending_number_formats`, passing that pass's own `(new_xml, effective)`
/// output back in here, so a cell touched by BOTH `set_number_format` and `set_style`
/// before one save gets both changes rather than one silently overwriting the other (an
/// independent second pass starting fresh from the original bytes would only ever see
/// one). Returns `None` when there's nothing pending, so the caller writes
/// `starting_styles` straight through unchanged.
///
/// Same "no shared-style mutation" contract as the number-format pass, now spanning FOUR
/// tables instead of one: `<fonts>`/`<fills>`/`<borders>` are found-or-appended (via
/// `reader::with_font_edit`/`build_solid_fill`/`with_border_edit` + a byte-comparison
/// dedup, same conservative under-dedupe-never-over-dedupe bias), then `<cellXfs>` is
/// found-or-appended pointing at the resulting font/fill/border indices --
/// `<cellStyleXfs>` itself is never mutated, only READ (see the `named_style` case below).
/// Literal RGB/ARGB colors only; a font/fill/border that already carries a theme-relative
/// color (`<color theme="N"/>`) keeps it verbatim when that property isn't the one being
/// edited (0.15.0-C's job to mint a new one).
///
/// A pending `named_style` request (0.15.0-C1) is resolved FIRST in the per-cell loop,
/// before any of the other five fields on the same edit: it looks the name up against
/// `<cellStyles>`, then REPLACES the candidate `<xf>` wholesale with a clone of the
/// referenced `<cellStyleXfs>` entry (plus `xfId` set) -- matching real Excel's own
/// behavior of baking the named style's font/fill/border/numFmt/alignment/protection
/// directly onto the cell's own `<cellXfs>` entry, confirmed against a real fixture (see
/// `StyleAttrEdit::named_style`'s own doc comment). Any font/fill/border/alignment/
/// protection ALSO requested on the same edit then applies on top of that replacement, in
/// the usual order below. Returns `Err` (aborting the whole save) if the requested name
/// isn't in this file's `<cellStyles>` -- no minting fallback, matching 0.15.0-C's
/// decision to exclude named-style CREATE from this phase entirely.
/// Extracts the four style-table lists a `StyleAttrEdit` can touch, with the same
/// single-default-entry fallback `resolve_pending_style_attrs` always used when a table
/// is entirely absent (a from-scratch `Vm()`'s minimal `XLSX_STYLES`, or a genuinely
/// malformed source) -- shared by every resolve pass that mints/reuses font/fill/
/// border/cellXf records (`resolve_pending_style_attrs`,
/// `resolve_pending_row_column_styles`), so both always see identical starting tables.
fn extract_style_tables(xml: &str) -> (Vec<String>, Vec<String>, Vec<String>, Vec<String>) {
    let mut fonts = reader::extract_records(xml, "fonts", "font");
    if fonts.is_empty() {
        fonts.push("<font/>".to_string());
    }
    let mut fills = reader::extract_records(xml, "fills", "fill");
    if fills.is_empty() {
        fills.push("<fill><patternFill patternType=\"none\"/></fill>".to_string());
    }
    let mut borders = reader::extract_records(xml, "borders", "border");
    if borders.is_empty() {
        borders.push("<border><left/><right/><top/><bottom/><diagonal/></border>".to_string());
    }
    let mut xfs = reader::extract_cell_xfs(xml);
    if xfs.is_empty() {
        xfs.push("<xf/>".to_string());
    }
    (fonts, fills, borders, xfs)
}

fn style_edit_touches_shared_table(edit: &vm::StyleAttrEdit) -> bool {
    edit.font.is_some() || edit.fill.is_some() || edit.border.is_some()
}

fn reserialize_cell_xfs(xml: String, xfs: &[String]) -> String {
    let new_cell_xfs = format!(
        "<cellXfs count=\"{}\">{}</cellXfs>",
        xfs.len(),
        xfs.concat()
    );
    match reader::extract_raw_element(&xml, "cellXfs") {
        Some(old) => xml.replacen(old.as_str(), &new_cell_xfs, 1),
        None => xml.replacen("</styleSheet>", &format!("{new_cell_xfs}</styleSheet>"), 1),
    }
}

/// Re-serializes the four style tables back into `xml`'s `<styleSheet>`, replacing each
/// existing `<fonts>`/`<fills>`/`<borders>`/`<cellXfs>` element wholesale (or inserting
/// one at the correct schema position if the source never had it at all -- defensive
/// fallback only, every real file and `XLSX_STYLES` itself always has all four). Shared
/// by every resolve pass that can grow these tables.
fn reserialize_style_tables(
    xml: String,
    fonts: &[String],
    fills: &[String],
    borders: &[String],
    xfs: &[String],
) -> String {
    let mut new_xml = xml;
    let new_fonts = format!(
        "<fonts count=\"{}\">{}</fonts>",
        fonts.len(),
        fonts.concat()
    );
    new_xml = match reader::extract_raw_element(&new_xml, "fonts") {
        Some(old) => new_xml.replacen(old.as_str(), &new_fonts, 1),
        // Schema order: fonts precedes fills. Defensive fallback only -- every real file
        // and XLSX_STYLES itself always has <fonts>.
        None => new_xml.replacen("<fills", &format!("{new_fonts}<fills"), 1),
    };
    let new_fills = format!(
        "<fills count=\"{}\">{}</fills>",
        fills.len(),
        fills.concat()
    );
    new_xml = match reader::extract_raw_element(&new_xml, "fills") {
        Some(old) => new_xml.replacen(old.as_str(), &new_fills, 1),
        None => new_xml.replacen("<borders", &format!("{new_fills}<borders"), 1),
    };
    let new_borders = format!(
        "<borders count=\"{}\">{}</borders>",
        borders.len(),
        borders.concat()
    );
    new_xml = match reader::extract_raw_element(&new_xml, "borders") {
        Some(old) => new_xml.replacen(old.as_str(), &new_borders, 1),
        None => new_xml.replacen("<cellStyleXfs", &format!("{new_borders}<cellStyleXfs"), 1),
    };
    let new_cell_xfs = format!(
        "<cellXfs count=\"{}\">{}</cellXfs>",
        xfs.len(),
        xfs.concat()
    );
    new_xml = match reader::extract_raw_element(&new_xml, "cellXfs") {
        Some(old) => new_xml.replacen(old.as_str(), &new_cell_xfs, 1),
        None => new_xml.replacen("</styleSheet>", &format!("{new_cell_xfs}</styleSheet>"), 1),
    };
    new_xml
}

/// Applies one `StyleAttrEdit` against `current_xf_index`'s existing `<xf>` record --
/// clones it, merges in only the requested font/fill/border/alignment/protection/
/// named-style properties, find-or-appends the result, and returns its index. Shared by
/// `resolve_pending_style_attrs` (per-cell, 0.15.0-B) and
/// `resolve_pending_row_column_styles` (per-row/-column, 0.15.0-C2) -- both need the
/// identical clone-merge-dedup logic; only WHERE the resulting index gets stored
/// afterward differs between the two callers.
#[allow(clippy::too_many_arguments)]
fn apply_style_edit_to_xf(
    current_xf_index: usize,
    edit: &vm::StyleAttrEdit,
    xfs: &mut Vec<String>,
    fonts: &mut Vec<String>,
    fills: &mut Vec<String>,
    borders: &mut Vec<String>,
    cell_style_xfs: &[String],
    xml: &str,
) -> Result<u32, String> {
    let mut current_xf = xfs
        .get(current_xf_index)
        .cloned()
        .unwrap_or_else(|| "<xf/>".to_string());

    if let Some(name) = &edit.named_style {
        let xf_id = reader::named_style_xf_id(xml, name)
            .ok_or_else(|| format!("named style '{name}' not found in this file's <cellStyles>"))?;
        let style_xf = cell_style_xfs
            .get(xf_id as usize)
            .cloned()
            .unwrap_or_else(|| "<xf/>".to_string());
        current_xf = reader::with_attr(&style_xf, "xfId", &xf_id.to_string());
    }

    if let Some(font_edit) = &edit.font {
        let font_id = reader::span_attr_u32(&current_xf, "fontId") as usize;
        let current_font = fonts
            .get(font_id)
            .cloned()
            .unwrap_or_else(|| "<font/>".to_string());
        let candidate = reader::with_font_edit(&current_font, font_edit);
        let new_font_id = match fonts.iter().position(|f| f == &candidate) {
            Some(i) => i as u32,
            None => {
                fonts.push(candidate);
                (fonts.len() - 1) as u32
            }
        };
        current_xf = reader::with_attr(&current_xf, "fontId", &new_font_id.to_string());
        current_xf = reader::with_attr(&current_xf, "applyFont", "1");
    }
    if let Some(fill_edit) = &edit.fill {
        let candidate = reader::build_solid_fill(&fill_edit.color_argb);
        let new_fill_id = match fills.iter().position(|f| f == &candidate) {
            Some(i) => i as u32,
            None => {
                fills.push(candidate);
                (fills.len() - 1) as u32
            }
        };
        current_xf = reader::with_attr(&current_xf, "fillId", &new_fill_id.to_string());
        current_xf = reader::with_attr(&current_xf, "applyFill", "1");
    }
    if let Some(border_edit) = &edit.border {
        let border_id = reader::span_attr_u32(&current_xf, "borderId") as usize;
        let current_border = borders.get(border_id).cloned().unwrap_or_else(|| {
            "<border><left/><right/><top/><bottom/><diagonal/></border>".to_string()
        });
        let candidate = reader::with_border_edit(&current_border, border_edit);
        let new_border_id = match borders.iter().position(|b| b == &candidate) {
            Some(i) => i as u32,
            None => {
                borders.push(candidate);
                (borders.len() - 1) as u32
            }
        };
        current_xf = reader::with_attr(&current_xf, "borderId", &new_border_id.to_string());
        current_xf = reader::with_attr(&current_xf, "applyBorder", "1");
    }
    if let Some(alignment_edit) = &edit.alignment {
        let new_alignment = reader::merged_alignment_span(&current_xf, alignment_edit);
        current_xf = reader::with_ordered_child(
            &current_xf,
            "alignment",
            &reader::XF_CHILD_ORDER,
            Some(&new_alignment),
        );
        current_xf = reader::with_attr(&current_xf, "applyAlignment", "1");
    }
    if let Some(protection_edit) = &edit.protection {
        let new_protection = reader::merged_protection_span(&current_xf, protection_edit);
        current_xf = reader::with_ordered_child(
            &current_xf,
            "protection",
            &reader::XF_CHILD_ORDER,
            Some(&new_protection),
        );
        current_xf = reader::with_attr(&current_xf, "applyProtection", "1");
    }

    Ok(match xfs.iter().position(|xf| xf == &current_xf) {
        Some(i) => i as u32,
        None => {
            xfs.push(current_xf);
            (xfs.len() - 1) as u32
        }
    })
}

fn resolve_pending_style_attrs(
    vm: &Vm,
    starting_styles: &[u8],
    starting_indices: &StyleIndexMap,
) -> Result<Option<(String, StyleIndexMap)>, String> {
    if vm.pending_style_attrs.values().all(|m| m.is_empty()) {
        return Ok(None);
    }
    let xml = String::from_utf8_lossy(starting_styles).into_owned();
    let touches_shared_tables = vm
        .pending_style_attrs
        .values()
        .flatten()
        .any(|(_, edit)| style_edit_touches_shared_table(edit));
    let (mut fonts, mut fills, mut borders, mut xfs) = if touches_shared_tables {
        extract_style_tables(&xml)
    } else {
        (
            Vec::new(),
            Vec::new(),
            Vec::new(),
            reader::extract_cell_xfs(&xml),
        )
    };
    if xfs.is_empty() {
        xfs.push("<xf/>".to_string());
    }
    let cell_style_xfs = reader::extract_records(&xml, "cellStyleXfs", "xf");

    let pending_sheets = pending_cell_style_sheets(vm);
    let mut effective = clone_pending_cell_style_sheets(vm, starting_indices, &pending_sheets);

    for (sheet_key, edits) in &vm.pending_style_attrs {
        if edits.is_empty() {
            continue;
        }
        let sheet_indices = effective.entry(sheet_key.clone()).or_default();
        for (&(row, col), edit) in edits {
            let current_index = sheet_indices.get(&(row, col)).copied().unwrap_or(0) as usize;
            let new_index = apply_style_edit_to_xf(
                current_index,
                edit,
                &mut xfs,
                &mut fonts,
                &mut fills,
                &mut borders,
                &cell_style_xfs,
                &xml,
            )?;
            sheet_indices.insert((row, col), new_index);
        }
    }

    let new_xml = if touches_shared_tables {
        reserialize_style_tables(xml, &fonts, &fills, &borders, &xfs)
    } else {
        reserialize_cell_xfs(xml, &xfs)
    };
    Ok(Some((new_xml, effective)))
}

type RowStyleIndexMap = std::collections::HashMap<String, std::collections::HashMap<u32, u32>>;
type ColumnStyleRangeMap = std::collections::HashMap<String, Vec<(u32, u32, u32)>>;

fn pending_row_column_style_sheets(vm: &Vm) -> std::collections::HashSet<String> {
    vm.pending_row_styles
        .iter()
        .filter(|(_, edits)| !edits.is_empty())
        .map(|(sheet, _)| sheet.clone())
        .chain(
            vm.pending_column_styles
                .iter()
                .filter(|(_, edits)| !edits.is_empty())
                .map(|(sheet, _)| sheet.clone()),
        )
        .collect()
}

/// Resolves `vm.pending_row_styles`/`vm.pending_column_styles` (`set_row_style`/
/// `set_column_style`, 0.15.0-C2) -- chained after `resolve_pending_style_attrs` at save
/// time, sharing the SAME font/fill/border/cellXf tables (both mint into the same
/// `<cellXfs>`, so an independent pass starting fresh here would risk near-duplicate
/// records or index collisions with whatever the cell-level pass just appended -- same
/// "must chain, not run independently" reasoning as `resolve_pending_style_attrs`'s own
/// doc comment against `resolve_pending_number_formats`).
///
/// Row styles resolve like `pending_style_attrs`'s per-cell case (a plain per-row index
/// map). Column styles are range-shaped (`(min, max, style_index)`, like
/// `column_widths`) -- setting ONE column's style splits any existing range that
/// contains it into up to two remaining sub-ranges (before/after), then appends a fresh
/// singleton `(col, col, new_index)` for the touched column, mirroring how real Excel
/// itself fragments a `<cols>` run when an individual column's formatting changes.
fn resolve_pending_row_column_styles(
    vm: &Vm,
    starting_styles: &[u8],
    starting_row_styles: &RowStyleIndexMap,
    starting_column_styles: &ColumnStyleRangeMap,
) -> Result<Option<(String, RowStyleIndexMap, ColumnStyleRangeMap)>, String> {
    if vm.pending_row_styles.values().all(|m| m.is_empty())
        && vm.pending_column_styles.values().all(|m| m.is_empty())
    {
        return Ok(None);
    }
    let xml = String::from_utf8_lossy(starting_styles).into_owned();
    let touches_shared_tables = vm
        .pending_row_styles
        .values()
        .flatten()
        .chain(vm.pending_column_styles.values().flatten())
        .any(|(_, edit)| style_edit_touches_shared_table(edit));
    let (mut fonts, mut fills, mut borders, mut xfs) = if touches_shared_tables {
        extract_style_tables(&xml)
    } else {
        (
            Vec::new(),
            Vec::new(),
            Vec::new(),
            reader::extract_cell_xfs(&xml),
        )
    };
    if xfs.is_empty() {
        xfs.push("<xf/>".to_string());
    }
    let cell_style_xfs = reader::extract_records(&xml, "cellStyleXfs", "xf");

    let pending_sheets = pending_row_column_style_sheets(vm);
    let mut effective_rows: RowStyleIndexMap = pending_sheets
        .iter()
        .map(|sheet| {
            (
                sheet.clone(),
                starting_row_styles.get(sheet).cloned().unwrap_or_default(),
            )
        })
        .collect();
    let mut effective_cols: ColumnStyleRangeMap = pending_sheets
        .iter()
        .map(|sheet| {
            (
                sheet.clone(),
                starting_column_styles
                    .get(sheet)
                    .cloned()
                    .unwrap_or_default(),
            )
        })
        .collect();

    for (sheet_key, edits) in &vm.pending_row_styles {
        if edits.is_empty() {
            continue;
        }
        let sheet_rows = effective_rows.entry(sheet_key.clone()).or_default();
        for (&row, edit) in edits {
            let current_index = sheet_rows.get(&row).copied().unwrap_or(0) as usize;
            let new_index = apply_style_edit_to_xf(
                current_index,
                edit,
                &mut xfs,
                &mut fonts,
                &mut fills,
                &mut borders,
                &cell_style_xfs,
                &xml,
            )?;
            sheet_rows.insert(row, new_index);
        }
    }

    for (sheet_key, edits) in &vm.pending_column_styles {
        if edits.is_empty() {
            continue;
        }
        let sheet_cols = effective_cols.entry(sheet_key.clone()).or_default();
        for (&col, edit) in edits {
            let current_index = sheet_cols
                .iter()
                .find(|&&(min, max, _)| min <= col && col <= max)
                .map(|&(_, _, s)| s)
                .unwrap_or(0) as usize;
            let new_index = apply_style_edit_to_xf(
                current_index,
                edit,
                &mut xfs,
                &mut fonts,
                &mut fills,
                &mut borders,
                &cell_style_xfs,
                &xml,
            )?;
            let mut remaining: Vec<(u32, u32, u32)> = Vec::with_capacity(sheet_cols.len() + 1);
            for &(min, max, style) in sheet_cols.iter() {
                if col < min || col > max {
                    remaining.push((min, max, style));
                    continue;
                }
                if min < col {
                    remaining.push((min, col - 1, style));
                }
                if col < max {
                    remaining.push((col + 1, max, style));
                }
            }
            remaining.push((col, col, new_index));
            *sheet_cols = remaining;
        }
    }

    let new_xml = if touches_shared_tables {
        reserialize_style_tables(xml, &fonts, &fills, &borders, &xfs)
    } else {
        reserialize_cell_xfs(xml, &xfs)
    };
    Ok(Some((new_xml, effective_rows, effective_cols)))
}

/// Resolves `vm.pending_style_copies` (`copy_style`, 0.15.0-C1) against `starting_indices`
/// -- chained LAST at save time, after BOTH `resolve_pending_number_formats` and
/// `resolve_pending_style_attrs`, so a `copy_style` call picks up whatever the source cell
/// resolved to from either of those passes automatically (see `Vm::pending_style_copies`'s
/// own doc comment). Pure index aliasing: a destination cell is pointed at EXACTLY the
/// same style index the source cell already resolves to -- multiple cells sharing one
/// index is exactly what a style table already supports, so this never mints a new
/// `<xf>`/font/fill/border/numFmt record and never touches the styles.xml bytes
/// themselves. Returns `None` when there's nothing pending, so the caller reuses
/// `starting_indices`/`starting_styles` unchanged.
///
/// Snapshots each sheet's indices before applying any copy in that sheet's batch, rather
/// than reading and writing the same live map -- so if one `copy_style` call's destination
/// happens to be another (same-batch) call's source, resolution isn't order-dependent on
/// `HashMap` iteration order.
fn resolve_pending_style_copies(
    vm: &Vm,
    starting_indices: &StyleIndexMap,
) -> Option<StyleIndexMap> {
    if vm.pending_style_copies.values().all(|m| m.is_empty()) {
        return None;
    }
    let pending_sheets = pending_cell_style_sheets(vm);
    let mut effective = clone_pending_cell_style_sheets(vm, starting_indices, &pending_sheets);
    for (sheet_key, copies) in &vm.pending_style_copies {
        if copies.is_empty() {
            continue;
        }
        let source_snapshot = effective.get(sheet_key).cloned().unwrap_or_default();
        let sheet_indices = effective.entry(sheet_key.clone()).or_default();
        for (&dest, &src) in copies {
            let src_index = source_snapshot.get(&src).copied().unwrap_or(0);
            sheet_indices.insert(dest, src_index);
        }
    }
    Some(effective)
}

fn build_xlsx_content_types(
    worksheet_plans: &[WorksheetOutputPlan],
    is_xlsm_output: bool,
    carried_overrides: &[(String, String)],
) -> String {
    let mut out = String::from(concat!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n",
        "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">\n",
        "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>\n",
        "<Default Extension=\"xml\" ContentType=\"application/xml\"/>\n",
    ));
    // The macro-enabled content type is a property of the FILE FORMAT (.xlsm), not of
    // whether a VBA project happens to be present right now -- confirmed live against a
    // real Excel-authored .xlsm fixture with zero VBA content, which still declares
    // macroEnabled.main+xml for workbook.xml. Using has_vba here instead (as this
    // function did originally) declares the WRONG content type for the very common case
    // of an .xlsm workbook with no macros, which Excel treats as a fatal extension/format
    // mismatch and refuses to open at all -- not even a repair prompt.
    let workbook_ct = if is_xlsm_output {
        "application/vnd.ms-excel.sheet.macroEnabled.main+xml"
    } else {
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
    };
    out.push_str(&format!(
        "<Override PartName=\"/xl/workbook.xml\" ContentType=\"{}\"/>\n",
        workbook_ct
    ));
    for plan in worksheet_plans {
        out.push_str(&format!(
            "<Override PartName=\"/{}\" \
             ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>\n",
            plan.output_part_name
        ));
    }
    out.push_str(concat!(
        "<Override PartName=\"/xl/sharedStrings.xml\" ",
          "ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml\"/>\n",
        "<Override PartName=\"/xl/styles.xml\" ",
          "ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>\n",
    ));
    for (part_name, ct) in carried_overrides {
        out.push_str(&format!(
            "<Override PartName=\"{}\" ContentType=\"{}\"/>\n",
            xml_escape(part_name),
            xml_escape(ct)
        ));
    }
    out.push_str("</Types>\n");
    out
}

/// `origins` (0.10.0-A, `Vm::worksheet_origins`) lets a surviving sheet keep its
/// original `sheetId` across a save instead of always renumbering by current position --
/// see `vm::WorksheetOrigin`'s own doc comment for why (it's the one identifier
/// `snapshot.rs`'s `stable_id` already treats as cross-save-stable, and this writer was
/// the reason that promise didn't actually hold). `r:id="rIdN"` numbering stays purely
/// positional either way -- it's entirely internal to this writer's own
/// workbook.xml/workbook.xml.rels pair (see `build_xlsx_workbook_rels`), unrelated to a
/// sheet's `sheetId` identity, so it doesn't need to track a sheet's origin at all.
/// 0.10.0-C's opaque-fragment passthrough bundle for `xl/workbook.xml`, slices C1+C2:
/// raw text captured from the SOURCE workbook XML (see `save_xlsx_impl`'s
/// `workbook_source_xml`), re-emitted verbatim at the correct `CT_Workbook` schema
/// position (§8) rather than reconstructed. `None` for every field when there's no
/// passthrough source (new-from-scratch `Vm`, or an `.ods` source).
///
/// `book_views`'s `<workbookView>` can carry `activeTab`/`firstSheet` (sheet-position
/// indices) in principle, but every real fixture checked before adding this field
/// omits both (XSD default 0) -- a verbatim copy is correct against all currently
/// known evidence. See `check_workbook_elements()`'s docstring in
/// `compat/oracle-excel-com/mechanical_check.py` for the full reasoning on why no
/// gating logic was built for the unevidenced case.
///
/// `defined_names` is `None` whenever ANY sheet present at load time is no longer in
/// `Vm::sheets` (i.e. `Sheets(...).Delete` ran) -- a `<definedName>`'s `localSheetId` is
/// a 0-based index into `<sheets>`, so a deletion can leave every remaining
/// `localSheetId` pointing at a different sheet than it originally meant. Caller
/// (`save_xlsx_impl`) computes this gate, not `build_xlsx_workbook` itself, since it
/// needs direct access to `Vm::worksheet_origins`/`Vm::sheets`. Dropping the whole
/// element rather than remapping or pruning individual names is a deliberate
/// simplification -- see docs/xlsx-worksheet-preservation-0.10.0-design.md §10's C3
/// entry for why partial remapping is future work, not this slice's scope.
#[derive(Default)]
struct OpaqueWorkbookFragments<'a> {
    /// Source's root `<workbook ...>` tag's raw attribute string (namespace
    /// declarations, `mc:Ignorable`, ...) — replaces the hardcoded minimal
    /// `xmlns=".."`/`xmlns:r=".."` root tag when available. The caller
    /// (`save_xlsx_impl`) runs this through `reader::ensure_r_prefix_bound` before
    /// storing it here, which is what actually guarantees `r:` resolves correctly for
    /// the writer's own `r:id` emission below — a source binding the relationships
    /// namespace to some OTHER prefix (fully valid OOXML) is not, on its own, enough to
    /// guarantee that; see that function's own doc comment for the real report this
    /// fixed.
    root_attrs: Option<&'a str>,
    /// Hidden / very hidden sheets by sheet key, written as `<sheet state>`.
    sheet_states: Option<&'a std::collections::HashMap<String, vm::SheetState>>,
    workbook_pr: Option<&'a str>,
    workbook_protection: Option<&'a str>,
    book_views: Option<&'a str>,
    pivot_caches: Option<&'a str>,
    external_references: Option<&'a str>,
    defined_names: Option<&'a str>,
    calc_pr: Option<&'a str>,
    ext_lst: Option<&'a str>,
}

/// A chart sheet, dialog sheet or Excel 4.0 macro sheet of the source
/// workbook, carried through a save untouched.
struct OtherSheet {
    /// The sheet's name, lowercased: its key among the source sheets.
    key: String,
    /// Index into the worksheet plans of the worksheet it follows in the
    /// source `<sheets>` (the nearest one still present), or `None` to put it
    /// first.
    after: Option<usize>,
    /// The `<sheet .../>` element to write, with its new relationship id.
    element: String,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum SheetsEntry {
    Worksheet(usize),
    Other(usize),
}

/// The output `<sheets>` order: the worksheets in plan order, each
/// non-worksheet sheet right after the worksheet it followed in the source.
fn merged_sheet_order(worksheets: usize, others: &[OtherSheet]) -> Vec<SheetsEntry> {
    let mut order: Vec<SheetsEntry> = others
        .iter()
        .enumerate()
        .filter(|(_, o)| o.after.is_none())
        .map(|(i, _)| SheetsEntry::Other(i))
        .collect();
    for plan in 0..worksheets {
        order.push(SheetsEntry::Worksheet(plan));
        order.extend(
            others
                .iter()
                .enumerate()
                .filter(|(_, o)| o.after == Some(plan))
                .map(|(i, _)| SheetsEntry::Other(i)),
        );
    }
    order
}

/// The source workbook's chart, dialog and macro sheets whose parts and
/// relationships survive this save (see `carried_rels`), each with the id its
/// relationship gets in the new `workbook.xml.rels`.
fn source_non_worksheet_sheets(
    workbook_xml: &str,
    rels_xml: &str,
    plans: &[WorksheetOutputPlan],
    origins: &std::collections::HashMap<String, WorksheetOrigin>,
    carried_rels: &[(String, String)],
    first_carried_id: usize,
) -> Vec<OtherSheet> {
    let others = reader::xlsx_non_worksheet_sheet_rels(rels_xml);
    if others.is_empty() {
        return Vec::new();
    }
    let source_rels = reader::workbook_rels_decls_with_ids(rels_xml);
    let plan_for_rel = |rid: &str| {
        plans.iter().position(|plan| {
            origins
                .get(&plan.sheet_key)
                .and_then(|o| o.original_workbook_rel_id.as_deref())
                == Some(rid)
        })
    };
    let mut used_ids: std::collections::HashSet<String> =
        plans.iter().map(|p| p.sheet_id.clone()).collect();
    let mut used_names: std::collections::HashSet<String> = plans
        .iter()
        .map(|p| p.display_name.to_lowercase())
        .collect();
    let mut next_id = plans
        .iter()
        .filter_map(|p| p.sheet_id.parse::<u32>().ok())
        .max()
        .unwrap_or(0);
    let mut after = None;
    let mut result = Vec::new();
    for (name, rid, sheet_id, state) in reader::xlsx_workbook_sheets(workbook_xml) {
        if !others.contains(&rid) {
            if let Some(plan) = plan_for_rel(&rid) {
                after = Some(plan);
            }
            continue;
        }
        let Some((_, ty, target)) = source_rels.iter().find(|(id, ..)| *id == rid) else {
            continue;
        };
        let Some(index) = carried_rels
            .iter()
            .position(|(t, tg)| t == ty && tg == target)
        else {
            continue;
        };
        // A sheet a macro added under the same name wins.
        if !used_names.insert(name.to_lowercase()) {
            continue;
        }
        let sheet_id = match sheet_id.filter(|id| !used_ids.contains(id)) {
            Some(id) => id,
            None => {
                next_id += 1;
                while used_ids.contains(&next_id.to_string()) {
                    next_id += 1;
                }
                next_id.to_string()
            }
        };
        used_ids.insert(sheet_id.clone());
        if let Ok(n) = sheet_id.parse::<u32>() {
            next_id = next_id.max(n);
        }
        let state = state
            .map(|state| format!(" state=\"{}\"", xml_escape(&state)))
            .unwrap_or_default();
        result.push(OtherSheet {
            key: name.to_lowercase(),
            after,
            element: format!(
                "<sheet name=\"{}\" sheetId=\"{}\"{} r:id=\"rId{}\"/>",
                xml_escape(&name),
                sheet_id,
                state,
                first_carried_id + index
            ),
        });
    }
    result
}

fn build_xlsx_workbook(
    worksheet_plans: &[WorksheetOutputPlan],
    other_sheets: &[OtherSheet],
    fragments: &OpaqueWorkbookFragments,
) -> String {
    let mut out = String::new();
    match fragments.root_attrs {
        Some(attrs) => {
            out.push_str("<workbook ");
            out.push_str(attrs);
            out.push_str(">\n");
        }
        None => out.push_str(concat!(
            "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" ",
            "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">\n",
        )),
    }
    // CT_Workbook order (§8): fileVersion, fileSharing, workbookPr, workbookProtection,
    // bookViews, sheets, functionGroups, externalReferences, definedNames, calcPr, ...
    for fragment in [
        fragments.workbook_pr,
        fragments.workbook_protection,
        fragments.book_views,
    ]
    .into_iter()
    .flatten()
    {
        out.push_str(fragment);
        out.push('\n');
    }
    out.push_str("<sheets>\n");
    for slot in merged_sheet_order(worksheet_plans.len(), other_sheets) {
        match slot {
            SheetsEntry::Worksheet(i) => {
                let plan = &worksheet_plans[i];
                let state = fragments
                    .sheet_states
                    .and_then(|states| states.get(&plan.sheet_key))
                    .and_then(|state| state.as_xml_attr())
                    .map(|state| format!(" state=\"{state}\""))
                    .unwrap_or_default();
                out.push_str(&format!(
                    "<sheet name=\"{}\" sheetId=\"{}\"{} r:id=\"{}\"/>\n",
                    xml_escape(&plan.display_name),
                    plan.sheet_id,
                    state,
                    plan.workbook_rel_id
                ));
            }
            SheetsEntry::Other(i) => {
                out.push_str(&other_sheets[i].element);
                out.push('\n');
            }
        }
    }
    out.push_str("</sheets>\n");
    // CT_Workbook order (§8): ... sheets, functionGroups, externalReferences,
    // definedNames, calcPr, ...
    for fragment in [
        fragments.pivot_caches,
        fragments.external_references,
        fragments.defined_names,
        fragments.calc_pr,
        fragments.ext_lst,
    ]
    .into_iter()
    .flatten()
    {
        out.push_str(fragment);
        out.push('\n');
    }
    out.push_str("</workbook>\n");
    out
}

/// Resolves a relationship `Target` (as written in some `.rels` file, e.g.
/// `"theme/theme1.xml"` or `"../customXml/item1.xml"`) against a zip-entry path,
/// collapsing `.`/`..` segments -- mirrors OOXML's own "relative to the part's own
/// directory" resolution rule (the same rule `compat/oracle-excel-com/
/// mechanical_check.py`'s `_normalize_part_path` implements independently, for the same
/// reason: a target can legitimately climb out of `xl/`).
fn normalize_part_path(joined: &str) -> String {
    let mut parts: Vec<&str> = Vec::new();
    for seg in joined.split('/') {
        match seg {
            "" | "." => {}
            ".." => {
                parts.pop();
            }
            _ => parts.push(seg),
        }
    }
    parts.join("/")
}

fn build_xlsx_workbook_rels(
    worksheet_plans: &[WorksheetOutputPlan],
    has_vba: bool,
    carried_rels: &[(String, String)],
) -> String {
    let mut out = String::from(concat!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n",
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">\n",
    ));
    for plan in worksheet_plans {
        // Target is relative to xl/ (this rels file's own part is xl/_rels/workbook.xml.rels),
        // matching how every other target below is already written relative to xl/.
        let target = plan
            .output_part_name
            .strip_prefix("xl/")
            .unwrap_or(&plan.output_part_name);
        out.push_str(&format!(
            "<Relationship Id=\"{}\" \
             Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" \
             Target=\"{}\"/>\n",
            plan.workbook_rel_id, target
        ));
    }
    let ss_id = worksheet_plans.len() + 1;
    let styles_id = worksheet_plans.len() + 2;
    out.push_str(&format!(
        "<Relationship Id=\"rId{}\" \
         Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings\" \
         Target=\"sharedStrings.xml\"/>\n",
        ss_id
    ));
    out.push_str(&format!(
        "<Relationship Id=\"rId{}\" \
         Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" \
         Target=\"styles.xml\"/>\n",
        styles_id
    ));
    let mut next_id = worksheet_plans.len() + 3;
    if has_vba {
        out.push_str(&format!(
            "<Relationship Id=\"rId{}\" \
             Type=\"http://schemas.microsoft.com/office/2006/relationships/vbaProject\" \
             Target=\"vbaProject.bin\"/>\n",
            next_id
        ));
        next_id += 1;
    }
    for (ty, target) in carried_rels {
        out.push_str(&format!(
            "<Relationship Id=\"rId{}\" Type=\"{}\" Target=\"{}\"/>\n",
            next_id,
            xml_escape(ty),
            xml_escape(target)
        ));
        next_id += 1;
    }
    out.push_str("</Relationships>\n");
    out
}

/// 0.10.0-B's opaque-fragment passthrough bundle for one worksheet: raw text captured
/// from the SOURCE worksheet XML (see `save_xlsx_impl`'s `sheet_source_xml`), re-emitted
/// verbatim at the correct `CT_Worksheet` schema position (§8) rather than reconstructed.
/// Every field is `None` for a sheet with no known `WorksheetOrigin` (new sheet, or an
/// `.ods` source), in which case `write_xlsx_sheet`'s behavior is unchanged from before
/// 0.10.0-B.
#[derive(Default)]
struct OpaqueWorksheetFragments<'a> {
    /// Source's root `<worksheet ...>` tag's raw attribute string (namespace
    /// declarations, `mc:Ignorable`, `xr:uid`, ...) — replaces the hardcoded minimal
    /// `xmlns=".."` root tag when available. See
    /// docs/xlsx-worksheet-preservation-0.10.0-design.md §8.
    root_attrs: Option<&'a str>,
    sheet_pr: Option<&'a str>,
    /// `<sheetViews>` (freeze panes via `<pane>`, active-cell `<selection>`).
    sheet_views: Option<&'a str>,
    sheet_format_pr: Option<&'a str>,
    /// Row/column outline levels to write on `<row>` / `<col>`.
    outline: Option<&'a vm::outline::SheetOutline>,
    /// `<sheetProtection>`: the source's own, or the one set through the API.
    sheet_protection: Option<&'a str>,
    /// `<autoFilter ref="..."><filterColumn .../>...</autoFilter>` -- unlike
    /// `table_parts`/`drawing`/`legacy_drawing` below, `CT_AutoFilter` has no `r:id` at
    /// all (confirmed against openpyxl's own writer, `worksheet/_writer.py`'s
    /// `write_tail` schema-order docstring and `write_filter`), so it needs no
    /// `rels_survived` gate -- same unconditional-passthrough treatment as
    /// `data_validations` below. Byte-preservation only: no structured `Vm` state, no
    /// create/remove/filter-type API (that's `0.16.0`, see ROADMAP.md's known gap 28).
    auto_filter: Option<&'a str>,
    phonetic_pr: Option<&'a str>,
    /// Every top-level `<conditionalFormatting sqref="...">...</conditionalFormatting>`
    /// block, in document order (`CT_Worksheet` allows more than one — one per distinct
    /// range/rule-set is the common real shape, see `fixture3`/`fixture4`). Unconditional,
    /// non-relationship-backed passthrough, same treatment as `data_validations` below —
    /// a `dxfId` a rule references stays valid regardless of any style mutation, since
    /// nothing in this codebase's `<cellXfs>`/`<fonts>`/`<fills>`/`<borders>` resolve
    /// passes ever touches `xl/styles.xml`'s `<dxfs>` (verified: no `dxf` reference
    /// anywhere in `resolve_pending_*`). Byte-preservation only: no structured `Vm`
    /// state, no create/edit API (that's `0.16.0`, a separate, much larger effort).
    conditional_formatting: &'a [String],
    data_validations: Option<&'a str>,
    /// Raw `<hyperlink .../>` spans (see `reader::extract_hyperlinks`) — NOT the whole
    /// source `<hyperlinks>` container. Location-only children are always included;
    /// r:id-bearing ones only when the caller passed `rels_survived` to
    /// `extract_hyperlinks`. `write_xlsx_sheet` synthesizes the `<hyperlinks>`/
    /// `</hyperlinks>` wrapper itself, based on whether this list is empty:
    /// `CT_Hyperlinks`' `<hyperlink>` child is `minOccurs="1"` (confirmed against the real
    /// XSD), so an empty container is invalid XML and must be omitted entirely rather
    /// than emitted as `<hyperlinks/>`.
    hyperlinks: &'a [String],
    page_margins: Option<&'a str>,
    /// Only ever `Some` for a `<pageSetup>` with NO `r:id` -- unlike `page_margins` above,
    /// `CT_PageSetup` genuinely can be relationship-backed, so the caller (`save_xlsx_impl`)
    /// filters those out via `reader::root_tag_has_rid` before this is ever populated.
    page_setup: Option<&'a str>,
    /// `<printOptions>`, `<headerFooter>`, `<rowBreaks>`, `<colBreaks>`: no
    /// relationship, restored verbatim (or as `PageSetup` edits rewrote them).
    print_options: Option<&'a str>,
    header_footer: Option<&'a str>,
    row_breaks: Option<&'a str>,
    col_breaks: Option<&'a str>,
    /// `<tableParts><tablePart r:id="..."/></tableParts>`, `<drawing r:id="..."/>`, and
    /// `<legacyDrawing r:id="..."/>` -- 0.10.0-D relationship-backed elements. Unlike every
    /// fragment above, the caller must only pass `Some` for these when the sheet's own
    /// `xl/worksheets/_rels/sheetN.xml.rels` genuinely survived into THIS save's output
    /// (see `save_xlsx_impl`'s `rels_survived` check) -- splicing one back over a `.rels`
    /// that didn't pass through would emit a dangling `r:id` reference, a real Excel
    /// repair warning and strictly worse than the prior silent inertness
    /// `check_source_references()`'s `SOURCE_REFERENCE_LOSS` was built to catch.
    table_parts: Option<&'a str>,
    drawing: Option<&'a str>,
    legacy_drawing: Option<&'a str>,
}

trait XmlSink {
    fn xml_str(&mut self, value: &str) -> std::io::Result<()>;
    fn xml_char(&mut self, value: char) -> std::io::Result<()>;
    fn xml_fmt(&mut self, args: std::fmt::Arguments<'_>) -> std::io::Result<()>;
}

impl XmlSink for String {
    fn xml_str(&mut self, value: &str) -> std::io::Result<()> {
        self.push_str(value);
        Ok(())
    }

    fn xml_char(&mut self, value: char) -> std::io::Result<()> {
        self.push(value);
        Ok(())
    }

    fn xml_fmt(&mut self, args: std::fmt::Arguments<'_>) -> std::io::Result<()> {
        use std::fmt::Write as _;
        self.write_fmt(args)
            .map_err(|_| std::io::Error::other("XML string formatting failed"))
    }
}

struct ZipXmlSink<W>(W);

impl<W: std::io::Write> XmlSink for ZipXmlSink<W> {
    fn xml_str(&mut self, value: &str) -> std::io::Result<()> {
        self.0.write_all(value.as_bytes())
    }

    fn xml_char(&mut self, value: char) -> std::io::Result<()> {
        let mut buf = [0u8; 4];
        self.0.write_all(value.encode_utf8(&mut buf).as_bytes())
    }

    fn xml_fmt(&mut self, args: std::fmt::Arguments<'_>) -> std::io::Result<()> {
        std::io::Write::write_fmt(&mut self.0, args)
    }
}

/// A bounded writer wrapper that checks the host-owned cancellation flag at
/// every XML write boundary. The underlying writer remains responsible for
/// buffering and ZIP compression; this wrapper adds no workbook-sized buffer.
struct CancellableWriter<'a, W> {
    cancellation: Option<&'a std::sync::atomic::AtomicBool>,
    inner: W,
}

impl<W: std::io::Write> std::io::Write for CancellableWriter<'_, W> {
    fn write(&mut self, bytes: &[u8]) -> std::io::Result<usize> {
        if self
            .cancellation
            .is_some_and(|flag| flag.load(std::sync::atomic::Ordering::Relaxed))
        {
            return Err(std::io::Error::other(
                "CANCELED: workbook save was canceled",
            ));
        }
        let written = self.inner.write(bytes)?;
        if self
            .cancellation
            .is_some_and(|flag| flag.load(std::sync::atomic::Ordering::Relaxed))
        {
            return Err(std::io::Error::other(
                "CANCELED: workbook save was canceled",
            ));
        }
        Ok(written)
    }

    fn flush(&mut self) -> std::io::Result<()> {
        if self
            .cancellation
            .is_some_and(|flag| flag.load(std::sync::atomic::Ordering::Relaxed))
        {
            return Err(std::io::Error::other(
                "CANCELED: workbook save was canceled",
            ));
        }
        self.inner.flush()
    }
}

struct TemporaryOutputGuard {
    path: Option<std::path::PathBuf>,
}

impl TemporaryOutputGuard {
    fn new(path: std::path::PathBuf) -> Self {
        Self { path: Some(path) }
    }

    fn disarm(&mut self) {
        self.path = None;
    }
}

impl Drop for TemporaryOutputGuard {
    fn drop(&mut self) {
        if let Some(path) = self.path.take() {
            let _ = std::fs::remove_file(path);
        }
    }
}

#[allow(clippy::too_many_arguments)]
fn write_xlsx_sheet<'a, W: XmlSink>(
    vm: &'a Vm,
    sheet_name: &str,
    str_index: &mut StrIndex<'a>,
    fragments: &OpaqueWorksheetFragments,
    style_override: Option<&std::collections::HashMap<(u32, u32), u32>>,
    row_style_override: Option<&std::collections::HashMap<u32, u32>>,
    column_style_override: Option<&[(u32, u32, u32)]>,
    out: &mut W,
) -> std::io::Result<()> {
    out.xml_str("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n")?;
    match fragments.root_attrs {
        Some(attrs) => {
            out.xml_str("<worksheet ")?;
            out.xml_str(attrs)?;
            out.xml_str(">\n")?;
        }
        None => out.xml_str(
            "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">\n",
        )?,
    }
    // CT_Worksheet order (§8): sheetPr, dimension, sheetViews, sheetFormatPr, cols,
    // sheetData, ... — dimension is deliberately never emitted here (see design doc's
    // "dropped from 0.10.0-B's scope" note: it's derived from cell data, not opaque view
    // state, so carrying the source's stale value verbatim would be actively wrong after
    // a macro writes outside the original range).
    for fragment in [
        fragments.sheet_pr,
        fragments.sheet_views,
        fragments.sheet_format_pr,
    ]
    .into_iter()
    .flatten()
    {
        out.xml_str(fragment)?;
        out.xml_char('\n')?;
    }

    let sheet_key = sheet_name.to_lowercase();
    let rich_text_cells = vm.rich_text_cells.get(&sheet_key).filter(|m| !m.is_empty());
    // `style_override` contains only sheets participating in a pending cell-style
    // operation. A missing sheet falls back to the unchanged VM map below.
    let style_indices = style_override.or_else(|| vm.cell_style_indices.get(&sheet_key));
    let visibility = vm.sheet_visibility.get(&sheet_key);
    let hidden_columns = visibility
        .map(|v| v.hidden_columns.as_slice())
        .unwrap_or(&[]);
    let hidden_rows = visibility.map(|v| v.hidden_rows.as_slice()).unwrap_or(&[]);
    let row_heights = vm.row_heights.get(&sheet_key);
    let column_widths = vm.column_widths.get(&sheet_key);
    // `row_style_override`/`column_style_override` (0.15.0-C2) follow the exact same
    // present-for-every-sheet-whenever-anything-is-pending-anywhere convention as
    // `style_override` above.
    let row_styles = row_style_override.or_else(|| vm.row_styles.get(&sheet_key));
    let column_styles =
        column_style_override.or_else(|| vm.column_styles.get(&sheet_key).map(|v| v.as_slice()));

    // <cols> — schema-ordered before <sheetData>. Merged by exact (min,max)
    // range rather than emitted as two independent passes: a source `<col>`
    // can carry `hidden="1"` and `customWidth="1" width="..."` together on
    // one element (the reader parses both attributes off the SAME element
    // into these two separate maps -- see `reader.rs`'s `"col" =>` arm), and
    // this is the inverse of that, restoring the combined shape when both
    // maps agree on the same range rather than splitting it into two
    // elements. A hidden interval and a width triple that DON'T share the
    // same exact range (real producers don't always coalesce ranges either,
    // confirmed via openpyxl -- see `internal_docs/openpyxl-gap-audit.md`'s
    // "Implementation notes for P2: row height / column width") land as
    // separate `<col>` elements, same as those independent, unmerged
    // real-world shapes.
    let mut col_attrs: ColAttrsMap = std::collections::BTreeMap::new();
    for iv in hidden_columns {
        col_attrs.entry((iv.start, iv.end)).or_default().0 = true;
    }
    if let Some(widths) = column_widths {
        for &(min, max, width) in widths {
            col_attrs.entry((min, max)).or_default().1 = Some(width);
        }
    }
    // `style=` (0.15.0-C2) merges onto the same exact-range convention as hidden/width
    // above -- a style range that doesn't share its exact (min,max) with a hidden/width
    // range lands as its own separate `<col>` element, same as the pre-existing
    // hidden/width mismatch case already does.
    if let Some(styles) = column_styles {
        for &(min, max, style) in styles {
            col_attrs.entry((min, max)).or_default().2 = Some(style);
        }
    }
    if let Some(outline) = fragments.outline {
        for (&col, &entry) in &outline.cols {
            col_attrs.entry((col, col)).or_default().3 = Some(entry);
        }
    }
    if !col_attrs.is_empty() {
        out.xml_str("<cols>\n")?;
        for ((min, max), (hidden, width, style, outline)) in disjoint_col_attrs(col_attrs) {
            let width_attr = width
                .map(|w| format!(" customWidth=\"1\" width=\"{w}\""))
                .unwrap_or_default();
            let style_attr = style.map(|s| format!(" style=\"{s}\"")).unwrap_or_default();
            let hidden_attr = if hidden { " hidden=\"1\"" } else { "" };
            let outline_attr = outline_attrs(outline);
            out.xml_fmt(format_args!(
                "<col min=\"{min}\" max=\"{max}\"{width_attr}{style_attr}{hidden_attr}{outline_attr}/>\n"
            ))?;
        }
        out.xml_str("</cols>\n")?;
    }

    out.xml_str("<sheetData>\n")?;

    if let Some(cells) = vm.get_sheet_cells(sheet_name) {
        // One flat list of packed `(row << 32 | col)` positions, in row then
        // column order. `None` is style-only; column zero is an empty-row
        // marker, never a cell (including for sparse hidden/height/style
        // rows). Plain values are copied out while the map is walked, so
        // writing them needs no second visit to the map.
        let mut ordered_cells: Vec<(u64, SheetSlot<'_>)> = Vec::with_capacity(cells.len());
        for (&(r, c), v) in cells.iter() {
            if r > 0 && c > 0 {
                ordered_cells.push((
                    ((r as u64) << 32) | c as u64,
                    if cells.opaque_errors.contains(&(r, c)) {
                        SheetSlot::Cell(v)
                    } else {
                        PlainValue::of(v).map_or(SheetSlot::Cell(v), SheetSlot::Plain)
                    },
                ));
            }
        }
        // A value-less, pre-formatted cell (e.g. a merged-cell anchor styled but never
        // given a value — `fixture1`'s own `B1:C1`) has no entry in `cells` at all:
        // `populate_from_sheets` only inserts a `cells` entry from a real `<v>`/formula,
        // while `cell_style_indices` is populated unconditionally from the raw `s="N"`
        // attribute (see that field's own doc comment). Without this, such a cell's own
        // `<c>` element — and its style — was silently dropped on every save. `style_
        // indices` here is already the RESOLVED effective map (`style_override` when any
        // `set_number_format`/`set_style` edit is pending anywhere, falling back to
        // `vm.cell_style_indices` otherwise), so a cell newly styled via one of those
        // calls with no prior value is covered too, not just one preserved from the
        // loaded source.
        // The map hands cells out in row, then column order already; only
        // the positions added below need sorting in.
        let from_map = ordered_cells.len();
        if let Some(styles) = style_indices {
            for &(r, c) in styles.keys() {
                if r > 0 && c > 0 && !cells.contains_key(&(r, c)) {
                    ordered_cells.push((((r as u64) << 32) | c as u64, SheetSlot::Empty));
                }
            }
        }
        // A hidden row (or one with an explicit height) with no cell data
        // still needs its own <row .../> element for the attribute to
        // actually apply to a real reader — hidden-ness/height are <row>
        // attributes, so an absent element is just default/visible/
        // default-height. Expanded per-row (not min/max like <col>) because
        // that's what a real <row>-element-per-row source already looks like.
        for iv in hidden_rows {
            for r in iv.start..=iv.end {
                ordered_cells.push(((r as u64) << 32, SheetSlot::Empty));
            }
        }
        if let Some(heights) = row_heights {
            for &r in heights.keys() {
                ordered_cells.push(((r as u64) << 32, SheetSlot::Empty));
            }
        }
        if let Some(styles) = row_styles {
            for &r in styles.keys() {
                ordered_cells.push(((r as u64) << 32, SheetSlot::Empty));
            }
        }
        let row_outline = fragments.outline.map(|o| &o.rows);
        if let Some(rows) = row_outline {
            for &r in rows.keys() {
                ordered_cells.push(((r as u64) << 32, SheetSlot::Empty));
            }
        }
        if ordered_cells.len() > from_map {
            sort_packed_cells(&mut ordered_cells);
        }
        let mut cell_ref_buffer = [0u8; 17];
        // Rows are assembled in memory and handed to `out` in large batches:
        // every `out` write passes through cancellation checks, a BufWriter
        // and the zip compressor, which costs far more per call than the
        // few bytes of one cell.
        let mut buf = String::with_capacity(SHEET_XML_BATCH_BYTES + 4096);
        for row_cells in ordered_cells.chunk_by(|a, b| a.0 >> 32 == b.0 >> 32) {
            if buf.len() >= SHEET_XML_BATCH_BYTES {
                out.xml_str(&buf)?;
                buf.clear();
            }
            let out = &mut buf;
            let row = (row_cells[0].0 >> 32) as u32;
            let row_hidden = hidden_rows
                .iter()
                .any(|iv| iv.start <= row && row <= iv.end);
            let hidden_attr = if row_hidden { " hidden=\"1\"" } else { "" };
            let height_attr = row_heights
                .and_then(|m| m.get(&row))
                .map(|ht| format!(" customHeight=\"1\" ht=\"{ht}\""))
                .unwrap_or_default();
            let style_attr = row_styles
                .and_then(|m| m.get(&row))
                .map(|s| format!(" s=\"{s}\" customFormat=\"1\""))
                .unwrap_or_default();

            out.push_str("<row r=\"");
            push_u64(out, u64::from(row));
            out.push('"');
            out.push_str(&height_attr);
            out.push_str(&style_attr);
            out.push_str(hidden_attr);
            if let Some(entry) = row_outline.and_then(|rows| rows.get(&row)) {
                out.push_str(&outline_attrs(Some(*entry)));
            }
            out.push_str(">\n");
            for &(position, content) in row_cells {
                let c = position as u32;
                if c == 0 {
                    continue;
                }
                let cell_ref = xlsx_cell_ref(row, c, &mut cell_ref_buffer);
                let style_idx = style_indices.and_then(|m| m.get(&(row, c)).copied());
                if let Some(rich) = rich_text_cells.and_then(|m| m.get(&(row, c)))
                    && slot_holds_plain_text(&content, &rich.text)
                {
                    // Rich text gets its own shared-string entry: the `<si>`
                    // with its runs, keyed apart from the plain text.
                    let idx = shared_string_index(str_index, &rich.sst_key);
                    out.push_str("<c r=\"");
                    out.push_str(cell_ref);
                    out.push('"');
                    if let Some(idx) = style_idx {
                        out.push_str(" s=\"");
                        push_u64(out, u64::from(idx));
                        out.push('"');
                    }
                    out.push_str(" t=\"s\"><v>");
                    push_u64(out, idx as u64);
                    out.push_str("</v></c>\n");
                    continue;
                }
                match content {
                    SheetSlot::Plain(value) => {
                        push_plain_cell_xml(out, cell_ref, value, str_index, style_idx);
                        out.push('\n');
                    }
                    SheetSlot::Cell(content) => {
                        if let Variant::Str(code) = &content.value
                            && cells.opaque_errors.contains(&(row, c))
                        {
                            let style = style_idx.map(|idx| format!(" s=\"{idx}\""));
                            let formula = content.formula.as_deref().map(xlsx_formula_text);
                            xlsx_error_xml(
                                out,
                                cell_ref,
                                style.as_deref(),
                                formula.as_deref(),
                                code,
                            )?;
                            out.xml_char('\n')?;
                            continue;
                        }
                        if xlsx_cell_xml(
                            out,
                            cell_ref,
                            &content.value,
                            str_index,
                            style_idx,
                            content.formula.as_deref(),
                        )? {
                            out.xml_char('\n')?;
                        }
                    }
                    // Value-less, style-only cell — matches real Excel's own
                    // `<c r="A1" s="5"/>` shape for a formatted-but-empty cell.
                    SheetSlot::Empty => {
                        if let Some(idx) = style_idx {
                            out.xml_fmt(format_args!("<c r=\"{cell_ref}\" s=\"{idx}\"/>\n"))?;
                        }
                    }
                }
            }
            out.xml_str("</row>\n")?;
        }
        out.xml_str(&buf)?;
    }

    out.xml_str("</sheetData>\n")?;

    // <sheetProtection> -- CT_Worksheet: sheetData, sheetCalcPr, sheetProtection,
    // protectedRanges, scenarios, autoFilter, ...
    if let Some(protection) = fragments.sheet_protection {
        out.xml_str(protection)?;
        out.xml_char('\n')?;
    }

    // <autoFilter> — schema-ordered after <sheetData>/before <mergeCells> (CT_Worksheet's
    // real sequence has sheetCalcPr/sheetProtection/protectedRanges/scenarios/autoFilter
    // between sheetData and mergeCells; none of the earlier ones are emitted here, but
    // autoFilter itself is byte-preserved verbatim — see `OpaqueWorksheetFragments::
    // auto_filter`'s doc comment). Verified against openpyxl's own writer order
    // (`worksheet/_writer.py`'s `write_tail`), not guessed.
    //
    // 0.16.0-B: an untouched sheet's `<autoFilter>` passes through byte-identical exactly
    // as before this feature existed (`fragments.auto_filter`, captured from `source_xml`
    // same as every other opaque fragment here); a touched one (add/remove/set/clear a
    // filter column, a real structural-edit shift, or a copy with no source XML at all) is
    // regenerated from current `Vm` state instead — same `*_touched`-gated pattern as
    // `<dataValidations>` just below. See `resolve_autofilter_for_sheet`'s own doc comment.
    let af_output = if vm.autofilters_touched.contains(&sheet_key) {
        resolve_autofilter_for_sheet(vm, &sheet_key, fragments.auto_filter)
    } else {
        fragments.auto_filter.map(str::to_string)
    };
    if let Some(af) = af_output {
        out.xml_str(&af)?;
        out.xml_char('\n')?;
    }

    // <mergeCells> — schema-ordered after <sheetData>.
    if let Some(merges) = vm.merged_ranges.get(&sheet_key)
        && !merges.is_empty()
    {
        out.xml_fmt(format_args!("<mergeCells count=\"{}\">\n", merges.len()))?;
        for rect in merges {
            out.xml_fmt(format_args!(
                "<mergeCell ref=\"{}\"/>\n",
                merge_rect_to_a1(rect)
            ))?;
        }
        out.xml_str("</mergeCells>\n")?;
    }

    // CT_Worksheet order (§8): mergeCells, phoneticPr, conditionalFormatting,
    // dataValidations, hyperlinks, printOptions, pageMargins, ... — printOptions has no
    // fixture evidence yet, still not emitted. conditionalFormatting's real position
    // (immediately after phoneticPr, before dataValidations) is confirmed against real
    // bytes, not just this comment's own claim — both fixture3 and fixture4 show exactly
    // this order. `<dxfs>` (which a `dxfId` here may reference) is never touched by any
    // `<cellXfs>`/`<fonts>`/`<fills>`/`<borders>` resolve pass, so a preserved rule's
    // `dxfId` stays valid regardless of any style mutation — see
    // `OpaqueWorksheetFragments::conditional_formatting`'s own doc comment.
    if let Some(pp) = fragments.phonetic_pr {
        out.xml_str(pp)?;
        out.xml_char('\n')?;
    }
    for cf in fragments.conditional_formatting {
        out.xml_str(cf)?;
        out.xml_char('\n')?;
    }
    // 0.16.0-C: an untouched sheet's `<dataValidations>` passes through byte-identical
    // exactly as before this feature existed (`fragments.data_validations`, captured
    // from `source_xml` same as every other opaque fragment above); a touched one
    // (add/remove/a real structural-edit shift, or a copy with no source XML at all) is
    // regenerated from current `Vm` state instead. See `resolve_data_validations_for_sheet`'s
    // own doc comment.
    let dv_output = if vm.data_validations_touched.contains(&sheet_key) {
        resolve_data_validations_for_sheet(vm, &sheet_key, fragments.data_validations)
    } else {
        fragments.data_validations.map(str::to_string)
    };
    if let Some(dv) = dv_output {
        out.xml_str(&dv)?;
        out.xml_char('\n')?;
    }

    // <hyperlinks> — reconstructed from filtered children, not a single opaque blob
    // (unlike every other fragment above/below). `CT_Hyperlinks`' own `<hyperlink>`
    // child is `minOccurs="1"` (confirmed against the real XSD): if every hyperlink was
    // r:id-backed and got filtered out, the container itself must be omitted entirely --
    // an empty `<hyperlinks/>` would be invalid XML, not merely "nothing to show".
    if !fragments.hyperlinks.is_empty() {
        out.xml_str("<hyperlinks>\n")?;
        for hyperlink in fragments.hyperlinks {
            out.xml_str(hyperlink)?;
            out.xml_char('\n')?;
        }
        out.xml_str("</hyperlinks>\n")?;
    }

    for fragment in [
        fragments.print_options,
        fragments.page_margins,
        fragments.page_setup,
        fragments.header_footer,
        fragments.row_breaks,
        fragments.col_breaks,
    ]
    .into_iter()
    .flatten()
    {
        out.xml_str(fragment)?;
        out.xml_char('\n')?;
    }

    // CT_Worksheet order (§8): ... pageMargins, pageSetup, headerFooter, rowBreaks,
    // colBreaks, customProperties, cellWatches, ignoredErrors, smartTags, drawing,
    // legacyDrawing, legacyDrawingHF, drawingHF, picture, oleObjects, controls,
    // webPublishItems, tableParts, extLst. headerFooter..smartTags aren't emitted yet, so
    // drawing/legacyDrawing's schema-correct position is still simply "right after
    // pageSetup" until one of those unemitted slots is restored too.
    if let Some(d) = fragments.drawing {
        out.xml_str(d)?;
        out.xml_char('\n')?;
    }
    if let Some(ld) = fragments.legacy_drawing {
        out.xml_str(ld)?;
        out.xml_char('\n')?;
    }

    if let Some(tp) = fragments.table_parts {
        out.xml_str(tp)?;
        out.xml_char('\n')?;
    }

    out.xml_str("</worksheet>\n")?;
    Ok(())
}

// `style_idx` is the cell's original `s="N"` index (Milestone: safe round-trip,
// style-index preservation) -- `Some` when this cell survived from a passthrough
// source (see `Vm::cell_style_indices`), `None` for a cell built purely in-VBA.
// Always safe to re-emit unchanged: no VBA statement in this VM ever mutates a
// cell's style (see `Vm::cell_style_indices`'s own doc comment).
/// Shared-string index of a save: each distinct cell string and its
/// position in `sharedStrings.xml`, in order of first use.
type StrIndex<'a> = std::collections::HashMap<&'a str, usize>;

/// `text`'s shared-string index, given the next free one if it is new.
fn shared_string_index<'a>(index: &mut StrIndex<'a>, text: &'a str) -> usize {
    let next = index.len();
    *index.entry(text).or_insert(next)
}

/// Worksheets with at least this many cells are compressed on helper
/// threads while the XML is generated.
const PIPELINED_SHEET_MIN_CELLS: usize = 10_000;

/// Size of the in-memory batches `write_xlsx_sheet` hands to its sink.
const SHEET_XML_BATCH_BYTES: usize = 64 * 1024;

/// Append the decimal form of `n` (same text as `Display`).
fn push_u64(out: &mut String, mut n: u64) {
    let mut digits = [0u8; 20];
    let mut start = digits.len();
    loop {
        start -= 1;
        digits[start] = b'0' + (n % 10) as u8;
        n /= 10;
        if n == 0 {
            break;
        }
    }
    out.push_str(std::str::from_utf8(&digits[start..]).expect("decimal digits are ASCII"));
}

/// Append the decimal form of `n` (same text as `Display`).
fn push_i64(out: &mut String, n: i64) {
    if n < 0 {
        out.push('-');
    }
    push_u64(out, n.unsigned_abs());
}

/// A worksheet cell as `write_xlsx_sheet` orders it: a plain value copied
/// out of the cell map, any other cell by reference, or a position that only
/// carries row/cell formatting.
#[derive(Clone, Copy)]
enum SheetSlot<'a> {
    Plain(PlainValue<'a>),
    Cell(&'a vm::CellContent),
    Empty,
}

/// A cell without a formula holding a number, string or boolean: the values
/// [`push_plain_cell_xml`] writes without the formatting machinery.
#[derive(Clone, Copy)]
enum PlainValue<'a> {
    Integer(i64),
    Float(f64),
    /// `&Text`, not `&str`: a thin pointer keeps the slot at 16 bytes.
    Str(&'a elixcee_types::Text),
    Boolean(bool),
}

impl<'a> PlainValue<'a> {
    fn of(cell: &'a vm::CellContent) -> Option<Self> {
        if cell.formula.is_some() {
            return None;
        }
        Some(match &cell.value {
            Variant::Integer(n) => Self::Integer(*n),
            // NaN/infinity take the slow path, which writes an error cell.
            Variant::Float(f) if f.is_finite() => Self::Float(*f),
            Variant::Str(text) => Self::Str(text),
            Variant::Boolean(b) => Self::Boolean(*b),
            _ => return None,
        })
    }
}

/// Fast path of [`xlsx_cell_xml`] for a [`PlainValue`]: the same XML,
/// appended without the formatting machinery.
fn push_plain_cell_xml<'a>(
    out: &mut String,
    cell_ref: &str,
    v: PlainValue<'a>,
    str_index: &mut StrIndex<'a>,
    style_idx: Option<u32>,
) {
    let (type_attr, write_value): (&str, &dyn Fn(&mut String)) = match v {
        PlainValue::Integer(n) => ("", &move |out: &mut String| push_i64(out, n)),
        PlainValue::Float(f) => (
            "",
            &move |out: &mut String| match float_text::FloatText::default().display(f) {
                Some(text) => out.push_str(text),
                None => {
                    use std::fmt::Write as _;
                    let _ = write!(out, "{f}");
                }
            },
        ),
        PlainValue::Str(text) => {
            let idx = shared_string_index(str_index, text);
            (" t=\"s\"", &move |out: &mut String| {
                push_u64(out, idx as u64)
            })
        }
        PlainValue::Boolean(b) => (" t=\"b\"", &move |out: &mut String| {
            out.push(if b { '1' } else { '0' })
        }),
    };
    out.push_str("<c r=\"");
    out.push_str(cell_ref);
    out.push('"');
    if let Some(idx) = style_idx {
        out.push_str(" s=\"");
        push_u64(out, u64::from(idx));
        out.push('"');
    }
    out.push_str(type_attr);
    out.push_str("><v>");
    write_value(out);
    out.push_str("</v></c>");
}

/// `set_rich_text`'s *runs*: a string, or a list of strings and run dicts.
#[cfg(feature = "python")]
fn py_text_runs(runs: &Bound<'_, PyAny>) -> PyResult<Vec<vm::rich_text::TextRun>> {
    use vm::rich_text::{RunFont, TextRun};
    let bad = |msg: String| PyErr::new::<pyo3::exceptions::PyValueError, _>(msg);
    if let Ok(text) = runs.extract::<String>() {
        return Ok(vec![TextRun { text, font: None }]);
    }
    let mut out = Vec::new();
    for item in runs.try_iter()? {
        let item = item?;
        if let Ok(text) = item.extract::<String>() {
            out.push(TextRun { text, font: None });
            continue;
        }
        let dict = item
            .cast::<PyDict>()
            .map_err(|_| bad("each run must be a str or a dict".to_string()))?;
        let mut text = None;
        let mut font = RunFont::default();
        for (k, v) in dict.iter() {
            let k: String = k.extract()?;
            if v.is_none() {
                continue;
            }
            match k.as_str() {
                "text" => text = Some(v.extract::<String>()?),
                "bold" => font.bold = Some(v.extract()?),
                "italic" => font.italic = Some(v.extract()?),
                "strike" => font.strike = Some(v.extract()?),
                "underline" => {
                    font.underline = if let Ok(flag) = v.extract::<bool>() {
                        flag.then(|| "single".to_string())
                    } else {
                        Some(v.extract::<String>()?)
                    }
                }
                "color" => font.color = Some(v.extract()?),
                "theme_color" => font.theme_color = Some(v.extract()?),
                "size" => font.size = Some(v.extract()?),
                "font" => font.name = Some(v.extract()?),
                "vert_align" => font.vert_align = Some(v.extract()?),
                "family" => font.family = Some(v.extract()?),
                "charset" => font.charset = Some(v.extract()?),
                "scheme" => font.scheme = Some(v.extract()?),
                other => return Err(bad(format!("unknown rich-text run key '{other}'"))),
            }
        }
        let text = text.ok_or_else(|| bad("a run dict needs \"text\"".to_string()))?;
        let font = (font != RunFont::default()).then_some(font);
        out.push(TextRun { text, font });
    }
    Ok(out)
}

/// `get_rich_text`'s dict for one run: `"text"` plus the font keys set.
#[cfg(feature = "python")]
fn text_run_dict<'py>(
    py: Python<'py>,
    run: &vm::rich_text::TextRun,
) -> PyResult<Bound<'py, PyDict>> {
    let d = PyDict::new(py);
    d.set_item("text", &run.text)?;
    if let Some(f) = &run.font {
        if let Some(v) = &f.name {
            d.set_item("font", v)?;
        }
        if let Some(v) = f.charset {
            d.set_item("charset", v)?;
        }
        if let Some(v) = f.family {
            d.set_item("family", v)?;
        }
        if let Some(v) = f.bold {
            d.set_item("bold", v)?;
        }
        if let Some(v) = f.italic {
            d.set_item("italic", v)?;
        }
        if let Some(v) = f.strike {
            d.set_item("strike", v)?;
        }
        if let Some(v) = &f.color {
            d.set_item("color", v)?;
        }
        if let Some(v) = f.theme_color {
            d.set_item("theme_color", v)?;
        }
        if let Some(v) = f.size {
            d.set_item("size", v)?;
        }
        if let Some(v) = &f.underline {
            d.set_item("underline", v)?;
        }
        if let Some(v) = &f.vert_align {
            d.set_item("vert_align", v)?;
        }
        if let Some(v) = &f.scheme {
            d.set_item("scheme", v)?;
        }
    }
    Ok(d)
}

/// Whether a cell slot holds exactly the plain string `text` (no formula),
/// so rich-text runs made for that text still belong to it.
fn slot_holds_plain_text(slot: &SheetSlot<'_>, text: &str) -> bool {
    match slot {
        SheetSlot::Plain(PlainValue::Str(s)) => &***s == text,
        SheetSlot::Cell(content) => {
            content.formula.is_none() && matches!(&content.value, Variant::Str(s) if &**s == text)
        }
        _ => false,
    }
}

/// Sort `(row << 32 | col, _)` keys ascending. Large sheets are bucketed by
/// row first (a counting sort, linear and cache friendly), then each row's
/// handful of cells is sorted by column; small inputs use a plain sort.
/// Large inputs are bucketed on several threads: the scatter is bound by
/// cache misses, which threads overlap.
fn sort_packed_cells<T: Copy + Send + Sync>(cells: &mut Vec<(u64, T)>) {
    let len = cells.len();
    let max_row = cells.iter().map(|&(key, _)| key >> 32).max().unwrap_or(0) as usize;
    // The bucket table must stay small next to the cells themselves.
    if len < 4096 || max_row > len.saturating_mul(4) {
        cells.sort_unstable_by_key(|&(key, _)| key);
        return;
    }
    let threads = par::threads(len);
    let chunk_len = len.div_ceil(threads);
    // Per-thread row counts, then per-thread write positions: thread `t`
    // writes its cells of row `r` after those of threads before it.
    let mut counts: Vec<Vec<u32>> = par::run_chunks(cells.chunks(chunk_len), |chunk| {
        let mut count = vec![0u32; max_row + 1];
        for &(key, _) in chunk {
            count[(key >> 32) as usize] += 1;
        }
        count
    });
    let mut bounds = Vec::with_capacity(max_row + 2);
    let mut next = 0u32;
    for row in 0..=max_row {
        bounds.push(next);
        for count in counts.iter_mut() {
            let n = count[row];
            count[row] = next;
            next += n;
        }
    }
    bounds.push(next);
    let mut sorted: Vec<(u64, T)> = Vec::with_capacity(len);
    let target = par::SendPtr(sorted.as_mut_ptr());
    let jobs: Vec<_> = cells.chunks(chunk_len).zip(counts).collect();
    par::run_chunks(jobs.into_iter(), |(chunk, mut starts)| {
        let target = &target;
        for &cell in chunk {
            let slot = &mut starts[(cell.0 >> 32) as usize];
            // SAFETY: the positions handed to the threads are disjoint and
            // together cover `0..len` once, all inside the capacity.
            unsafe { target.0.add(*slot as usize).write(cell) };
            *slot += 1;
        }
    });
    // SAFETY: every slot in `0..len` was written above.
    unsafe { sorted.set_len(len) };
    // Then each row by column, the rows split between the threads.
    let mut rest: &mut [(u64, T)] = &mut sorted;
    let mut row_groups = Vec::with_capacity(threads);
    let mut taken = 0usize;
    let mut row = 0usize;
    for t in 1..=threads {
        let goal = len * t / threads;
        let first_row = row;
        while row <= max_row && (bounds[row + 1] as usize) <= goal {
            row += 1;
        }
        if t == threads {
            row = max_row + 1;
        }
        let end = bounds[row] as usize;
        let (group, tail) = std::mem::take(&mut rest).split_at_mut(end - taken);
        row_groups.push((group, &bounds[first_row..=row], taken));
        rest = tail;
        taken = end;
    }
    par::run_chunks(row_groups.into_iter(), |(group, rows, base)| {
        for window in rows.windows(2) {
            let cells = &mut group[window[0] as usize - base..window[1] as usize - base];
            if cells.len() > 1 {
                cells.sort_unstable_by_key(|&(key, _)| key);
            }
        }
    });
    *cells = sorted;
}

fn xlsx_formula_text(formula: &str) -> String {
    xml_escape(&crate::formula::to_file_formula(
        formula.trim().trim_start_matches('='),
    ))
}

fn xlsx_error_xml<W: XmlSink>(
    out: &mut W,
    cell_ref: &str,
    style: Option<&str>,
    formula: Option<&str>,
    code: &str,
) -> std::io::Result<()> {
    out.xml_fmt(format_args!(
        "<c r=\"{cell_ref}\"{} t=\"e\">",
        style.unwrap_or_default()
    ))?;
    write_formula_tag(out, formula)?;
    // Error codes use XML text escaping, without OOXML string-value escapes.
    let code = code
        .replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;");
    out.xml_fmt(format_args!("<v>{code}</v></c>"))
}

fn xlsx_cell_xml<'a, W: XmlSink>(
    out: &mut W,
    cell_ref: &str,
    v: &'a Variant,
    str_index: &mut StrIndex<'a>,
    style_idx: Option<u32>,
    formula: Option<&str>,
) -> std::io::Result<bool> {
    let s_attr = style_idx.map(|idx| format!(" s=\"{}\"", idx));
    // A loaded cell's formula text (no leading `=`, matching how <f> is written in the
    // file -- see WorkbookSheet::formulas' doc comment); a VBA-assigned formula
    // (Vm::set_cell_formula) may still carry one, so it's stripped here too rather than
    // trusting the source. Emitted before <v>, matching real Excel's own element order.
    let f_tag = formula.map(xlsx_formula_text);
    match v {
        Variant::Integer(n) => {
            write_cell_value(out, cell_ref, s_attr.as_deref(), f_tag.as_deref(), n)?;
            Ok(true)
        }
        // `<v>NaN</v>`/`<v>inf</v>` is not a valid number: Excel repairs the
        // file. Write the error a spreadsheet shows instead.
        Variant::Float(f) if !f.is_finite() => {
            let error = Variant::Error(
                float_text::nonfinite_cell_error(*f).expect("a non-finite value maps to an error"),
            );
            xlsx_cell_xml(
                out,
                cell_ref,
                &error,
                &mut StrIndex::default(),
                style_idx,
                formula,
            )
        }
        Variant::Float(f) => {
            write_cell_value(out, cell_ref, s_attr.as_deref(), f_tag.as_deref(), f)?;
            Ok(true)
        }
        Variant::Date(s) => {
            write_cell_value(out, cell_ref, s_attr.as_deref(), f_tag.as_deref(), s)?;
            Ok(true)
        }
        Variant::Str(s) => {
            let idx = shared_string_index(str_index, s);
            out.xml_fmt(format_args!(
                "<c r=\"{}\"{} t=\"s\">",
                cell_ref,
                s_attr.as_deref().unwrap_or_default()
            ))?;
            write_formula_tag(out, f_tag.as_deref())?;
            out.xml_fmt(format_args!("<v>{idx}</v></c>"))?;
            Ok(true)
        }
        // t="e" with the literal error text in <v>, never shared-string indexed -- matches
        // real Excel's own shape exactly (confirmed against fixture5_chart_image_freeze_
        // print.xlsm's D8, a real #VALUE! cell). Writing this as t="s" (the pre-fix
        // behavior) round-tripped the cell as an ordinary string, not an error.
        Variant::Error(e) => {
            xlsx_error_xml(
                out,
                cell_ref,
                s_attr.as_deref(),
                f_tag.as_deref(),
                e.as_str(),
            )?;
            Ok(true)
        }
        Variant::Boolean(b) => {
            out.xml_fmt(format_args!(
                "<c r=\"{}\"{} t=\"b\">",
                cell_ref,
                s_attr.as_deref().unwrap_or_default()
            ))?;
            write_formula_tag(out, f_tag.as_deref())?;
            out.xml_fmt(format_args!("<v>{}</v></c>", if *b { 1 } else { 0 }))?;
            Ok(true)
        }
        // An empty, styled cell still needs its <c> tag. A formula whose cached
        // value just happens to be Empty (freshly typed and not yet recalculated, or
        // -- 0.14.0-A2 -- a cross-sheet reference this engine doesn't evaluate) is NOT
        // the same as an empty cell and must never be silently dropped: "no cached
        // result" and "no formula" are different things. No <v> element is written at
        // all here, rather than fabricating a placeholder value -- valid per the OOXML
        // schema (<v> is optional) and avoids inventing a number that was never
        // computed. See `Vm::populate_from_sheets`'s matching reader-side fix -- a
        // formula-only cell now round-trips correctly on reload too, not just on save.
        Variant::Empty => {
            let Some(formula) = f_tag.as_deref() else {
                if let Some(style) = s_attr {
                    out.xml_fmt(format_args!("<c r=\"{cell_ref}\"{style}/>"))?;
                    return Ok(true);
                }
                return Ok(false);
            };
            out.xml_fmt(format_args!(
                "<c r=\"{}\"{}>",
                cell_ref,
                s_attr.as_deref().unwrap_or_default(),
            ))?;
            write_formula_tag(out, Some(formula))?;
            out.xml_str("</c>")?;
            Ok(true)
        }
        // A formula whose value is an unspilled array (e.g. `=SEQUENCE(3)` set
        // without `recalculate_all_with_spills`) used to vanish from the file
        // altogether. Keep the formula, caching its top-left value like Excel's
        // anchor cell does (a non-scalar or text top-left is left uncached).
        Variant::Array(items) if formula.is_some() => {
            let first = match items.first() {
                Some(
                    v @ (Variant::Integer(_)
                    | Variant::Float(_)
                    | Variant::Boolean(_)
                    | Variant::Error(_)
                    | Variant::Date(_)),
                ) => v.clone(),
                _ => Variant::Empty,
            };
            // Never a string, so it needs no shared-string index.
            xlsx_cell_xml(
                out,
                cell_ref,
                &first,
                &mut StrIndex::default(),
                style_idx,
                formula,
            )
        }
        Variant::Null | Variant::Array(_) | Variant::VbaArray(_) | Variant::Record(_) => Ok(false),
    }
}

fn write_formula_tag<W: XmlSink>(
    out: &mut W,
    escaped_formula: Option<&str>,
) -> std::io::Result<()> {
    if let Some(formula) = escaped_formula {
        out.xml_fmt(format_args!("<f>{formula}</f>"))?;
    }
    Ok(())
}

fn write_cell_value<W: XmlSink, T: std::fmt::Display>(
    out: &mut W,
    cell_ref: &str,
    style_attr: Option<&str>,
    formula: Option<&str>,
    value: T,
) -> std::io::Result<()> {
    out.xml_fmt(format_args!(
        "<c r=\"{}\"{}>",
        cell_ref,
        style_attr.unwrap_or_default()
    ))?;
    write_formula_tag(out, formula)?;
    out.xml_fmt(format_args!("<v>{value}</v></c>"))?;
    Ok(())
}

/// Write the shared-string table directly from its owning index.
///
/// `HashMap<String, usize>` is the authoritative store during a save. Sorting a
/// temporary vector of references preserves the insertion-assigned indices
/// without cloning every string into a second long-lived `Vec<String>`.
fn write_xlsx_shared_strings_from_index<W: std::io::Write>(
    out: &mut W,
    index: &StrIndex<'_>,
    phonetic: &std::collections::HashMap<String, String>,
) -> std::io::Result<()> {
    let count = index.len();
    write!(
        out,
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n\
         <sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" \
         count=\"{count}\" uniqueCount=\"{count}\">\n"
    )?;

    let mut ordered: Vec<(&str, usize)> = index
        .iter()
        .map(|(value, &position)| (*value, position))
        .collect();
    ordered.sort_unstable_by_key(|(_, position)| *position);
    for (s, _) in ordered {
        if let Some(element) = s.strip_prefix('\0') {
            // Rich text set through the API: the key is its `<si>` element.
            writeln!(out, "{element}")?;
        } else if let Some(element) = phonetic.get(s) {
            // The source `<si>` with its furigana (`<rPh>`) readings or
            // rich-text runs.
            writeln!(out, "{element}")?;
        } else if s.trim() != s {
            writeln!(
                out,
                "<si><t xml:space=\"preserve\">{}</t></si>",
                xml_escape(s)
            )?;
        } else {
            writeln!(out, "<si><t>{}</t></si>", xml_escape(s))?;
        }
    }
    out.write_all(b"</sst>\n")
}

/// Check whether the source shared-string table can be copied without creating
/// a second owned table. The index stores the source-compatible output order,
/// so compare by index directly instead of materializing a temporary Vec.
fn shared_string_table_matches_index(source: &[String], index: &StrIndex<'_>) -> bool {
    source.len() == index.len()
        && index.iter().all(|(value, position)| {
            source
                .get(*position)
                .is_some_and(|candidate| candidate == value)
        })
}

#[allow(dead_code)]
fn build_xlsx_shared_strings(strings: &[String]) -> String {
    let count = strings.len();
    let mut out = format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n\
         <sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" \
         count=\"{count}\" uniqueCount=\"{count}\">\n"
    );
    for s in strings {
        // Leading/trailing whitespace is only guaranteed to survive a round trip through a
        // spec-following XML consumer (real Excel included) when marked xml:space="preserve" —
        // the mirror-image, writer-side counterpart of the xml:space="preserve" handling
        // xlsx_sheet_cells already honors on read for `<v>` (see reader.rs).
        if s.trim() != s.as_str() {
            out.push_str(&format!(
                "<si><t xml:space=\"preserve\">{}</t></si>\n",
                xml_escape(s)
            ));
        } else {
            out.push_str(&format!("<si><t>{}</t></si>\n", xml_escape(s)));
        }
    }
    out.push_str("</sst>\n");
    out
}

#[cfg(test)]
mod shared_strings_tests {
    use super::{
        build_xlsx_shared_strings, shared_string_table_matches_index,
        write_xlsx_shared_strings_from_index,
    };
    use std::collections::HashMap;

    #[test]
    fn marks_leading_or_trailing_whitespace_as_xml_space_preserve() {
        let xml = build_xlsx_shared_strings(&[
            "plain".to_string(),
            " leading and trailing ".to_string(),
            "trailing ".to_string(),
        ]);
        assert!(xml.contains("<si><t>plain</t></si>"));
        assert!(xml.contains("<si><t xml:space=\"preserve\"> leading and trailing </t></si>"));
        assert!(xml.contains("<si><t xml:space=\"preserve\">trailing </t></si>"));
    }

    #[test]
    fn index_writer_preserves_insertion_assigned_order() {
        let values = [
            "plain".to_string(),
            " leading ".to_string(),
            "escaped & value".to_string(),
        ];
        let index = values
            .iter()
            .enumerate()
            .map(|(position, value)| (value.as_str(), position))
            .collect::<HashMap<_, _>>();
        let expected = build_xlsx_shared_strings(&values);
        let mut actual = Vec::new();
        write_xlsx_shared_strings_from_index(&mut actual, &index, &Default::default()).unwrap();
        assert_eq!(String::from_utf8(actual).unwrap(), expected);
    }

    #[test]
    fn rebuilt_table_keeps_furigana_from_the_source_table() {
        let source = concat!(
            "<sst><si><t>plain</t></si>",
            "<si><t>山田</t><rPh sb=\"0\" eb=\"2\"><t>ヤマダ</t></rPh><phoneticPr fontId=\"1\"/></si>",
            "</sst>"
        );
        let phonetic = crate::reader::xlsx_phonetic_shared_strings(source);
        assert_eq!(phonetic.len(), 1);
        let index = [("new", 0), ("山田", 1)]
            .into_iter()
            .collect::<HashMap<_, _>>();
        let mut out = Vec::new();
        write_xlsx_shared_strings_from_index(&mut out, &index, &phonetic).unwrap();
        let xml = String::from_utf8(out).unwrap();
        assert!(xml.contains("<si><t>new</t></si>"));
        assert!(xml.contains("<rPh sb=\"0\" eb=\"2\"><t>ヤマダ</t></rPh>"));
        assert_eq!(
            crate::reader::xlsx_shared_strings_for_stream(&xml),
            ["new", "山田"]
        );
    }

    #[test]
    fn rebuilt_table_keeps_rich_text_runs_from_the_source_table() {
        // openpyxl #2243/#2298's shape: bold runs around a whitespace-only run.
        let rich = concat!(
            "<si><r><rPr><b/></rPr><t>A</t></r>",
            "<r><t xml:space=\"preserve\"> </t></r>",
            "<r><rPr><b/></rPr><t>B</t></r></si>"
        );
        let source = format!("<sst><si><t>plain</t></si>{rich}</sst>");
        let kept = crate::reader::xlsx_phonetic_shared_strings(&source);
        assert_eq!(kept.len(), 1);
        let index = [("new", 0), ("A B", 1)]
            .into_iter()
            .collect::<HashMap<_, _>>();
        let mut out = Vec::new();
        write_xlsx_shared_strings_from_index(&mut out, &index, &kept).unwrap();
        let xml = String::from_utf8(out).unwrap();
        assert!(xml.contains(rich), "{xml}");
        assert_eq!(
            crate::reader::xlsx_shared_strings_for_stream(&xml),
            ["new", "A B"]
        );
    }

    #[test]
    fn source_table_match_checks_order_and_contents_without_rebuilding_table() {
        let index = [("first", 0), ("second", 1)]
            .into_iter()
            .collect::<HashMap<_, _>>();
        assert!(shared_string_table_matches_index(
            &["first".to_string(), "second".to_string()],
            &index
        ));
        assert!(!shared_string_table_matches_index(
            &["second".to_string(), "first".to_string()],
            &index
        ));
        assert!(!shared_string_table_matches_index(
            &["first".to_string()],
            &index
        ));
        assert!(!shared_string_table_matches_index(
            &["first".to_string(), "changed".to_string()],
            &index
        ));
    }
}

/// Allocation-free A1 address: a u32 column takes at most seven letters and a
/// u32 row ten decimal digits. Keep the full u32 range of the existing writer.
#[cfg(feature = "python")]
fn comment_dict<'py>(
    py: Python<'py>,
    cell: Option<(u32, u32)>,
    note: &vm::CommentSpec,
) -> PyResult<Bound<'py, PyDict>> {
    let dict = PyDict::new(py);
    if let Some((row, col)) = cell {
        let mut buffer = [0u8; 17];
        dict.set_item("cell", xlsx_cell_ref(row, col, &mut buffer))?;
    }
    dict.set_item("text", &note.text)?;
    dict.set_item("author", &note.author)?;
    Ok(dict)
}

/// Every value of `name="..."` attributes anywhere in `xml`.
fn attr_values<'a>(xml: &'a str, name: &str) -> Vec<&'a str> {
    let needle = format!(" {name}=\"");
    let mut out = Vec::new();
    let mut rest = xml;
    while let Some(i) = rest.find(needle.as_str()) {
        let tail = &rest[i + needle.len()..];
        let end = tail.find('"').unwrap_or(tail.len());
        out.push(&tail[..end]);
        rest = &tail[end..];
    }
    out
}

/// A `<dxf>` (differential format) for a conditional-format rule's style.
fn render_dxf(style: &reader::ConditionalFormatStyle) -> String {
    let mut font = String::new();
    if style.bold {
        font.push_str("<b/>");
    }
    if style.italic {
        font.push_str("<i/>");
    }
    if style.underline {
        font.push_str("<u/>");
    }
    if let Some(color) = &style.font_color {
        font.push_str(&format!("<color rgb=\"{}\"/>", xml_escape(color)));
    }
    let mut out = String::from("<dxf>");
    if !font.is_empty() {
        out.push_str(&format!("<font>{font}</font>"));
    }
    if let Some(color) = &style.fill_color {
        // Excel's own dxf fills carry the color as bgColor with no patternType.
        out.push_str(&format!(
            "<fill><patternFill><bgColor rgb=\"{}\"/></patternFill></fill>",
            xml_escape(color)
        ));
    }
    out.push_str("</dxf>");
    out
}

/// Appends `dxfs` to a stylesheet's `<dxfs>` (creating it at its schema
/// position when absent) and returns the new XML plus the first new dxfId.
fn append_dxfs(styles: &str, dxfs: &[String]) -> Result<(String, u32), String> {
    let joined = dxfs.concat();
    if let Some(open) = styles.find("<dxfs") {
        let open_end = open
            + styles[open..]
                .find('>')
                .ok_or("malformed <dxfs> in xl/styles.xml")?;
        let existing = reader::extract_records(styles, "dxfs", "dxf").len() as u32;
        let count = existing + dxfs.len() as u32;
        let open_tag = format!("<dxfs count=\"{count}\">");
        let out = if styles[..open_end].ends_with('/') {
            format!(
                "{}{open_tag}{joined}</dxfs>{}",
                &styles[..open],
                &styles[open_end + 1..]
            )
        } else {
            let close = open_end
                + styles[open_end..]
                    .find("</dxfs>")
                    .ok_or("malformed <dxfs> in xl/styles.xml")?;
            format!(
                "{}{open_tag}{}{joined}{}",
                &styles[..open],
                &styles[open_end + 1..close],
                &styles[close..]
            )
        };
        return Ok((out, existing));
    }
    let block = format!("<dxfs count=\"{}\">{joined}</dxfs>", dxfs.len());
    // CT_Stylesheet: ... cellXfs, cellStyles, dxfs, tableStyles, colors, extLst.
    let insert_at = ["</cellStyles>", "</cellXfs>"]
        .iter()
        .find_map(|tag| styles.find(tag).map(|i| i + tag.len()))
        .or_else(|| {
            ["<tableStyles", "<colors", "<extLst", "</styleSheet>"]
                .iter()
                .find_map(|tag| styles.find(tag))
        })
        .ok_or("xl/styles.xml has no <styleSheet> to add conditional formats to")?;
    let mut out = styles.to_string();
    out.insert_str(insert_at, &block);
    Ok((out, 0))
}

/// One `<conditionalFormatting>` block holding a single new rule.
fn render_conditional_formatting(
    rule: &vm::ConditionalFormatRule,
    priority: u32,
    dxf_id: Option<u32>,
) -> String {
    use vm::ConditionalFormatKind as K;
    let sqref = format_sqref(&rule.sqref);
    let top_left = rule
        .sqref
        .iter()
        .map(|&(start, _)| start)
        .min()
        .unwrap_or((1, 1));
    let mut buffer = [0u8; 17];
    let anchor = xlsx_cell_ref(top_left.0, top_left.1, &mut buffer).to_string();
    let formula = |f: &str| {
        format!(
            "<formula>{}</formula>",
            xml_escape(&crate::formula::to_file_formula(f))
        )
    };
    let mut attrs = String::new();
    let mut body = String::new();
    let rule_type = match &rule.kind {
        K::CellIs {
            operator,
            formula1,
            formula2,
        } => {
            attrs.push_str(&format!(" operator=\"{}\"", xml_escape(operator)));
            body.push_str(&formula(formula1));
            if let Some(f2) = formula2 {
                body.push_str(&formula(f2));
            }
            "cellIs"
        }
        K::Expression { formula: f } => {
            body.push_str(&formula(f));
            "expression"
        }
        K::Text { rule_type, text } => {
            let quoted = format!("\"{}\"", text.replace('"', "\"\""));
            let (operator, test) = match rule_type.as_str() {
                "notContainsText" => ("notContains", format!("ISERROR(SEARCH({quoted},{anchor}))")),
                "beginsWith" => (
                    "beginsWith",
                    format!("LEFT({anchor},LEN({quoted}))={quoted}"),
                ),
                "endsWith" => (
                    "endsWith",
                    format!("RIGHT({anchor},LEN({quoted}))={quoted}"),
                ),
                _ => (
                    "containsText",
                    format!("NOT(ISERROR(SEARCH({quoted},{anchor})))"),
                ),
            };
            attrs.push_str(&format!(
                " operator=\"{operator}\" text=\"{}\"",
                xml_escape(text)
            ));
            body.push_str(&formula(&test));
            rule_type.as_str()
        }
        K::DuplicateValues => "duplicateValues",
        K::UniqueValues => "uniqueValues",
        K::Top10 {
            rank,
            percent,
            bottom,
        } => {
            if *percent {
                attrs.push_str(" percent=\"1\"");
            }
            if *bottom {
                attrs.push_str(" bottom=\"1\"");
            }
            attrs.push_str(&format!(" rank=\"{rank}\""));
            "top10"
        }
        K::AboveAverage { above, equal } => {
            if !above {
                attrs.push_str(" aboveAverage=\"0\"");
            }
            if *equal {
                attrs.push_str(" equalAverage=\"1\"");
            }
            "aboveAverage"
        }
        K::ColorScale { colors } => {
            body.push_str("<colorScale><cfvo type=\"min\"/>");
            if colors.len() == 3 {
                body.push_str("<cfvo type=\"percentile\" val=\"50\"/>");
            }
            body.push_str("<cfvo type=\"max\"/>");
            for color in colors {
                body.push_str(&format!("<color rgb=\"{}\"/>", xml_escape(color)));
            }
            body.push_str("</colorScale>");
            "colorScale"
        }
        K::DataBar { color } => {
            body.push_str(&format!(
                "<dataBar><cfvo type=\"min\"/><cfvo type=\"max\"/><color rgb=\"{}\"/></dataBar>",
                xml_escape(color)
            ));
            "dataBar"
        }
    };
    let dxf = dxf_id
        .map(|id| format!(" dxfId=\"{id}\""))
        .unwrap_or_default();
    let stop = if rule.stop_if_true {
        " stopIfTrue=\"1\""
    } else {
        ""
    };
    format!(
        "<conditionalFormatting sqref=\"{}\"><cfRule type=\"{rule_type}\"{dxf} priority=\"{priority}\"{stop}{attrs}>{body}</cfRule></conditionalFormatting>",
        xml_escape(&sqref)
    )
}

/// `value * numerator / denominator`, rounded, at least 1.
#[cfg(feature = "python")]
fn scale_dimension(value: u32, numerator: u32, denominator: u32) -> u32 {
    if denominator == 0 {
        return numerator.max(1);
    }
    ((value as u64 * numerator as u64 + denominator as u64 / 2) / denominator as u64).max(1) as u32
}

/// The largest `id` on a drawing's `cNvPr` elements (shape ids must be unique
/// within a drawing), or 1 so new ids start at 2 like Excel's.
fn drawing_shape_max_id(xml: &str) -> u32 {
    let mut max = 1;
    let mut rest = xml;
    while let Some(i) = rest.find("cNvPr ") {
        rest = &rest[i + "cNvPr ".len()..];
        let tag = &rest[..rest.find('>').unwrap_or(rest.len())];
        if let Some(id) = attr_values(&format!(" {tag}"), "id")
            .first()
            .and_then(|v| v.parse::<u32>().ok())
        {
            max = max.max(id);
        }
    }
    max
}

/// Inserts `content` before the root element's closing tag, whatever its prefix.
fn insert_before_root_close(xml: &str, content: &str) -> Option<String> {
    let close = xml.trim_end().rfind("</")?;
    let mut out = String::with_capacity(xml.len() + content.len());
    out.push_str(&xml[..close]);
    out.push_str(content);
    out.push_str(&xml[close..]);
    Some(out)
}

/// A `oneCellAnchor` picture. Namespaces are declared on the anchor itself so it
/// is valid inside a drawing that binds other prefixes.
fn image_anchor_xml(image: &vm::ImageSpec, shape_id: u32, rid: u32) -> String {
    const EMU_PER_PIXEL: u64 = 9_525;
    let cx = image.width_px as u64 * EMU_PER_PIXEL;
    let cy = image.height_px as u64 * EMU_PER_PIXEL;
    let descr = image
        .description
        .as_deref()
        .map(|d| format!(" descr=\"{}\"", xml_escape(d)))
        .unwrap_or_default();
    format!(
        concat!(
            "<xdr:oneCellAnchor xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" ",
            "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" ",
            "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">",
            "<xdr:from><xdr:col>{col}</xdr:col><xdr:colOff>0</xdr:colOff>",
            "<xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>",
            "<xdr:ext cx=\"{cx}\" cy=\"{cy}\"/>",
            "<xdr:pic><xdr:nvPicPr><xdr:cNvPr id=\"{id}\" name=\"Picture {id}\"{descr}/>",
            "<xdr:cNvPicPr><a:picLocks noChangeAspect=\"1\"/></xdr:cNvPicPr></xdr:nvPicPr>",
            "<xdr:blipFill><a:blip r:embed=\"rId{rid}\"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>",
            "<xdr:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"{cx}\" cy=\"{cy}\"/></a:xfrm>",
            "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>",
            "<xdr:clientData/></xdr:oneCellAnchor>"
        ),
        col = image.col - 1,
        row = image.row - 1,
        cx = cx,
        cy = cy,
        id = shape_id,
        descr = descr,
        rid = rid,
    )
}

/// Writes a brand-new `xl/commentsN.xml` for the notes in `edits` (removals are
/// skipped). Authors are listed in first-use order.
fn render_comments_xml(edits: &[((u32, u32), Option<&vm::CommentSpec>)]) -> String {
    let mut authors: Vec<&str> = Vec::new();
    let mut list = String::new();
    for &((row, col), note) in edits {
        let Some(note) = note else { continue };
        list.push_str(&comment_element(row, col, note, &mut authors));
    }
    let authors_xml: String = authors
        .iter()
        .map(|a| format!("<author>{}</author>", xml_escape(a)))
        .collect();
    format!(
        concat!(
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n",
            "<comments xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">",
            "<authors>{}</authors><commentList>{}</commentList></comments>\n"
        ),
        authors_xml, list
    )
}

fn comment_element<'a>(
    row: u32,
    col: u32,
    note: &'a vm::CommentSpec,
    authors: &mut Vec<&'a str>,
) -> String {
    let author_id = match authors.iter().position(|a| *a == note.author) {
        Some(i) => i,
        None => {
            authors.push(&note.author);
            authors.len() - 1
        }
    };
    let mut buffer = [0u8; 17];
    let cell = xlsx_cell_ref(row, col, &mut buffer);
    format!(
        "<comment ref=\"{cell}\" authorId=\"{author_id}\"><text><t xml:space=\"preserve\">{}</t></text></comment>",
        xml_escape(&note.text)
    )
}

/// Rewrites an existing comments part: drops `<comment>`s on edited cells,
/// appends the new ones, and keeps every other byte of the part.
fn merge_comments_xml(
    source: &str,
    edits: &[((u32, u32), Option<&vm::CommentSpec>)],
) -> Result<String, String> {
    let list_start = source
        .find("<commentList")
        .ok_or("cannot edit notes: the comments part has no <commentList>")?;
    let open_end = list_start
        + source[list_start..]
            .find('>')
            .ok_or("cannot edit notes: malformed <commentList>")?;
    let list_end = if source[..open_end].ends_with('/') {
        open_end + 1
    } else {
        source[open_end..]
            .find("</commentList>")
            .map(|i| open_end + i + "</commentList>".len())
            .ok_or("cannot edit notes: malformed <commentList>")?
    };
    let mut authors: Vec<String> = reader::extract_records(source, "authors", "author")
        .iter()
        .map(|el| {
            let inner = el
                .split_once('>')
                .map(|(_, rest)| rest.trim_end_matches("</author>"))
                .unwrap_or("");
            if el.ends_with("/>") {
                String::new()
            } else {
                xml_unescape(inner)
            }
        })
        .collect();
    let original_author_count = authors.len();
    let kept: Vec<String> = reader::extract_records(source, "commentList", "comment")
        .into_iter()
        .filter(|el| {
            let Some(r) = reader::span_attr_str(el, "ref") else {
                return true;
            };
            let Ok(((r1, c1), _)) = validate_range_addr(&r) else {
                return true;
            };
            !edits.iter().any(|((row, col), _)| (*row, *col) == (r1, c1))
        })
        .collect();
    let mut created = String::new();
    {
        let mut refs: Vec<&str> = authors.iter().map(String::as_str).collect();
        let mut new_notes = Vec::new();
        for &((row, col), note) in edits {
            if let Some(note) = note {
                new_notes.push(comment_element(row, col, note, &mut refs));
            }
        }
        let added: Vec<String> = refs[original_author_count..]
            .iter()
            .map(|a| a.to_string())
            .collect();
        authors.extend(added);
        created.push_str(&new_notes.concat());
    }
    let mut out = String::with_capacity(source.len() + created.len());
    out.push_str(&source[..list_start]);
    out.push_str("<commentList>");
    out.push_str(&kept.concat());
    out.push_str(&created);
    out.push_str("</commentList>");
    out.push_str(&source[list_end..]);
    if authors.len() > original_author_count {
        let extra: String = authors[original_author_count..]
            .iter()
            .map(|a| format!("<author>{}</author>", xml_escape(a)))
            .collect();
        out = match (out.find("</authors>"), out.find("<authors/>")) {
            (Some(i), _) => format!("{}{}{}", &out[..i], extra, &out[i..]),
            (None, Some(i)) => format!(
                "{}<authors>{}</authors>{}",
                &out[..i],
                extra,
                &out[i + "<authors/>".len()..]
            ),
            (None, None) => {
                return Err("cannot edit notes: the comments part has no <authors>".into());
            }
        };
    }
    Ok(out)
}

fn xml_unescape(s: &str) -> String {
    s.replace("&lt;", "<")
        .replace("&gt;", ">")
        .replace("&quot;", "\"")
        .replace("&apos;", "'")
        .replace("&amp;", "&")
}

const VML_NS: &str = "urn:schemas-microsoft-com:vml";
const VML_OFFICE_NS: &str = "urn:schemas-microsoft-com:office:office";
const VML_EXCEL_NS: &str = "urn:schemas-microsoft-com:office:excel";

/// The element-name prefixes (`"v:"`, `"ns1:"`, or `""` for a default
/// namespace) a VML document uses for the VML, Office and Excel namespaces.
struct VmlPrefixes {
    v: String,
    o: String,
    x: String,
}

impl VmlPrefixes {
    fn standard() -> Self {
        VmlPrefixes {
            v: "v:".into(),
            o: "o:".into(),
            x: "x:".into(),
        }
    }
}

fn vml_note_shapetype(p: &VmlPrefixes) -> String {
    let (v, o) = (&p.v, &p.o);
    format!(
        concat!(
            "<{v}shapetype id=\"_x0000_t202\" coordsize=\"21600,21600\" {o}spt=\"202\" ",
            "path=\"m,l,21600r21600,l21600,xe\"><{v}stroke joinstyle=\"miter\"/>",
            "<{v}path gradientshapeok=\"t\" {o}connecttype=\"rect\"/></{v}shapetype>"
        ),
        v = v,
        o = o
    )
}

/// One hidden note box anchored next to 1-based `(row, col)`, like Excel's own.
fn vml_note_shape(p: &VmlPrefixes, shape_id: u32, row: u32, col: u32) -> String {
    let (r0, c0) = (row - 1, col - 1);
    let top = r0.saturating_sub(1);
    format!(
        concat!(
            "<{v}shape id=\"_x0000_s{id}\" type=\"#_x0000_t202\" ",
            "style=\"position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:108pt;",
            "height:59.25pt;z-index:1;visibility:hidden\" fillcolor=\"#ffffe1\" ",
            "{o}insetmode=\"auto\"><{v}fill color2=\"#ffffe1\"/>",
            "<{v}shadow on=\"t\" color=\"black\" obscured=\"t\"/>",
            "<{v}path {o}connecttype=\"none\"/><{v}textbox style=\"mso-direction-alt:auto\">",
            "<div style=\"text-align:left\"></div></{v}textbox>",
            "<{x}ClientData ObjectType=\"Note\"><{x}MoveWithCells/><{x}SizeWithCells/>",
            "<{x}Anchor>{c1}, 15, {top}, 10, {c2}, 15, {bottom}, 4</{x}Anchor>",
            "<{x}AutoFill>False</{x}AutoFill><{x}Row>{r0}</{x}Row><{x}Column>{c0}</{x}Column>",
            "</{x}ClientData></{v}shape>"
        ),
        v = p.v,
        o = p.o,
        x = p.x,
        id = shape_id,
        c1 = c0 + 1,
        c2 = c0 + 3,
        top = top,
        bottom = top + 4,
        r0 = r0,
        c0 = c0,
    )
}

/// Every `<o:idmap data="...">` block number a VML part claims (`data` is a
/// comma-separated list).
fn vml_idmap_blocks(xml: &str) -> Vec<u32> {
    let mut out = Vec::new();
    let mut rest = xml;
    while let Some(i) = rest.find("idmap") {
        rest = &rest[i + "idmap".len()..];
        let tag_end = rest.find('>').unwrap_or(rest.len());
        let tag = &rest[..tag_end];
        if let Some((_, tail)) = tag.split_once("data=") {
            let tail = tail.trim_start_matches(['"', '\'']);
            let value = &tail[..tail.find(['"', '\'']).unwrap_or(tail.len())];
            out.extend(
                value
                    .split(',')
                    .filter_map(|n| n.trim().parse::<u32>().ok()),
            );
        }
    }
    out
}

/// A new `xl/drawings/vmlDrawingN.vml` holding one note shape per created note.
fn render_vml_drawing(idmap: u32, edits: &[((u32, u32), Option<&vm::CommentSpec>)]) -> String {
    let p = VmlPrefixes::standard();
    let mut shapes = String::new();
    let mut next_id = idmap * 1024 + 1;
    for &((row, col), note) in edits {
        if note.is_some() {
            shapes.push_str(&vml_note_shape(&p, next_id, row, col));
            next_id += 1;
        }
    }
    format!(
        concat!(
            "<xml xmlns:v=\"{vns}\" xmlns:o=\"{ons}\" xmlns:x=\"{xns}\">",
            "<o:shapelayout v:ext=\"edit\"><o:idmap v:ext=\"edit\" data=\"{idmap}\"/></o:shapelayout>",
            "{shapetype}{shapes}</xml>\n"
        ),
        vns = VML_NS,
        ons = VML_OFFICE_NS,
        xns = VML_EXCEL_NS,
        idmap = idmap,
        shapetype = vml_note_shapetype(&p),
        shapes = shapes
    )
}

/// Rewrites an existing VML drawing: removes the note shapes of edited cells,
/// appends shapes for created notes, and keeps every other shape (form
/// controls, untouched notes) unchanged. New shapes use the prefixes the
/// source already binds; a namespace the root doesn't declare is declared.
fn merge_vml_drawing(source: &str, edits: &[((u32, u32), Option<&vm::CommentSpec>)]) -> String {
    let root_start = source.find("<xml").unwrap_or(0);
    let root_end = source[root_start..]
        .find('>')
        .map(|i| root_start + i)
        .unwrap_or(root_start);
    let root_tag = &source[root_start..root_end];
    let mut missing_decls = String::new();
    let mut prefix_for = |uri: &str, fallback: &str| -> String {
        let mut rest = root_tag;
        while let Some(i) = rest.find("xmlns") {
            let tail = &rest[i + "xmlns".len()..];
            let (prefix, after) = match tail.strip_prefix(':') {
                Some(t) => {
                    let end = t.find('=').unwrap_or(0);
                    (Some(t[..end].trim()), &t[end..])
                }
                None => (None, tail),
            };
            let value = after
                .trim_start_matches(|c: char| c == '=' || c.is_whitespace())
                .trim_start_matches(['"', '\'']);
            let value = &value[..value.find(['"', '\'']).unwrap_or(0)];
            if value == uri {
                return match prefix {
                    Some(p) => format!("{p}:"),
                    None => String::new(),
                };
            }
            rest = tail;
        }
        missing_decls.push_str(&format!(" xmlns:{fallback}=\"{uri}\""));
        format!("{fallback}:")
    };
    let p = VmlPrefixes {
        v: prefix_for(VML_NS, "v"),
        o: prefix_for(VML_OFFICE_NS, "o"),
        x: prefix_for(VML_EXCEL_NS, "x"),
    };
    let edited: std::collections::HashSet<(u32, u32)> = edits
        .iter()
        .map(|((row, col), _)| (*row - 1, *col - 1))
        .collect();
    let shape_open = format!("<{}shape", p.v);
    let shape_close = format!("</{}shape>", p.v);
    let mut out = String::with_capacity(source.len());
    let mut rest = source;
    let mut max_id = 0u32;
    loop {
        // `<v:shape` but not `<v:shapetype`/`<v:shapelayout`.
        let start = rest.match_indices(shape_open.as_str()).find_map(|(i, _)| {
            matches!(
                rest.as_bytes().get(i + shape_open.len()),
                Some(b' ' | b'>' | b'\t' | b'\n' | b'\r')
            )
            .then_some(i)
        });
        let Some(start) = start else { break };
        let Some(end_rel) = rest[start..].find(shape_close.as_str()) else {
            break;
        };
        let end = start + end_rel + shape_close.len();
        let shape = &rest[start..end];
        if let Some(id) = shape
            .split_once("_x0000_s")
            .and_then(|(_, tail)| tail.split(|c: char| !c.is_ascii_digit()).next())
            .and_then(|digits| digits.parse::<u32>().ok())
        {
            max_id = max_id.max(id);
        }
        let tag_text = |name: &str| -> Option<u32> {
            let open = format!("<{}{name}>", p.x);
            let (_, tail) = shape.split_once(open.as_str())?;
            tail.split('<').next()?.trim().parse().ok()
        };
        let is_note = shape.contains("ObjectType=\"Note\"");
        let drop = is_note
            && matches!((tag_text("Row"), tag_text("Column")), (Some(r), Some(c)) if edited.contains(&(r, c)));
        out.push_str(&rest[..start]);
        if !drop {
            out.push_str(shape);
        }
        rest = &rest[end..];
    }
    out.push_str(rest);
    let mut created = String::new();
    if !out.contains("\"_x0000_t202\"") && edits.iter().any(|(_, note)| note.is_some()) {
        created.push_str(&vml_note_shapetype(&p));
    }
    let mut next_id = max_id.max(1024) + 1;
    for &((row, col), note) in edits {
        if note.is_some() {
            created.push_str(&vml_note_shape(&p, next_id, row, col));
            next_id += 1;
        }
    }
    if !missing_decls.is_empty() && source[root_start..].starts_with("<xml") {
        // `root_end` is unchanged in `out`: everything before the first shape is copied.
        out.insert_str(root_end, &missing_decls);
    }
    match out.rfind("</xml>") {
        Some(i) => format!("{}{}{}", &out[..i], created, &out[i..]),
        None => out + &created,
    }
}

/// Appends one relationship to a worksheet's `.rels` part (`rels_name`) and
/// returns its numeric `rId`. Patches the copy already in `passthrough`, else the
/// source `.rels`, else creates the part. `external` adds `TargetMode="External"`
/// (hyperlinks); `target` is escaped for the attribute.
fn append_worksheet_relationship(
    passthrough: &mut Vec<(String, Vec<u8>)>,
    passthrough_source_names: &mut Vec<String>,
    source_relationship_parts: &std::collections::HashMap<String, String>,
    rels_name: &str,
    rel_type: &str,
    target: &str,
    external: bool,
) -> u32 {
    let existing_rels_idx = passthrough.iter().position(|(name, _)| name == rels_name);
    let existing_rels_xml = existing_rels_idx
        .map(|i| String::from_utf8_lossy(&passthrough[i].1).into_owned())
        .or_else(|| source_relationship_parts.get(rels_name).cloned());
    let next_rid = existing_rels_xml
        .as_deref()
        .map(reader::relationship_ids)
        .unwrap_or_default()
        .iter()
        .filter_map(|id| id.strip_prefix("rId").and_then(|n| n.parse::<u32>().ok()))
        .max()
        .unwrap_or(0)
        + 1;
    let mode = if external {
        " TargetMode=\"External\""
    } else {
        ""
    };
    let new_rel = format!(
        "<Relationship Id=\"rId{next_rid}\" Type=\"{rel_type}\" Target=\"{}\"{mode}/>",
        xml_escape(target)
    );
    let new_rels_bytes = match &existing_rels_xml {
        Some(xml) => reader::insert_before_close(xml, &new_rel).into_bytes(),
        None => format!(
            concat!(
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n",
                "<Relationships xmlns=\"http://schemas.openxmlformats.org/",
                "package/2006/relationships\">{}</Relationships>\n",
            ),
            new_rel
        )
        .into_bytes(),
    };
    match existing_rels_idx {
        Some(i) => passthrough[i].1 = new_rels_bytes,
        None => {
            passthrough_source_names.retain(|name| name != rels_name);
            passthrough.push((rels_name.to_string(), new_rels_bytes));
        }
    }
    next_rid
}

/// Rewrites (or creates) a worksheet's `<sheetViews>` so its first `<sheetView>`
/// freezes the panes above/left of `top_left` (1-based `(row, col)` of the first
/// scrollable cell), or carries no freeze when `top_left` is `None`. Any existing
/// `<pane>` and `<selection>` children of that view are replaced -- a selection's
/// `pane` attribute must name a pane that exists -- while the view's own attributes
/// (zoom, tabSelected, ...) and its later children are kept. Returns `None` only
/// when there was no source view and nothing to freeze.
fn sheet_views_with_freeze(source: Option<&str>, top_left: Option<(u32, u32)>) -> Option<String> {
    let mut children = String::new();
    if let Some((row, col)) = top_left {
        let mut buffer = [0u8; 17];
        let cell = xlsx_cell_ref(row, col, &mut buffer).to_string();
        let active = match (row > 1, col > 1) {
            (true, true) => "bottomRight",
            (true, false) => "bottomLeft",
            _ => "topRight",
        };
        children.push_str("<pane");
        if col > 1 {
            children.push_str(&format!(" xSplit=\"{}\"", col - 1));
        }
        if row > 1 {
            children.push_str(&format!(" ySplit=\"{}\"", row - 1));
        }
        children.push_str(&format!(
            " topLeftCell=\"{cell}\" activePane=\"{active}\" state=\"frozen\"/>\
             <selection pane=\"{active}\" activeCell=\"{cell}\" sqref=\"{cell}\"/>"
        ));
    }
    let Some(source) = source else {
        return top_left.map(|_| {
            format!(
                "<sheetViews><sheetView workbookViewId=\"0\">{children}</sheetView></sheetViews>"
            )
        });
    };
    let view_start = source.match_indices("<sheetView").find_map(|(i, _)| {
        let next = source.as_bytes().get(i + "<sheetView".len()).copied();
        matches!(next, Some(b' ' | b'\t' | b'\r' | b'\n' | b'>' | b'/')).then_some(i)
    });
    let Some(view_start) = view_start else {
        return Some(source.to_string());
    };
    let Some(tag_len) = source[view_start..].find('>') else {
        return Some(source.to_string());
    };
    let tag_end = view_start + tag_len + 1;
    let open_tag = &source[view_start..tag_end];
    if let Some(attrs) = open_tag.strip_suffix("/>") {
        let attrs = attrs.trim_end();
        return Some(format!(
            "{}{attrs}>{children}</sheetView>{}",
            &source[..view_start],
            &source[tag_end..]
        ));
    }
    let Some(close_rel) = source[tag_end..].find("</sheetView>") else {
        return Some(source.to_string());
    };
    let body = &source[tag_end..tag_end + close_rel];
    let kept = strip_xml_elements(&strip_xml_elements(body, "pane"), "selection");
    Some(format!(
        "{}{children}{}{}",
        &source[..tag_end],
        kept,
        &source[tag_end + close_rel..]
    ))
}

/// Removes every `<name .../>` or `<name ...>...</name>` element (non-nested)
/// from an XML fragment.
fn strip_xml_elements(xml: &str, name: &str) -> String {
    let open = format!("<{name}");
    let close = format!("</{name}>");
    let mut out = String::with_capacity(xml.len());
    let mut rest = xml;
    loop {
        let found = rest.match_indices(&open).find(|(i, _)| {
            matches!(
                rest.as_bytes().get(i + open.len()).copied(),
                Some(b' ' | b'\t' | b'\r' | b'\n' | b'>' | b'/')
            )
        });
        let Some((start, _)) = found else {
            out.push_str(rest);
            return out;
        };
        out.push_str(&rest[..start]);
        let Some(tag_len) = rest[start..].find('>') else {
            return out;
        };
        let tag_end = start + tag_len + 1;
        if rest[start..tag_end].ends_with("/>") {
            rest = &rest[tag_end..];
        } else if let Some(close_rel) = rest[tag_end..].find(&close) {
            rest = &rest[tag_end + close_rel + close.len()..];
        } else {
            rest = &rest[tag_end..];
        }
    }
}

fn xlsx_cell_ref(mut row: u32, mut col: u32, buffer: &mut [u8; 17]) -> &str {
    let mut start = buffer.len();
    loop {
        start -= 1;
        buffer[start] = b'0' + (row % 10) as u8;
        row /= 10;
        if row == 0 {
            break;
        }
    }
    while col > 0 {
        col -= 1;
        start -= 1;
        buffer[start] = b'A' + (col % 26) as u8;
        col /= 26;
    }
    std::str::from_utf8(&buffer[start..]).expect("A1 addresses contain only ASCII")
}

#[cfg(test)]
mod cell_ref_tests {
    use super::{OpaqueWorksheetFragments, Vm, write_xlsx_sheet, xlsx_cell_ref, xlsx_col_letters};
    use crate::{
        types::Variant,
        vm::{Interval, SheetVisibility},
    };
    use std::collections::HashMap;

    #[test]
    fn flat_coordinate_sort_preserves_sparse_and_overlapping_row_metadata() {
        let mut vm = Vm::new();
        let name = vm.sheet_names()[0].clone();
        let key = name.to_lowercase();
        // Reverse insertion order, a column-name boundary, and Excel's far edge.
        for (r, c, value) in [(1_048_576, 16_384, 9), (3, 27, 27), (3, 1, 1)] {
            vm.write_rect(&name, (r, c), &[vec![Variant::Integer(value)]]);
        }
        vm.cell_style_indices
            .insert(key.clone(), HashMap::from([((3, 2), 0), ((19, 26), 0)]));
        vm.row_heights
            .insert(key.clone(), HashMap::from([(9, 20.0), (17, 30.5)]));
        vm.row_styles
            .insert(key.clone(), HashMap::from([(9, 0), (15, 0)]));
        vm.sheet_visibility.insert(
            key,
            SheetVisibility {
                hidden_rows: vec![Interval { start: 9, end: 11 }],
                hidden_columns: vec![],
            },
        );
        let mut xml = String::new();
        write_xlsx_sheet(
            &vm,
            &name,
            &mut HashMap::new(),
            &OpaqueWorksheetFragments::default(),
            None,
            None,
            None,
            &mut xml,
        )
        .unwrap();
        let data = xml
            .split_once("<sheetData>\n")
            .unwrap()
            .1
            .split_once("</sheetData>")
            .unwrap()
            .0;
        assert_eq!(
            data,
            concat!(
                "<row r=\"3\">\n<c r=\"A3\"><v>1</v></c>\n<c r=\"B3\" s=\"0\"/>\n<c r=\"AA3\"><v>27</v></c>\n</row>\n",
                "<row r=\"9\" customHeight=\"1\" ht=\"20\" s=\"0\" customFormat=\"1\" hidden=\"1\">\n</row>\n",
                "<row r=\"10\" hidden=\"1\">\n</row>\n<row r=\"11\" hidden=\"1\">\n</row>\n",
                "<row r=\"15\" s=\"0\" customFormat=\"1\">\n</row>\n",
                "<row r=\"17\" customHeight=\"1\" ht=\"30.5\">\n</row>\n",
                "<row r=\"19\">\n<c r=\"Z19\" s=\"0\"/>\n</row>\n",
                "<row r=\"1048576\">\n<c r=\"XFD1048576\"><v>9</v></c>\n</row>\n"
            )
        );
    }

    #[test]
    fn stack_cell_reference_matches_existing_format_across_column_boundaries() {
        let mut buffer = [0; 17];
        for row in [0, 1, 9, 10, 99, 100, 1_048_576, u32::MAX] {
            for col in (0..=16_384).chain([u32::MAX]) {
                assert_eq!(
                    xlsx_cell_ref(row, col, &mut buffer),
                    format!("{}{row}", xlsx_col_letters(col))
                );
            }
        }
        // Reuse after a maximal address must not leak the previous tail.
        assert_eq!(xlsx_cell_ref(1, 1, &mut buffer), "A1");
    }
}

fn xlsx_col_letters(mut col: u32) -> String {
    let mut bytes = Vec::new();
    while col > 0 {
        col -= 1;
        bytes.push(b'A' + (col % 26) as u8);
        col /= 26;
    }
    bytes.reverse();
    String::from_utf8(bytes).unwrap()
}

/// `((r1,c1),(r2,c2))` -> A1-style range string (e.g. `"B1:D1"`). Factored out
/// of `save_xlsx_impl`'s `<mergeCell ref="...">` writer since it's now also
/// used by `PyVm::merged_cells`.
fn merge_rect_to_a1(rect: &((u32, u32), (u32, u32))) -> String {
    let ((r1, c1), (r2, c2)) = *rect;
    format!(
        "{}{}:{}{}",
        xlsx_col_letters(c1),
        r1,
        xlsx_col_letters(c2),
        r2
    )
}

/// Formats data-validation-style `sqref` areas back to `ST_Sqref` notation (0.16.0-C):
/// one SPACE-delimited token per range, a single-cell area omitting the colon ("E1", not
/// "E1:E1") to match real Excel's own convention (confirmed against `fixture3`'s real
/// `sqref="E1"`) -- distinct from `merge_rect_to_a1`, which always includes the colon.
pub(crate) fn format_sqref(ranges: &[RangeBounds]) -> String {
    ranges
        .iter()
        .map(|&((r1, c1), (r2, c2))| {
            if (r1, c1) == (r2, c2) {
                format!("{}{}", xlsx_col_letters(c1), r1)
            } else {
                merge_rect_to_a1(&((r1, c1), (r2, c2)))
            }
        })
        .collect::<Vec<_>>()
        .join(" ")
}

/// Builds a brand-new `<dataValidation>` element from `add_data_validation`'s own
/// fields (0.16.0-C) -- used only for a genuinely NEW rule, which has no prior
/// `raw_span` to preserve unknown attributes of (there are none yet). An existing rule's
/// `raw_span`, by contrast, is only ever surgically patched (`reader::with_attr`), never
/// rebuilt this way -- see `DataValidationRule`'s own doc comment.
pub(crate) fn build_data_validation_span(
    spec: &reader::DataValidationSpec,
    sqref: &[RangeBounds],
) -> String {
    let mut attrs = format!(" type=\"{}\"", xml_escape(&spec.validation_type));
    if let Some(op) = &spec.operator {
        attrs.push_str(&format!(" operator=\"{}\"", xml_escape(op)));
    }
    if spec.allow_blank {
        attrs.push_str(" allowBlank=\"1\"");
    }
    if spec.show_input_message {
        attrs.push_str(" showInputMessage=\"1\"");
    }
    if spec.show_error_message {
        attrs.push_str(" showErrorMessage=\"1\"");
    }
    if let Some(es) = &spec.error_style {
        attrs.push_str(&format!(" errorStyle=\"{}\"", xml_escape(es)));
    }
    if let Some(t) = &spec.error_title {
        attrs.push_str(&format!(" errorTitle=\"{}\"", xml_attr_text_escape(t)));
    }
    if let Some(e) = &spec.error {
        attrs.push_str(&format!(" error=\"{}\"", xml_attr_text_escape(e)));
    }
    if let Some(t) = &spec.prompt_title {
        attrs.push_str(&format!(" promptTitle=\"{}\"", xml_attr_text_escape(t)));
    }
    if let Some(p) = &spec.prompt {
        attrs.push_str(&format!(" prompt=\"{}\"", xml_attr_text_escape(p)));
    }
    attrs.push_str(&format!(" sqref=\"{}\"", xml_escape(&format_sqref(sqref))));

    let mut body = String::new();
    if let Some(f1) = &spec.formula1 {
        body.push_str(&format!(
            "<formula1>{}</formula1>",
            xml_escape(&crate::formula::to_file_formula(f1))
        ));
    }
    if let Some(f2) = &spec.formula2 {
        body.push_str(&format!(
            "<formula2>{}</formula2>",
            xml_escape(&crate::formula::to_file_formula(f2))
        ));
    }
    if body.is_empty() {
        format!("<dataValidation{attrs}/>")
    } else {
        format!("<dataValidation{attrs}>{body}</dataValidation>")
    }
}

/// Rebuilds a counted container element (e.g. `<dataValidations count="N">...`) with
/// `count` set to `new_count` and `body` as its new inner content, preserving every
/// OTHER attribute the ORIGINAL container had (if any) -- e.g. a real `disablePrompts`/
/// `xWindow`/`yWindow` on `<dataValidations>` itself, which a naive count-only
/// reconstruction would otherwise silently drop. Reuses `reader::with_attr` rather than
/// reimplementing attribute-merging: synthesizes the original's own attributes as a bare
/// self-closing tag, lets `with_attr` upsert `count` on it, then wraps `body` in the
/// result. `original` absent (no such container existed in the source at all) falls back
/// to a plain `count`-only tag.
fn rebuild_counted_container(
    original: Option<&str>,
    container_tag: &str,
    new_count: usize,
    body: &str,
) -> String {
    let attrs_only = original
        .and_then(|span| {
            let open_end = span.find('>')?;
            span[..open_end].strip_prefix(&format!("<{container_tag}"))
        })
        .map(|raw| raw.trim_end().strip_suffix('/').unwrap_or(raw).to_string())
        .unwrap_or_default();
    let synthetic = format!("<{container_tag}{attrs_only}/>");
    let with_count = reader::with_attr(&synthetic, "count", &new_count.to_string());
    let open = with_count
        .trim_end()
        .strip_suffix("/>")
        .unwrap_or(&with_count);
    format!("{open}>{body}</{container_tag}>")
}

/// Regenerates `<dataValidations>` for a sheet whose rules were touched (add/remove/a
/// real structural-edit shift, or a sheet-copy landing with no original XML of its own)
/// since load -- `vm.data_validations_touched` gates whether this runs at all (see
/// `write_xlsx_sheet`'s own call site: an untouched sheet's original fragment is passed
/// through byte-identical instead, this function is never even called for it). Each
/// rule's `raw_span` is used as-is UNLESS `dirty` (a structural-edit shift updated its
/// parsed `sqref` but not yet its `raw_span`), in which case exactly the `sqref`
/// attribute is patched via `with_attr`, preserving every other attribute/child
/// (including extension GUIDs like a real `xr:uid`) byte-for-byte. `None` when every
/// rule was removed -- `CT_DataValidations`' own `<dataValidation>` child is
/// `minOccurs="1"` (same convention already confirmed for `<hyperlinks>`), so an empty
/// container must be omitted entirely, not emitted as `<dataValidations count="0"/>`.
fn resolve_data_validations_for_sheet(
    vm: &Vm,
    sheet_key: &str,
    original: Option<&str>,
) -> Option<String> {
    let rules = vm.data_validations.get(sheet_key)?;
    if rules.is_empty() {
        return None;
    }
    let body: String = rules
        .iter()
        .map(|r| {
            if r.dirty {
                reader::with_attr(&r.raw_span, "sqref", &format_sqref(&r.sqref))
            } else {
                r.raw_span.clone()
            }
        })
        .collect();
    Some(rebuild_counted_container(
        original,
        "dataValidations",
        rules.len(),
        &body,
    ))
}

/// Read-side mirror of `build_filter_column_xml` -- turns one `FilterColumn` into the
/// same `{"col_offset": ..., "type": ..., ...}` dict shape, shared by `autofilter()`
/// (standalone) and `tables()`'s own `autofilter_columns` key (0.16.0-B2), so the two
/// storage contexts report identically rather than duplicating this match.
#[cfg(feature = "python")]
fn filter_column_to_pydict<'py>(
    py: Python<'py>,
    c: &reader::FilterColumn,
) -> PyResult<Bound<'py, PyDict>> {
    let cd = PyDict::new(py);
    cd.set_item("col_offset", c.col_offset)?;
    match &c.criteria {
        reader::FilterCriteria::Values(v) => {
            cd.set_item("type", "values")?;
            cd.set_item("values", v.clone())?;
        }
        reader::FilterCriteria::Custom {
            op1,
            val1,
            and,
            op2,
            val2,
        } => {
            cd.set_item("type", "custom")?;
            cd.set_item("operator", op1)?;
            cd.set_item("value", val1)?;
            cd.set_item("and_", *and)?;
            cd.set_item("operator2", op2.as_deref())?;
            cd.set_item("value2", val2.as_deref())?;
        }
        reader::FilterCriteria::Blank => {
            cd.set_item("type", "blank")?;
        }
        reader::FilterCriteria::Top10 { top, percent, val } => {
            cd.set_item("type", "top10")?;
            cd.set_item("top", *top)?;
            cd.set_item("percent", *percent)?;
            cd.set_item("val", *val)?;
        }
        reader::FilterCriteria::DateGroup(items) => {
            cd.set_item("type", "date_group")?;
            let groups = PyList::empty(py);
            for it in items {
                let gd = PyDict::new(py);
                gd.set_item("year", it.year)?;
                gd.set_item("month", it.month)?;
                gd.set_item("day", it.day)?;
                gd.set_item("hour", it.hour)?;
                gd.set_item("minute", it.minute)?;
                gd.set_item("second", it.second)?;
                gd.set_item("grouping", &it.date_time_grouping)?;
                groups.append(gd)?;
            }
            cd.set_item("groups", groups)?;
        }
    }
    Ok(cd)
}

/// Builds one `<filterColumn>` element fresh from a `FilterColumn` whose criteria was
/// just set via `set_*_filter` (`raw_span: None` -- nothing to preserve). Real shapes
/// verified against actual `openpyxl`-generated bytes for every variant (0.16.0-B),
/// not assumed from spec text alone -- see `internal_docs/autofilter-0.16.0-b-design.md`
/// Finding 3.
fn build_filter_column_xml(fc: &reader::FilterColumn) -> String {
    let mut attrs = format!(" colId=\"{}\"", fc.col_offset);
    if fc.hidden_button {
        attrs.push_str(" hiddenButton=\"1\"");
    }
    if !fc.show_button {
        attrs.push_str(" showButton=\"0\"");
    }
    let body = match &fc.criteria {
        reader::FilterCriteria::Values(vals) => {
            let inner: String = vals
                .iter()
                .map(|v| format!("<filter val=\"{}\"/>", xml_escape(v)))
                .collect();
            format!("<filters>{inner}</filters>")
        }
        reader::FilterCriteria::Custom {
            op1,
            val1,
            and,
            op2,
            val2,
        } => {
            let mut inner = format!(
                "<customFilter operator=\"{}\" val=\"{}\"/>",
                xml_escape(op1),
                xml_escape(val1)
            );
            if let (Some(op2), Some(val2)) = (op2, val2) {
                inner.push_str(&format!(
                    "<customFilter operator=\"{}\" val=\"{}\"/>",
                    xml_escape(op2),
                    xml_escape(val2)
                ));
            }
            format!(
                "<customFilters and=\"{}\">{inner}</customFilters>",
                if *and { "1" } else { "0" }
            )
        }
        reader::FilterCriteria::Blank => "<filters blank=\"1\"/>".to_string(),
        reader::FilterCriteria::Top10 { top, percent, val } => {
            format!(
                "<top10 top=\"{}\" percent=\"{}\" val=\"{}\"/>",
                if *top { "1" } else { "0" },
                if *percent { "1" } else { "0" },
                val
            )
        }
        reader::FilterCriteria::DateGroup(items) => {
            let inner: String = items
                .iter()
                .map(|g| {
                    let mut a = String::new();
                    if let Some(y) = g.year {
                        a.push_str(&format!(" year=\"{y}\""));
                    }
                    if let Some(m) = g.month {
                        a.push_str(&format!(" month=\"{m}\""));
                    }
                    if let Some(d) = g.day {
                        a.push_str(&format!(" day=\"{d}\""));
                    }
                    if let Some(h) = g.hour {
                        a.push_str(&format!(" hour=\"{h}\""));
                    }
                    if let Some(mi) = g.minute {
                        a.push_str(&format!(" minute=\"{mi}\""));
                    }
                    if let Some(s) = g.second {
                        a.push_str(&format!(" second=\"{s}\""));
                    }
                    a.push_str(&format!(
                        " dateTimeGrouping=\"{}\"",
                        xml_escape(&g.date_time_grouping)
                    ));
                    format!("<dateGroupItem{a}/>")
                })
                .collect();
            format!("<filters calendarType=\"gregorian\">{inner}</filters>")
        }
    };
    format!("<filterColumn{attrs}>{body}</filterColumn>")
}

/// Regenerates `<autoFilter>` for a sheet whose autofilter was touched (add/remove/set/
/// clear a filter column, a real structural-edit shift, or a copy landing with no
/// original XML of its own) since load -- `vm.autofilters_touched` gates whether this
/// runs at all (see `write_xlsx_sheet`'s own call site: an untouched sheet's original
/// fragment passes through byte-identical instead). Each `FilterColumn`'s `raw_span` is
/// used as-is unless `dirty` (a structural-edit shift updated `col_offset` but not yet
/// `raw_span`, patched via `with_attr`) or absent (a freshly set/replaced column, built
/// fresh via `build_filter_column_xml`) -- mirrors `resolve_data_validations_for_sheet`'s
/// exact per-record preservation discipline. `None` when the autofilter was removed
/// entirely.
fn resolve_autofilter_for_sheet(
    vm: &Vm,
    sheet_key: &str,
    original: Option<&str>,
) -> Option<String> {
    let af = vm.autofilters.get(sheet_key)?;
    let body: String = af
        .columns
        .iter()
        .map(|c| match (&c.raw_span, c.dirty) {
            (Some(raw), false) => raw.clone(),
            (Some(raw), true) => reader::with_attr(raw, "colId", &c.col_offset.to_string()),
            (None, _) => build_filter_column_xml(c),
        })
        .collect();
    Some(rebuild_autofilter_container(
        original,
        &merge_rect_to_a1(&af.ref_range),
        &body,
    ))
}

/// Rebuilds `<autoFilter ref="...">...</autoFilter>` (or a bare self-closing
/// `<autoFilter ref="..."/>` when `body` is empty -- unlike `<dataValidation>`,
/// `<filterColumn>` has no `minOccurs="1"` constraint on its parent, confirmed against a
/// real bare `<autoFilter ref="A1:C4"/>` with zero filter columns, e.g. right after
/// `add_autofilter` before any column criteria is set), preserving every OTHER attribute
/// the original `<autoFilter>` had (there are none real Excel/openpyxl ever emit beyond
/// `ref`, but the mechanism doesn't assume that). Reuses `reader::with_attr` the same way
/// `rebuild_counted_container` does for `<dataValidations>`'s `count`, applied to `ref`
/// instead.
fn rebuild_autofilter_container(original: Option<&str>, new_ref: &str, body: &str) -> String {
    let attrs_only = original
        .and_then(|span| {
            let open_end = span.find('>')?;
            span[..open_end].strip_prefix("<autoFilter")
        })
        .map(|raw| raw.trim_end().strip_suffix('/').unwrap_or(raw).to_string())
        .unwrap_or_default();
    let synthetic = format!("<autoFilter{attrs_only}/>");
    let with_ref = reader::with_attr(&synthetic, "ref", new_ref);
    let open = with_ref.trim_end().strip_suffix("/>").unwrap_or(&with_ref);
    if body.is_empty() {
        format!("{open}/>")
    } else {
        format!("{open}>{body}</autoFilter>")
    }
}

// ── ODS write ────────────────────────────────────────────────────────────────

fn save_ods_impl(vm: &Vm, path: &str) -> Result<(), String> {
    use std::io::{Cursor, Write};
    use zip::CompressionMethod;
    use zip::write::ZipWriter;

    let cursor = Cursor::new(Vec::<u8>::new());
    let mut zip = ZipWriter::new(cursor);
    let stored =
        zip::write::SimpleFileOptions::default().compression_method(CompressionMethod::Stored);
    let deflated =
        zip::write::SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);

    // 1. mimetype (must be STORE and first entry per ODF spec)
    zip.start_file("mimetype", stored)
        .map_err(|e| e.to_string())?;
    zip.write_all(b"application/vnd.oasis.opendocument.spreadsheet")
        .map_err(|e| e.to_string())?;

    // 2. META-INF/manifest.xml
    let manifest = build_ods_manifest(vm);
    zip.start_file("META-INF/manifest.xml", deflated)
        .map_err(|e| e.to_string())?;
    zip.write_all(manifest.as_bytes())
        .map_err(|e| e.to_string())?;

    // 3. content.xml
    let content = build_ods_content(vm);
    zip.start_file("content.xml", deflated)
        .map_err(|e| e.to_string())?;
    zip.write_all(content.as_bytes())
        .map_err(|e| e.to_string())?;

    let data = zip.finish().map_err(|e| e.to_string())?.into_inner();
    write_output_atomically(path, &data)?;
    Ok(())
}

fn build_ods_manifest(_vm: &Vm) -> String {
    let mut m = String::from(concat!(
        r#"<?xml version="1.0" encoding="UTF-8"?>"#,
        "\n",
        r#"<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2">"#,
        "\n",
        r#" <manifest:file-entry manifest:media-type="application/vnd.oasis.opendocument.spreadsheet" manifest:version="1.2" manifest:full-path="/"/>"#,
        "\n",
        r#" <manifest:file-entry manifest:media-type="text/xml" manifest:full-path="content.xml"/>"#,
        "\n",
    ));
    m.push_str("</manifest:manifest>\n");
    m
}

fn build_ods_content(vm: &Vm) -> String {
    let mut out = String::from(concat!(
        r#"<?xml version="1.0" encoding="UTF-8"?>"#,
        "\n",
        r#"<office:document-content"#,
        r#" xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0""#,
        r#" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0""#,
        r#" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0""#,
        r#" office:version="1.2">"#,
        "\n",
        r#"<office:body><office:spreadsheet>"#,
        "\n",
    ));

    // Tabs in workbook order, under their display names (not the
    // lowercase keys in alphabetical order).
    for sheet_name in &vm.sheet_order {
        let escaped = xml_escape(&vm.sheet_display_name(sheet_name));
        out.push_str(&format!("<table:table table:name=\"{}\">\n", escaped));

        if let Some(cells) = vm.get_sheet_cells(sheet_name)
            && !cells.is_empty()
        {
            let max_row = cells.keys().map(|(r, _)| *r).max().unwrap_or(0);
            let max_col = cells.keys().map(|(_, c)| *c).max().unwrap_or(0);

            for r in 1..=max_row {
                out.push_str("<table:table-row>");
                for c in 1..=max_col {
                    let cell_xml = match cells.get(&(r, c)) {
                        None
                        | Some(vm::CellContent {
                            value: Variant::Empty,
                            ..
                        }) => "<table:table-cell/>".to_string(),
                        Some(content) => ods_cell_xml(&content.value),
                    };
                    out.push_str(&cell_xml);
                }
                out.push_str("</table:table-row>\n");
            }
        }

        out.push_str("</table:table>\n");
    }

    out.push_str("</office:spreadsheet></office:body>\n</office:document-content>\n");
    out
}

fn ods_cell_xml(v: &Variant) -> String {
    match v {
        Variant::Integer(n) => format!(
            r#"<table:table-cell office:value-type="float" office:value="{}"><text:p>{}</text:p></table:table-cell>"#,
            n, n
        ),
        Variant::Float(f) => format!(
            r#"<table:table-cell office:value-type="float" office:value="{}"><text:p>{}</text:p></table:table-cell>"#,
            f, f
        ),
        Variant::Str(s) => format!(
            r#"<table:table-cell office:value-type="string"><text:p>{}</text:p></table:table-cell>"#,
            xml_escape(s)
        ),
        Variant::Boolean(b) => {
            let bv = if *b { "true" } else { "false" };
            format!(
                r#"<table:table-cell office:value-type="boolean" office:boolean-value="{}"><text:p>{}</text:p></table:table-cell>"#,
                bv,
                if *b { "TRUE" } else { "FALSE" }
            )
        }
        Variant::Date(s) => format!(
            r#"<table:table-cell office:value-type="float" office:value="{}"><text:p>{}</text:p></table:table-cell>"#,
            s, s
        ),
        Variant::Error(e) => format!(
            r#"<table:table-cell office:value-type="string"><text:p>{}</text:p></table:table-cell>"#,
            xml_escape(e.as_str())
        ),
        Variant::Empty
        | Variant::Null
        | Variant::Array(_)
        | Variant::VbaArray(_)
        | Variant::Record(_) => "<table:table-cell/>".to_string(),
    }
}

pub(crate) fn xml_escape(s: &str) -> String {
    let escaped = s
        .replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
        .replace('"', "&quot;")
        .replace('\'', "&apos;");
    encode_xstring(&escaped)
}

/// `xml_escape` for a free-text attribute value (tooltips, data-validation
/// messages): also writes tab and line feed as character references, because
/// an XML parser turns a raw tab or line break inside an attribute into a
/// space (attribute-value normalization), and Excel would show one line.
pub(crate) fn xml_attr_text_escape(s: &str) -> String {
    let escaped = xml_escape(s);
    if !escaped.contains(['\n', '\t']) {
        return escaped;
    }
    escaped.replace('\n', "&#10;").replace('\t', "&#9;")
}

/// Whether `ch` has to be written as an `_xHHHH_` escape: control characters
/// other than tab, line feed and carriage return, and the two noncharacters
/// U+FFFE and U+FFFF, none of which XML 1.0 allows in a document.
fn needs_xstring_escape(ch: char) -> bool {
    ((ch as u32) < 0x20 && !matches!(ch, '\t' | '\n' | '\r'))
        || matches!(ch, '\u{FFFE}' | '\u{FFFF}')
}

/// Writes characters XML 1.0 cannot carry (control characters other than
/// tab, line feed and carriage return, U+FFFE and U+FFFF) as OOXML `_xHHHH_`
/// escapes, as Excel does, and protects a literal `_xHHHH_` in the text as
/// `_x005F_xHHHH_` so a reader does not decode it. A carriage return is
/// written as `&#13;`: XML parsers turn a raw one into a line feed (line-end
/// normalization), so another reader would see `\n` instead of `\r`.
fn encode_xstring(s: &str) -> String {
    let needs_escape = s.chars().any(|c| c == '\r' || needs_xstring_escape(c));
    if !needs_escape && !s.contains("_x") {
        return s.to_string();
    }
    let bytes = s.as_bytes();
    let mut out = String::with_capacity(s.len() + 8);
    for (i, ch) in s.char_indices() {
        if ch == '\r' {
            out.push_str("&#13;");
        } else if needs_xstring_escape(ch) {
            out.push_str(&format!("_x{:04X}_", ch as u32));
        } else if ch == '_'
            && i + 7 <= s.len()
            && bytes[i + 1] == b'x'
            && bytes[i + 6] == b'_'
            && bytes[i + 2..i + 6].iter().all(u8::is_ascii_hexdigit)
        {
            out.push_str("_x005F_");
        } else {
            out.push(ch);
        }
    }
    out
}

// ── Module ────────────────────────────────────────────────────────────────────

#[cfg(feature = "python")]
#[pymodule]
mod elixcee {
    use pyo3::prelude::*;

    #[pymodule_export]
    use super::stream::{PyStreamReader, PyStreamWriter};
    #[pymodule_export]
    use super::{
        PyExcelError, PyReadCancellation, PyVm, create_stream, create_stream_bounded,
        diagnose_macro, hello, load_workbook, open_stream, read_values, repair_workbook, run_macro,
        validate_workbook,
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
mod tests {
    use super::*;
    use calamine::{Reader, Xlsx, open_workbook};

    #[test]
    fn sorting_packed_cells_matches_a_plain_sort() {
        // Sizes on both sides of the bucketed and the threaded paths, with
        // rows shuffled the way a hash map hands them out.
        let mut seed = 0x9e37_79b9_7f4a_7c15u64;
        let mut next = move || {
            seed ^= seed << 13;
            seed ^= seed >> 7;
            seed ^= seed << 17;
            seed
        };
        for (len, rows) in [(100, 7), (5000, 400), (300_000, 30_000), (300_000, 3)] {
            let mut cells: Vec<(u64, u32)> = (0..len)
                .map(|i| {
                    let row = next() % rows + 1;
                    let col = next() % 20 + 1;
                    ((row << 32) | col, i as u32)
                })
                .collect();
            let mut want = cells.clone();
            want.sort_unstable_by_key(|&(key, _)| key);
            super::sort_packed_cells(&mut cells);
            let keys = |v: &[(u64, u32)]| v.iter().map(|c| c.0).collect::<Vec<_>>();
            assert_eq!(keys(&cells), keys(&want), "len {len} rows {rows}");
            let mut payloads: Vec<u32> = cells.iter().map(|c| c.1).collect();
            payloads.sort_unstable();
            assert!(payloads.iter().copied().eq(0..len as u32));
        }
    }

    #[test]
    fn structural_ooxml_reference_gate_detects_chart_and_pivot_packages() {
        let mut chart = std::collections::HashMap::new();
        chart.insert(
            "xl/worksheets/sheet1.xml".to_string(),
            b"<worksheet><drawing r:id=\"rId1\"/></worksheet>".to_vec(),
        );
        chart.insert(
            "xl/worksheets/_rels/sheet1.xml.rels".to_string(),
            b"<Relationship Type=\".../chart\"/>".to_vec(),
        );
        assert!(has_unrewritable_structural_ooxml_refs(&chart, false));

        let mut pivot = std::collections::HashMap::new();
        pivot.insert(
            "xl/workbook.xml".to_string(),
            b"<workbook><pivotCaches/></workbook>".to_vec(),
        );
        assert!(has_unrewritable_structural_ooxml_refs(&pivot, false));
        assert!(!has_unrewritable_structural_ooxml_refs(&pivot, true));

        let mut plain = std::collections::HashMap::new();
        plain.insert(
            "xl/worksheets/sheet1.xml".to_string(),
            b"<worksheet><sheetData/></worksheet>".to_vec(),
        );
        assert!(!has_unrewritable_structural_ooxml_refs(&plain, false));
    }

    #[test]
    fn chart_formula_rewriter_changes_only_qualified_sheet_references() {
        let mut renames = std::collections::HashMap::new();
        renames.insert("sheet1".to_string(), "Data 2026".to_string());
        let source = r#"<c:chart><c:f>Sheet1!$A$1:$B$2</c:f><c:v>cached</c:v><c:f>Other!$C$1</c:f></c:chart>"#;
        let actual = rewrite_chart_sheet_refs(source, &renames).unwrap();
        assert_eq!(
            actual,
            r#"<c:chart><c:f>'Data 2026'!$A$1:$B$2</c:f><c:v>cached</c:v><c:f>Other!$C$1</c:f></c:chart>"#
        );
    }

    #[test]
    fn chart_series_rewriter_changes_only_selected_series_references() {
        let mut edits = std::collections::HashMap::new();
        edits.insert(
            1,
            vm::ChartSeriesEdit {
                name: None,
                categories: Some("Data & 2026!$A$2:$A$4".to_string()),
                values: Some("Data & 2026!$B$2:$B$4".to_string()),
                marker_symbol: None,
                marker_size: None,
                smooth: None,
                invert_if_negative: None,
                deleted: None,
                category_cache: None,
                value_cache: None,
            },
        );
        let source = concat!(
            "<c:chart><c:plotArea>",
            "<c:ser><c:idx val=\"0\"/><c:cat><c:strRef><c:f>Old!$A$1:$A$2</c:f></c:strRef></c:cat>",
            "<c:val><c:numRef><c:f>Old!$B$1:$B$2</c:f></c:numRef></c:val></c:ser>",
            "<c:ser><c:idx val=\"1\"/><c:cat><c:strRef><c:f>Old!$C$1:$C$2</c:f></c:strRef></c:cat>",
            "<c:val><c:numRef><c:f>Old!$D$1:$D$2</c:f></c:numRef></c:val></c:ser>",
            "</c:plotArea></c:chart>"
        );
        let actual = rewrite_chart_series_formulas(source, &edits).unwrap();
        assert!(actual.contains("Data &amp; 2026!$A$2:$A$4"));
        assert!(actual.contains("Data &amp; 2026!$B$2:$B$4"));
        assert!(actual.contains("Old!$A$1:$A$2"));
        assert!(actual.contains("Old!$B$1:$B$2"));
        assert!(!actual.contains("Old!$D$1:$D$2"));
    }

    #[test]
    fn chart_series_line_color_rewriter_changes_only_selected_series() {
        let mut edits = std::collections::HashMap::new();
        edits.insert(1usize, "aBc123".to_string());
        let source = concat!(
            r#"<c:chart><c:plotArea><c:ser><c:spPr><a:ln><a:solidFill><a:srgbClr val="112233"/></a:solidFill></a:ln></c:spPr></c:ser>"#,
            r#"<c:ser><c:spPr><a:ln><a:solidFill><a:srgbClr val="445566"/></a:solidFill></a:ln></c:spPr></c:ser></c:plotArea></c:chart>"#,
        );
        let actual = rewrite_chart_series_line_colors(source, &edits).unwrap();
        assert!(actual.contains(r#"<a:srgbClr val="112233"/>"#));
        assert!(actual.contains(r#"<a:srgbClr val="aBc123"/>"#));
        assert!(!actual.contains(r#"<a:srgbClr val="445566"/>"#));
    }

    #[test]
    fn chart_series_line_color_rewriter_rejects_unsupported_style() {
        let mut edits = std::collections::HashMap::new();
        edits.insert(0usize, "ABCDEF".to_string());
        let source = r#"<c:chart><c:ser><c:spPr><a:ln><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></a:ln></c:spPr></c:ser></c:chart>"#;
        let error = rewrite_chart_series_line_colors(source, &edits).unwrap_err();
        assert!(error.contains("missing <a:srgbClr>"));
    }

    #[test]
    fn chart_series_fill_color_rewriter_changes_only_selected_series() {
        let mut edits = std::collections::HashMap::new();
        edits.insert(1usize, "ABC123".to_string());
        let source = concat!(
            r#"<c:chart><c:plotArea><c:ser><c:spPr><a:solidFill><a:srgbClr val="112233"/></a:solidFill></c:spPr></c:ser>"#,
            r#"<c:ser><c:spPr><a:solidFill><a:srgbClr val="445566"/></a:solidFill></c:spPr></c:ser></c:plotArea></c:chart>"#,
        );
        let actual = rewrite_chart_series_fill_colors(source, &edits).unwrap();
        assert!(actual.contains(r#"<a:srgbClr val="112233"/>"#));
        assert!(actual.contains(r#"<a:srgbClr val="ABC123"/>"#));
        assert!(!actual.contains(r#"<a:srgbClr val="445566"/>"#));
    }

    #[test]
    fn chart_series_fill_color_rewriter_rejects_theme_style() {
        let mut edits = std::collections::HashMap::new();
        edits.insert(0usize, "ABCDEF".to_string());
        let source = r#"<c:chart><c:ser><c:spPr><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></c:spPr></c:ser></c:chart>"#;
        let error = rewrite_chart_series_fill_colors(source, &edits).unwrap_err();
        assert!(error.contains("missing <a:srgbClr>"));
    }

    #[test]
    fn chart_series_name_rewriter_changes_only_selected_name_formula() {
        let mut edits = std::collections::HashMap::new();
        edits.insert(
            0,
            vm::ChartSeriesEdit {
                name: Some("Data & 2026!$B$1".to_string()),
                categories: None,
                values: None,
                marker_symbol: None,
                marker_size: None,
                smooth: None,
                invert_if_negative: None,
                deleted: None,
                category_cache: None,
                value_cache: None,
            },
        );
        let source = concat!(
            "<c:chart><c:plotArea>",
            "<c:ser><c:tx><c:strRef><c:f>Old!$A$1</c:f></c:strRef></c:tx>",
            "<c:cat><c:strRef><c:f>Old!$A$2</c:f></c:strRef></c:cat>",
            "<c:val><c:numRef><c:f>Old!$B$2</c:f></c:numRef></c:val></c:ser>",
            "</c:plotArea></c:chart>"
        );
        let actual = rewrite_chart_series_formulas(source, &edits).unwrap();
        assert!(actual.contains("<c:tx><c:strRef><c:f>Data &amp; 2026!$B$1</c:f>"));
        assert!(actual.contains("<c:f>Old!$A$2</c:f>"));
        assert!(actual.contains("<c:f>Old!$B$2</c:f>"));
    }

    #[test]
    fn chart_series_marker_smooth_and_visibility_rewriter_changes_only_selected_attributes() {
        let mut edits = std::collections::HashMap::new();
        edits.insert(
            0,
            vm::ChartSeriesEdit {
                name: None,
                categories: None,
                values: None,
                marker_symbol: Some("diamond".to_string()),
                marker_size: Some(12),
                smooth: Some(true),
                invert_if_negative: Some(true),
                deleted: Some(true),
                category_cache: None,
                value_cache: None,
            },
        );
        let source = concat!(
            "<c:chart><c:plotArea>",
            "<c:ser><c:marker><c:symbol val=\"circle\"/><c:size val=\"6\"/></c:marker>",
            "<c:smooth val=\"0\"/>",
            "<c:invertIfNegative val=\"0\"/>",
            "<c:delete val=\"0\"/>",
            "<c:val><c:numRef><c:f>Sheet1!$A$1:$A$2</c:f></c:numRef></c:val></c:ser>",
            "</c:plotArea></c:chart>"
        );
        let actual = rewrite_chart_series_formulas(source, &edits).unwrap();
        assert!(actual.contains("<c:symbol val=\"diamond\"/>"));
        assert!(actual.contains("<c:size val=\"12\"/>"));
        assert!(actual.contains("<c:smooth val=\"1\"/>"));
        assert!(actual.contains("<c:invertIfNegative val=\"1\"/>"));
        assert!(actual.contains("<c:delete val=\"1\"/>"));
    }

    #[test]
    fn chart_series_marker_rewriter_rejects_missing_marker() {
        let mut edits = std::collections::HashMap::new();
        edits.insert(
            0,
            vm::ChartSeriesEdit {
                name: None,
                categories: None,
                values: None,
                marker_symbol: Some("diamond".to_string()),
                marker_size: None,
                smooth: None,
                invert_if_negative: None,
                deleted: None,
                category_cache: None,
                value_cache: None,
            },
        );
        assert!(rewrite_chart_series_formulas("<c:chart><c:ser/></c:chart>", &edits).is_err());
    }

    #[test]
    fn chart_series_rewriter_rejects_missing_series_or_reference() {
        let mut edits = std::collections::HashMap::new();
        edits.insert(
            2,
            vm::ChartSeriesEdit {
                name: None,
                categories: Some("Sheet1!$A$1".to_string()),
                values: None,
                marker_symbol: None,
                marker_size: None,
                smooth: None,
                invert_if_negative: None,
                deleted: None,
                category_cache: None,
                value_cache: None,
            },
        );
        assert!(
            rewrite_chart_series_formulas("<c:chart><c:ser></c:ser></c:chart>", &edits).is_err()
        );
    }

    #[test]
    fn chart_title_rewriter_changes_only_first_title_text_run() {
        let source = concat!(
            "<c:chart><c:title><c:tx><c:rich><a:p>",
            "<a:r><a:rPr lang=\"en-US\"/><a:t>Old &amp; title</a:t></a:r>",
            "<a:r><a:t>second run</a:t></a:r>",
            "</a:p></c:rich></c:tx></c:title>",
            "<c:plotArea><c:layout/></c:plotArea></c:chart>"
        );
        let actual = rewrite_chart_title(source, "New & title").unwrap();
        assert!(actual.contains("<a:t>New &amp; title</a:t>"));
        assert!(actual.contains("<a:t>second run</a:t>"));
        assert!(actual.contains("<c:plotArea><c:layout/></c:plotArea>"));
    }

    #[test]
    fn xml_escape_keeps_carriage_returns_and_noncharacters_readable() {
        // A raw CR would come back as LF from any XML parser; U+FFFE/U+FFFF
        // are not allowed in XML at all.
        assert_eq!(xml_escape("a\rb"), "a&#13;b");
        assert_eq!(xml_escape("a\u{FFFE}b\u{FFFF}"), "a_xFFFE_b_xFFFF_");
        assert_eq!(xml_escape("\u{1}_x0041_\t\n"), "_x0001__x005F_x0041_\t\n");
        assert_eq!(xml_escape("plain"), "plain");
        assert_eq!(
            reader::decode_xstring(&reader::xml_unescape(&xml_escape("x\ry\u{FFFF}_x0041_"))),
            "x\ry\u{FFFF}_x0041_"
        );
    }

    #[test]
    fn attribute_text_keeps_line_breaks_and_tabs() {
        assert_eq!(
            xml_attr_text_escape("line1\nline2\tx\r\"q\""),
            "line1&#10;line2&#9;x&#13;&quot;q&quot;"
        );
        assert_eq!(xml_attr_text_escape("plain"), "plain");
    }

    #[test]
    fn chart_title_rewriter_rejects_missing_text() {
        assert!(rewrite_chart_title("<c:chart><c:title/></c:chart>", "x").is_err());
    }

    #[test]
    fn chart_title_rewriter_adds_title_before_plot_area_when_missing() {
        let source = "<c:chart><c:plotArea><c:layout/></c:plotArea></c:chart>";
        let actual = rewrite_chart_title(source, "New & title").unwrap();
        assert!(actual.contains(
            "<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:pPr><a:defRPr/></a:pPr><a:r><a:t>New &amp; title</a:t>"
        ));
        assert!(actual.contains("</c:title><c:plotArea><c:layout/></c:plotArea>"));
        assert_eq!(actual.matches("<c:title>").count(), 1);
    }

    #[test]
    fn chart_title_renderer_escapes_text_and_uses_compatible_rich_text_shape() {
        let actual = render_chart_title("A < B & C > D");
        assert_eq!(
            actual,
            "<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:pPr><a:defRPr/></a:pPr><a:r><a:t>A &lt; B &amp; C &gt; D</a:t></a:r></a:p></c:rich></c:tx></c:title>"
        );
    }

    #[test]
    fn chart_numeric_cache_coerces_boolean_and_date_without_text() {
        assert_eq!(chart_numeric_cache_value(&Variant::Boolean(true)), "1");
        assert_eq!(chart_numeric_cache_value(&Variant::Boolean(false)), "0");
        assert_eq!(chart_numeric_cache_value(&Variant::Date(45351)), "45351");
        assert_eq!(chart_numeric_cache_value(&Variant::Str("text".into())), "");
    }

    #[test]
    fn chart_legend_position_rewriter_changes_only_val() {
        let source = concat!(
            "<c:chart><c:legend><c:legendPos val=\"r\"/>",
            "<c:layout/><c:overlay val=\"0\"/></c:legend>",
            "<c:plotArea/></c:chart>"
        );
        let actual = rewrite_chart_legend_position(source, "b").unwrap();
        assert!(actual.contains("<c:legendPos val=\"b\"/>"));
        assert!(actual.contains("<c:layout/><c:overlay val=\"0\"/>"));
        assert!(actual.contains("<c:plotArea/>"));
    }

    #[test]
    fn chart_legend_position_rewriter_adds_legend_before_plot_area_when_missing() {
        let actual = rewrite_chart_legend_position(
            "<c:chart><c:plotArea><c:layout/></c:plotArea></c:chart>",
            "b",
        )
        .unwrap();
        assert!(
            actual.contains("<c:legend><c:legendPos val=\"b\"/><c:layout/></c:legend><c:plotArea>")
        );
    }

    #[test]
    fn chart_style_rewriter_updates_or_adds_style_without_touching_chart() {
        let existing = r#"<c:chartSpace><c:style val="2"/><c:chart><c:plotArea/></c:chart><c:extLst><x:keep/></c:extLst></c:chartSpace>"#;
        let updated = rewrite_chart_style(existing, 47).unwrap();
        assert!(updated.contains("<c:style val=\"47\"/>"));
        assert!(
            updated.contains("<c:plotArea/>") && updated.contains("<c:extLst><x:keep/></c:extLst>")
        );

        let missing = r#"<c:chartSpace><c:chart><c:plotArea/></c:chart></c:chartSpace>"#;
        assert_eq!(
            rewrite_chart_style(missing, 1).unwrap(),
            r#"<c:chartSpace><c:style val="1"/><c:chart><c:plotArea/></c:chart></c:chartSpace>"#
        );
    }

    #[test]
    fn chart_style_rewriter_rejects_out_of_range_style() {
        assert!(rewrite_chart_style("<c:chartSpace/>", 0).is_err());
        assert!(rewrite_chart_style("<c:chartSpace/>", 49).is_err());
    }

    #[test]
    fn chart_axis_title_rewriter_changes_only_selected_axis_title() {
        let source = concat!(
            "<c:chart><c:plotArea>",
            "<c:catAx><c:axId val=\"1\"/><c:title><c:tx><c:rich><a:t>Category</a:t></c:rich></c:tx></c:title></c:catAx>",
            "<c:valAx><c:axId val=\"2\"/><c:title><c:tx><c:rich><a:t>Value</a:t></c:rich></c:tx></c:title></c:valAx>",
            "</c:plotArea><c:legend/></c:chart>"
        );
        let mut edits = std::collections::HashMap::new();
        edits.insert(1usize, "Amount & total".to_string());
        let actual = rewrite_chart_axis_titles(source, &edits).unwrap();
        assert!(actual.contains("<a:t>Category</a:t>"));
        assert!(actual.contains("<a:t>Amount &amp; total</a:t>"));
        assert!(actual.contains("<c:legend/>") && actual.contains("<c:axId val=\"2\"/>"));
    }

    #[test]
    fn chart_axis_title_rewriter_adds_missing_title_before_axis_tail() {
        let mut edits = std::collections::HashMap::new();
        edits.insert(0usize, "Axis & title".to_string());
        let actual = rewrite_chart_axis_titles(
            "<c:chart><c:plotArea><c:valAx><c:axId val=\"1\"/><c:crossAx val=\"2\"/></c:valAx></c:plotArea></c:chart>",
            &edits,
        )
        .unwrap();
        assert!(actual.contains("<c:title><c:tx><c:rich>") && actual.contains("Axis &amp; title"));
        assert!(
            actual.contains("</c:title><c:crossAx val=\"2\"/>")
                && actual.contains("<c:axId val=\"1\"/>")
        );
    }

    #[test]
    fn chart_legend_overlay_rewriter_updates_or_adds_flag() {
        let source = r#"<c:chart><c:legend><c:legendPos val="r"/><c:layout/></c:legend><c:plotArea/></c:chart>"#;
        let actual = rewrite_chart_legend_overlay(source, true).unwrap();
        assert!(actual.contains("<c:layout/><c:overlay val=\"1\"/></c:legend>"));
        let actual = rewrite_chart_legend_overlay(&actual, false).unwrap();
        assert!(
            actual.contains("<c:overlay val=\"0\"/>")
                && actual.contains("<c:legendPos val=\"r\"/>")
        );
    }

    fn dlbls_body(xml: &str) -> &str {
        let open = xml.find("<c:dLbls>").unwrap() + "<c:dLbls>".len();
        let close = xml.find("</c:dLbls>").unwrap();
        &xml[open..close]
    }

    #[test]
    fn chart_data_labels_rewriter_replaces_existing_show_value_child() {
        let source = r#"<c:chart><c:plotArea><c:dLbls><c:showLegendKey val="1"/><c:showVal val="0"/></c:dLbls></c:plotArea></c:chart>"#;
        let actual = rewrite_chart_data_labels_show_value(source, true).unwrap();
        assert_eq!(
            dlbls_body(&actual),
            r#"<c:showLegendKey val="1"/><c:showVal val="1"/>"#
        );
        let actual = rewrite_chart_data_labels_show_value(&actual, false).unwrap();
        assert_eq!(
            dlbls_body(&actual),
            r#"<c:showLegendKey val="1"/><c:showVal val="0"/>"#
        );
        // CT_DLbls has no attributes; the flag must never be written as one.
        assert!(actual.contains("<c:dLbls>"));
    }

    #[test]
    fn chart_data_labels_rewriter_inserts_missing_flags_in_schema_order() {
        let source = r#"<c:chart><c:dLbls><c:numFmt formatCode="0" sourceLinked="0"/><c:txPr/><c:showVal val="1"/><c:showLeaderLines val="0"/><c:extLst/></c:dLbls></c:chart>"#;
        let mut actual = source.to_string();
        for flag in [
            "showLegendKey",
            "showPercent",
            "showCatName",
            "showBubbleSize",
            "showSerName",
        ] {
            actual = rewrite_chart_data_labels_flag(&actual, flag, true).unwrap();
        }
        actual = rewrite_chart_data_labels_position(&actual, "outEnd").unwrap();
        actual = rewrite_chart_data_labels_separator(&actual, "; ").unwrap();
        assert_eq!(
            dlbls_body(&actual),
            concat!(
                r#"<c:numFmt formatCode="0" sourceLinked="0"/><c:txPr/>"#,
                r#"<c:dLblPos val="outEnd"/>"#,
                r#"<c:showLegendKey val="1"/><c:showVal val="1"/><c:showCatName val="1"/>"#,
                r#"<c:showSerName val="1"/><c:showPercent val="1"/><c:showBubbleSize val="1"/>"#,
                r#"<c:separator>; </c:separator><c:showLeaderLines val="0"/><c:extLst/>"#,
            )
        );
    }

    #[test]
    fn chart_data_labels_rewriter_leaves_per_point_labels_untouched() {
        let point =
            r#"<c:dLbl><c:idx val="2"/><c:showVal val="0"/><c:showCatName val="0"/></c:dLbl>"#;
        let source =
            format!(r#"<c:chart><c:dLbls>{point}<c:showVal val="0"/></c:dLbls></c:chart>"#);
        let actual = rewrite_chart_data_labels_show_value(&source, true).unwrap();
        assert_eq!(
            dlbls_body(&actual),
            format!(r#"{point}<c:showVal val="1"/>"#)
        );
        let actual = rewrite_chart_data_labels_flag(&actual, "showCatName", true).unwrap();
        assert_eq!(
            dlbls_body(&actual),
            format!(r#"{point}<c:showVal val="1"/><c:showCatName val="1"/>"#)
        );
    }

    #[test]
    fn chart_data_labels_rewriter_expands_self_closing_dlbls() {
        let actual =
            rewrite_chart_data_labels_show_value("<c:chart><c:dLbls/></c:chart>", true).unwrap();
        assert_eq!(
            actual,
            r#"<c:chart><c:dLbls><c:showVal val="1"/></c:dLbls></c:chart>"#
        );
    }

    #[test]
    fn chart_data_labels_rewriter_updates_or_adds_position() {
        let source =
            r#"<c:chart><c:dLbls><c:dLblPos val="inEnd"/><c:showVal val="1"/></c:dLbls></c:chart>"#;
        let actual = rewrite_chart_data_labels_position(source, "outEnd").unwrap();
        assert_eq!(
            dlbls_body(&actual),
            r#"<c:dLblPos val="outEnd"/><c:showVal val="1"/>"#
        );
        assert!(rewrite_chart_data_labels_position(source, "middle").is_err());
    }

    #[test]
    fn chart_data_labels_rewriter_rejects_missing_element() {
        assert!(
            rewrite_chart_data_labels_show_value("<c:chart><c:plotArea/></c:chart>", true).is_err()
        );
    }

    #[test]
    fn chart_data_labels_rewriter_updates_or_adds_number_format() {
        let source = r#"<c:chart><c:dLbls><c:numFmt formatCode="0.0" sourceLinked="1"/><c:showVal val="1"/></c:dLbls></c:chart>"#;
        let actual = rewrite_chart_data_labels_number_format(source, "0.00\"kg\"").unwrap();
        assert_eq!(
            dlbls_body(&actual),
            r#"<c:numFmt formatCode="0.00&quot;kg&quot;" sourceLinked="0"/><c:showVal val="1"/>"#
        );

        let source = r#"<c:chart><c:dLbls><c:showPercent val="1"/></c:dLbls></c:chart>"#;
        let actual = rewrite_chart_data_labels_number_format(source, "0.0%").unwrap();
        assert_eq!(
            dlbls_body(&actual),
            r#"<c:numFmt formatCode="0.0%" sourceLinked="0"/><c:showPercent val="1"/>"#
        );
        assert!(rewrite_chart_data_labels_number_format(source, "").is_err());
        assert!(rewrite_chart_data_labels_number_format(source, "bad\nformat").is_err());
    }

    #[test]
    fn chart_data_labels_rewriter_updates_or_adds_separator() {
        let source = r#"<c:chart><c:dLbls><c:showVal val="1"/><c:separator>, </c:separator><c:showLeaderLines val="1"/></c:dLbls></c:chart>"#;
        let actual = rewrite_chart_data_labels_separator(source, " | ").unwrap();
        assert_eq!(
            dlbls_body(&actual),
            r#"<c:showVal val="1"/><c:separator> | </c:separator><c:showLeaderLines val="1"/>"#
        );

        let source = r#"<c:chart><c:dLbls></c:dLbls></c:chart>"#;
        let actual = rewrite_chart_data_labels_separator(source, "&").unwrap();
        assert_eq!(dlbls_body(&actual), "<c:separator>&amp;</c:separator>");
        assert!(rewrite_chart_data_labels_separator(source, "").is_err());
    }

    #[test]
    fn chart_legend_overlay_rewriter_rejects_missing_legend() {
        assert!(rewrite_chart_legend_overlay("<c:chart><c:plotArea/></c:chart>", true).is_err());
    }

    #[test]
    fn drawing_anchor_rewriter_changes_only_selected_cell_markers() {
        let mut edits = std::collections::HashMap::new();
        edits.insert(
            0,
            vm::DrawingAnchorEdit {
                from_row: 2,
                from_col: 3,
                to_row: 10,
                to_col: 12,
            },
        );
        let source = concat!(
            "<xdr:wsDr>",
            "<xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>7</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>8</xdr:rowOff></xdr:from>",
            "<xdr:pic>first</xdr:pic><xdr:to><xdr:col>1</xdr:col><xdr:colOff>9</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>10</xdr:rowOff></xdr:to></xdr:twoCellAnchor>",
            "<xdr:twoCellAnchor editAs=\"oneCell\"><xdr:from><xdr:col>4</xdr:col><xdr:colOff>11</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>12</xdr:rowOff></xdr:from>",
            "<xdr:pic>second</xdr:pic><xdr:to><xdr:col>6</xdr:col><xdr:colOff>13</xdr:colOff><xdr:row>7</xdr:row><xdr:rowOff>14</xdr:rowOff></xdr:to></xdr:twoCellAnchor>",
            "</xdr:wsDr>"
        );
        let actual = rewrite_drawing_anchors(source, &edits).unwrap();
        assert!(actual.contains(
            "<xdr:from><xdr:col>2</xdr:col><xdr:colOff>7</xdr:colOff><xdr:row>1</xdr:row>"
        ));
        assert!(actual.contains(
            "<xdr:to><xdr:col>11</xdr:col><xdr:colOff>9</xdr:colOff><xdr:row>9</xdr:row>"
        ));
        assert!(actual.contains("<xdr:pic>first</xdr:pic>"));
        assert!(actual.contains("<xdr:col>4</xdr:col><xdr:colOff>11</xdr:colOff>"));
    }

    #[test]
    fn drawing_anchor_rewriter_rejects_one_cell_only_anchor() {
        let mut edits = std::collections::HashMap::new();
        edits.insert(
            0,
            vm::DrawingAnchorEdit {
                from_row: 1,
                from_col: 1,
                to_row: 2,
                to_col: 2,
            },
        );
        assert!(
            rewrite_drawing_anchors("<xdr:wsDr><xdr:oneCellAnchor/></xdr:wsDr>", &edits).is_err()
        );
    }

    #[test]
    fn drawing_shape_name_rewriter_escapes_name_and_preserves_shape() {
        let mut edits = std::collections::HashMap::new();
        edits.insert(0usize, "Chart & preview".to_string());
        let source = r#"<xdr:wsDr><xdr:twoCellAnchor><xdr:from/><xdr:to/><xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="Old"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>"#;
        let actual = rewrite_drawing_shape_attribute(source, &edits, "name").unwrap();
        assert!(actual.contains("name=\"Chart &amp; preview\""));
        assert!(actual.contains("<xdr:spPr/></xdr:sp>"));
        assert!(actual.contains("<xdr:from/><xdr:to/>"));
    }

    #[test]
    fn drawing_shape_name_rewriter_rejects_missing_cnvpr() {
        let mut edits = std::collections::HashMap::new();
        edits.insert(0usize, "Shape".to_string());
        assert!(
            rewrite_drawing_shape_attribute(
                "<xdr:wsDr><xdr:twoCellAnchor><xdr:sp/></xdr:twoCellAnchor></xdr:wsDr>",
                &edits,
                "name"
            )
            .is_err()
        );
    }

    #[test]
    fn drawing_shape_hidden_rewriter_adds_and_updates_flag() {
        let mut edits = std::collections::HashMap::new();
        edits.insert(0usize, "1".to_string());
        let source = r#"<xdr:wsDr><xdr:twoCellAnchor><xdr:from/><xdr:to/><xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="Shape"/></xdr:nvSpPr></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>"#;
        let actual = rewrite_drawing_shape_attribute(source, &edits, "hidden").unwrap();
        assert!(actual.contains("name=\"Shape\" hidden=\"1\""));

        edits.insert(0, "0".to_string());
        let actual = rewrite_drawing_shape_attribute(&actual, &edits, "hidden").unwrap();
        assert!(actual.contains("hidden=\"0\""));
        assert!(actual.contains("<xdr:from/><xdr:to/>") && actual.contains("<xdr:sp>"));
    }

    #[test]
    fn drawing_shape_rotation_rewriter_updates_only_selected_transform() {
        let mut edits = std::collections::HashMap::new();
        edits.insert(0usize, 45i32);
        let source = concat!(
            r#"<xdr:wsDr><xdr:twoCellAnchor><xdr:sp><xdr:spPr><a:xfrm rot="0"><a:off x="0" y="0"/></a:xfrm></xdr:spPr></xdr:sp></xdr:twoCellAnchor>"#,
            r#"<xdr:twoCellAnchor><xdr:sp><xdr:spPr><a:xfrm rot="1200000"><a:off x="1" y="1"/></a:xfrm></xdr:spPr></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>"#,
        );
        let actual = rewrite_drawing_shape_rotation(source, &edits).unwrap();
        assert!(actual.contains(r#"<a:xfrm rot="2700000">"#));
        assert!(actual.contains(r#"<a:xfrm rot="1200000">"#));
        assert!(actual.contains(r#"<a:off x="0" y="0"/>"#));
    }

    #[test]
    fn drawing_shape_rotation_rewriter_rejects_a_missing_transform() {
        let mut edits = std::collections::HashMap::new();
        edits.insert(0usize, 90i32);
        assert!(
            rewrite_drawing_shape_rotation(
                "<xdr:wsDr><xdr:twoCellAnchor><xdr:sp/></xdr:twoCellAnchor></xdr:wsDr>",
                &edits
            )
            .is_err()
        );
    }

    #[test]
    fn drawing_shape_flip_rewriter_updates_only_selected_transform() {
        let mut edits = std::collections::HashMap::new();
        edits.insert(0usize, (Some(true), Some(false)));
        let source = concat!(
            r#"<xdr:wsDr><xdr:twoCellAnchor><xdr:sp><xdr:spPr><a:xfrm rot="0" flipH="0"><a:off x="0" y="0"/></a:xfrm></xdr:spPr></xdr:sp></xdr:twoCellAnchor>"#,
            r#"<xdr:twoCellAnchor><xdr:sp><xdr:spPr><a:xfrm rot="1200000" flipV="1"><a:off x="1" y="1"/></a:xfrm></xdr:spPr></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>"#,
        );
        let actual = rewrite_drawing_shape_flip(source, &edits).unwrap();
        assert!(actual.contains(r#"<a:xfrm rot="0" flipH="1" flipV="0">"#));
        assert!(actual.contains(r#"<a:xfrm rot="1200000" flipV="1">"#));
        assert!(actual.contains(r#"<a:off x="0" y="0"/>"#));
    }

    #[test]
    fn drawing_shape_flip_rewriter_adds_missing_attributes() {
        let mut edits = std::collections::HashMap::new();
        edits.insert(0usize, (None, Some(true)));
        let source = r#"<xdr:wsDr><xdr:oneCellAnchor><xdr:sp><xdr:spPr><a:xfrm><a:off x="0" y="0"/></a:xfrm></xdr:spPr></xdr:sp></xdr:oneCellAnchor></xdr:wsDr>"#;
        let actual = rewrite_drawing_shape_flip(source, &edits).unwrap();
        assert!(actual.contains(r#"<a:xfrm flipV="1">"#));
        assert!(!actual.contains("flipH="));
    }

    #[test]
    fn drawing_shape_flip_rewriter_rejects_a_missing_transform() {
        let mut edits = std::collections::HashMap::new();
        edits.insert(0usize, (Some(false), None));
        assert!(
            rewrite_drawing_shape_flip(
                "<xdr:wsDr><xdr:absoluteAnchor><xdr:sp/></xdr:absoluteAnchor></xdr:wsDr>",
                &edits
            )
            .is_err()
        );
    }

    #[test]
    fn drawing_shape_geometry_rewriter_updates_only_selected_anchor() {
        let mut edits = std::collections::HashMap::new();
        edits.insert(1usize, "roundRect".to_string());
        let source = concat!(
            r#"<xdr:wsDr><xdr:twoCellAnchor><xdr:sp><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp></xdr:twoCellAnchor>"#,
            r#"<xdr:oneCellAnchor><xdr:sp><xdr:spPr><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp></xdr:oneCellAnchor></xdr:wsDr>"#,
        );
        let actual = rewrite_drawing_shape_geometry(source, &edits).unwrap();
        assert!(actual.contains(r#"<a:prstGeom prst="rect">"#));
        assert!(actual.contains(r#"<a:prstGeom prst="roundRect">"#));
        assert!(!actual.contains(r#"<a:prstGeom prst="ellipse">"#));
    }

    #[test]
    fn drawing_shape_geometry_rewriter_rejects_missing_geometry() {
        let mut edits = std::collections::HashMap::new();
        edits.insert(0usize, "rect".to_string());
        assert!(
            rewrite_drawing_shape_geometry(
                "<xdr:wsDr><xdr:twoCellAnchor><xdr:sp/></xdr:twoCellAnchor></xdr:wsDr>",
                &edits
            )
            .is_err()
        );
    }

    #[test]
    fn drawing_shape_fill_rewriter_updates_rgb_and_preserves_shape_content() {
        let mut edits = std::collections::HashMap::new();
        edits.insert(0usize, "FF112233".to_string());
        let source = r#"<xdr:wsDr><xdr:twoCellAnchor><xdr:sp><xdr:spPr><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:ln/></xdr:spPr><xdr:txBody>text</xdr:txBody></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>"#;
        let actual = rewrite_drawing_shape_fill(source, &edits).unwrap();
        assert!(actual.contains(r#"<a:srgbClr val="112233"/>"#));
        assert!(actual.contains("<a:ln/>") && actual.contains("<xdr:txBody>text</xdr:txBody>"));
    }

    #[test]
    fn drawing_shape_fill_rewriter_adds_a_solid_fill_when_missing() {
        let mut edits = std::collections::HashMap::new();
        edits.insert(0usize, "80112233".to_string());
        let source = r#"<xdr:wsDr><xdr:oneCellAnchor><xdr:sp><xdr:spPr><a:ln/></xdr:spPr></xdr:sp></xdr:oneCellAnchor></xdr:wsDr>"#;
        let actual = rewrite_drawing_shape_fill(source, &edits).unwrap();
        assert!(actual.contains(r#"<a:solidFill><a:srgbClr val="112233"/></a:solidFill>"#));
        assert!(actual.contains("<a:ln/>") && actual.contains("<xdr:spPr>"));
    }

    #[test]
    fn drawing_shape_line_rewriter_updates_only_existing_line_color() {
        let mut edits = std::collections::HashMap::new();
        edits.insert(0usize, "FF445566".to_string());
        let source = concat!(
            r#"<xdr:wsDr><xdr:twoCellAnchor><xdr:sp><xdr:spPr><a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></xdr:spPr></xdr:sp></xdr:twoCellAnchor>"#,
            r#"<xdr:twoCellAnchor><xdr:sp><xdr:spPr><a:ln><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln></xdr:spPr></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>"#,
        );
        let actual = rewrite_drawing_shape_line_color(source, &edits).unwrap();
        assert!(actual.contains(r#"<a:ln w="12700"><a:solidFill><a:srgbClr val="445566"/>"#));
        assert!(actual.contains(r#"<a:srgbClr val="FFFFFF"/>"#));
    }

    #[test]
    fn drawing_shape_line_width_rewriter_updates_only_selected_line() {
        let mut edits = std::collections::HashMap::new();
        edits.insert(0usize, 25400u32);
        let source = concat!(
            r#"<xdr:wsDr><xdr:twoCellAnchor><xdr:sp><xdr:spPr><a:ln w="12700"><a:solidFill/></a:ln></xdr:spPr></xdr:sp></xdr:twoCellAnchor>"#,
            r#"<xdr:twoCellAnchor><xdr:sp><xdr:spPr><a:ln w="38100"/></xdr:spPr></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>"#,
        );
        let actual = rewrite_drawing_shape_line_width(source, &edits).unwrap();
        assert!(actual.contains(r#"<a:ln w="25400"><a:solidFill/>"#));
        assert!(actual.contains(r#"<a:ln w="38100"/>"#));
    }

    #[test]
    fn drawing_shape_line_dash_rewriter_updates_only_selected_line() {
        let mut edits = std::collections::HashMap::new();
        edits.insert(0usize, "lgDashDot".to_string());
        let source = concat!(
            r#"<xdr:wsDr><xdr:twoCellAnchor><xdr:sp><xdr:spPr><a:ln><a:prstDash val="solid"/></a:ln></xdr:spPr></xdr:sp></xdr:twoCellAnchor>"#,
            r#"<xdr:twoCellAnchor><xdr:sp><xdr:spPr><a:ln><a:prstDash val="dot"/></a:ln></xdr:spPr></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>"#,
        );
        let actual = rewrite_drawing_shape_line_dash(source, &edits).unwrap();
        assert!(actual.contains(r#"<a:prstDash val="lgDashDot"/>"#));
        assert!(actual.contains(r#"<a:prstDash val="dot"/>"#));
    }

    #[test]
    fn drawing_shape_line_dash_edit_survives_xlsx_save() {
        use std::io::{Cursor, Read, Write};
        use zip::write::ZipWriter;

        let mut zip = ZipWriter::new(Cursor::new(Vec::<u8>::new()));
        let add = |zip: &mut ZipWriter<Cursor<Vec<u8>>>, name: &str, body: &str| {
            zip.start_file(name, zip::write::SimpleFileOptions::default())
                .unwrap();
            zip.write_all(body.as_bytes()).unwrap();
        };
        add(
            &mut zip,
            "[Content_Types].xml",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>"#,
        );
        add(
            &mut zip,
            "_rels/.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>"#,
        );
        add(
            &mut zip,
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        );
        add(
            &mut zip,
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        );
        add(
            &mut zip,
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData/><drawing r:id="rId1"/></worksheet>"#,
        );
        add(
            &mut zip,
            "xl/worksheets/_rels/sheet1.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>"#,
        );
        add(
            &mut zip,
            "xl/drawings/drawing1.xml",
            r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:row>0</xdr:row></xdr:from><xdr:sp><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:ln><a:prstDash val="solid"/></a:ln></xdr:spPr><xdr:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Old</a:t></a:r><a:r><a:rPr lang="en-US"/><a:t>Keep</a:t></a:r></a:p></xdr:txBody></xdr:sp><xdr:to><xdr:col>1</xdr:col><xdr:row>1</xdr:row></xdr:to></xdr:twoCellAnchor></xdr:wsDr>"#,
        );
        let directory = std::env::temp_dir().join(format!(
            "elixcee-line-dash-save-test-{}",
            std::process::id()
        ));
        std::fs::create_dir_all(&directory).unwrap();
        let source = directory.join("source.xlsx");
        let output = directory.join("output.xlsx");
        std::fs::write(&source, zip.finish().unwrap().into_inner()).unwrap();

        let mut vm = Vm::new();
        vm.load_workbook_file(source.to_str().unwrap()).unwrap();
        vm.set_drawing_shape_line_dash("xl/drawings/drawing1.xml", 0, "lgDashDot")
            .unwrap();
        vm.set_drawing_shape_geometry("xl/drawings/drawing1.xml", 0, "roundRect")
            .unwrap();
        vm.set_drawing_shape_text("xl/drawings/drawing1.xml", 0, "Updated & text")
            .unwrap();
        vm.set_drawing_shape_text_run("xl/drawings/drawing1.xml", 0, 1, "Second & text")
            .unwrap();
        save_workbook(&vm, output.to_str().unwrap()).unwrap();

        let file = std::fs::File::open(output).unwrap();
        let mut archive = zip::ZipArchive::new(file).unwrap();
        let mut drawing = String::new();
        archive
            .by_name("xl/drawings/drawing1.xml")
            .unwrap()
            .read_to_string(&mut drawing)
            .unwrap();
        assert!(drawing.contains(r#"<a:prstDash val="lgDashDot"/>"#));
        assert!(drawing.contains(r#"<a:prstGeom prst="roundRect">"#));
        assert!(drawing.contains("<a:t>Updated &amp; text</a:t>"));
        assert!(drawing.contains("<a:t>Second &amp; text</a:t>"));
        let _ = std::fs::remove_dir_all(directory);
    }

    #[test]
    fn drawing_shape_text_rewriter_escapes_first_run_and_preserves_other_runs() {
        let mut edits = std::collections::HashMap::new();
        edits.insert(0, "Updated & text".to_string());
        let source = concat!(
            "<xdr:wsDr><xdr:twoCellAnchor><xdr:sp><xdr:txBody>",
            "<a:p><a:r><a:t>Old</a:t></a:r><a:r><a:t>Keep</a:t></a:r></a:p>",
            "</xdr:txBody></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>"
        );
        let actual = rewrite_drawing_shape_text(source, &edits).unwrap();
        assert!(actual.contains("<a:t>Updated &amp; text</a:t>"));
        assert!(actual.contains("<a:t>Keep</a:t>"));
    }

    #[test]
    fn drawing_shape_text_run_rewriter_updates_selected_run_only() {
        let mut edits = std::collections::HashMap::new();
        edits.insert((0, 1), "Second & text".to_string());
        let source = concat!(
            "<xdr:wsDr><xdr:twoCellAnchor><xdr:sp><xdr:txBody>",
            "<a:p><a:r><a:t>First</a:t></a:r><a:r><a:t>Second</a:t></a:r>",
            "</xdr:txBody></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>"
        );
        let actual = rewrite_drawing_shape_text_runs(source, &edits).unwrap();
        assert!(actual.contains("<a:t>First</a:t>"));
        assert!(actual.contains("<a:t>Second &amp; text</a:t>"));
    }

    #[test]
    fn chart_series_cache_rewriter_preserves_formula_and_replaces_points() {
        let mut edits = std::collections::HashMap::new();
        edits.insert(
            0,
            vm::ChartSeriesEdit {
                name: None,
                categories: None,
                values: None,
                marker_symbol: None,
                marker_size: None,
                smooth: None,
                invert_if_negative: None,
                deleted: None,
                category_cache: Some(vec!["Jan & Feb".to_string(), "Mar".to_string()]),
                value_cache: Some(vec!["10".to_string(), "20.5".to_string()]),
            },
        );
        let source = concat!(
            "<c:chart><c:ser><c:cat><c:strRef><c:f>Sheet1!$A$1:$A$2</c:f>",
            "<c:strCache><c:pt idx=\"0\"><c:v>old</c:v></c:pt></c:strCache>",
            "</c:strRef></c:cat><c:val><c:numRef><c:f>Sheet1!$B$1:$B$2</c:f>",
            "<c:numCache><c:formatCode>General</c:formatCode><c:ptCount val=\"1\"/>",
            "<c:pt idx=\"0\"><c:v>1</c:v></c:pt></c:numCache></c:numRef>",
            "</c:val></c:ser></c:chart>"
        );
        let actual = rewrite_chart_series_caches(source, &edits).unwrap();
        assert!(actual.contains("<c:f>Sheet1!$A$1:$A$2</c:f>"));
        assert!(actual.contains("<c:ptCount val=\"2\"/>"));
        assert!(actual.contains("<c:v>Jan &amp; Feb</c:v>"));
        assert!(actual.contains("<c:v>20.5</c:v>"));
        assert!(actual.contains("<c:formatCode>General</c:formatCode>"));
    }

    #[test]
    fn chart_series_cache_rewriter_creates_missing_numeric_cache() {
        let mut edits = std::collections::HashMap::new();
        edits.insert(
            0,
            vm::ChartSeriesEdit {
                name: None,
                categories: None,
                values: None,
                marker_symbol: None,
                marker_size: None,
                smooth: None,
                invert_if_negative: None,
                deleted: None,
                category_cache: None,
                value_cache: Some(vec!["1".to_string()]),
            },
        );
        let actual = rewrite_chart_series_caches(
            "<c:chart><c:ser><c:val><c:numRef><c:f>A1</c:f></c:numRef></c:val></c:ser></c:chart>",
            &edits,
        )
        .unwrap();
        assert!(actual.contains(
            "<c:numCache><c:ptCount val=\"1\"/><c:pt idx=\"0\"><c:v>1</c:v></c:pt></c:numCache>"
        ));
        assert!(actual.contains("<c:f>A1</c:f>"));
    }

    #[test]
    fn chart_series_cache_rewriter_expands_empty_self_closing_cache() {
        let mut edits = std::collections::HashMap::new();
        edits.insert(
            0,
            vm::ChartSeriesEdit {
                name: None,
                categories: None,
                values: None,
                marker_symbol: None,
                marker_size: None,
                smooth: None,
                invert_if_negative: None,
                deleted: None,
                category_cache: None,
                value_cache: Some(vec!["3.5".to_string()]),
            },
        );
        let source = concat!(
            "<c:chart><c:ser><c:val><c:numRef><c:f>A1</c:f>",
            "<c:numCache formatCode=\"0.0\"/></c:numRef></c:val></c:ser></c:chart>"
        );
        let actual = rewrite_chart_series_caches(source, &edits).unwrap();
        assert!(actual.contains(
            "<c:numCache formatCode=\"0.0\"><c:ptCount val=\"1\"/><c:pt idx=\"0\"><c:v>3.5</c:v></c:pt></c:numCache>"
        ));
    }

    #[test]
    fn drawing_shape_name_rewriter_supports_all_anchor_kinds() {
        let mut edits = std::collections::HashMap::new();
        edits.insert(1usize, "Absolute & shape".to_string());
        let source = concat!(
            "<xdr:wsDr>",
            "<xdr:oneCellAnchor><xdr:pic><xdr:nvPicPr><xdr:cNvPr id=\"1\" name=\"One\"/></xdr:nvPicPr></xdr:pic></xdr:oneCellAnchor>",
            "<xdr:absoluteAnchor><xdr:sp><xdr:nvSpPr><xdr:cNvPr id=\"2\" name=\"Old\"/></xdr:nvSpPr></xdr:sp></xdr:absoluteAnchor>",
            "</xdr:wsDr>"
        );
        let actual = rewrite_drawing_shape_attribute(source, &edits, "name").unwrap();
        assert!(actual.contains("name=\"One\""));
        assert!(actual.contains("name=\"Absolute &amp; shape\""));
    }

    #[test]
    fn drawing_shape_description_rewriter_adds_optional_attribute() {
        let mut edits = std::collections::HashMap::new();
        edits.insert(0usize, "Accessible & clear".to_string());
        let source = r#"<xdr:wsDr><xdr:oneCellAnchor><xdr:sp><xdr:nvSpPr><xdr:cNvPr id="1" name="Shape"/></xdr:nvSpPr></xdr:sp></xdr:oneCellAnchor></xdr:wsDr>"#;
        let actual = rewrite_drawing_shape_attribute(source, &edits, "descr").unwrap();
        assert!(actual.contains("name=\"Shape\" descr=\"Accessible &amp; clear\""));
    }

    #[test]
    fn drawing_shape_title_rewriter_adds_optional_attribute() {
        let mut edits = std::collections::HashMap::new();
        edits.insert(0usize, "Preview & title".to_string());
        let source = r#"<xdr:wsDr><xdr:absoluteAnchor><xdr:sp><xdr:nvSpPr><xdr:cNvPr id="1" name="Shape"/></xdr:nvSpPr></xdr:sp></xdr:absoluteAnchor></xdr:wsDr>"#;
        let actual = rewrite_drawing_shape_attribute(source, &edits, "title").unwrap();
        assert!(actual.contains("title=\"Preview &amp; title\""));
        assert!(actual.contains("name=\"Shape\""));
    }

    #[test]
    fn pivot_cache_rewriter_changes_only_worksheet_source_sheet() {
        let mut renames = std::collections::HashMap::new();
        renames.insert("sheet1".to_string(), "Data & 2026".to_string());
        let source = r#"<pivotCacheDefinition><cacheSource><worksheetSource ref="A1:B2" sheet="Sheet1"/></cacheSource><extLst><x:note sheet="Sheet1"/></extLst></pivotCacheDefinition>"#;
        let actual = rewrite_pivot_cache_sheet_refs(source, &renames).unwrap();
        assert_eq!(
            actual,
            r#"<pivotCacheDefinition><cacheSource><worksheetSource ref="A1:B2" sheet="Data &amp; 2026"/></cacheSource><extLst><x:note sheet="Sheet1"/></extLst></pivotCacheDefinition>"#
        );
    }

    #[test]
    fn pivot_source_rewriter_changes_only_selected_source_attributes() {
        let edit = vm::PivotWorksheetSourceEdit {
            sheet: Some("Data & 2026".to_string()),
            reference: Some("A1:C3".to_string()),
            refresh_on_load: None,
            field_captions: std::collections::HashMap::new(),
        };
        let source = r#"<pivotCacheDefinition><cacheSource><worksheetSource ref="A1:B2" sheet="Sheet1"/></cacheSource><extLst><x:note sheet="Sheet1"/></extLst></pivotCacheDefinition>"#;
        let actual = rewrite_pivot_worksheet_source(source, &edit).unwrap();
        assert_eq!(
            actual,
            r#"<pivotCacheDefinition><cacheSource><worksheetSource ref="A1:C3" sheet="Data &amp; 2026"/></cacheSource><extLst><x:note sheet="Sheet1"/></extLst></pivotCacheDefinition>"#
        );
    }

    #[test]
    fn pivot_source_rewriter_rejects_missing_worksheet_source() {
        let edit = vm::PivotWorksheetSourceEdit {
            sheet: Some("Sheet1".to_string()),
            reference: None,
            refresh_on_load: None,
            field_captions: std::collections::HashMap::new(),
        };
        assert!(rewrite_pivot_worksheet_source("<cacheSource/>", &edit).is_err());
    }

    #[test]
    fn pivot_refresh_on_load_rewriter_updates_or_adds_root_attribute() {
        let source = r#"<pivotCacheDefinition cacheId="7"><cacheSource/></pivotCacheDefinition>"#;
        assert_eq!(
            rewrite_pivot_cache_refresh_on_load(source, true).unwrap(),
            r#"<pivotCacheDefinition cacheId="7" refreshOnLoad="1"><cacheSource/></pivotCacheDefinition>"#
        );
        let existing =
            r#"<pivotCacheDefinition refreshOnLoad="1"><cacheSource/></pivotCacheDefinition>"#;
        assert_eq!(
            rewrite_pivot_cache_refresh_on_load(existing, false).unwrap(),
            r#"<pivotCacheDefinition refreshOnLoad="0"><cacheSource/></pivotCacheDefinition>"#
        );
    }

    #[test]
    fn pivot_refresh_on_load_rewriter_rejects_missing_root() {
        assert!(rewrite_pivot_cache_refresh_on_load("<cacheSource/>", true).is_err());
    }

    #[test]
    fn pivot_cache_field_caption_rewriter_preserves_children() {
        let mut edits = std::collections::HashMap::new();
        edits.insert(1usize, "Amount & total".to_string());
        let source = r#"<pivotCacheDefinition><cacheFields count="2"><cacheField name="Region"><sharedItems/></cacheField><cacheField name="Amount"><sharedItems count="2"/></cacheField></cacheFields><extLst><x:keep/></extLst></pivotCacheDefinition>"#;
        let actual = rewrite_pivot_cache_field_captions(source, &edits).unwrap();
        assert!(actual.contains(
            "<cacheField name=\"Amount &amp; total\"><sharedItems count=\"2\"/></cacheField>"
        ));
        assert!(actual.contains("name=\"Region\""));
        assert!(actual.contains("<extLst><x:keep/></extLst>"));
    }

    #[test]
    fn pivot_cache_field_caption_rewriter_rejects_missing_field() {
        let mut edits = std::collections::HashMap::new();
        edits.insert(0usize, "Region".to_string());
        assert!(
            rewrite_pivot_cache_field_captions(
                "<pivotCacheDefinition><cacheFields/></pivotCacheDefinition>",
                &edits
            )
            .is_err()
        );
    }

    #[cfg(feature = "python")]
    #[test]
    fn pyvm_reuses_the_parsed_program_only_for_identical_source() {
        let source = "Sub Main()\n    Cells(1, 1).Value = 1\nEnd Sub\n";
        let replacement = "Sub Main()\n    Cells(1, 1).Value = 2\nEnd Sub\n";
        let mut vm = PyVm::new("skip", None).unwrap();

        vm.run(source, "Main", None).unwrap();
        assert_eq!(vm.program_parse_count, 1);

        vm.run(source, "Main", None).unwrap();
        assert_eq!(vm.program_parse_count, 1);

        vm.run(replacement, "Main", None).unwrap();
        assert_eq!(vm.program_parse_count, 2);
        assert_eq!(vm.inner.get_cell(1, 1), Variant::Integer(2));
    }

    #[cfg(feature = "python")]
    #[test]
    fn pyvm_exposes_a_stable_termination_class_without_changing_python_errors() {
        let mut vm = PyVm::new("skip", None).unwrap();
        assert_eq!(vm.last_termination_class(), None);

        vm.run(
            "Sub Main()\n    Cells(1, 1).Value = 7\nEnd Sub\n",
            "Main",
            None,
        )
        .unwrap();
        assert_eq!(vm.last_termination_class(), Some("success".to_owned()));

        let error = vm.run(
            "Sub Main()\n    Cells(1, 1).Value = missing\nEnd Sub\n",
            "Main",
            None,
        );
        assert!(error.is_err());
        assert_eq!(
            vm.last_termination_class(),
            Some("runtime_error".to_owned())
        );

        let syntax_error = vm.run("Sub Main(\n", "Main", None);
        assert!(syntax_error.is_err());
        assert_eq!(vm.last_termination_class(), Some("parse_error".to_owned()));
    }

    #[cfg(feature = "python")]
    #[test]
    fn pyvm_fork_isolates_workbook_state() {
        let mut original = PyVm::new("skip", None).unwrap();
        original.inner.cells_mut().insert(
            (1, 1),
            CellContent {
                formula: None,
                value: Variant::Integer(10),
            },
        );

        let mut fork = original.fork();
        fork.inner.cells_mut().insert(
            (1, 1),
            CellContent {
                formula: None,
                value: Variant::Integer(20),
            },
        );

        assert_eq!(original.inner.get_cell(1, 1), Variant::Integer(10));
        assert_eq!(fork.inner.get_cell(1, 1), Variant::Integer(20));
    }

    #[cfg(feature = "python")]
    #[test]
    fn pyvm_run_and_save_is_transactional_on_macro_failure() {
        let directory =
            std::env::temp_dir().join(format!("elixcee-pyvm-run-and-save-{}", std::process::id()));
        std::fs::create_dir_all(&directory).unwrap();
        let output = directory.join("output.xlsx");
        std::fs::write(&output, b"sentinel").unwrap();

        let mut vm = PyVm::new("skip", None).unwrap();
        let result = vm.run_and_save(
            "Sub Main()\n    Cells(1,1).Value = 99\n    Err.Raise 5\nEnd Sub\n",
            "Main",
            output.to_str().unwrap(),
            None,
        );

        assert!(result.is_err());
        assert_eq!(std::fs::read(&output).unwrap(), b"sentinel");
        assert_eq!(vm.inner.get_cell(1, 1), Variant::Empty);
        let _ = std::fs::remove_dir_all(directory);
    }

    #[cfg(feature = "python")]
    #[test]
    fn pyvm_run_and_save_cancellation_keeps_caller_and_destination_clean() {
        const CASES: usize = 100;
        let directory = std::env::temp_dir().join(format!(
            "elixcee-pyvm-run-and-save-cancel-{}",
            std::process::id()
        ));
        std::fs::create_dir_all(&directory).unwrap();
        let cancellation = std::sync::Arc::new(std::sync::atomic::AtomicBool::new(true));
        let mut vm = PyVm::new("skip", None).unwrap();
        vm.inner.set_cancellation(Some(cancellation));

        for case in 0..CASES {
            let output = directory.join(format!("output-{case}.xlsx"));
            let sentinel = format!("sentinel {case}");
            std::fs::write(&output, sentinel.as_bytes()).unwrap();
            let result = vm.run_and_save(
                "Sub Main()\n    Cells(1,1).Value = 99\nEnd Sub\n",
                "Main",
                output.to_str().unwrap(),
                None,
            );
            assert!(result.is_err(), "case={case} should be canceled");
            assert_eq!(
                std::fs::read(&output).unwrap(),
                sentinel.as_bytes(),
                "case={case}"
            );
            assert_eq!(vm.inner.get_cell(1, 1), Variant::Empty, "case={case}");
        }

        let mut independent = PyVm::new("skip", None).unwrap();
        independent
            .run(
                "Sub Main()\n    Cells(1,1).Value = 7\nEnd Sub\n",
                "Main",
                None,
            )
            .unwrap();
        assert_eq!(independent.inner.get_cell(1, 1), Variant::Integer(7));
        let _ = std::fs::remove_dir_all(directory);
    }

    #[test]
    // 3.14 is an arbitrary decimal test value for the save/load round trip, not π.
    #[allow(clippy::approx_constant)]
    fn test_save_workbook_roundtrip() {
        let mut vm = Vm::new();
        vm.cells_mut().insert(
            (1, 1),
            CellContent {
                formula: None,
                value: Variant::Integer(42),
            },
        );
        vm.cells_mut().insert(
            (2, 1),
            CellContent {
                formula: None,
                value: Variant::Str("hello".into()),
            },
        );
        vm.cells_mut().insert(
            (3, 1),
            CellContent {
                formula: None,
                value: Variant::Float(3.14),
            },
        );
        vm.cells_mut().insert(
            (4, 1),
            CellContent {
                formula: None,
                value: Variant::Boolean(true),
            },
        );

        let path = "/tmp/elixcee_test_roundtrip.xlsx";
        save_workbook_impl(&vm, path).expect("save should succeed");

        // Reload with calamine and verify
        let mut wb: Xlsx<_> = open_workbook(path).expect("open should succeed");
        let range = wb.worksheet_range("sheet1").expect("sheet1 should exist");
        let cells: Vec<_> = range.cells().collect();
        assert!(!cells.is_empty(), "saved file should have cells");
    }

    #[test]
    fn verified_save_requires_a_reader_roundtrip_before_publish() {
        let suffix = std::process::id();
        let path = std::env::temp_dir().join(format!("elixcee-verified-save-{suffix}.xlsx"));
        let mut vm = Vm::new();
        vm.cells_mut().insert(
            (1, 1),
            CellContent {
                formula: None,
                value: Variant::Str("verified".into()),
            },
        );

        save_workbook_verified_impl(&vm, path.to_str().unwrap()).unwrap();
        let mut verifier = Vm::new();
        verifier.load_workbook_file(path.to_str().unwrap()).unwrap();
        assert_eq!(verifier.get_cell(1, 1), Variant::Str("verified".into()));
        let _ = std::fs::remove_file(path);
    }

    #[test]
    fn canceled_save_does_not_publish_or_leave_a_temporary_output() {
        let suffix = std::process::id();
        let path = std::env::temp_dir().join(format!("elixcee-canceled-save-{suffix}.xlsx"));
        std::fs::write(&path, b"sentinel").unwrap();
        let cancellation = std::sync::Arc::new(std::sync::atomic::AtomicBool::new(true));
        let mut vm = Vm::new();
        vm.set_cancellation(Some(cancellation));

        let result = save_workbook_impl(&vm, path.to_str().unwrap());

        assert_eq!(
            result,
            Err("CANCELED: workbook save was canceled".to_string())
        );
        assert_eq!(std::fs::read(&path).unwrap(), b"sentinel");
        let temporary_prefix = format!(
            ".elixcee-canceled-save-{suffix}.xlsx.elixcee-tmp-{}-",
            std::process::id()
        );
        assert!(
            !std::fs::read_dir(std::env::temp_dir())
                .unwrap()
                .flatten()
                .any(|entry| entry
                    .file_name()
                    .to_string_lossy()
                    .starts_with(&temporary_prefix))
        );
        let _ = std::fs::remove_file(path);
    }

    #[test]
    fn cancellable_writer_stops_when_cancellation_arrives_during_a_write() {
        use std::io::Write;
        use std::sync::Arc;
        use std::sync::atomic::{AtomicBool, Ordering};

        struct FlipWriter {
            cancellation: Arc<AtomicBool>,
            bytes: Vec<u8>,
        }

        impl Write for FlipWriter {
            fn write(&mut self, bytes: &[u8]) -> std::io::Result<usize> {
                self.bytes.extend_from_slice(bytes);
                self.cancellation.store(true, Ordering::Relaxed);
                Ok(bytes.len())
            }

            fn flush(&mut self) -> std::io::Result<()> {
                Ok(())
            }
        }

        let cancellation = Arc::new(AtomicBool::new(false));
        let mut vm = Vm::new();
        vm.set_cancellation(Some(Arc::clone(&cancellation)));
        let mut writer = CancellableWriter {
            cancellation: vm.cancellation_flag(),
            inner: FlipWriter {
                cancellation,
                bytes: Vec::new(),
            },
        };

        let error = writer.write_all(b"worksheet fragment").unwrap_err();
        assert!(error.to_string().starts_with("CANCELED:"));
        assert_eq!(writer.inner.bytes, b"worksheet fragment");
    }

    #[cfg(unix)]
    #[test]
    fn save_workbook_rejects_symbolic_link_output_without_touching_target() {
        use std::os::unix::fs::symlink;

        let suffix = std::process::id();
        let target = std::env::temp_dir().join(format!("elixcee_symlink_target_{suffix}.xlsx"));
        let link = std::env::temp_dir().join(format!("elixcee_symlink_output_{suffix}.xlsx"));
        let _ = std::fs::remove_file(&link);
        std::fs::write(&target, b"sentinel").expect("write sentinel target");
        symlink(&target, &link).expect("create output symlink");

        let result = save_workbook_impl(&Vm::new(), link.to_str().unwrap());

        assert_eq!(
            result,
            Err("refusing to overwrite a symbolic-link output path".to_string())
        );
        assert_eq!(
            std::fs::read(&target).expect("read sentinel target"),
            b"sentinel"
        );
        let _ = std::fs::remove_file(&link);
        let _ = std::fs::remove_file(&target);
    }

    #[cfg(unix)]
    #[test]
    fn save_workbook_rejects_symbolic_link_parent_without_touching_target() {
        use std::os::unix::fs::symlink;

        let suffix = std::process::id();
        let real_dir = std::env::temp_dir().join(format!("elixcee_real_output_dir_{suffix}"));
        let linked_dir = std::env::temp_dir().join(format!("elixcee_linked_output_dir_{suffix}"));
        let target = real_dir.join("output.xlsx");
        let link = linked_dir.join("output.xlsx");
        let _ = std::fs::remove_file(&link);
        let _ = std::fs::remove_file(&target);
        let _ = std::fs::remove_dir(&linked_dir);
        let _ = std::fs::remove_dir(&real_dir);
        std::fs::create_dir(&real_dir).expect("create real output directory");
        std::fs::write(&target, b"sentinel").expect("write sentinel target");
        symlink(&real_dir, &linked_dir).expect("create output directory symlink");

        let result = save_workbook_impl(&Vm::new(), link.to_str().unwrap());

        assert_eq!(
            result,
            Err("refusing to overwrite a symbolic-link output path".to_string())
        );
        assert_eq!(
            std::fs::read(&target).expect("read sentinel target"),
            b"sentinel"
        );
        let _ = std::fs::remove_file(&link);
        let _ = std::fs::remove_file(&target);
        let _ = std::fs::remove_dir(&linked_dir);
        let _ = std::fs::remove_dir(&real_dir);
    }

    #[test]
    fn atomic_output_replaces_existing_file_without_leaving_temp_artifact() {
        let path =
            std::env::temp_dir().join(format!("elixcee_atomic_output_{}.xlsx", std::process::id()));
        std::fs::write(&path, b"old").expect("write old output");

        write_output_atomically(path.to_str().unwrap(), b"new").expect("publish output");

        assert_eq!(std::fs::read(&path).expect("read new output"), b"new");
        let prefix = format!(
            ".elixcee_atomic_output_{}.xlsx.elixcee-tmp-",
            std::process::id()
        );
        let leftovers = std::fs::read_dir(path.parent().unwrap())
            .expect("read temp directory")
            .filter_map(Result::ok)
            .filter(|entry| entry.file_name().to_string_lossy().starts_with(&prefix))
            .count();
        assert_eq!(
            leftovers, 0,
            "atomic publish must clean temporary artifacts"
        );
        let _ = std::fs::remove_file(&path);
    }

    #[cfg(unix)]
    #[test]
    fn atomic_output_preserves_permissions_and_rejects_read_only_files() {
        use std::os::unix::fs::PermissionsExt;

        let path = std::env::temp_dir().join(format!(
            "elixcee_atomic_permissions_{}.xlsx",
            std::process::id()
        ));
        std::fs::write(&path, b"old").expect("write old output");
        let mut permissions = std::fs::metadata(&path)
            .expect("read output metadata")
            .permissions();
        permissions.set_mode(0o640);
        std::fs::set_permissions(&path, permissions).expect("set output permissions");

        write_output_atomically(path.to_str().unwrap(), b"new").expect("publish output");

        let mode = std::fs::metadata(&path)
            .expect("read published metadata")
            .permissions()
            .mode()
            & 0o777;
        assert_eq!(
            mode, 0o640,
            "atomic publish must preserve output permissions"
        );
        assert_eq!(std::fs::read(&path).expect("read published output"), b"new");

        let mut readonly = std::fs::metadata(&path)
            .expect("read published metadata")
            .permissions();
        readonly.set_readonly(true);
        std::fs::set_permissions(&path, readonly).expect("make output read-only");
        let result = write_output_atomically(path.to_str().unwrap(), b"blocked");
        assert_eq!(
            result,
            Err("refusing to overwrite a read-only output path".to_string())
        );
        assert_eq!(std::fs::read(&path).expect("read protected output"), b"new");
        let _ = std::fs::remove_file(&path);
    }

    #[test]
    fn save_workbook_rejects_unsupported_output_extension() {
        let path = std::env::temp_dir().join(format!(
            "elixcee_unsupported_output_{}.txt",
            std::process::id()
        ));
        let _ = std::fs::remove_file(&path);

        let result = save_workbook_impl(&Vm::new(), path.to_str().unwrap());

        assert_eq!(
            result,
            Err("unsupported output extension; use .xlsx, .xlsm, or .ods".to_string())
        );
        assert!(!path.exists(), "unsupported output must not create a file");
    }

    #[test]
    fn rewrite_defined_names_xml_rewrites_only_the_renamed_qualifier() {
        let xml = concat!(
            "<definedNames>",
            "<definedName name=\"MyRange\">Sheet1!$A$1:$A$3</definedName>",
            "<definedName name=\"Other\">Sheet2!$B$1</definedName>",
            "</definedNames>",
        );
        let renames: std::collections::HashMap<String, String> =
            [("sheet1".to_string(), "Renamed".to_string())]
                .into_iter()
                .collect();
        let out = rewrite_defined_names_xml(xml, &renames).unwrap();
        assert!(out.contains("<definedName name=\"MyRange\">Renamed!$A$1:$A$3</definedName>"));
        assert!(out.contains("<definedName name=\"Other\">Sheet2!$B$1</definedName>"));
    }

    #[test]
    fn rewrite_defined_names_xml_preserves_print_titles_full_row_and_column() {
        let xml = concat!(
            "<definedNames>",
            "<definedName name=\"_xlnm.Print_Titles\" localSheetId=\"0\">",
            "Sheet1!$1:$3,Sheet1!$A:$A</definedName>",
            "</definedNames>",
        );
        let renames: std::collections::HashMap<String, String> =
            [("sheet1".to_string(), "Data".to_string())]
                .into_iter()
                .collect();
        let out = rewrite_defined_names_xml(xml, &renames).unwrap();
        assert!(out.contains("Data!$1:$3,Data!$A:$A"));
    }

    #[test]
    fn rewrite_defined_names_xml_unescapes_and_reescapes_a_formula_value() {
        // Raw wire form of a value containing `&` -- must be unescaped before
        // `formula::rewrite_defined_name_for_renames` sees it (a literal "&amp;" isn't
        // valid formula syntax) and re-escaped in the rewritten result.
        let xml = concat!(
            "<definedNames>",
            "<definedName name=\"X\">Sheet1!$A$1 &amp; \"text\"</definedName>",
            "</definedNames>",
        );
        let renames: std::collections::HashMap<String, String> =
            [("sheet1".to_string(), "Renamed".to_string())]
                .into_iter()
                .collect();
        let out = rewrite_defined_names_xml(xml, &renames).unwrap();
        assert!(out.contains("Renamed!$A$1 &amp; &quot;text&quot;"));
    }

    #[test]
    fn rewrite_defined_names_xml_drops_only_the_unconfirmable_name() {
        let xml = concat!(
            "<definedNames>",
            "<definedName name=\"Dynamic\">SUM([1]Sheet1!$A$1)</definedName>",
            "<definedName name=\"Plain\">Sheet1!$B$1</definedName>",
            "</definedNames>",
        );
        let renames: std::collections::HashMap<String, String> =
            [("sheet1".to_string(), "Renamed".to_string())]
                .into_iter()
                .collect();
        let out = rewrite_defined_names_xml(xml, &renames).unwrap();
        assert!(!out.contains("Dynamic"));
        assert!(out.contains("<definedName name=\"Plain\">Renamed!$B$1</definedName>"));
    }

    #[test]
    fn remap_defined_names_follows_sheet_moves_deletes_and_row_inserts() {
        let xml = concat!(
            "<definedNames>",
            r#"<definedName name="Total">Data!$A$1:$A$2</definedName>"#,
            r#"<definedName name="_xlnm.Print_Area" localSheetId="1">Data!$A$1:$B$2</definedName>"#,
            r#"<definedName name="_xlnm.Print_Titles" localSheetId="1">Data!$1:$1</definedName>"#,
            r#"<definedName name="Local" localSheetId="0">Gone!$A$1</definedName>"#,
            r#"<definedName name="ToGone">Gone!$B$2</definedName>"#,
            "</definedNames>"
        );
        // Source tabs: Gone, Data. Now: New, Data (Gone deleted, New inserted first).
        let source_keys = vec!["gone".to_string(), "data".to_string()];
        let positions: std::collections::HashMap<&str, usize> =
            [("new", 0), ("data", 1)].into_iter().collect();
        let edits = vec![(
            "data".to_string(),
            formula::RefAxis::Row,
            formula::StructuralEdit::insert(formula::RefAxis::Row, 1, 2),
        )];
        let out =
            remap_defined_names_xml(xml, &source_keys, &positions, &["gone"], &edits).unwrap();
        assert_eq!(
            out,
            concat!(
                "<definedNames>",
                r#"<definedName name="Total">Data!$A$3:$A$4</definedName>"#,
                r#"<definedName name="_xlnm.Print_Area" localSheetId="1">Data!$A$3:$B$4</definedName>"#,
                r#"<definedName name="_xlnm.Print_Titles" localSheetId="1">Data!$3:$3</definedName>"#,
                r#"<definedName name="ToGone">#REF!</definedName>"#,
                "</definedNames>"
            )
        );
        // Deleting the only print-title row removes the name instead of
        // writing a `#REF!` print title.
        let edits = vec![(
            "data".to_string(),
            formula::RefAxis::Row,
            formula::StructuralEdit::Delete { at: 1, count: 1 },
        )];
        let out = remap_defined_names_xml(xml, &source_keys, &positions, &[], &edits).unwrap();
        assert!(!out.contains("Print_Titles"));
        assert!(out.contains(r#"localSheetId="1">Data!$A$1:$B$1<"#));
    }

    #[test]
    fn rewrite_defined_names_xml_returns_none_when_every_name_is_dropped() {
        let xml = concat!(
            "<definedNames>",
            "<definedName name=\"Dynamic\">SUM([1]Sheet1!$A$1)</definedName>",
            "</definedNames>",
        );
        let renames: std::collections::HashMap<String, String> =
            [("sheet1".to_string(), "Renamed".to_string())]
                .into_iter()
                .collect();
        assert_eq!(rewrite_defined_names_xml(xml, &renames), None);
    }

    #[test]
    fn freeze_panes_widths_and_heights_set_through_the_api_survive_a_save_and_reload() {
        let mut vm = Vm::new();
        vm.cells_mut().insert(
            (1, 1),
            CellContent {
                formula: None,
                value: Variant::Str("header".into()),
            },
        );
        vm.set_freeze_panes_on_sheet("sheet1", Some((2, 2)));
        vm.set_column_width_on_sheet("sheet1", 1, 3, Some(20.0));
        vm.set_column_width_on_sheet("sheet1", 2, 2, Some(8.0));
        vm.set_row_height_on_sheet("sheet1", 1, Some(30.0));
        // A hidden column inside the width range must not create overlapping
        // <col> elements.
        vm.set_column_hidden_on_sheet("sheet1", 3, true);

        let path = "/tmp/elixcee_test_freeze_width_height_api.xlsx";
        save_workbook_impl(&vm, path).expect("save should succeed");
        let sheet_xml = String::from_utf8(
            reader::read_raw_zip_entry_if_present(path, "xl/worksheets/sheet1.xml")
                .unwrap()
                .unwrap(),
        )
        .unwrap();
        assert!(sheet_xml.contains(
            "<pane xSplit=\"1\" ySplit=\"1\" topLeftCell=\"B2\" activePane=\"bottomRight\" state=\"frozen\"/>"
        ));
        assert!(sheet_xml.contains("<col min=\"1\" max=\"1\" customWidth=\"1\" width=\"20\"/>"));
        assert!(sheet_xml.contains("<col min=\"2\" max=\"2\" customWidth=\"1\" width=\"8\"/>"));
        assert!(
            sheet_xml
                .contains("<col min=\"3\" max=\"3\" customWidth=\"1\" width=\"20\" hidden=\"1\"/>")
        );

        let mut reloaded = Vm::new();
        reloaded.load_workbook_file(path).expect("reload");
        let key = reloaded.resolve_sheet_key(None).unwrap();
        assert_eq!(reloaded.freeze_panes_on_sheet(&key).unwrap(), Some((2, 2)));
        assert_eq!(reloaded.column_width_on_sheet(&key, 1), Some(20.0));
        assert_eq!(reloaded.column_width_on_sheet(&key, 2), Some(8.0));
        assert_eq!(reloaded.column_width_on_sheet(&key, 3), Some(20.0));
        assert_eq!(reloaded.row_height_on_sheet(&key, 1), Some(30.0));

        // Unfreezing a loaded frozen sheet removes the pane on the next save.
        reloaded.set_freeze_panes_on_sheet(&key, None);
        reloaded.set_column_width_on_sheet(&key, 1, 3, None);
        let path2 = "/tmp/elixcee_test_freeze_width_height_api_2.xlsx";
        save_workbook_impl(&reloaded, path2).expect("second save");
        let sheet_xml = String::from_utf8(
            reader::read_raw_zip_entry_if_present(path2, "xl/worksheets/sheet1.xml")
                .unwrap()
                .unwrap(),
        )
        .unwrap();
        assert!(!sheet_xml.contains("<pane"));
        assert!(!sheet_xml.contains("customWidth"));
        let mut again = Vm::new();
        again.load_workbook_file(path2).expect("reload 2");
        assert_eq!(again.freeze_panes_on_sheet(&key).unwrap(), None);
        let _ = std::fs::remove_file(path);
        let _ = std::fs::remove_file(path2);
    }

    #[test]
    fn notes_set_through_the_api_create_parts_and_merge_into_existing_ones() {
        let read_part = |path: &str, part: &str| {
            String::from_utf8(
                reader::read_raw_zip_entry_if_present(path, part)
                    .unwrap()
                    .unwrap(),
            )
            .unwrap()
        };
        let note = |text: &str, author: &str| {
            Some(vm::CommentSpec {
                text: text.to_string(),
                author: author.to_string(),
            })
        };
        let mut vm = Vm::new();
        vm.set_comment_on_sheet("sheet1", 2, 2, note("a < b & c", "kent"));
        vm.set_comment_on_sheet("sheet1", 3, 3, note("second", "bob"));
        let path = "/tmp/elixcee_test_notes_api.xlsx";
        save_workbook_impl(&vm, path).expect("save");
        let sheet = read_part(path, "xl/worksheets/sheet1.xml");
        let rels = read_part(path, "xl/worksheets/_rels/sheet1.xml.rels");
        let comments = read_part(path, "xl/comments1.xml");
        let vml = read_part(path, "xl/drawings/vmlDrawing1.vml");
        let types = read_part(path, "[Content_Types].xml");
        assert!(sheet.contains("<legacyDrawing"), "{sheet}");
        assert!(rels.contains("relationships/comments\" Target=\"../comments1.xml\""));
        assert!(rels.contains("Target=\"../drawings/vmlDrawing1.vml\""));
        assert!(comments.contains("<author>kent</author><author>bob</author>"));
        assert!(comments.contains("a &lt; b &amp; c"));
        assert_eq!(vml.matches("ObjectType=\"Note\"").count(), 2);
        assert!(types.contains("/xl/comments1.xml"));
        assert!(types.contains("vmlDrawing"));

        let mut reloaded = Vm::new();
        reloaded.load_workbook_file(path).expect("reload");
        let key = reloaded.resolve_sheet_key(None).unwrap();
        assert_eq!(
            reloaded.comment_on_sheet(&key, 2, 2).unwrap().text,
            "a < b & c"
        );
        reloaded.set_comment_on_sheet(&key, 3, 3, None);
        reloaded.set_comment_on_sheet(&key, 5, 1, note("added", "carol"));
        let path2 = "/tmp/elixcee_test_notes_api_2.xlsx";
        save_workbook_impl(&reloaded, path2).expect("second save");
        let comments = read_part(path2, "xl/comments1.xml");
        let vml = read_part(path2, "xl/drawings/vmlDrawing1.vml");
        assert!(!comments.contains("second"), "{comments}");
        assert!(comments.contains("ref=\"B2\""), "{comments}");
        assert!(comments.contains("<author>carol</author>"), "{comments}");
        assert!(
            vml.contains("<x:Row>4</x:Row><x:Column>0</x:Column>"),
            "{vml}"
        );
        assert!(!vml.contains("<x:Row>2</x:Row>"), "{vml}");
        let mut third = Vm::new();
        third.load_workbook_file(path2).expect("third load");
        let key = third.resolve_sheet_key(None).unwrap();
        let cells: Vec<_> = third
            .comments_on_sheet(&key)
            .into_iter()
            .map(|(pos, n)| (pos, n.author))
            .collect();
        assert_eq!(
            cells,
            vec![((2, 2), "kent".to_string()), ((5, 1), "carol".to_string())]
        );
    }

    #[test]
    fn conditional_formats_added_through_the_api_get_dxfs_and_priorities() {
        let read_part = |path: &str, part: &str| {
            String::from_utf8(
                reader::read_raw_zip_entry_if_present(path, part)
                    .unwrap()
                    .unwrap(),
            )
            .unwrap()
        };
        let mut vm = Vm::new();
        let style = reader::ConditionalFormatStyle {
            bold: true,
            italic: false,
            underline: false,
            font_color: None,
            fill_color: Some("FFFFC7CE".into()),
        };
        vm.add_conditional_format_on_sheet(
            "sheet1",
            vm::ConditionalFormatRule {
                sqref: vec![((1, 1), (10, 1))],
                kind: vm::ConditionalFormatKind::CellIs {
                    operator: "greaterThan".into(),
                    formula1: "5".into(),
                    formula2: None,
                },
                style: Some(style.clone()),
                stop_if_true: false,
            },
        );
        vm.add_conditional_format_on_sheet(
            "sheet1",
            vm::ConditionalFormatRule {
                sqref: vec![((2, 2), (4, 2))],
                kind: vm::ConditionalFormatKind::ColorScale {
                    colors: vec!["FFFF0000".into(), "FF00FF00".into()],
                },
                style: None,
                stop_if_true: false,
            },
        );
        let path = "/tmp/elixcee_test_cf_api.xlsx";
        save_workbook_impl(&vm, path).expect("save");
        let sheet = read_part(path, "xl/worksheets/sheet1.xml");
        let styles = read_part(path, "xl/styles.xml");
        assert!(sheet.contains("<conditionalFormatting sqref=\"A1:A10\"><cfRule type=\"cellIs\" dxfId=\"0\" priority=\"1\" operator=\"greaterThan\"><formula>5</formula></cfRule>"), "{sheet}");
        assert!(
            sheet.contains(
                "<conditionalFormatting sqref=\"B2:B4\"><cfRule type=\"colorScale\" priority=\"2\">"
            ),
            "{sheet}"
        );
        assert!(styles.contains("<dxfs count=\"1\"><dxf><font><b/></font><fill><patternFill><bgColor rgb=\"FFFFC7CE\"/></patternFill></fill></dxf></dxfs>"), "{styles}");

        // Reload and add one more: the first rule is kept verbatim, the new
        // one gets the next dxfId and priority.
        let mut reloaded = Vm::new();
        reloaded.load_workbook_file(path).expect("reload");
        let key = reloaded.resolve_sheet_key(None).unwrap();
        reloaded.add_conditional_format_on_sheet(
            &key,
            vm::ConditionalFormatRule {
                sqref: vec![((1, 3), (1, 3))],
                kind: vm::ConditionalFormatKind::Text {
                    rule_type: "beginsWith".into(),
                    text: "ab".into(),
                },
                style: Some(style),
                stop_if_true: true,
            },
        );
        let path2 = "/tmp/elixcee_test_cf_api_2.xlsx";
        save_workbook_impl(&reloaded, path2).expect("second save");
        let sheet = read_part(path2, "xl/worksheets/sheet1.xml");
        let styles = read_part(path2, "xl/styles.xml");
        assert!(sheet.contains("dxfId=\"0\" priority=\"1\""), "{sheet}");
        assert!(sheet.contains("<cfRule type=\"beginsWith\" dxfId=\"1\" priority=\"3\" stopIfTrue=\"1\" operator=\"beginsWith\" text=\"ab\"><formula>LEFT(C1,LEN(&quot;ab&quot;))=&quot;ab&quot;</formula>"), "{sheet}");
        assert!(styles.contains("<dxfs count=\"2\">"), "{styles}");

        reloaded.clear_conditional_formats_on_sheet(&key);
        let path3 = "/tmp/elixcee_test_cf_api_3.xlsx";
        save_workbook_impl(&reloaded, path3).expect("third save");
        assert!(!read_part(path3, "xl/worksheets/sheet1.xml").contains("conditionalFormatting"));
    }

    #[test]
    fn append_dxfs_handles_existing_self_closed_and_missing_blocks() {
        let (xml, base) = append_dxfs(
            "<styleSheet><cellXfs/><dxfs count=\"1\"><dxf/></dxfs></styleSheet>",
            &["<dxf><font><b/></font></dxf>".to_string()],
        )
        .unwrap();
        assert_eq!(base, 1);
        assert!(
            xml.contains("<dxfs count=\"2\"><dxf/><dxf><font><b/></font></dxf></dxfs>"),
            "{xml}"
        );
        let (xml, base) = append_dxfs(
            "<styleSheet><dxfs count=\"0\"/></styleSheet>",
            &["<dxf/>".into()],
        )
        .unwrap();
        assert_eq!(base, 0);
        assert!(xml.contains("<dxfs count=\"1\"><dxf/></dxfs>"), "{xml}");
        let (xml, _) = append_dxfs(
            "<styleSheet><cellXfs><xf/></cellXfs><tableStyles/></styleSheet>",
            &["<dxf/>".into()],
        )
        .unwrap();
        assert!(
            xml.contains("</cellXfs><dxfs count=\"1\"><dxf/></dxfs><tableStyles/>"),
            "{xml}"
        );
    }

    #[test]
    fn merge_vml_drawing_reuses_the_source_prefixes_and_ids() {
        let source = concat!(
            "<xml xmlns:ns0=\"urn:schemas-microsoft-com:office:office\" ",
            "xmlns:ns1=\"urn:schemas-microsoft-com:vml\" ",
            "xmlns:ns2=\"urn:schemas-microsoft-com:office:excel\">",
            "<ns1:shapetype id=\"_x0000_t202\"/>",
            "<ns1:shape id=\"_x0000_s1030\"><ns2:ClientData ObjectType=\"Note\">",
            "<ns2:Row>0</ns2:Row><ns2:Column>0</ns2:Column></ns2:ClientData></ns1:shape>",
            "<ns1:shape id=\"_x0000_s1031\"><ns2:ClientData ObjectType=\"Button\">",
            "<ns2:Row>1</ns2:Row><ns2:Column>1</ns2:Column></ns2:ClientData></ns1:shape></xml>"
        );
        let note = vm::CommentSpec {
            text: "x".into(),
            author: String::new(),
        };
        // Replace A1's note; the form-control button at B2 must survive even if
        // B2 is edited, since it isn't a note.
        let merged = merge_vml_drawing(source, &[((1, 1), Some(&note)), ((2, 2), None)]);
        assert!(!merged.contains("_x0000_s1030"), "{merged}");
        assert!(merged.contains("ObjectType=\"Button\""), "{merged}");
        assert!(
            merged.contains("<ns1:shape id=\"_x0000_s1032\""),
            "{merged}"
        );
        assert!(merged.contains("<ns2:Row>0</ns2:Row>"), "{merged}");
        assert!(!merged.contains("<v:"), "{merged}");
        assert_eq!(merged.matches("id=\"_x0000_t202\"").count(), 1, "{merged}");
    }

    #[test]
    fn merge_comments_xml_keeps_untouched_notes_verbatim() {
        let source = concat!(
            "<comments xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">",
            "<authors><author>a&amp;b</author></authors><commentList>",
            "<comment ref=\"A1\" authorId=\"0\"><text><r><rPr><b/></rPr><t>bold</t></r></text></comment>",
            "<comment ref=\"B1\" authorId=\"0\"><text><t>old</t></text></comment>",
            "</commentList></comments>"
        );
        let note = vm::CommentSpec {
            text: "new".into(),
            author: "a&b".into(),
        };
        let merged = merge_comments_xml(source, &[((1, 2), Some(&note))]).unwrap();
        assert!(
            merged.contains("<r><rPr><b/></rPr><t>bold</t></r>"),
            "{merged}"
        );
        assert!(!merged.contains("<t>old</t>"), "{merged}");
        assert!(merged.contains("ref=\"B1\" authorId=\"0\""), "{merged}");
        assert_eq!(merged.matches("<author>").count(), 1, "{merged}");
        let empty = "<comments><authors/><commentList/></comments>";
        let merged = merge_comments_xml(empty, &[((1, 1), Some(&note))]).unwrap();
        assert!(
            merged.contains("<authors><author>a&amp;b</author></authors>"),
            "{merged}"
        );
        assert!(
            merged.contains("<commentList><comment ref=\"A1\""),
            "{merged}"
        );
    }

    #[test]
    fn hyperlinks_set_through_the_api_are_written_with_relationships_and_survive_edits() {
        let read_part = |path: &str, part: &str| {
            String::from_utf8(
                reader::read_raw_zip_entry_if_present(path, part)
                    .unwrap()
                    .unwrap(),
            )
            .unwrap()
        };
        let mut vm = Vm::new();
        for col in 1..=3 {
            vm.cells_mut().insert(
                (1, col),
                CellContent {
                    formula: None,
                    value: Variant::Str(format!("link{col}").into()),
                },
            );
        }
        let url = |u: &str| vm::HyperlinkSpec {
            target: vm::HyperlinkTarget::Url(u.to_string()),
            tooltip: None,
            display: None,
        };
        vm.set_hyperlink_on_sheet("sheet1", 1, 1, Some(url("https://example.com/?a=1&b=2")));
        vm.set_hyperlink_on_sheet(
            "sheet1",
            1,
            2,
            Some(vm::HyperlinkSpec {
                target: vm::HyperlinkTarget::Location("Sheet1!C3".to_string()),
                tooltip: Some("Go".to_string()),
                display: None,
            }),
        );
        let path = "/tmp/elixcee_test_hyperlink_api.xlsx";
        save_workbook_impl(&vm, path).expect("save");
        let sheet = read_part(path, "xl/worksheets/sheet1.xml");
        let rels = read_part(path, "xl/worksheets/_rels/sheet1.xml.rels");
        assert!(sheet.contains("<hyperlinks>"), "{sheet}");
        assert!(sheet.contains("ref=\"A1\""));
        assert!(sheet.contains("r:id=\"rId1\""));
        assert!(sheet.contains("<hyperlink ref=\"B1\" location=\"Sheet1!C3\" tooltip=\"Go\"/>"));
        assert!(
            rels.contains("Target=\"https://example.com/?a=1&amp;b=2\" TargetMode=\"External\"")
        );

        // Reload, keep A1, add C1, replace B1 with a URL: rIds stay unique.
        let mut reloaded = Vm::new();
        reloaded.load_workbook_file(path).expect("reload");
        let key = reloaded.resolve_sheet_key(None).unwrap();
        reloaded.set_hyperlink_on_sheet(&key, 1, 3, Some(url("https://example.org/")));
        reloaded.set_hyperlink_on_sheet(&key, 1, 2, None);
        let path2 = "/tmp/elixcee_test_hyperlink_api_2.xlsx";
        save_workbook_impl(&reloaded, path2).expect("second save");
        let sheet = read_part(path2, "xl/worksheets/sheet1.xml");
        let rels = read_part(path2, "xl/worksheets/_rels/sheet1.xml.rels");
        assert!(sheet.contains("ref=\"A1\""), "{sheet}");
        assert!(!sheet.contains("ref=\"B1\""), "{sheet}");
        assert!(sheet.contains("ref=\"C1\""), "{sheet}");
        assert!(sheet.contains("r:id=\"rId2\""), "{sheet}");
        assert!(
            rels.contains("Id=\"rId1\"") && rels.contains("Id=\"rId2\""),
            "{rels}"
        );
        assert!(rels.contains("https://example.org/"));
        let _ = std::fs::remove_file(path);
        let _ = std::fs::remove_file(path2);
    }

    #[test]
    fn sheet_views_with_freeze_rewrites_only_pane_and_selection() {
        let source = "<sheetViews><sheetView tabSelected=\"1\" zoomScale=\"85\" workbookViewId=\"0\"><pane ySplit=\"3\" topLeftCell=\"A4\" activePane=\"bottomLeft\" state=\"frozen\"/><selection pane=\"bottomLeft\" activeCell=\"C9\" sqref=\"C9\"/><extLst/></sheetView></sheetViews>";
        let rewritten = sheet_views_with_freeze(Some(source), Some((1, 3))).unwrap();
        assert_eq!(
            rewritten,
            "<sheetViews><sheetView tabSelected=\"1\" zoomScale=\"85\" workbookViewId=\"0\"><pane xSplit=\"2\" topLeftCell=\"C1\" activePane=\"topRight\" state=\"frozen\"/><selection pane=\"topRight\" activeCell=\"C1\" sqref=\"C1\"/><extLst/></sheetView></sheetViews>"
        );
        let cleared = sheet_views_with_freeze(Some(source), None).unwrap();
        assert_eq!(
            cleared,
            "<sheetViews><sheetView tabSelected=\"1\" zoomScale=\"85\" workbookViewId=\"0\"><extLst/></sheetView></sheetViews>"
        );
        let self_closing = "<sheetViews><sheetView workbookViewId=\"0\"/></sheetViews>";
        assert_eq!(
            sheet_views_with_freeze(Some(self_closing), Some((2, 1))).unwrap(),
            "<sheetViews><sheetView workbookViewId=\"0\"><pane ySplit=\"1\" topLeftCell=\"A2\" activePane=\"bottomLeft\" state=\"frozen\"/><selection pane=\"bottomLeft\" activeCell=\"A2\" sqref=\"A2\"/></sheetView></sheetViews>"
        );
        assert_eq!(sheet_views_with_freeze(None, None), None);
    }

    #[test]
    fn disjoint_col_attrs_splits_overlapping_ranges() {
        let mut map: ColAttrsMap = std::collections::BTreeMap::new();
        map.insert((1, 5), (false, Some(10.0), None, None));
        map.insert((3, 3), (true, None, None, None));
        assert_eq!(
            disjoint_col_attrs(map),
            vec![
                ((1, 2), (false, Some(10.0), None, None)),
                ((3, 3), (true, Some(10.0), None, None)),
                ((4, 5), (false, Some(10.0), None, None)),
            ]
        );
        let mut plain: ColAttrsMap = std::collections::BTreeMap::new();
        plain.insert((1, 1), (false, Some(5.0), None, None));
        plain.insert((2, 2), (false, Some(5.0), None, None));
        assert_eq!(disjoint_col_attrs(plain).len(), 2);
    }

    #[test]
    fn row_height_and_column_width_survive_a_save_and_reload() {
        // Was previously dropped on EVERY save -- xlsx_worksheet_xml's
        // <row>/<cols> emission was fully regenerated from Vm.sheet_visibility
        // alone, not passthrough (see ROADMAP.md's known gaps, item 26, and
        // internal_docs/openpyxl-gap-audit.md's "Implementation notes for P2:
        // row height / column width"). No real fixture in this repo has a
        // genuine custom row height/column width to build this test from (the
        // same reason write support -- set_row_height/set_column_width -- is
        // still deferred), so this constructs the Vm state directly rather
        // than loading a file, matching this project's other pub(crate)-field
        // unit tests. A row/column with BOTH a custom size AND hidden state
        // (matching how a real <col>/<row> source element commonly carries
        // both attributes together -- see reader.rs's "col" => arm) is
        // included so the merged-attribute emission path is exercised too,
        // not just the size-only path.
        let mut vm = Vm::new();
        vm.cells_mut().insert(
            (5, 1),
            CellContent {
                formula: None,
                value: Variant::Integer(1),
            },
        );
        vm.row_heights
            .entry("sheet1".to_string())
            .or_default()
            .insert(5, 30.5);
        vm.row_heights
            .entry("sheet1".to_string())
            .or_default()
            .insert(10, 20.0);
        vm.sheet_visibility
            .entry("sheet1".to_string())
            .or_default()
            .hidden_rows
            .push(vm::Interval { start: 10, end: 10 });
        vm.column_widths
            .entry("sheet1".to_string())
            .or_default()
            .push((2, 2, 12.5));

        let path = "/tmp/elixcee_test_row_height_column_width_roundtrip.xlsx";
        save_workbook_impl(&vm, path).expect("save should succeed");

        let mut reloaded = Vm::new();
        reloaded
            .load_workbook_file(path)
            .expect("reload should succeed");
        let key = reloaded.resolve_sheet_key(None).unwrap();
        assert_eq!(reloaded.row_height_on_sheet(&key, 5), Some(30.5));
        assert_eq!(reloaded.column_width_on_sheet(&key, 2), Some(12.5));
        // The row that's BOTH hidden and explicitly sized: both attributes
        // must survive on the same <row> element, not just one of them.
        assert_eq!(reloaded.row_height_on_sheet(&key, 10), Some(20.0));
        assert_eq!(reloaded.hidden_rows_on_sheet(&key), vec![10]);
        // A row/column with neither is still None, not a stray zero/default.
        assert_eq!(reloaded.row_height_on_sheet(&key, 1), None);
        assert_eq!(reloaded.column_width_on_sheet(&key, 1), None);

        let _ = std::fs::remove_file(path);
    }

    #[test]
    fn temporary_xlsx_validation_rejects_a_truncated_zip() {
        let path = std::env::temp_dir().join(format!(
            "elixcee-invalid-package-{}.xlsx",
            std::process::id()
        ));
        std::fs::write(&path, b"truncated package").unwrap();
        let result = validate_xlsx_archive_before_publish(&path);
        assert!(
            result.is_err(),
            "invalid ZIP must not pass pre-publish validation"
        );
        let _ = std::fs::remove_file(path);
    }

    #[test]
    fn parse_table_part_number_extracts_n_and_rejects_a_non_matching_name() {
        assert_eq!(parse_table_part_number("xl/tables/table3.xml"), Some(3));
        assert_eq!(parse_table_part_number("xl/tables/table1.xml"), Some(1));
        assert_eq!(parse_table_part_number("xl/worksheets/sheet1.xml"), None);
        assert_eq!(parse_table_part_number("xl/tables/table.xml"), None);
    }

    fn zip_text(zip: &mut zip::ZipArchive<std::fs::File>, name: &str) -> String {
        let mut s = String::new();
        std::io::Read::read_to_string(&mut zip.by_name(name).unwrap(), &mut s).unwrap();
        s
    }

    #[test]
    fn page_setup_tab_color_and_names_are_written_and_survive_a_second_save() {
        let prog = crate::parser::parse(
            "Sub M()\n\
             Range(\"A1\").Value = 1\n\
             With ActiveSheet.PageSetup\n\
             .Orientation = xlLandscape\n\
             .Zoom = False\n\
             .FitToPagesWide = 1\n\
             .FitToPagesTall = False\n\
             .CenterHeader = \"月次 & 集計\"\n\
             .PrintGridlines = True\n\
             .PrintArea = \"A1:C9\"\n\
             .PrintTitleRows = \"$1:$1\"\n\
             End With\n\
             ActiveSheet.Tab.Color = RGB(0, 0, 255)\n\
             ThisWorkbook.Names.Add Name:=\"Total\", RefersTo:=\"=sheet1!$A$1\"\n\
             End Sub\n",
        )
        .unwrap();
        let mut vm = Vm::new();
        vm.run_sub(&prog, "M").unwrap();
        let path = "/tmp/elixcee_test_page_setup_save.xlsx";
        save_workbook_impl(&vm, path).unwrap();
        let check = |path: &str| {
            let mut zip = zip::ZipArchive::new(std::fs::File::open(path).unwrap()).unwrap();
            let sheet = zip_text(&mut zip, "xl/worksheets/sheet1.xml");
            let workbook = zip_text(&mut zip, "xl/workbook.xml");
            assert!(
                sheet.contains(
                    "<sheetPr><tabColor rgb=\"FF0000FF\"/><pageSetUpPr fitToPage=\"1\"/></sheetPr>"
                ),
                "{sheet}"
            );
            let options = sheet
                .find("<printOptions gridLines=\"1\"/>")
                .expect("printOptions");
            let setup = sheet
                .find("<pageSetup orientation=\"landscape\" fitToWidth=\"1\" fitToHeight=\"0\"/>")
                .expect("pageSetup");
            let header = sheet
                .find("<headerFooter><oddHeader>&amp;C月次 &amp; 集計</oddHeader></headerFooter>")
                .unwrap_or_else(|| panic!("{sheet}"));
            assert!(options < setup && setup < header);
            for name in [
                "<definedName name=\"Total\">sheet1!$A$1</definedName>",
                "<definedName name=\"_xlnm.Print_Area\" localSheetId=\"0\">sheet1!$A$1:$C$9</definedName>",
                "<definedName name=\"_xlnm.Print_Titles\" localSheetId=\"0\">sheet1!$1:$1</definedName>",
            ] {
                assert!(workbook.contains(name), "{workbook}");
            }
        };
        check(path);
        // Loaded again and saved untouched, every fragment passes through.
        let mut reloaded = Vm::new();
        reloaded.load_workbook_file(path).unwrap();
        let again = "/tmp/elixcee_test_page_setup_save_again.xlsx";
        save_workbook_impl(&reloaded, again).unwrap();
        check(again);
        // A second macro run replaces the print area instead of adding one.
        let prog =
            crate::parser::parse("Sub M()\nActiveSheet.PageSetup.PrintArea = \"B2:D4\"\nEnd Sub\n")
                .unwrap();
        reloaded.run_sub(&prog, "M").unwrap();
        save_workbook_impl(&reloaded, again).unwrap();
        let mut zip = zip::ZipArchive::new(std::fs::File::open(again).unwrap()).unwrap();
        let workbook = zip_text(&mut zip, "xl/workbook.xml");
        assert_eq!(
            workbook.matches("_xlnm.Print_Area").count(),
            1,
            "{workbook}"
        );
        assert!(workbook.contains("sheet1!$B$2:$D$4"), "{workbook}");
        let _ = std::fs::remove_file(path);
        let _ = std::fs::remove_file(again);
    }

    /// 0.16.0-A3: a from-scratch `Vm()` (no loaded source at all) creating a table needs
    /// its OWN worksheet `.rels` synthesized from nothing -- the case that never existed
    /// in this codebase before this phase (only an already-loaded sheet's `.rels` was
    /// ever passed through; nothing wrote one fresh). Checks all four linkage artifacts
    /// directly in the raw output bytes, not just the read-back `Vm.tables` state.
    #[test]
    fn create_table_from_scratch_writes_all_four_linkage_artifacts_and_round_trips() {
        let mut vm = Vm::new();
        vm.write_rect(
            "sheet1",
            (1, 1),
            &[
                vec![Variant::Str("Name".into()), Variant::Str("Qty".into())],
                vec![Variant::Str("Widget".into()), Variant::Integer(5)],
            ],
        );
        vm.create_table_on_sheet("sheet1", ((1, 1), (2, 2)), Some("Table1"), None, None)
            .unwrap();

        let path = "/tmp/elixcee_test_create_table_from_scratch.xlsx";
        save_workbook_impl(&vm, path).expect("save should succeed");

        let file = std::fs::File::open(path).unwrap();
        let mut zip = zip::ZipArchive::new(file).unwrap();
        let sheet_part = zip
            .file_names()
            .map(|n| n.unwrap().into_owned())
            .find(|n| n.starts_with("xl/worksheets/sheet") && n.ends_with(".xml"))
            .unwrap()
            .to_string();

        let table_xml = zip_text(&mut zip, "xl/tables/table1.xml");
        assert!(table_xml.contains(r#"ref="A1:B2""#));
        assert!(table_xml.contains(r#"name="Name""#));
        assert!(table_xml.contains(r#"name="Qty""#));
        assert!(table_xml.contains("<autoFilter"));

        let rels_xml = zip_text(&mut zip, "xl/worksheets/_rels/sheet1.xml.rels");
        assert!(rels_xml.contains(r#"Target="../tables/table1.xml""#));
        assert!(rels_xml.contains(
            "Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/table\""
        ));

        let sheet_xml = zip_text(&mut zip, &sheet_part);
        assert!(sheet_xml.contains("<tableParts"));
        assert!(sheet_xml.contains("<tablePart"));

        let content_types = zip_text(&mut zip, "[Content_Types].xml");
        assert!(content_types.contains(
            "PartName=\"/xl/tables/table1.xml\" \
             ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml\""
        ));

        let mut reloaded = Vm::new();
        reloaded
            .load_workbook_file(path)
            .expect("reload should succeed");
        let key = reloaded.resolve_sheet_key(None).unwrap();
        let tables = reloaded
            .tables
            .get(&key)
            .expect("table must survive reload");
        assert_eq!(tables.len(), 1);
        assert_eq!(tables[0].display_name, "Table1");
        assert_eq!(tables[0].ref_range, ((1, 1), (2, 2)));

        // Second save-reload cycle: the now-loaded table (source_part non-empty) must
        // round-trip unchanged via the ordinary passthrough path, not be re-synthesized.
        let path2 = "/tmp/elixcee_test_create_table_from_scratch_2.xlsx";
        save_workbook_impl(&reloaded, path2).expect("second save should succeed");
        let mut reloaded2 = Vm::new();
        reloaded2
            .load_workbook_file(path2)
            .expect("second reload should succeed");
        let key2 = reloaded2.resolve_sheet_key(None).unwrap();
        assert_eq!(reloaded2.tables.get(&key2).unwrap().len(), 1);

        let _ = std::fs::remove_file(path);
        let _ = std::fs::remove_file(path2);
    }

    /// 0.16.0-A3: creating a table on a sheet that ALREADY has a table (and therefore
    /// already has its own worksheet `.rels`/`<tableParts>`) exercises the MERGE path,
    /// not the from-scratch-synthesis path above -- both must be handled correctly.
    #[test]
    fn create_table_alongside_an_existing_table_merges_rather_than_replaces() {
        let mut vm = Vm::new();
        vm.write_rect("sheet1", (1, 1), &[vec![Variant::Str("A".into())]]);
        vm.create_table_on_sheet("sheet1", ((1, 1), (1, 1)), Some("First"), None, None)
            .unwrap();
        let path = "/tmp/elixcee_test_create_table_first.xlsx";
        save_workbook_impl(&vm, path).expect("first save should succeed");

        let mut loaded = Vm::new();
        loaded
            .load_workbook_file(path)
            .expect("reload should succeed");
        let key = loaded.resolve_sheet_key(None).unwrap();
        loaded.write_rect(&key, (1, 3), &[vec![Variant::Str("B".into())]]);
        loaded
            .create_table_on_sheet(&key, ((1, 3), (1, 3)), Some("Second"), None, None)
            .unwrap();

        let path2 = "/tmp/elixcee_test_create_table_second.xlsx";
        save_workbook_impl(&loaded, path2).expect("second save should succeed");

        let file = std::fs::File::open(path2).unwrap();
        let mut zip = zip::ZipArchive::new(file).unwrap();
        // Both tables must have their own distinct part -- the second must not have
        // overwritten or reused the first's number.
        assert!(zip.by_name("xl/tables/table1.xml").is_ok());
        assert!(zip.by_name("xl/tables/table2.xml").is_ok());
        let rels_xml = zip_text(&mut zip, "xl/worksheets/_rels/sheet1.xml.rels");
        // Both relationships must coexist in the SAME .rels file with distinct ids.
        assert!(rels_xml.contains("table1.xml"));
        assert!(rels_xml.contains("table2.xml"));
        assert_eq!(reader::relationship_ids(&rels_xml).len(), 2);
        drop(zip);

        let mut reloaded = Vm::new();
        reloaded
            .load_workbook_file(path2)
            .expect("final reload should succeed");
        let key2 = reloaded.resolve_sheet_key(None).unwrap();
        let tables = reloaded.tables.get(&key2).unwrap();
        assert_eq!(tables.len(), 2);
        let names: Vec<&str> = tables.iter().map(|t| t.display_name.as_str()).collect();
        assert!(names.contains(&"First"));
        assert!(names.contains(&"Second"));

        let _ = std::fs::remove_file(path);
        let _ = std::fs::remove_file(path2);
    }

    #[test]
    fn create_table_on_a_sheet_with_no_prior_relationships_does_not_falsely_revive_drawing_restoration()
     {
        // Regression test for a real risk found during implementation: synthesizing a
        // worksheet's FIRST-EVER `.rels` for a new table must not flip `rels_survived`
        // to true for that sheet's OTHER relationship-backed fragments (drawing,
        // legacyDrawing, a pre-existing tableParts) when the ORIGINAL source never had
        // a `.rels` for those to safely reference in the first place. Not reachable via
        // this project's own writer (which never emits a dangling r:id-bearing element
        // without a `.rels`), so this only re-confirms the snapshot-based `rels_survived`
        // computation itself stays correct: a from-scratch Vm() has no source at all,
        // so `plan.is_existing` is false regardless, and `rels_survived` must stay false.
        let mut vm = Vm::new();
        vm.write_rect("sheet1", (1, 1), &[vec![Variant::Str("A".into())]]);
        vm.create_table_on_sheet("sheet1", ((1, 1), (1, 1)), Some("T"), None, None)
            .unwrap();
        let path = "/tmp/elixcee_test_create_table_no_prior_rels.xlsx";
        save_workbook_impl(&vm, path).expect("save should succeed");
        let file = std::fs::File::open(path).unwrap();
        let mut zip = zip::ZipArchive::new(file).unwrap();
        // No drawing/legacyDrawing was ever requested, so none should appear regardless.
        let sheet_name = zip
            .file_names()
            .map(|n| n.unwrap().into_owned())
            .find(|n| n.starts_with("xl/worksheets/sheet") && n.ends_with(".xml"))
            .unwrap()
            .to_string();
        let sheet_xml = zip_text(&mut zip, &sheet_name);
        assert!(!sheet_xml.contains("<drawing"));
        assert!(!sheet_xml.contains("<legacyDrawing"));
        let _ = std::fs::remove_file(path);
    }

    #[test]
    fn resolve_pending_number_formats_returns_none_with_no_pending_edits() {
        let vm = Vm::new();
        assert!(resolve_pending_number_formats(&vm, XLSX_STYLES.as_bytes()).is_none());
    }

    #[test]
    fn resolve_pending_number_formats_reuses_a_builtin_id_against_a_from_scratch_stylesheet() {
        let mut vm = Vm::new();
        vm.set_number_format_on_sheet("sheet1", 1, 1, 1, 1, "#,##0.00");
        let (new_xml, effective) =
            resolve_pending_number_formats(&vm, XLSX_STYLES.as_bytes()).expect("pending edit");
        // id 4 is BUILTIN_NUMBER_FORMATS' own "#,##0.00" -- no <numFmts> should be minted.
        assert!(!new_xml.contains("<numFmts"));
        assert!(new_xml.contains("numFmtId=\"4\""));
        let idx = effective["sheet1"][&(1, 1)];
        assert_ne!(idx, 0); // index 0 is the untouched bare <xf/>, General.
    }

    #[test]
    fn resolve_pending_number_formats_mints_a_new_custom_numfmt_when_no_source_has_none() {
        let mut vm = Vm::new();
        vm.set_number_format_on_sheet("sheet1", 1, 1, 1, 1, "0.00\"kg\"");
        let (new_xml, _) =
            resolve_pending_number_formats(&vm, XLSX_STYLES.as_bytes()).expect("pending edit");
        assert!(new_xml.contains("<numFmts count=\"1\">"));
        assert!(new_xml.contains("numFmtId=\"164\" formatCode=\"0.00&quot;kg&quot;\""));
        assert!(new_xml.contains("numFmtId=\"164\"")); // used on the minted <xf> too.
        // Schema order: <numFmts> must precede <fonts>.
        assert!(new_xml.find("<numFmts").unwrap() < new_xml.find("<fonts").unwrap());
    }

    #[test]
    fn resolve_pending_number_formats_appends_to_an_existing_numfmts_block_without_disturbing_it() {
        let source = concat!(
            "<styleSheet>",
            "<numFmts count=\"1\"><numFmt numFmtId=\"164\" formatCode=\"0.00&quot;kg&quot;\"/></numFmts>",
            "<fonts><font/></fonts><fills><fill/></fills><borders><border/></borders>",
            "<cellStyleXfs><xf/></cellStyleXfs>",
            "<cellXfs count=\"1\"><xf/></cellXfs>",
            "</styleSheet>",
        );
        let mut vm = Vm::new();
        vm.set_number_format_on_sheet("sheet1", 1, 1, 1, 1, "0.00\"lb\"");
        let (new_xml, _) =
            resolve_pending_number_formats(&vm, source.as_bytes()).expect("pending edit");
        // The pre-existing 164/"kg" entry must survive untouched, and the new one gets 165.
        assert!(new_xml.contains("numFmtId=\"164\" formatCode=\"0.00&quot;kg&quot;\""));
        assert!(new_xml.contains("numFmtId=\"165\" formatCode=\"0.00&quot;lb&quot;\""));
        assert!(new_xml.contains("<numFmts count=\"2\">"));
    }

    #[test]
    fn resolve_pending_number_formats_reuses_an_existing_xf_dedup_not_a_duplicate() {
        let mut vm = Vm::new();
        vm.set_number_format_on_sheet("sheet1", 1, 1, 1, 1, "#,##0.00");
        vm.set_number_format_on_sheet("sheet1", 5, 5, 5, 5, "#,##0.00");
        let (_, effective) =
            resolve_pending_number_formats(&vm, XLSX_STYLES.as_bytes()).expect("pending edit");
        // Two DIFFERENT cells asking for the SAME format must land on the SAME new index,
        // not two separate ones -- both requests clone from the same source (bare <xf/>,
        // index 0) with the same target numFmtId, so they're byte-identical candidates.
        assert_eq!(effective["sheet1"][&(1, 1)], effective["sheet1"][&(5, 5)]);
    }

    #[test]
    fn resolve_pending_number_formats_never_mutates_the_index_of_an_untouched_cell() {
        // Two cells sharing style index 0 (both bare/General) on a from-scratch stylesheet
        // -- only one is touched. The untouched one's effective index must stay 0 (its
        // <xf> record, shared by both, is never mutated in place).
        let mut vm = Vm::new();
        vm.set_number_format_on_sheet("sheet1", 1, 1, 1, 1, "0%");
        let (_, effective) =
            resolve_pending_number_formats(&vm, XLSX_STYLES.as_bytes()).expect("pending edit");
        assert_ne!(effective["sheet1"][&(1, 1)], 0);
        // (2,2) was never touched -- absent from the effective override map entirely,
        // meaning callers fall back to `cell_style_indices` (still empty/0 for it).
        assert!(!effective.get("sheet1").unwrap().contains_key(&(2, 2)));
    }

    #[test]
    fn set_number_format_on_a_from_scratch_vm_survives_a_save_and_reload() {
        let mut vm = Vm::new();
        vm.cells_mut().insert(
            (1, 1),
            CellContent {
                formula: None,
                value: Variant::Float(1234.5),
            },
        );
        vm.set_number_format_on_sheet("sheet1", 1, 1, 1, 1, "#,##0.00");

        let path = "/tmp/elixcee_test_set_number_format_from_scratch.xlsx";
        save_workbook_impl(&vm, path).expect("save should succeed");

        let mut reloaded = Vm::new();
        reloaded
            .load_workbook_file(path)
            .expect("reload should succeed");
        assert_eq!(reloaded.get_cell_number_format(1, 1), Some("#,##0.00"));

        let _ = std::fs::remove_file(path);
    }

    #[test]
    fn set_number_format_mints_a_custom_numfmt_that_survives_a_save_and_reload() {
        let mut vm = Vm::new();
        vm.cells_mut().insert(
            (1, 1),
            CellContent {
                formula: None,
                value: Variant::Float(2.5),
            },
        );
        vm.set_number_format_on_sheet("sheet1", 1, 1, 1, 1, "0.00\"kg\"");

        let path = "/tmp/elixcee_test_set_number_format_custom.xlsx";
        save_workbook_impl(&vm, path).expect("save should succeed");

        let mut reloaded = Vm::new();
        reloaded
            .load_workbook_file(path)
            .expect("reload should succeed");
        assert_eq!(reloaded.get_cell_number_format(1, 1), Some("0.00\"kg\""));

        let _ = std::fs::remove_file(path);
    }

    #[test]
    fn set_number_format_leaves_an_untouched_sibling_cell_unaffected_after_a_reload() {
        // The concrete "no shared-style mutation" regression: two cells start sharing
        // style index 0 (both General, from-scratch default). Only one gets a format.
        let mut vm = Vm::new();
        vm.cells_mut().insert(
            (1, 1),
            CellContent {
                formula: None,
                value: Variant::Float(1.0),
            },
        );
        vm.cells_mut().insert(
            (2, 1),
            CellContent {
                formula: None,
                value: Variant::Float(2.0),
            },
        );
        vm.set_number_format_on_sheet("sheet1", 1, 1, 1, 1, "0%");

        let path = "/tmp/elixcee_test_set_number_format_sibling_unaffected.xlsx";
        save_workbook_impl(&vm, path).expect("save should succeed");

        let mut reloaded = Vm::new();
        reloaded
            .load_workbook_file(path)
            .expect("reload should succeed");
        assert_eq!(reloaded.get_cell_number_format(1, 1), Some("0%"));
        // General has no format string to report at all -- must stay None, not "0%".
        assert_eq!(reloaded.get_cell_number_format(2, 1), None);

        let _ = std::fs::remove_file(path);
    }

    #[test]
    fn set_number_format_get_cell_number_format_reflects_the_edit_before_any_save() {
        let mut vm = Vm::new();
        assert_eq!(vm.get_cell_number_format(1, 1), None);
        vm.set_number_format_on_sheet("sheet1", 1, 1, 1, 1, "0.00%");
        assert_eq!(vm.get_cell_number_format(1, 1), Some("0.00%"));
    }

    // ── 0.15.0-B: resolve_pending_style_attrs ────────────────────────────────────

    fn style_attr_edit(edit: StyleAttrEdit) -> StyleAttrEdit {
        edit
    }

    #[test]
    fn resolve_pending_style_attrs_returns_none_with_no_pending_edits() {
        let vm = Vm::new();
        let indices = vm.cell_style_indices.clone();
        assert!(
            resolve_pending_style_attrs(&vm, XLSX_STYLES.as_bytes(), &indices)
                .unwrap()
                .is_none()
        );
    }

    #[test]
    fn resolve_pending_style_attrs_mints_a_new_font_preserving_other_properties() {
        let source = concat!(
            "<styleSheet>",
            "<fonts count=\"1\"><font><sz val=\"11\"/><color rgb=\"FF112233\"/><name val=\"Calibri\"/></font></fonts>",
            "<fills count=\"1\"><fill><patternFill patternType=\"none\"/></fill></fills>",
            "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>",
            "<cellStyleXfs count=\"1\"><xf/></cellStyleXfs>",
            "<cellXfs count=\"1\"><xf/></cellXfs>",
            "</styleSheet>",
        );
        let mut vm = Vm::new();
        vm.set_style_on_sheet(
            "sheet1",
            1,
            1,
            1,
            1,
            &style_attr_edit(StyleAttrEdit {
                font: Some(reader::FontEdit {
                    bold: Some(true),
                    ..Default::default()
                }),
                ..Default::default()
            }),
        );
        let indices = vm.cell_style_indices.clone();
        let (new_xml, effective) = resolve_pending_style_attrs(&vm, source.as_bytes(), &indices)
            .unwrap()
            .expect("pending edit");
        assert!(new_xml.contains("<b val=\"1\"/>"));
        // Original font's other properties survive on the NEW cloned font record.
        assert!(new_xml.contains("<color rgb=\"FF112233\"/>"));
        assert!(new_xml.contains("<name val=\"Calibri\"/>"));
        assert_ne!(effective["sheet1"][&(1, 1)], 0);
    }

    #[test]
    fn resolve_pending_style_attrs_mints_a_solid_fill() {
        let mut vm = Vm::new();
        vm.set_style_on_sheet(
            "sheet1",
            1,
            1,
            1,
            1,
            &style_attr_edit(StyleAttrEdit {
                fill: Some(FillEdit {
                    color_argb: "FF4472C4".to_string(),
                }),
                ..Default::default()
            }),
        );
        let indices = vm.cell_style_indices.clone();
        let (new_xml, _) = resolve_pending_style_attrs(&vm, XLSX_STYLES.as_bytes(), &indices)
            .unwrap()
            .expect("pending edit");
        assert!(new_xml.contains("<fgColor rgb=\"FF4472C4\"/>"));
        assert!(new_xml.contains("<bgColor indexed=\"64\"/>"));
    }

    #[test]
    fn resolve_pending_style_attrs_reuses_a_font_dedup_not_a_duplicate() {
        let mut vm = Vm::new();
        vm.set_style_on_sheet(
            "sheet1",
            1,
            1,
            1,
            1,
            &style_attr_edit(StyleAttrEdit {
                font: Some(reader::FontEdit {
                    bold: Some(true),
                    ..Default::default()
                }),
                ..Default::default()
            }),
        );
        vm.set_style_on_sheet(
            "sheet1",
            5,
            5,
            5,
            5,
            &style_attr_edit(StyleAttrEdit {
                font: Some(reader::FontEdit {
                    bold: Some(true),
                    ..Default::default()
                }),
                ..Default::default()
            }),
        );
        let indices = vm.cell_style_indices.clone();
        let (_, effective) = resolve_pending_style_attrs(&vm, XLSX_STYLES.as_bytes(), &indices)
            .unwrap()
            .expect("pending edit");
        assert_eq!(effective["sheet1"][&(1, 1)], effective["sheet1"][&(5, 5)]);
    }

    #[test]
    fn resolve_pending_style_attrs_never_mutates_the_index_of_an_untouched_cell() {
        let mut vm = Vm::new();
        vm.set_style_on_sheet(
            "sheet1",
            1,
            1,
            1,
            1,
            &style_attr_edit(StyleAttrEdit {
                font: Some(reader::FontEdit {
                    bold: Some(true),
                    ..Default::default()
                }),
                ..Default::default()
            }),
        );
        let indices = vm.cell_style_indices.clone();
        let (_, effective) = resolve_pending_style_attrs(&vm, XLSX_STYLES.as_bytes(), &indices)
            .unwrap()
            .expect("pending edit");
        assert_ne!(effective["sheet1"][&(1, 1)], 0);
        assert!(!effective.get("sheet1").unwrap().contains_key(&(2, 2)));
    }

    #[test]
    fn resolve_pending_style_attrs_chains_onto_the_number_format_passs_own_output() {
        // The mandatory chaining fix: a cell edited by BOTH set_number_format and
        // set_style before one save must end up with both changes, not just
        // whichever pass ran last starting fresh from the original bytes.
        let mut vm = Vm::new();
        vm.set_number_format_on_sheet("sheet1", 1, 1, 1, 1, "#,##0.00");
        vm.set_style_on_sheet(
            "sheet1",
            1,
            1,
            1,
            1,
            &style_attr_edit(StyleAttrEdit {
                font: Some(reader::FontEdit {
                    bold: Some(true),
                    ..Default::default()
                }),
                ..Default::default()
            }),
        );
        let (numfmt_xml, numfmt_indices) =
            resolve_pending_number_formats(&vm, XLSX_STYLES.as_bytes()).expect("pending edit");
        let (final_xml, final_indices) =
            resolve_pending_style_attrs(&vm, numfmt_xml.as_bytes(), &numfmt_indices)
                .unwrap()
                .expect("pending edit");
        let idx = final_indices["sheet1"][&(1, 1)] as usize;
        let xfs = reader::extract_cell_xfs(&final_xml);
        let xf = &xfs[idx];
        assert!(xf.contains("numFmtId=\"4\""), "numFmtId lost: {xf}");
        let font_id = reader::span_attr_u32(xf, "fontId") as usize;
        let fonts = reader::extract_records(&final_xml, "fonts", "font");
        assert!(
            fonts[font_id].contains("<b val=\"1\"/>"),
            "font edit lost: {}",
            fonts[font_id]
        );
    }

    #[test]
    fn resolve_pending_style_attrs_alignment_merges_onto_a_real_fixture_shaped_xf() {
        let source = concat!(
            "<styleSheet>",
            "<fonts count=\"1\"><font/></fonts>",
            "<fills count=\"1\"><fill><patternFill patternType=\"none\"/></fill></fills>",
            "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>",
            "<cellStyleXfs count=\"1\"><xf/></cellStyleXfs>",
            "<cellXfs count=\"1\"><xf><alignment vertical=\"center\"/></xf></cellXfs>",
            "</styleSheet>",
        );
        let mut vm = Vm::new();
        vm.set_style_on_sheet(
            "sheet1",
            1,
            1,
            1,
            1,
            &style_attr_edit(StyleAttrEdit {
                alignment: Some(reader::AlignmentEdit {
                    horizontal: Some("center".to_string()),
                    ..Default::default()
                }),
                ..Default::default()
            }),
        );
        let indices = vm.cell_style_indices.clone();
        let (new_xml, _) = resolve_pending_style_attrs(&vm, source.as_bytes(), &indices)
            .unwrap()
            .expect("pending edit");
        assert!(new_xml.contains("vertical=\"center\""));
        assert!(new_xml.contains("horizontal=\"center\""));
    }

    // ── 0.15.0-C1: named-style apply, copy_style ─────────────────────────────────

    /// `fixture4_hyperlink_comment_name.xlsm`'s real `xl/styles.xml` shape (font
    /// index/xfId/cellStyle name verified directly against that fixture).
    const FIXTURE4_SHAPED_STYLES: &str = concat!(
        "<styleSheet>",
        "<fonts count=\"3\">",
        "<font><sz val=\"12\"/><color theme=\"1\"/><name val=\"游ゴシック\"/></font>",
        "<font><sz val=\"6\"/><name val=\"游ゴシック\"/></font>",
        "<font><u/><sz val=\"12\"/><color theme=\"10\"/><name val=\"游ゴシック\"/></font>",
        "</fonts>",
        "<fills count=\"1\"><fill><patternFill patternType=\"none\"/></fill></fills>",
        "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>",
        "<cellStyleXfs count=\"2\">",
        "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"><alignment vertical=\"center\"/></xf>",
        "<xf numFmtId=\"0\" fontId=\"2\" fillId=\"0\" borderId=\"0\" applyNumberFormat=\"0\" \
           applyFill=\"0\" applyBorder=\"0\" applyAlignment=\"0\" applyProtection=\"0\">\
           <alignment vertical=\"center\"/></xf>",
        "</cellStyleXfs>",
        "<cellXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\">\
           <alignment vertical=\"center\"/></xf></cellXfs>",
        "<cellStyles count=\"2\">",
        "<cellStyle name=\"ハイパーリンク\" xfId=\"1\" builtinId=\"8\"/>",
        "<cellStyle name=\"標準\" xfId=\"0\" builtinId=\"0\"/>",
        "</cellStyles>",
        "</styleSheet>",
    );

    #[test]
    fn resolve_pending_style_attrs_applies_a_real_fixture_shaped_named_style() {
        let mut vm = Vm::new();
        vm.set_style_on_sheet(
            "sheet1",
            1,
            1,
            1,
            1,
            &style_attr_edit(StyleAttrEdit {
                named_style: Some("ハイパーリンク".to_string()),
                ..Default::default()
            }),
        );
        let indices = vm.cell_style_indices.clone();
        let (new_xml, effective) =
            resolve_pending_style_attrs(&vm, FIXTURE4_SHAPED_STYLES.as_bytes(), &indices)
                .unwrap()
                .expect("pending edit");
        let idx = effective["sheet1"][&(1, 1)] as usize;
        let xfs = reader::extract_cell_xfs(&new_xml);
        let xf = &xfs[idx];
        // Matches real Excel's own behavior: the named style's fontId is baked directly
        // onto the cell's cellXfs entry, not left to xfId-based inheritance alone.
        assert!(xf.contains("xfId=\"1\""), "xfId not set: {xf}");
        assert_eq!(
            reader::span_attr_u32(xf, "fontId"),
            2,
            "fontId not baked in: {xf}"
        );
    }

    #[test]
    fn resolve_pending_style_attrs_errors_on_an_unknown_named_style() {
        let mut vm = Vm::new();
        vm.set_style_on_sheet(
            "sheet1",
            1,
            1,
            1,
            1,
            &style_attr_edit(StyleAttrEdit {
                named_style: Some("Bad".to_string()),
                ..Default::default()
            }),
        );
        let indices = vm.cell_style_indices.clone();
        let err = resolve_pending_style_attrs(&vm, FIXTURE4_SHAPED_STYLES.as_bytes(), &indices)
            .unwrap_err();
        assert!(
            err.contains("Bad"),
            "error should name the missing style: {err}"
        );
    }

    #[test]
    fn resolve_pending_style_attrs_applies_named_style_before_other_fields_on_the_same_edit() {
        // font=bold on the SAME edit as named_style must apply ON TOP of the named
        // style's own baked-in font, not be discarded by it.
        let mut vm = Vm::new();
        vm.set_style_on_sheet(
            "sheet1",
            1,
            1,
            1,
            1,
            &style_attr_edit(StyleAttrEdit {
                named_style: Some("ハイパーリンク".to_string()),
                font: Some(reader::FontEdit {
                    bold: Some(true),
                    ..Default::default()
                }),
                ..Default::default()
            }),
        );
        let indices = vm.cell_style_indices.clone();
        let (new_xml, effective) =
            resolve_pending_style_attrs(&vm, FIXTURE4_SHAPED_STYLES.as_bytes(), &indices)
                .unwrap()
                .expect("pending edit");
        let idx = effective["sheet1"][&(1, 1)] as usize;
        let xfs = reader::extract_cell_xfs(&new_xml);
        let xf = &xfs[idx];
        assert!(xf.contains("xfId=\"1\""), "named style lost: {xf}");
        let font_id = reader::span_attr_u32(xf, "fontId") as usize;
        let fonts = reader::extract_records(&new_xml, "fonts", "font");
        // Cloned from font index 2 (the hyperlink font: underlined, theme-colored) with
        // bold ADDED, not replaced by a from-scratch font.
        assert!(fonts[font_id].contains("<b/>") || fonts[font_id].contains("<b val=\"1\"/>"));
        assert!(
            fonts[font_id].contains("<u/>"),
            "underline lost: {}",
            fonts[font_id]
        );
        assert!(
            fonts[font_id].contains("theme=\"10\""),
            "theme color lost: {}",
            fonts[font_id]
        );
    }

    #[test]
    fn resolve_pending_style_copies_returns_none_with_no_pending_edits() {
        let vm = Vm::new();
        let indices = vm.cell_style_indices.clone();
        assert!(resolve_pending_style_copies(&vm, &indices).is_none());
    }

    #[test]
    fn resolve_pending_style_copies_points_dest_at_the_resolved_source_index() {
        let mut vm = Vm::new();
        vm.cell_style_indices.insert(
            "sheet1".to_string(),
            std::collections::HashMap::from([((1, 1), 7u32)]),
        );
        vm.copy_style_on_sheet("sheet1", (1, 1), 2, 2, 2, 2);
        let indices = vm.cell_style_indices.clone();
        let effective = resolve_pending_style_copies(&vm, &indices).expect("pending copy");
        assert_eq!(effective["sheet1"][&(2, 2)], 7);
        // Source cell itself is untouched.
        assert_eq!(effective["sheet1"][&(1, 1)], 7);
    }

    #[test]
    fn resolve_pending_style_copies_picks_up_a_pending_edit_on_the_source_not_just_its_resolved_index()
     {
        // The critical Finding-1-shaped case: set_style on the source, then copy_style
        // from it, before any save -- the copy must see the NEW style, not the stale
        // pre-edit one. Simulated here by chaining resolve_pending_style_attrs's own
        // output into resolve_pending_style_copies, exactly like save_xlsx_impl does.
        let mut vm = Vm::new();
        vm.set_style_on_sheet(
            "sheet1",
            1,
            1,
            1,
            1,
            &style_attr_edit(StyleAttrEdit {
                font: Some(reader::FontEdit {
                    bold: Some(true),
                    ..Default::default()
                }),
                ..Default::default()
            }),
        );
        vm.copy_style_on_sheet("sheet1", (1, 1), 2, 2, 2, 2);

        let starting_indices = vm.cell_style_indices.clone();
        let (_, style_attrs_effective) =
            resolve_pending_style_attrs(&vm, XLSX_STYLES.as_bytes(), &starting_indices)
                .unwrap()
                .expect("pending style edit");
        let final_effective =
            resolve_pending_style_copies(&vm, &style_attrs_effective).expect("pending copy");
        assert_eq!(
            final_effective["sheet1"][&(2, 2)],
            style_attrs_effective["sheet1"][&(1, 1)],
            "copy_style should point at the source's NEWLY resolved (bold) index, not a stale one"
        );
        assert_ne!(final_effective["sheet1"][&(2, 2)], 0);
    }

    #[test]
    fn resolve_pending_style_copies_never_mutates_an_untouched_cell() {
        let mut vm = Vm::new();
        vm.cell_style_indices.insert(
            "sheet1".to_string(),
            std::collections::HashMap::from([((1, 1), 7u32), ((3, 3), 9u32)]),
        );
        vm.copy_style_on_sheet("sheet1", (1, 1), 2, 2, 2, 2);
        let indices = vm.cell_style_indices.clone();
        let effective = resolve_pending_style_copies(&vm, &indices).expect("pending copy");
        assert_eq!(effective["sheet1"][&(3, 3)], 9);
    }

    // ── 0.15.0-C2: resolve_pending_row_column_styles ─────────────────────────────

    #[test]
    fn resolve_pending_row_column_styles_returns_none_with_no_pending_edits() {
        let vm = Vm::new();
        assert!(
            resolve_pending_row_column_styles(
                &vm,
                XLSX_STYLES.as_bytes(),
                &vm.row_styles,
                &vm.column_styles
            )
            .unwrap()
            .is_none()
        );
    }

    #[test]
    fn resolve_pending_row_column_styles_resolves_a_row_style() {
        let mut vm = Vm::new();
        vm.set_row_style_on_sheet(
            "sheet1",
            3,
            &style_attr_edit(StyleAttrEdit {
                font: Some(reader::FontEdit {
                    bold: Some(true),
                    ..Default::default()
                }),
                ..Default::default()
            }),
        );
        let (new_xml, rows, cols) = resolve_pending_row_column_styles(
            &vm,
            XLSX_STYLES.as_bytes(),
            &vm.row_styles,
            &vm.column_styles,
        )
        .unwrap()
        .expect("pending row edit");
        assert!(new_xml.contains("<b val=\"1\"/>"));
        assert_ne!(rows["sheet1"][&3], 0);
        assert!(cols.is_empty() || cols["sheet1"].is_empty());
    }

    #[test]
    fn resolve_pending_row_column_styles_resolves_a_column_style() {
        let mut vm = Vm::new();
        vm.set_column_style_on_sheet(
            "sheet1",
            2,
            &style_attr_edit(StyleAttrEdit {
                fill: Some(FillEdit {
                    color_argb: "FF4472C4".to_string(),
                }),
                ..Default::default()
            }),
        );
        let (new_xml, _, cols) = resolve_pending_row_column_styles(
            &vm,
            XLSX_STYLES.as_bytes(),
            &vm.row_styles,
            &vm.column_styles,
        )
        .unwrap()
        .expect("pending column edit");
        assert!(new_xml.contains("<fgColor rgb=\"FF4472C4\"/>"));
        assert_eq!(cols["sheet1"], vec![(2, 2, 1)]);
    }

    #[test]
    fn resolve_pending_row_column_styles_splits_an_existing_column_range_when_setting_one_column() {
        let mut vm = Vm::new();
        vm.column_styles
            .insert("sheet1".to_string(), vec![(1, 10, 3u32)]);
        vm.set_column_style_on_sheet(
            "sheet1",
            5,
            &style_attr_edit(StyleAttrEdit {
                font: Some(reader::FontEdit {
                    bold: Some(true),
                    ..Default::default()
                }),
                ..Default::default()
            }),
        );
        let (_, _, cols) = resolve_pending_row_column_styles(
            &vm,
            XLSX_STYLES.as_bytes(),
            &vm.row_styles,
            &vm.column_styles,
        )
        .unwrap()
        .expect("pending column edit");
        let mut ranges = cols["sheet1"].clone();
        ranges.sort();
        // The (1,10,3) range splits into (1,4,3) and (6,10,3), plus a fresh (5,5,new)
        // singleton for the touched column -- columns 1-4 and 6-10 keep the ORIGINAL
        // style index 3 unchanged, only column 5 gets the new one.
        assert_eq!(ranges.len(), 3);
        assert!(ranges.contains(&(1, 4, 3)));
        assert!(ranges.contains(&(6, 10, 3)));
        let touched = ranges
            .iter()
            .find(|&&(min, max, _)| min == 5 && max == 5)
            .expect("a (5,5,_) singleton for the touched column");
        assert_ne!(touched.2, 3);
    }

    #[test]
    fn resolve_pending_row_column_styles_chains_onto_the_style_attrs_passs_own_output() {
        // The mandatory chaining fix (0.15.0-B's own Finding 1, extended here): a cell
        // touched by set_style AND a row touched by set_row_style before one save must
        // resolve into the SAME cellXfs/fonts/fills/borders tables, not two independent
        // ones that could mint near-duplicate records or collide on index.
        let mut vm = Vm::new();
        vm.set_style_on_sheet(
            "sheet1",
            1,
            1,
            1,
            1,
            &style_attr_edit(StyleAttrEdit {
                font: Some(reader::FontEdit {
                    bold: Some(true),
                    ..Default::default()
                }),
                ..Default::default()
            }),
        );
        vm.set_row_style_on_sheet(
            "sheet1",
            9,
            &style_attr_edit(StyleAttrEdit {
                font: Some(reader::FontEdit {
                    bold: Some(true),
                    ..Default::default()
                }),
                ..Default::default()
            }),
        );
        let starting_indices = vm.cell_style_indices.clone();
        let (style_attrs_xml, style_attrs_effective) =
            resolve_pending_style_attrs(&vm, XLSX_STYLES.as_bytes(), &starting_indices)
                .unwrap()
                .expect("pending style edit");
        let (_, rows, _) = resolve_pending_row_column_styles(
            &vm,
            style_attrs_xml.as_bytes(),
            &vm.row_styles,
            &vm.column_styles,
        )
        .unwrap()
        .expect("pending row edit");
        // Both edits request the identical bold-only change, so they must dedup onto
        // the SAME cellXf index the cell-level pass already minted -- not a second,
        // near-duplicate record.
        assert_eq!(rows["sheet1"][&9], style_attrs_effective["sheet1"][&(1, 1)]);
    }

    #[test]
    fn copy_style_on_a_from_scratch_vm_survives_a_save_and_reload() {
        let mut vm = Vm::new();
        vm.cells_mut().insert(
            (1, 1),
            CellContent {
                formula: None,
                value: Variant::Str("styled".into()),
            },
        );
        vm.cells_mut().insert(
            (2, 2),
            CellContent {
                formula: None,
                value: Variant::Str("plain".into()),
            },
        );
        vm.set_style_on_sheet(
            "sheet1",
            1,
            1,
            1,
            1,
            &style_attr_edit(StyleAttrEdit {
                font: Some(reader::FontEdit {
                    bold: Some(true),
                    ..Default::default()
                }),
                ..Default::default()
            }),
        );
        vm.copy_style_on_sheet("sheet1", (1, 1), 2, 2, 2, 2);

        let path = "/tmp/elixcee_test_copy_style_from_scratch.xlsx";
        save_workbook_impl(&vm, path).expect("save should succeed");

        let bytes = std::fs::read(path).expect("read output");
        let mut zip = zip::ZipArchive::new(std::io::Cursor::new(bytes)).expect("open zip");
        let mut styles_xml = String::new();
        std::io::Read::read_to_string(
            &mut zip.by_name("xl/styles.xml").expect("styles.xml"),
            &mut styles_xml,
        )
        .expect("read styles.xml");
        assert!(styles_xml.contains("<b val=\"1\"/>"));

        let mut sheet_xml = String::new();
        std::io::Read::read_to_string(
            &mut zip.by_name("xl/worksheets/sheet1.xml").expect("sheet1.xml"),
            &mut sheet_xml,
        )
        .expect("read sheet1.xml");
        // Both cells must share the SAME non-default style index.
        let a1_style = sheet_xml
            .split("r=\"A1\"")
            .nth(1)
            .and_then(|s| s.split('>').next())
            .and_then(|s| s.split("s=\"").nth(1))
            .and_then(|s| s.split('"').next())
            .expect("A1 has an s= attribute");
        let b2_style = sheet_xml
            .split("r=\"B2\"")
            .nth(1)
            .and_then(|s| s.split('>').next())
            .and_then(|s| s.split("s=\"").nth(1))
            .and_then(|s| s.split('"').next())
            .expect("B2 has an s= attribute");
        assert_eq!(a1_style, b2_style);
        assert_ne!(a1_style, "0");

        let _ = std::fs::remove_file(path);
    }

    #[test]
    fn set_style_on_a_from_scratch_vm_survives_a_save_and_reload() {
        let mut vm = Vm::new();
        vm.cells_mut().insert(
            (1, 1),
            CellContent {
                formula: None,
                value: Variant::Str("hi".into()),
            },
        );
        vm.set_style_on_sheet(
            "sheet1",
            1,
            1,
            1,
            1,
            &style_attr_edit(StyleAttrEdit {
                font: Some(reader::FontEdit {
                    bold: Some(true),
                    ..Default::default()
                }),
                ..Default::default()
            }),
        );

        let path = "/tmp/elixcee_test_set_style_from_scratch.xlsx";
        save_workbook_impl(&vm, path).expect("save should succeed");

        let bytes = std::fs::read(path).expect("read output");
        let mut zip = zip::ZipArchive::new(std::io::Cursor::new(bytes)).expect("open zip");
        let mut styles_xml = String::new();
        std::io::Read::read_to_string(
            &mut zip.by_name("xl/styles.xml").expect("styles.xml"),
            &mut styles_xml,
        )
        .expect("read styles.xml");
        assert!(styles_xml.contains("<b val=\"1\"/>"));

        let _ = std::fs::remove_file(path);
    }

    #[test]
    fn set_row_style_and_set_column_style_survive_a_save_and_reload() {
        let mut vm = Vm::new();
        vm.set_row_style_on_sheet(
            "sheet1",
            3,
            &style_attr_edit(StyleAttrEdit {
                font: Some(reader::FontEdit {
                    bold: Some(true),
                    ..Default::default()
                }),
                ..Default::default()
            }),
        );
        vm.set_column_style_on_sheet(
            "sheet1",
            2,
            &style_attr_edit(StyleAttrEdit {
                fill: Some(FillEdit {
                    color_argb: "FF4472C4".to_string(),
                }),
                ..Default::default()
            }),
        );

        let path = "/tmp/elixcee_test_row_column_style_from_scratch.xlsx";
        save_workbook_impl(&vm, path).expect("save should succeed");

        let bytes = std::fs::read(path).expect("read output");
        let mut zip = zip::ZipArchive::new(std::io::Cursor::new(bytes)).expect("open zip");
        let mut styles_xml = String::new();
        std::io::Read::read_to_string(
            &mut zip.by_name("xl/styles.xml").expect("styles.xml"),
            &mut styles_xml,
        )
        .expect("read styles.xml");
        assert!(styles_xml.contains("<b val=\"1\"/>"));
        assert!(styles_xml.contains("<fgColor rgb=\"FF4472C4\"/>"));

        let mut sheet_xml = String::new();
        std::io::Read::read_to_string(
            &mut zip.by_name("xl/worksheets/sheet1.xml").expect("sheet1.xml"),
            &mut sheet_xml,
        )
        .expect("read sheet1.xml");
        assert!(sheet_xml.contains("customFormat=\"1\""));
        assert!(sheet_xml.contains("<row r=\"3\""));
        assert!(sheet_xml.contains("<col min=\"2\" max=\"2\""));

        let _ = std::fs::remove_file(path);
    }

    #[test]
    fn a_cells_own_set_style_wins_over_its_rows_default_style_on_reload() {
        // Real Excel precedence: a cell's own explicit s= always overrides its row's
        // customFormat default -- this project's job is only to persist both facts
        // independently (row_styles vs. cell_style_indices are separate fields), never
        // to resolve precedence itself.
        let mut vm = Vm::new();
        vm.cells_mut().insert(
            (3, 1),
            CellContent {
                formula: None,
                value: Variant::Str("own style".into()),
            },
        );
        vm.set_style_on_sheet(
            "sheet1",
            3,
            1,
            3,
            1,
            &style_attr_edit(StyleAttrEdit {
                font: Some(reader::FontEdit {
                    italic: Some(true),
                    ..Default::default()
                }),
                ..Default::default()
            }),
        );
        vm.set_row_style_on_sheet(
            "sheet1",
            3,
            &style_attr_edit(StyleAttrEdit {
                font: Some(reader::FontEdit {
                    bold: Some(true),
                    ..Default::default()
                }),
                ..Default::default()
            }),
        );

        let path = "/tmp/elixcee_test_row_style_vs_cell_style_precedence.xlsx";
        save_workbook_impl(&vm, path).expect("save should succeed");

        let bytes = std::fs::read(path).expect("read output");
        let mut zip = zip::ZipArchive::new(std::io::Cursor::new(bytes)).expect("open zip");
        let mut sheet_xml = String::new();
        std::io::Read::read_to_string(
            &mut zip.by_name("xl/worksheets/sheet1.xml").expect("sheet1.xml"),
            &mut sheet_xml,
        )
        .expect("read sheet1.xml");
        // The <row> element carries the row's own default style index...
        let row_style = sheet_xml
            .split("<row r=\"3\"")
            .nth(1)
            .and_then(|s| s.split('>').next())
            .and_then(|s| s.split("s=\"").nth(1))
            .and_then(|s| s.split('"').next())
            .expect("row 3 has an s= attribute")
            .to_string();
        // ...and the cell keeps its OWN, different style index, not the row's.
        let cell_style = sheet_xml
            .split("r=\"A3\"")
            .nth(1)
            .and_then(|s| s.split('>').next())
            .and_then(|s| s.split("s=\"").nth(1))
            .and_then(|s| s.split('"').next())
            .expect("A3 has an s= attribute");
        assert_ne!(row_style, cell_style);

        let _ = std::fs::remove_file(path);
    }

    #[test]
    fn insert_rows_on_sheet_shifts_row_styles() {
        let mut vm = Vm::new();
        vm.row_styles.insert(
            "sheet1".to_string(),
            std::collections::HashMap::from([(5u32, 3u32)]),
        );
        vm.insert_rows_on_sheet("sheet1", 1, 2).unwrap();
        assert_eq!(vm.row_styles.get("sheet1").unwrap().get(&7), Some(&3));
        assert!(!vm.row_styles.get("sheet1").unwrap().contains_key(&5));
    }

    #[test]
    fn delete_rows_on_sheet_drops_a_row_style_inside_the_deleted_band() {
        let mut vm = Vm::new();
        vm.row_styles.insert(
            "sheet1".to_string(),
            std::collections::HashMap::from([(5u32, 3u32)]),
        );
        vm.delete_rows_on_sheet("sheet1", 4, 3).unwrap();
        assert!(vm.row_styles.get("sheet1").unwrap().is_empty());
    }

    #[test]
    fn insert_cols_on_sheet_shifts_column_styles() {
        let mut vm = Vm::new();
        vm.column_styles
            .insert("sheet1".to_string(), vec![(3, 5, 3u32)]);
        vm.insert_cols_on_sheet("sheet1", 1, 2).unwrap();
        assert_eq!(vm.column_styles.get("sheet1").unwrap(), &vec![(5, 7, 3)]);
    }

    #[test]
    fn rename_sheet_re_keys_row_styles_and_column_styles() {
        let mut vm = Vm::new();
        vm.row_styles.insert(
            "sheet1".to_string(),
            std::collections::HashMap::from([(3u32, 5u32)]),
        );
        vm.column_styles
            .insert("sheet1".to_string(), vec![(1, 2, 7)]);
        vm.pending_row_styles.insert(
            "sheet1".to_string(),
            std::collections::HashMap::from([(9u32, StyleAttrEdit::default())]),
        );
        vm.rename_sheet("Sheet1", "Renamed").unwrap();
        assert!(!vm.row_styles.contains_key("sheet1"));
        assert_eq!(vm.row_styles.get("renamed").unwrap().get(&3), Some(&5));
        assert_eq!(vm.column_styles.get("renamed").unwrap(), &vec![(1, 2, 7)]);
        assert!(
            vm.pending_row_styles
                .get("renamed")
                .unwrap()
                .contains_key(&9)
        );
    }

    #[test]
    fn remove_sheet_clears_row_styles_and_column_styles() {
        // delete_sheet no-ops on the ACTIVE sheet (matches every other remove_sheet
        // test in this codebase) -- "Sheet1" stays active by construction, so create
        // and delete a second, non-active sheet instead.
        let mut vm = Vm::new();
        vm.ensure_sheet("Sheet2");
        vm.row_styles.insert(
            "sheet2".to_string(),
            std::collections::HashMap::from([(3u32, 5u32)]),
        );
        vm.column_styles
            .insert("sheet2".to_string(), vec![(1, 2, 7)]);
        vm.delete_sheet("Sheet2").unwrap();
        assert!(!vm.row_styles.contains_key("sheet2"));
        assert!(!vm.column_styles.contains_key("sheet2"));
    }

    #[test]
    fn test_save_ods_roundtrip() {
        use calamine::{Reader, open_workbook_auto};

        let mut vm = Vm::new();
        vm.cells_mut().insert(
            (1, 1),
            CellContent {
                formula: None,
                value: Variant::Integer(42),
            },
        );
        vm.cells_mut().insert(
            (1, 2),
            CellContent {
                formula: None,
                value: Variant::Str("hello".into()),
            },
        );
        vm.cells_mut().insert(
            (2, 1),
            CellContent {
                formula: None,
                value: Variant::Boolean(true),
            },
        );

        let path = "/tmp/elixcee_test_ods.ods";
        save_workbook_impl(&vm, path).expect("ODS save should succeed");

        // Reload with calamine
        let mut wb = open_workbook_auto(path).expect("ODS open should succeed");
        let range = wb.worksheet_range("sheet1").expect("sheet1 should exist");
        let cells: Vec<_> = range.cells().collect();
        assert!(!cells.is_empty(), "ODS file should have cells");
    }

    #[test]
    fn test_save_workbook_multi_sheet() {
        let mut vm = Vm::new();
        vm.cells_mut().insert(
            (1, 1),
            CellContent {
                formula: None,
                value: Variant::Integer(1),
            },
        );
        vm.ensure_sheet("sheet2");
        let prev = vm.active_sheet.clone();
        vm.active_sheet = "sheet2".into();
        vm.cells_mut().insert(
            (1, 1),
            CellContent {
                formula: None,
                value: Variant::Integer(2),
            },
        );
        vm.active_sheet = prev;

        let path = "/tmp/elixcee_test_multisheet.xlsx";
        save_workbook_impl(&vm, path).expect("save should succeed");

        let mut wb: Xlsx<_> = open_workbook(path).expect("open should succeed");
        assert!(wb.worksheet_range("sheet1").is_ok(), "sheet1 should exist");
        assert!(wb.worksheet_range("sheet2").is_ok(), "sheet2 should exist");
    }

    // 0.10.0-A: build_xlsx_workbook must preserve a surviving sheet's original sheetId
    // (see WorksheetOrigin's own doc comment for why -- this is the one identifier
    // snapshot.rs's stable_id already treats as cross-save-stable) instead of always
    // renumbering positionally, while a sheet with no known origin still gets a fresh,
    // non-colliding id.
    #[test]
    fn build_xlsx_workbook_preserves_original_sheet_ids_and_assigns_fresh_ones_for_new_sheets() {
        let mut origins = std::collections::HashMap::new();
        origins.insert(
            "sheet1".to_string(),
            WorksheetOrigin {
                original_sheet_id: Some("7".to_string()),
                original_workbook_rel_id: Some("rId3".to_string()),
                original_part_name: Some("xl/worksheets/sheet2.xml".to_string()),
                original_display_name: Some("Sheet1".to_string()),
            },
        );
        origins.insert(
            "sheet2".to_string(),
            WorksheetOrigin {
                original_sheet_id: Some("2".to_string()),
                original_workbook_rel_id: None,
                original_part_name: None,
                original_display_name: None,
            },
        );
        // "newsheet" is deliberately absent from `origins` -- a sheet created purely
        // in-VBA, or one populate_from_sheets never saw.
        let plans = plan_worksheet_output(
            &[
                "sheet1".to_string(),
                "sheet2".to_string(),
                "newsheet".to_string(),
            ],
            &origins,
            &[],
        );
        let xml = build_xlsx_workbook(&plans, &[], &OpaqueWorkbookFragments::default());

        assert!(
            xml.contains("<sheet name=\"Sheet1\" sheetId=\"7\" r:id=\"rId1\"/>"),
            "expected sheet1 to keep its original sheetId 7 and original-case display name: {xml}"
        );
        assert!(
            xml.contains("<sheet name=\"sheet2\" sheetId=\"2\" r:id=\"rId2\"/>"),
            "expected sheet2 (no display name recorded) to fall back to its lookup key: {xml}"
        );
        // Fresh id must not collide with any preserved original id (max is 7) --
        // asserting it's strictly greater than 7 rather than a specific number, since
        // the exact fresh value is an implementation detail this test shouldn't pin down.
        let newsheet_id: u32 = xml
            .lines()
            .find(|l| l.contains("name=\"newsheet\""))
            .and_then(|l| l.split("sheetId=\"").nth(1))
            .and_then(|rest| rest.split('"').next())
            .and_then(|id| id.parse().ok())
            .expect("newsheet should have a numeric sheetId");
        assert!(
            newsheet_id > 7,
            "fresh sheetId {newsheet_id} must not collide with the highest preserved original id (7)"
        );
        assert!(
            xml.contains("r:id=\"rId3\""),
            "newsheet's r:id must still be positional: {xml}"
        );

        // 0.10.0-D, D1: sheet1's output part name is its ORIGIN's part name
        // (sheet2.xml), not a position-derived sheet1.xml.
        assert_eq!(plans[0].output_part_name, "xl/worksheets/sheet2.xml");
        assert!(plans[0].is_existing);
        // sheet2 has a sheetId but no original_part_name (e.g. an .ods-sourced origin) --
        // treated as needing a fresh part name, same as a brand-new sheet.
        assert!(!plans[1].is_existing);
        // newsheet's fresh part name must not collide with sheet1's real original
        // (sheet2.xml) -- it starts counting from that number, not from 0.
        assert_ne!(plans[2].output_part_name, "xl/worksheets/sheet2.xml");
        assert_ne!(plans[1].output_part_name, plans[2].output_part_name);
    }

    #[test]
    fn build_xlsx_workbook_assigns_sequential_ids_when_no_sheet_has_a_known_origin() {
        let origins = std::collections::HashMap::new();
        let plans = plan_worksheet_output(&["a".to_string(), "b".to_string()], &origins, &[]);
        let xml = build_xlsx_workbook(&plans, &[], &OpaqueWorkbookFragments::default());
        assert!(
            xml.contains("<sheet name=\"a\" sheetId=\"1\" r:id=\"rId1\"/>"),
            "{xml}"
        );
        assert!(
            xml.contains("<sheet name=\"b\" sheetId=\"2\" r:id=\"rId2\"/>"),
            "{xml}"
        );
    }

    #[test]
    fn external_references_rewrite_to_fresh_carried_relationship_ids() {
        let owner = r#"<externalReferences xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><externalReference r:id="rId9"/></externalReferences>"#;
        let rels = r#"<Relationships><Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/></Relationships>"#;
        let carried = vec![(
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink"
                .to_string(),
            "externalLinks/externalLink1.xml".to_string(),
        )];
        let rewritten =
            rewrite_external_references_xml(owner, rels, &carried, 8).expect("owner should map");
        assert!(rewritten.contains(r#"r:id="rId8""#), "{rewritten}");
        assert!(!rewritten.contains(r#"r:id="rId9""#), "{rewritten}");
    }

    #[test]
    fn external_references_are_dropped_when_their_relationship_is_not_carried() {
        let owner = r#"<externalReferences xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><externalReference r:id="rId9"/></externalReferences>"#;
        let rels = r#"<Relationships><Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="https://example.invalid/book.xlsx"/></Relationships>"#;
        assert!(rewrite_external_references_xml(owner, rels, &[], 8).is_none());
    }

    #[test]
    fn relationship_owner_requires_a_surviving_internal_target() {
        let owner = r#"<drawing xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId4"/>"#;
        let rels = r#"<Relationships><Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>"#;
        let mut surviving = std::collections::HashSet::new();
        surviving.insert("xl/drawings/drawing1.xml".to_string());
        let mut relationship_parts = std::collections::HashMap::new();
        relationship_parts.insert(
            "xl/drawings/_rels/drawing1.xml.rels".to_string(),
            "<Relationships/>".to_string(),
        );
        assert!(relationship_owner_graph_is_connected(
            owner,
            rels,
            "xl/worksheets/_rels/sheet1.xml.rels",
            &relationship_parts,
            &surviving
        ));
        surviving.clear();
        assert!(!relationship_owner_graph_is_connected(
            owner,
            rels,
            "xl/worksheets/_rels/sheet1.xml.rels",
            &relationship_parts,
            &surviving
        ));
    }

    #[test]
    fn merge_rect_to_a1_formats_a_multi_cell_range() {
        assert_eq!(merge_rect_to_a1(&((1, 2), (1, 4))), "B1:D1");
    }

    #[test]
    fn merge_rect_to_a1_formats_a_single_cell_range() {
        assert_eq!(merge_rect_to_a1(&((3, 3), (3, 3))), "C3:C3");
    }
}

// ── Differential read tests: calamine (oracle) vs hand-written reader ─────────
#[cfg(test)]
mod chart_rewrite_sweep_tests;
#[cfg(test)]
mod drawing_rewrite_sweep_tests;
#[cfg(test)]
mod lib_helper_tests;
#[cfg(test)]
mod save_edit_tests;
#[cfg(test)]
mod diff_reader_tests {
    use super::*;
    use crate::reader::{SheetCell, read_workbook as rd};
    use calamine::{Data, Reader, Xlsx, open_workbook, open_workbook_auto};

    fn calamine_cell_to_variant(d: &Data) -> Option<Variant> {
        match d {
            Data::String(s) => Some(Variant::Str(s.clone().into())),
            Data::Float(f) => {
                if f.fract() == 0.0 && *f >= i64::MIN as f64 && *f <= i64::MAX as f64 {
                    Some(Variant::Integer(*f as i64))
                } else {
                    Some(Variant::Float(*f))
                }
            }
            Data::Bool(b) => Some(Variant::Boolean(*b)),
            _ => None,
        }
    }

    fn rd_cell_to_variant(c: &SheetCell) -> Variant {
        match c {
            SheetCell::Integer(n) => Variant::Integer(*n),
            SheetCell::Float(f) => Variant::Float(*f),
            SheetCell::Str(s) => Variant::Str(s.clone()),
            SheetCell::Bool(b) => Variant::Boolean(*b),
            SheetCell::Error(e) => Variant::Error(e.clone()),
        }
    }

    fn calamine_xlsx_cells(
        path: &str,
        sheet: &str,
    ) -> std::collections::HashMap<(u32, u32), Variant> {
        let mut wb: Xlsx<_> = open_workbook(path).unwrap();
        let range = wb.worksheet_range(sheet).unwrap();
        let (sr, sc) = range.start().unwrap_or((0, 0));
        range
            .cells()
            .filter_map(|(r, c, d)| {
                calamine_cell_to_variant(d).map(|v| ((r as u32 + sr + 1, c as u32 + sc + 1), v))
            })
            .collect()
    }

    fn rd_xlsx_cells(path: &str, sheet: &str) -> std::collections::HashMap<(u32, u32), Variant> {
        rd(path)
            .unwrap()
            .into_iter()
            .find(|s| s.name == sheet)
            .unwrap()
            .cells
            .iter()
            .map(|(&k, v)| (k, rd_cell_to_variant(v)))
            .collect()
    }

    fn calamine_ods_cells(
        path: &str,
        sheet: &str,
    ) -> std::collections::HashMap<(u32, u32), Variant> {
        let mut wb = open_workbook_auto(path).unwrap();
        let range = wb.worksheet_range(sheet).unwrap();
        let (sr, sc) = range.start().unwrap_or((0, 0));
        range
            .cells()
            .filter_map(|(r, c, d)| {
                calamine_cell_to_variant(d).map(|v| ((r as u32 + sr + 1, c as u32 + sc + 1), v))
            })
            .collect()
    }

    fn rd_ods_cells(path: &str, sheet: &str) -> std::collections::HashMap<(u32, u32), Variant> {
        rd(path)
            .unwrap()
            .into_iter()
            .find(|s| s.name == sheet)
            .unwrap()
            .cells
            .iter()
            .map(|(&k, v)| (k, rd_cell_to_variant(v)))
            .collect()
    }

    #[test]
    // 3.14 is an arbitrary decimal test value covering a float cell type, not π.
    #[allow(clippy::approx_constant)]
    fn diff_xlsx_all_types() {
        let mut vm = Vm::new();
        vm.cells_mut().insert(
            (1, 1),
            CellContent {
                formula: None,
                value: Variant::Integer(42),
            },
        );
        vm.cells_mut().insert(
            (2, 1),
            CellContent {
                formula: None,
                value: Variant::Str("hello".into()),
            },
        );
        vm.cells_mut().insert(
            (3, 1),
            CellContent {
                formula: None,
                value: Variant::Float(3.14),
            },
        );
        vm.cells_mut().insert(
            (4, 1),
            CellContent {
                formula: None,
                value: Variant::Boolean(true),
            },
        );
        vm.cells_mut().insert(
            (5, 1),
            CellContent {
                formula: None,
                value: Variant::Str(" leading and trailing ".into()),
            },
        );

        let path = "/tmp/elixcee_diff_xlsx.xlsx";
        save_workbook_impl(&vm, path).unwrap();

        let cal = calamine_xlsx_cells(path, "sheet1");
        let mine = rd_xlsx_cells(path, "sheet1");
        assert_eq!(cal, mine, "XLSX diff failed");
    }

    #[test]
    fn diff_xlsx_multi_sheet() {
        let mut vm = Vm::new();
        vm.cells_mut().insert(
            (1, 1),
            CellContent {
                formula: None,
                value: Variant::Integer(1),
            },
        );
        vm.ensure_sheet("sheet2");
        let prev = vm.active_sheet.clone();
        vm.active_sheet = "sheet2".into();
        vm.cells_mut().insert(
            (2, 3),
            CellContent {
                formula: None,
                value: Variant::Str("s2".into()),
            },
        );
        vm.active_sheet = prev;

        let path = "/tmp/elixcee_diff_multi.xlsx";
        save_workbook_impl(&vm, path).unwrap();

        for sheet in &["sheet1", "sheet2"] {
            let cal = calamine_xlsx_cells(path, sheet);
            let mine = rd_xlsx_cells(path, sheet);
            assert_eq!(cal, mine, "XLSX multi-sheet diff failed for {}", sheet);
        }
    }

    // Every test above round-trips a file elixcee itself wrote — it proves the
    // writer and reader agree with each other via calamine, not that either
    // agrees with a real, independent producer. `source.xlsx`/`source.ods`
    // are generated by real LibreOffice (see tests/fixtures/e2e/README.md),
    // exercising real-world encoding elixcee's own writer never produces:
    // ODS `number-columns-repeated`, non-contiguous XLSX `<row r="...">`
    // numbering from a dropped blank row, and a shared string split across
    // multiple `<r><t>` rich-text runs.
    fn e2e_fixture(name: &str) -> String {
        std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("tests/fixtures/e2e")
            .join(name)
            .to_str()
            .unwrap()
            .to_string()
    }

    #[test]
    fn diff_real_producer_xlsx() {
        let path = e2e_fixture("source.xlsx");
        let cal = calamine_xlsx_cells(&path, "source");
        let mine = rd_xlsx_cells(&path, "source");
        assert_eq!(cal, mine, "real-LibreOffice-produced XLSX diff failed");
        assert_eq!(
            mine.get(&(2, 4)),
            Some(&Variant::Str("quote \" amp & lt < gt >".into())),
            "named-entity decoding on a real producer's sharedStrings.xml"
        );
        assert_eq!(
            mine.get(&(3, 4)),
            Some(&Variant::Str("unicode: café ★ 日本語".into())),
            "multi-run <si> (split across two <r><t> runs by a real producer) must concatenate"
        );
        assert!(
            !mine.contains_key(&(4, 1)),
            "row 4 is blank and dropped entirely from <sheetData> by the real producer"
        );
        assert_eq!(
            mine.get(&(5, 4)),
            Some(&Variant::Str("after-column-gap".into())),
            "real content after 3 leading blank columns"
        );
        assert_eq!(
            mine.get(&(9, 1)),
            Some(&Variant::Str("Carol".into())),
            "row numbering after 4 dropped blank rows (4,6,7,8) stays non-contiguous, not shifted"
        );
    }

    #[test]
    fn diff_real_producer_ods() {
        let path = e2e_fixture("source.ods");
        let cal = calamine_ods_cells(&path, "source");
        let mine = rd_ods_cells(&path, "source");
        assert_eq!(cal, mine, "real-LibreOffice-produced ODS diff failed");
        assert_eq!(
            mine.get(&(2, 4)),
            Some(&Variant::Str("quote \" amp & lt < gt >".into()))
        );
        assert_eq!(
            mine.get(&(5, 4)),
            Some(&Variant::Str("after-column-gap".into())),
            "table:number-columns-repeated=\"3\" followed by real content in the same row must not shift its column"
        );
        assert_eq!(
            mine.get(&(9, 1)),
            Some(&Variant::Str("Carol".into())),
            "table:number-rows-repeated=\"3\" must advance the row counter by 3, not 1"
        );
    }

    #[test]
    fn diff_ods_all_types() {
        let mut vm = Vm::new();
        vm.cells_mut().insert(
            (1, 1),
            CellContent {
                formula: None,
                value: Variant::Integer(42),
            },
        );
        vm.cells_mut().insert(
            (1, 2),
            CellContent {
                formula: None,
                value: Variant::Str("hello".into()),
            },
        );
        vm.cells_mut().insert(
            (2, 1),
            CellContent {
                formula: None,
                value: Variant::Boolean(true),
            },
        );
        vm.cells_mut().insert(
            (3, 1),
            CellContent {
                formula: None,
                value: Variant::Float(1.5),
            },
        );
        vm.cells_mut().insert(
            (4, 1),
            CellContent {
                formula: None,
                value: Variant::Str(" padded ".into()),
            },
        );

        let path = "/tmp/elixcee_diff_ods.ods";
        save_workbook_impl(&vm, path).unwrap();

        let cal = calamine_ods_cells(path, "sheet1");
        let mine = rd_ods_cells(path, "sheet1");
        assert_eq!(cal, mine, "ODS diff failed");
    }

    /// Every autofilter criteria kind written by `build_filter_column_xml`
    /// must survive save -> reload unchanged; a lossy writer silently changes
    /// which rows Excel hides on open.
    #[test]
    fn autofilter_criteria_of_every_kind_round_trip_through_save() {
        use reader::{DateGroupItem, FilterCriteria};
        use std::io::Read;
        let mut vm = Vm::new();
        for row in 1..=6 {
            for col in 1..=5 {
                vm.set_cell_value(row, col, Variant::Integer((row * 10 + col) as i64))
                    .unwrap();
            }
        }
        vm.add_autofilter_on_sheet("sheet1", ((1, 1), (6, 5)));
        let criteria = vec![
            FilterCriteria::Values(vec!["21".into(), "a&b".into()]),
            FilterCriteria::Custom {
                op1: "greaterThan".into(),
                val1: "20".into(),
                and: true,
                op2: Some("lessThan".into()),
                val2: Some("<50".into()),
            },
            FilterCriteria::Blank,
            FilterCriteria::Top10 {
                top: false,
                percent: true,
                val: 2.5,
            },
            FilterCriteria::DateGroup(vec![DateGroupItem {
                year: Some(2026),
                month: Some(11),
                day: None,
                hour: None,
                minute: None,
                second: None,
                date_time_grouping: "month".into(),
            }]),
        ];
        for (offset, c) in criteria.iter().enumerate() {
            vm.set_filter_column_on_sheet("sheet1", offset as u32, c.clone())
                .unwrap();
        }
        assert!(
            vm.set_filter_column_on_sheet("sheet1", 5, FilterCriteria::Blank)
                .is_err(),
            "a column outside the autofilter ref must be rejected"
        );

        let dir = std::env::temp_dir().join(format!(
            "elixcee-autofilter-roundtrip-{}",
            std::process::id()
        ));
        std::fs::create_dir_all(&dir).unwrap();
        let path = dir.join("af.xlsx");
        save_workbook(&vm, path.to_str().unwrap()).unwrap();

        let mut archive = zip::ZipArchive::new(std::fs::File::open(&path).unwrap()).unwrap();
        let mut sheet = String::new();
        archive
            .by_name("xl/worksheets/sheet1.xml")
            .unwrap()
            .read_to_string(&mut sheet)
            .unwrap();
        for needle in [
            r#"<autoFilter ref="A1:E6">"#,
            r#"<filterColumn colId="0"><filters><filter val="21"/><filter val="a&amp;b"/></filters></filterColumn>"#,
            r#"<customFilters and="1"><customFilter operator="greaterThan" val="20"/><customFilter operator="lessThan" val="&lt;50"/></customFilters>"#,
            r#"<filterColumn colId="2"><filters blank="1"/></filterColumn>"#,
            r#"<top10 top="0" percent="1" val="2.5"/>"#,
            r#"<dateGroupItem year="2026" month="11" dateTimeGrouping="month"/>"#,
        ] {
            assert!(sheet.contains(needle), "missing {needle:?} in\n{sheet}");
        }

        let mut reloaded = Vm::new();
        reloaded.load_workbook_file(path.to_str().unwrap()).unwrap();
        let af = reloaded
            .autofilters
            .get("sheet1")
            .expect("autofilter reloaded");
        assert_eq!(af.ref_range, ((1, 1), (6, 5)));
        let mut columns: Vec<_> = af.columns.iter().collect();
        columns.sort_by_key(|c| c.col_offset);
        let got: Vec<_> = columns.iter().map(|c| c.criteria.clone()).collect();
        assert_eq!(got, criteria);
        let _ = std::fs::remove_dir_all(dir);
    }

    fn single_sheet_xlsx(sheet_xml: &str, tag: &str) -> std::path::PathBuf {
        use std::io::{Cursor, Write};
        use zip::write::ZipWriter;
        let mut zip = ZipWriter::new(Cursor::new(Vec::<u8>::new()));
        for (name, body) in [
            (
                "[Content_Types].xml",
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>"#,
            ),
            (
                "_rels/.rels",
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>"#,
            ),
            (
                "xl/workbook.xml",
                r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
            ),
            (
                "xl/_rels/workbook.xml.rels",
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
            ),
            ("xl/worksheets/sheet1.xml", sheet_xml),
        ] {
            zip.start_file(name, zip::write::SimpleFileOptions::default())
                .unwrap();
            zip.write_all(body.as_bytes()).unwrap();
        }
        let dir = std::env::temp_dir().join(format!("elixcee-{tag}-{}", std::process::id()));
        std::fs::create_dir_all(&dir).unwrap();
        let path = dir.join("source.xlsx");
        std::fs::write(&path, zip.finish().unwrap().into_inner()).unwrap();
        path
    }

    fn saved_sheet1(vm: &Vm, path: &std::path::Path) -> String {
        use std::io::Read;
        save_workbook(vm, path.to_str().unwrap()).unwrap();
        let mut archive = zip::ZipArchive::new(std::fs::File::open(path).unwrap()).unwrap();
        let mut sheet = String::new();
        archive
            .by_name("xl/worksheets/sheet1.xml")
            .unwrap()
            .read_to_string(&mut sheet)
            .unwrap();
        sheet
    }

    #[test]
    fn corrected_f_dist_density_survives_recalculation_and_reload() {
        let mut vm = Vm::new();
        vm.set_cell_formula(1, 1, "=F.DIST(0.25,2,2,FALSE)")
            .unwrap();
        vm.recalculate_all().unwrap();
        let path = std::env::temp_dir().join(format!("elixcee-f-dist-{}.xlsx", std::process::id()));
        save_workbook(&vm, path.to_str().unwrap()).unwrap();
        let mut reloaded = Vm::new();
        reloaded.load_workbook_file(path.to_str().unwrap()).unwrap();
        assert!(matches!(reloaded.get_cell(1, 1), Variant::Float(v) if (v - 0.64).abs() < 1e-9));
        std::fs::remove_file(path).unwrap();
    }

    #[test]
    fn sort_moves_direct_styles_and_pending_formats_through_save_and_reload() {
        let sheet = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>"#;
        let empty = single_sheet_xlsx(sheet, "sort-style-roundtrip");
        let dir = empty.parent().unwrap();
        let original = dir.join("styled.xlsx");
        let mut seed = Vm::new();
        seed.write_rect(
            "sheet1",
            (1, 1),
            &[
                vec![Variant::Str("Amount".into())],
                vec![Variant::Integer(200)],
                vec![Variant::Integer(100)],
                vec![Variant::Integer(300)],
                vec![Variant::Integer(300)],
            ],
        );
        seed.set_cell_formula(2, 2, "=A2+1").unwrap();
        seed.set_cell_value(3, 3, Variant::Str("outside".into()))
            .unwrap();
        let bold = vm::StyleAttrEdit {
            font: Some(reader::FontEdit {
                bold: Some(true),
                ..Default::default()
            }),
            ..Default::default()
        };
        for (row, col) in [(1, 1), (2, 1), (3, 3), (5, 2)] {
            seed.set_style_on_sheet("sheet1", row, col, row, col, &bold);
        }
        seed.recalculate_all().unwrap();
        save_workbook(&seed, original.to_str().unwrap()).unwrap();

        let mut vm = Vm::new();
        vm.load_workbook_file(original.to_str().unwrap()).unwrap();
        let bold_index = vm.cell_style_indices["sheet1"][&(2, 1)];
        vm.set_number_format_on_sheet("sheet1", 3, 1, 3, 1, "0.000");
        vm.sort_range_on_sheet("sheet1", 1, 1, 5, 2, 1, false, true);
        assert_eq!(vm.get_cell(2, 1), Variant::Integer(100));
        assert_eq!(
            vm.cell_style_indices["sheet1"].get(&(3, 1)),
            Some(&bold_index)
        );
        assert_eq!(
            vm.cell_number_format_on_sheet("sheet1", 2, 1),
            Some("0.000")
        );
        assert!(vm.undo_edit());
        assert_eq!(vm.get_cell(2, 1), Variant::Integer(200));
        assert_eq!(
            vm.cell_style_indices["sheet1"].get(&(2, 1)),
            Some(&bold_index)
        );
        assert_eq!(
            vm.cell_number_format_on_sheet("sheet1", 3, 1),
            Some("0.000")
        );
        assert!(vm.redo_edit());

        let output = dir.join("sorted.xlsx");
        let saved = saved_sheet1(&vm, &output);
        assert!(saved.contains("<f>A3+1</f>"), "{saved}");
        let mut reloaded = Vm::new();
        reloaded
            .load_workbook_file(output.to_str().unwrap())
            .unwrap();
        let styles = &reloaded.cell_style_indices["sheet1"];
        for pos in [(1, 1), (3, 1), (3, 3), (5, 2)] {
            assert_eq!(styles.get(&pos), Some(&bold_index), "{pos:?}");
        }
        for pos in [(2, 1), (4, 1), (5, 1), (4, 2)] {
            assert_ne!(styles.get(&pos), Some(&bold_index), "{pos:?}");
        }
        assert_eq!(reloaded.get_cell(3, 1), Variant::Integer(200));
        assert_eq!(reloaded.get_cell(3, 2), Variant::Integer(201));
        assert_eq!(
            reloaded.cell_number_format_on_sheet("sheet1", 2, 1),
            Some("0.000")
        );
        assert_eq!(reloaded.get_cell(3, 3), Variant::Str("outside".into()));
        std::fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn sort_left_to_right_moves_styles_with_columns() {
        let mut vm = Vm::new();
        vm.write_rect(
            "sheet1",
            (1, 1),
            &[vec![
                Variant::Str("Header".into()),
                Variant::Integer(2),
                Variant::Integer(1),
            ]],
        );
        vm.set_number_format_on_sheet("sheet1", 1, 2, 1, 2, "0.000");
        let program = parser::parse(
            "Sub Main()
Range(\"A1:C1\").Sort Key1:=Range(\"B1\"), Header:=xlYes, Orientation:=xlLeftToRight
End Sub",
        )
        .unwrap();
        vm.run_sub(&program, "main").unwrap();
        assert_eq!(vm.get_cell(1, 2), Variant::Integer(1));
        assert_eq!(vm.get_cell(1, 3), Variant::Integer(2));
        assert_eq!(
            vm.cell_number_format_on_sheet("sheet1", 1, 3),
            Some("0.000")
        );
    }

    #[test]
    fn saves_and_reloads_error_codes_outside_the_public_enum() {
        let sheet = concat!(
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">"#,
            r#"<sheetData><row r="1">"#,
            r#"<c r="A1" t="e"><v>#SPILL!</v></c>"#,
            r#"<c r="B1" t="e"><v>#CALC!</v></c>"#,
            r#"<c r="C1" t="e"><v>#BUSY!</v></c>"#,
            r#"<c r="D1" t="e"><v>#N/A</v></c>"#,
            r#"<c r="E1" t="e"><v>#REF!</v></c>"#,
            r#"<c r="F1" t="str"><v>#SPILL!</v></c>"#,
            r#"<c r="G1" t="e"><f>A1</f><v>#SPILL!</v></c>"#,
            r#"<c r="H1" t="e"><v>#FUTURE&amp;TEST!</v></c>"#,
            r#"<c r="I1" t="e"><v>#SPILL!</v></c>"#,
            r#"</row></sheetData></worksheet>"#,
        );
        let source = single_sheet_xlsx(sheet, "opaque-error-roundtrip");
        let dir = source.parent().unwrap();
        let output = dir.join("edited.xlsx");
        let mut vm = Vm::new();
        vm.load_workbook_file(source.to_str().unwrap()).unwrap();
        vm.set_cell_value(2, 7, Variant::Integer(42)).unwrap();
        // Replacing an error with ordinary text of the same spelling changes its type.
        vm.set_cell_value(1, 9, Variant::Str("#SPILL!".into()))
            .unwrap();
        let edited = saved_sheet1(&vm, &output);
        for cell in ["A1", "B1", "C1", "D1", "E1", "G1", "H1"] {
            assert!(
                edited.contains(&format!(r#"<c r="{cell}" t="e">"#)),
                "{edited}"
            );
        }
        for cell in ["F1", "I1"] {
            assert!(
                edited.contains(&format!(r#"<c r="{cell}" t="s">"#)),
                "{edited}"
            );
        }
        assert!(edited.contains("<f>A1</f><v>#SPILL!</v>"));
        assert!(edited.contains("<v>#FUTURE&amp;TEST!</v>"));

        let mut reloaded = Vm::new();
        reloaded
            .load_workbook_file(output.to_str().unwrap())
            .unwrap();
        assert_eq!(reloaded.get_cell(2, 7), Variant::Integer(42));
        assert_eq!(reloaded.get_cell(1, 4), Variant::Error(vm::ExcelError::NA));
        assert_eq!(
            reloaded.get_cell(1, 8),
            Variant::Str("#FUTURE&TEST!".into())
        );
        let saved_again = saved_sheet1(&reloaded, &dir.join("resaved.xlsx"));
        assert_eq!(edited, saved_again);
        std::fs::remove_dir_all(dir).unwrap();
    }

    /// Removing one loaded data-validation rule and shifting another by a row
    /// insert must keep the container's own attributes, recount it, patch only
    /// the shifted `sqref`, and leave every other byte of the surviving rule
    /// (including its `xr:uid`) intact. Removing the last rule must drop the
    /// container, since `CT_DataValidations` requires at least one child.
    #[test]
    fn loaded_data_validations_are_recounted_shifted_and_dropped_when_empty() {
        let sheet = concat!(
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision">"#,
            r#"<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>"#,
            r#"<dataValidations count="2" disablePrompts="1">"#,
            r#"<dataValidation type="whole" allowBlank="1" sqref="A1:A3" xr:uid="{11111111-2222-3333-4444-555555555555}"><formula1>1</formula1><formula2>9</formula2></dataValidation>"#,
            r#"<dataValidation type="list" sqref="B2"><formula1>"a,b"</formula1></dataValidation>"#,
            r#"</dataValidations></worksheet>"#,
        );
        let source = single_sheet_xlsx(sheet, "dv-roundtrip");
        let dir = source.parent().unwrap().to_path_buf();
        let mut vm = Vm::new();
        vm.load_workbook_file(source.to_str().unwrap()).unwrap();
        assert!(vm.remove_data_validation_on_sheet("sheet1", 5).is_err());
        vm.remove_data_validation_on_sheet("sheet1", 1).unwrap();
        vm.insert_rows_on_sheet("sheet1", 1, 1).unwrap();

        let saved = saved_sheet1(&vm, &dir.join("one.xlsx"));
        // Attribute order may change when an attribute is upserted; XML
        // attribute order carries no meaning, so check each one.
        let container = &saved
            [saved.find("<dataValidations").unwrap()..saved.find("</dataValidations>").unwrap()];
        for needle in [
            r#"count="1""#,
            r#"disablePrompts="1""#,
            r#"sqref="A2:A4""#,
            r#"xr:uid="{11111111-2222-3333-4444-555555555555}""#,
            r#"<formula1>1</formula1><formula2>9</formula2>"#,
        ] {
            assert!(
                container.contains(needle),
                "missing {needle:?} in {container}"
            );
        }
        assert_eq!(
            container.matches("<dataValidation ").count(),
            1,
            "{container}"
        );
        assert!(!saved.contains(r#"type="list""#), "{saved}");

        vm.remove_data_validation_on_sheet("sheet1", 0).unwrap();
        let saved = saved_sheet1(&vm, &dir.join("none.xlsx"));
        assert!(!saved.contains("dataValidation"), "{saved}");
        let _ = std::fs::remove_dir_all(dir);
    }
}
