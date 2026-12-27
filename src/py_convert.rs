//! Conversions between Python values and VM values.

use super::*;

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
    pub(super) fn new(code: String) -> Self {
        PyExcelError { code }
    }
    pub(super) fn __repr__(&self) -> String {
        format!("ExcelError('{}')", self.code)
    }
    pub(super) fn __str__(&self) -> String {
        self.code.clone()
    }
    pub(super) fn __eq__(&self, other: &PyExcelError) -> bool {
        self.code == other.code
    }
    pub(super) fn __hash__(&self) -> isize {
        self.code.len() as isize
    }
}

/// Cooperative cancellation handle for a workbook read.
#[cfg(feature = "python")]
#[pyclass(name = "ReadCancellation", from_py_object)]
#[derive(Clone)]
pub struct PyReadCancellation {
    pub(super) flag: Arc<AtomicBool>,
}

#[cfg(feature = "python")]
#[pymethods]
impl PyReadCancellation {
    #[new]
    pub(super) fn new() -> Self {
        Self {
            flag: Arc::new(AtomicBool::new(false)),
        }
    }

    /// Request cancellation of a workbook read using this handle.
    pub(super) fn cancel(&self) {
        self.flag.store(true, Ordering::Relaxed);
    }

    #[getter]
    pub(super) fn cancelled(&self) -> bool {
        self.flag.load(Ordering::Relaxed)
    }
}

// ── Variant ↔ Python conversion ───────────────────────────────────────────────

#[cfg(feature = "python")]
pub(super) fn variant_to_py(py: Python<'_>, v: &Variant) -> Py<PyAny> {
    match v {
        Variant::Integer(n) => (*n).into_pyobject(py).unwrap().into_any().unbind(),
        Variant::Float(f) => (*f).into_pyobject(py).unwrap().into_any().unbind(),
        Variant::Currency(value) => elixcee_types::currency_to_f64(*value)
            .into_pyobject(py)
            .unwrap()
            .into_any()
            .unbind(),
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
pub(super) fn vba_array_to_py(
    py: Python<'_>,
    arr: &vm::VbaArray,
    prefix: &mut Vec<i64>,
) -> Py<PyAny> {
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
pub(super) fn py_to_variant(obj: &Bound<'_, PyAny>) -> PyResult<Variant> {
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
pub(super) fn normalize_color_hex(input: &str) -> PyResult<String> {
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
pub(super) fn dict_str(dict: &Bound<'_, PyDict>, key: &str) -> PyResult<Option<String>> {
    match dict.get_item(key)? {
        Some(v) => Ok(Some(v.extract().map_err(|_| {
            PyErr::new::<pyo3::exceptions::PyTypeError, _>(format!("{key:?} must be a string"))
        })?)),
        None => Ok(None),
    }
}

#[cfg(feature = "python")]
pub(super) fn dict_bool(dict: &Bound<'_, PyDict>, key: &str) -> PyResult<Option<bool>> {
    match dict.get_item(key)? {
        Some(v) => Ok(Some(v.extract().map_err(|_| {
            PyErr::new::<pyo3::exceptions::PyTypeError, _>(format!("{key:?} must be a bool"))
        })?)),
        None => Ok(None),
    }
}

#[cfg(feature = "python")]
pub(super) fn dict_f64(dict: &Bound<'_, PyDict>, key: &str) -> PyResult<Option<f64>> {
    match dict.get_item(key)? {
        Some(v) => Ok(Some(v.extract().map_err(|_| {
            PyErr::new::<pyo3::exceptions::PyTypeError, _>(format!("{key:?} must be a number"))
        })?)),
        None => Ok(None),
    }
}

#[cfg(feature = "python")]
pub(super) fn dict_u32(dict: &Bound<'_, PyDict>, key: &str) -> PyResult<Option<u32>> {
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
pub(super) fn dict_color(dict: &Bound<'_, PyDict>, key: &str) -> PyResult<Option<String>> {
    match dict_str(dict, key)? {
        Some(s) => Ok(Some(normalize_color_hex(&s)?)),
        None => Ok(None),
    }
}

#[cfg(feature = "python")]
pub(super) fn extract_font_edit(dict: &Bound<'_, PyDict>) -> PyResult<reader::FontEdit> {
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
pub(super) fn extract_fill_edit(dict: &Bound<'_, PyDict>) -> PyResult<FillEdit> {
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
pub(super) fn extract_border_side_edit(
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
pub(super) fn extract_border_edit(dict: &Bound<'_, PyDict>) -> PyResult<reader::BorderEdit> {
    Ok(reader::BorderEdit {
        left: extract_border_side_edit(dict, "left")?,
        right: extract_border_side_edit(dict, "right")?,
        top: extract_border_side_edit(dict, "top")?,
        bottom: extract_border_side_edit(dict, "bottom")?,
        diagonal: extract_border_side_edit(dict, "diagonal")?,
    })
}

#[cfg(feature = "python")]
pub(super) fn extract_alignment_edit(dict: &Bound<'_, PyDict>) -> PyResult<reader::AlignmentEdit> {
    Ok(reader::AlignmentEdit {
        horizontal: dict_str(dict, "horizontal")?,
        vertical: dict_str(dict, "vertical")?,
        wrap_text: dict_bool(dict, "wrap_text")?,
        indent: dict_u32(dict, "indent")?,
    })
}

#[cfg(feature = "python")]
pub(super) fn extract_protection_edit(
    dict: &Bound<'_, PyDict>,
) -> PyResult<reader::ProtectionEdit> {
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

/// A document-property date from Python: W3CDTF text as given, or a
/// `datetime` / `date` (`isoformat()`; a naive datetime is taken as UTC).
#[cfg(feature = "python")]
pub(super) fn w3cdtf_from_py(value: &Bound<'_, PyAny>) -> PyResult<String> {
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
pub(super) fn is_whole_axis_span(text: &str, rows: bool) -> bool {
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

/// `set_rich_text`'s *runs*: a string, or a list of strings and run dicts.
#[cfg(feature = "python")]
pub(super) fn py_text_runs(runs: &Bound<'_, PyAny>) -> PyResult<Vec<vm::rich_text::TextRun>> {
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
pub(super) fn text_run_dict<'py>(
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

#[cfg(feature = "python")]
fn dict_value<'py, T>(dict: &Bound<'py, PyDict>, key: &str) -> PyResult<Option<T>>
where
    T: for<'a> pyo3::FromPyObject<'a, 'py>,
{
    match dict.get_item(key)? {
        Some(v) if !v.is_none() => Ok(Some(v.extract::<T>().map_err(|_| {
            PyErr::new::<pyo3::exceptions::PyTypeError, _>(format!("{key:?} has the wrong type"))
        })?)),
        _ => Ok(None),
    }
}

/// The drawing settings of one `add_sheet_chart` series dict.
#[cfg(feature = "python")]
pub(super) fn series_style(item: &Bound<'_, PyDict>) -> PyResult<vm::SeriesStyle> {
    Ok(vm::SeriesStyle {
        fill: dict_value(item, "fill")?,
        line: dict_value(item, "line")?,
        line_width: dict_value(item, "line_width")?,
        smooth: dict_value(item, "smooth")?.unwrap_or(false),
        marker: dict_value(item, "marker")?,
        points: dict_value(item, "points")?.unwrap_or_default(),
        trendline: dict_value(item, "trendline")?,
        kind: dict_value(item, "kind")?,
        secondary: dict_value(item, "secondary")?.unwrap_or(false),
    })
}

/// The data labels and axis settings in `add_sheet_chart`'s *options* dict.
#[cfg(feature = "python")]
pub(super) fn apply_chart_options(
    extra: &Bound<'_, PyDict>,
    options: &mut vm::ChartOptions,
) -> PyResult<()> {
    if let Some(labels) = dict_value::<Vec<String>>(extra, "labels")? {
        let has = |name: &str| labels.iter().any(|label| label == name);
        options.labels = Some(vm::DataLabels {
            value: has("value"),
            category: has("category"),
            series_name: has("series_name"),
            percent: has("percent"),
        });
    }
    for (axis, prefix) in [(&mut options.x_axis, "x"), (&mut options.y_axis, "y")] {
        axis.min = dict_value(extra, &format!("{prefix}_min"))?;
        axis.max = dict_value(extra, &format!("{prefix}_max"))?;
        axis.number_format = dict_value(extra, &format!("{prefix}_number_format"))?;
        axis.hide_gridlines =
            !dict_value::<bool>(extra, &format!("{prefix}_gridlines"))?.unwrap_or(true);
        axis.hidden = dict_value(extra, &format!("{prefix}_hidden"))?.unwrap_or(false);
    }
    Ok(())
}
