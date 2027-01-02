//! JavaScript entry points of the SheetJS-compatible number formatter.

use crate::ssf::{self, SsfError, Value};
use elixcee::diagnostics::json_string;
use js_sys::{Date, Error, Object, RangeError, Reflect, TypeError};
use std::collections::{BTreeMap, HashMap};
use wasm_bindgen::{JsCast, prelude::*};

fn js_error(error: SsfError) -> JsValue {
    match error {
        SsfError::Error(message) => Error::new(&message).into(),
        SsfError::Range(message) => RangeError::new(&message).into(),
        SsfError::Type(message) => TypeError::new(&message).into(),
        SsfError::Thrown(message) => JsValue::from_str(&message),
    }
}

fn option(options: &JsValue, name: &str) -> Result<JsValue, JsValue> {
    if options.is_object() {
        Reflect::get(options, &JsValue::from_str(name))
    } else {
        Ok(JsValue::UNDEFINED)
    }
}

/// An entry of a caller's or the shared format table.
fn table_entry(table: &JsValue, id: f64) -> Result<Option<String>, JsValue> {
    if !table.is_object() {
        return Ok(None);
    }
    let entry = Reflect::get(table, &JsValue::from_f64(id))?;
    Ok(entry.as_string())
}

/// The format code for a number format id: the caller's table, then the table
/// entry of the id that stands in for it, then the built-in text.
fn resolve_id(id: f64, own: &JsValue, shared: &JsValue) -> Result<String, JsValue> {
    let table = if own.is_object() { own } else { shared };
    if let Some(code) = table_entry(table, id)? {
        return Ok(code);
    }
    if id < 0.0 || id.fract() != 0.0 || id > f64::from(u32::MAX) {
        return Ok(ssf::GENERAL.into());
    }
    let id = id as u32;
    if let Some(substitute) = ssf::substitute_id(id) {
        for table in [own, shared] {
            if let Some(code) = table_entry(table, f64::from(substitute))? {
                return Ok(code);
            }
        }
    }
    Ok(ssf::fallback(id).into())
}

/// A workbook's number formats, resolved for the cells `readWorkbook` returns.
pub struct CellFormats {
    codes: BTreeMap<u32, String>,
    date1904: bool,
}

impl CellFormats {
    /// Resolve every format id in `used`: the workbook's own formats first,
    /// then `shared`, the table that `SSF.load` changes.
    pub fn new(
        used: impl Iterator<Item = u32>,
        own: &HashMap<u32, String>,
        shared: &JsValue,
        date1904: bool,
    ) -> Result<Self, JsValue> {
        let mut codes = BTreeMap::new();
        for id in used {
            if codes.contains_key(&id) {
                continue;
            }
            let code = if let Some(code) = own.get(&id) {
                code.clone()
            } else if let Some(target) = ssf::substitute_id(id).filter(|_| (67..=71).contains(&id))
            {
                let builtin = || ssf::builtin(target).unwrap_or(ssf::GENERAL).into();
                own.get(&target).cloned().unwrap_or_else(builtin)
            } else if shared.is_object() {
                table_entry(shared, f64::from(id))?.unwrap_or_else(|| ssf::GENERAL.into())
            } else {
                ssf::builtin(id).unwrap_or(ssf::GENERAL).into()
            };
            codes.insert(id, code);
        }
        Ok(CellFormats { codes, date1904 })
    }

    fn code(&self, id: u32) -> &str {
        self.codes.get(&id).map_or(ssf::GENERAL, String::as_str)
    }

    /// The displayed text, or `None` when the format code is invalid.
    pub fn text(&self, id: u32, value: f64) -> Option<String> {
        if !value.is_finite() {
            return Some(String::new());
        }
        ssf::format(self.code(id), Value::Number(value), self.date1904).ok()
    }

    /// `{"<id>":["<format code>",<whether it shows a date>],...}`.
    pub fn json(&self) -> String {
        let entries: Vec<String> = self
            .codes
            .iter()
            .map(|(id, code)| format!("\"{id}\":[{},{}]", json_string(code), ssf::is_date(code)))
            .collect();
        format!("{{{}}}", entries.join(","))
    }
}

/// The serial number of a `Date` in local time, as ssf computes it.
fn date_serial(date: &Date, date1904: bool) -> f64 {
    const DAY_MS: f64 = 86_400_000.0;
    let base = Date::new_with_year_month_day(1899, 11, 31);
    let leap_bug_end = Date::new_with_year_month_day(1900, 2, 1);
    let mut epoch = date.get_time();
    if date1904 {
        epoch -= 1461.0 * DAY_MS;
    } else if epoch >= leap_bug_end.get_time() {
        epoch += DAY_MS;
    }
    let offset = (date.get_timezone_offset() - base.get_timezone_offset()) * 60_000.0;
    (epoch - (base.get_time() + offset)) / DAY_MS
}

/// `SSF.format(format, value, options)`. `shared` is the table that
/// `SSF.load` changes.
/// [`ssf_format`] over many numbers in one call, so the boundary is crossed
/// once. Returns the texts as a JSON array.
#[wasm_bindgen(js_name = ssfFormatNumbers)]
pub fn ssf_format_numbers(
    format: &JsValue,
    values: &[f64],
    options: &JsValue,
    shared: &JsValue,
) -> Result<String, JsValue> {
    let date1904 = option(options, "date1904")?.is_truthy();
    let code = format_code(format, options, shared)?;
    let mut out = String::from("[");
    for (i, &number) in values.iter().enumerate() {
        if i > 0 {
            out.push(',');
        }
        let text = format_number(&code, number, date1904)?;
        out.push_str(&elixcee::diagnostics::json_string(&text));
    }
    out.push(']');
    Ok(out)
}

fn format_number(code: &str, number: f64, date1904: bool) -> Result<String, JsValue> {
    if number.is_nan() {
        return Ok("#NUM!".into());
    }
    if number.is_infinite() {
        return Ok("#DIV/0!".into());
    }
    ssf::format(code, Value::Number(number), date1904).map_err(js_error)
}

/// The format code behind the first argument of `SSF.format`.
fn format_code(format: &JsValue, options: &JsValue, shared: &JsValue) -> Result<String, JsValue> {
    let date_format = || option(options, "dateNF").map(|v| v.as_string().filter(|f| !f.is_empty()));
    Ok(if let Some(id) = format.as_f64() {
        match date_format()? {
            Some(code) if id == 14.0 => code,
            _ => resolve_id(id, &option(options, "table")?, shared)?,
        }
    } else {
        match (format.as_string(), date_format()?) {
            (Some(code), Some(date_format)) if code == "m/d/yy" => date_format,
            (code, _) => code.unwrap_or_default(),
        }
    })
}

#[wasm_bindgen(js_name = ssfFormat)]
pub fn ssf_format(
    format: &JsValue,
    value: &JsValue,
    options: &JsValue,
    shared: &JsValue,
) -> Result<String, JsValue> {
    let date1904 = option(options, "date1904")?.is_truthy();
    let code = format_code(format, options, shared)?;
    if let Some(number) = value.as_f64() {
        return format_number(&code, number, date1904);
    }
    if let Some(text) = value.as_string() {
        return ssf::format(&code, Value::Text(&text), date1904).map_err(js_error);
    }
    if let Some(flag) = value.as_bool() {
        return ssf::format(&code, Value::Bool(flag), date1904).map_err(js_error);
    }
    if value.is_null() || value.is_undefined() {
        // An empty text runs the same checks on the format and shows nothing.
        return ssf::format(&code, Value::Text(""), date1904).map_err(js_error);
    }
    if let Some(date) = value.dyn_ref::<Date>() {
        let serial = JsValue::from_f64(date_serial(date, date1904));
        let format = if ssf::is_general(&code) {
            JsValue::from_f64(14.0)
        } else {
            JsValue::from_str(&code)
        };
        return ssf_format(&format, &serial, options, shared);
    }
    Err(Error::new("unsupported value in General format: [object Object]").into())
}

/// `SSF.is_date(format)`: whether a format code shows a date or time.
#[wasm_bindgen(js_name = ssfIsDate)]
pub fn ssf_is_date(format: &str) -> bool {
    ssf::is_date(format)
}

/// The built-in format codes, keyed by id.
#[wasm_bindgen(js_name = ssfTable)]
pub fn ssf_table() -> Result<Object, JsValue> {
    let table = Object::new();
    for (id, code) in ssf::TABLE {
        Reflect::set(&table, &JsValue::from(id), &JsValue::from_str(code))?;
    }
    Ok(table)
}

/// `SSF.parse_date_code(value, options, hijri)`.
#[wasm_bindgen(js_name = ssfParseDateCode)]
pub fn ssf_parse_date_code(
    value: f64,
    options: &JsValue,
    hijri: Option<bool>,
) -> Result<JsValue, JsValue> {
    let date1904 = option(options, "date1904")?.is_truthy();
    let Some(code) = ssf::parse_date_code(value, date1904, hijri.unwrap_or(false)) else {
        return Ok(JsValue::NULL);
    };
    let out = Object::new();
    for (name, field) in [
        ("D", code.days),
        ("T", code.seconds),
        ("u", code.fraction),
        ("y", f64::from(code.y)),
        ("m", f64::from(code.m)),
        ("d", f64::from(code.d)),
        ("H", code.h),
        ("M", code.min),
        ("S", code.s),
        ("q", f64::from(code.weekday)),
    ] {
        Reflect::set(&out, &JsValue::from_str(name), &JsValue::from_f64(field))?;
    }
    Ok(out.into())
}
