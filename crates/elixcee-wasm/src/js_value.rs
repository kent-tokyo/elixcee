//! Small helpers for reading a loosely typed JavaScript object the way
//! JavaScript itself would.

use crate::js_num;
use js_sys::{Array, Error, RangeError, Reflect};
use wasm_bindgen::{JsCast, prelude::*};

#[wasm_bindgen]
extern "C" {
    /// `String(value)`.
    #[wasm_bindgen(js_name = String, catch)]
    fn js_string(value: &JsValue) -> Result<String>;

    /// `Number(value)`.
    #[wasm_bindgen(js_name = Number, catch)]
    fn js_number(value: &JsValue) -> Result<f64>;

    /// A cell object. Named getters are faster than `Reflect::get`, and every
    /// cell goes through these.
    pub type Cell;
    #[wasm_bindgen(method, getter, structural)]
    pub fn t(this: &Cell) -> JsValue;
    #[wasm_bindgen(method, getter, structural)]
    pub fn v(this: &Cell) -> JsValue;
    #[wasm_bindgen(method, getter, structural)]
    pub fn f(this: &Cell) -> JsValue;
    #[wasm_bindgen(method, getter, structural)]
    pub fn z(this: &Cell) -> JsValue;
    #[wasm_bindgen(method, getter, structural)]
    pub fn s(this: &Cell) -> JsValue;
    #[wasm_bindgen(method, getter, structural)]
    pub fn l(this: &Cell) -> JsValue;
    #[wasm_bindgen(method, getter, structural)]
    pub fn c(this: &Cell) -> JsValue;
}

pub type Result<T> = std::result::Result<T, JsValue>;

/// `value?.[name]`.
pub fn get(value: &JsValue, name: &str) -> Result<JsValue> {
    if value.is_object() || value.is_function() {
        Reflect::get(value, &JsValue::from_str(name))
    } else {
        Ok(JsValue::UNDEFINED)
    }
}

/// `String(value)`.
pub fn text(value: &JsValue) -> Result<String> {
    if let Some(text) = value.as_string() {
        Ok(text)
    } else if let Some(number) = value.as_f64() {
        Ok(js_num::to_string(number))
    } else {
        js_string(value)
    }
}

/// `String(value || fallback)`.
pub fn text_or(value: &JsValue, fallback: &str) -> Result<String> {
    if value.is_truthy() {
        text(value)
    } else {
        Ok(fallback.into())
    }
}

/// `String(value ?? '')`.
pub fn text_or_empty(value: &JsValue) -> Result<String> {
    if is_nullish(value) {
        Ok(String::new())
    } else {
        text(value)
    }
}

/// `Number(value)`, or NaN for a value that cannot be converted.
pub fn number(value: &JsValue) -> f64 {
    if let Some(number) = value.as_f64() {
        number
    } else if value.is_undefined() {
        f64::NAN
    } else {
        js_number(value).unwrap_or(f64::NAN)
    }
}

/// `value` when `Number.isInteger(value)`.
pub fn integer(value: &JsValue) -> Option<f64> {
    value.as_f64().filter(|n| n.is_finite() && n.fract() == 0.0)
}

pub fn is_nullish(value: &JsValue) -> bool {
    value.is_null() || value.is_undefined()
}

/// `first ?? second`.
pub fn coalesce(first: JsValue, second: impl FnOnce() -> Result<JsValue>) -> Result<JsValue> {
    if is_nullish(&first) {
        second()
    } else {
        Ok(first)
    }
}

pub fn array(value: &JsValue) -> Option<&Array> {
    if Array::is_array(value) {
        value.dyn_ref()
    } else {
        None
    }
}

/// The items of `value` when it is an array; holes read as `undefined`.
pub fn items(value: &JsValue) -> Vec<JsValue> {
    array(value).map(Array::to_vec).unwrap_or_default()
}

fn with_code(error: JsValue, code: &str) -> JsValue {
    // Setting a plain property on a fresh error cannot fail.
    let _ = Reflect::set(&error, &JsValue::from_str("code"), &JsValue::from_str(code));
    error
}

pub fn error(code: &str, message: &str) -> JsValue {
    with_code(Error::new(message).into(), code)
}

pub fn range_error(code: &str, message: &str) -> JsValue {
    with_code(RangeError::new(message).into(), code)
}
